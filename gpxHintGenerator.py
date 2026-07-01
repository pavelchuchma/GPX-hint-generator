#!/usr/bin/env python3
"""Generate a "hint list" spreadsheet from a GPX file.

For the "1000 mil" ultra-cycling event, each route leg (a GPX <rte>) is
summarised into a list of significant waypoints with distances. This replaces
the old clipboard + grep/sed workflow (hints/getHintList.bat).

Selection of the significant route points reproduces the old filter:

    grep "^[A-Z0-9] \\|^z[0-9][0-9] \\|^CP\\|^FINISH"

applied to each route point's name. In addition, a text file of waypoint names
can be supplied via --include to force-include points regardless of the filter.

Distances are computed as cumulative great-circle (haversine) distance along the
route points, which reproduces the reference totals within ~0.5 km.
"""

import argparse
import math
import os
import re
import sys
import unicodedata
import xml.etree.ElementTree as ET

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

GPX_NS = "http://www.topografix.com/GPX/1/1"
NS = {"g": GPX_NS}

# Ported from the old getHintList.bat grep. Applied to each route point name.
HINT_RE = re.compile(r"^[A-Z0-9] |^z[0-9][0-9] |^CP|^FINISH")

# "No riding" ban: starts at a ZAKAZ point and ends at the next re-allowed point.
# Matched against an accent-normalised name (so e.g. "JÍZDA" matches "JIZDA").
# The ban may span several routes; its length is reported in column F of the
# Hints sheet on the row where the ban starts.
BAN_START_RE = re.compile("ZAKAZ NOC|JIZDA.*ZAKAZ")
BAN_END_RE = re.compile("NOCNI JIZDA POV|JIZDA.*POVOL")


def strip_accents(s):
    """Remove diacritics so ban patterns match regardless of accents."""
    return "".join(c for c in unicodedata.normalize("NFD", s)
                   if unicodedata.category(c) != "Mn")

EARTH_RADIUS_KM = 6371.0

# A GPS route cannot hold more than this many points.
MAX_ROUTE_POINTS = 250


def haversine(a, b):
    """Great-circle distance in km between (lat, lon) tuples a and b."""
    lat1, lon1, lat2, lon2 = map(math.radians, [a[0], a[1], b[0], b[1]])
    d = (
        math.sin((lat2 - lat1) / 2) ** 2
        + math.cos(lat1) * math.cos(lat2) * math.sin((lon2 - lon1) / 2) ** 2
    )
    return 2 * EARTH_RADIUS_KM * math.asin(math.sqrt(d))


# Fitting a column to the *rendered* width of proportional text (not the raw
# character count). The Excel column-width unit is the width of the '0' digit, so
# we express text width in multiples of that. Preferred: measure with the real
# font (Calibri is Excel's default) via Pillow. Fallback: a weight table
# calibrated to Calibri metrics (digits are exactly 1.0 by definition).
_FONT_CANDIDATES = [
    "/Applications/Microsoft OneNote.app/Contents/Resources/DFonts/Calibri.ttf",
    "/Library/Fonts/Microsoft/Calibri.ttf",
    "/Library/Fonts/Calibri.ttf",
    "/System/Library/Fonts/Supplemental/Arial.ttf",  # metric-similar fallback
    "/Library/Fonts/Arial.ttf",
]
_FONT_CACHE = {}

_WIDE_CHARS = set("mwMW@%")
_NARROW_CHARS = set("iljI")
_THIN_CHARS = set(" .,;:!'\"|()[]{}`ftr")


def _char_width(ch):
    if ch.isdigit():
        return 1.0
    if ch in _WIDE_CHARS:
        return 1.3
    if ch in _NARROW_CHARS:
        return 0.35
    if ch in _THIN_CHARS:
        return 0.45
    if ch.isupper():
        return 1.0
    return 0.9  # lowercase and other


def _measure_font():
    """Return (font, zero_width) for rendered text measurement, or (None, None)."""
    if "font" not in _FONT_CACHE:
        font = None
        try:
            from PIL import ImageFont
            for path in _FONT_CANDIDATES:
                if os.path.isfile(path):
                    font = ImageFont.truetype(path, 100)  # large size => precise
                    break
        except Exception:
            font = None
        _FONT_CACHE["font"] = font
        _FONT_CACHE["zero"] = font.getlength("0") if font else None
    return _FONT_CACHE["font"], _FONT_CACHE["zero"]


def text_width(s, size=11, base_size=11, pad=0.8):
    """Excel column width needed to show `s` at font `size` (in digit-width units)."""
    font, zero = _measure_font()
    if font is not None:
        units = font.getlength(s) / zero
    else:
        units = sum(_char_width(c) for c in s)
    return units * (size / base_size) + pad


def round_sig(x, sig=3):
    """Round x to `sig` significant figures (0 stays 0)."""
    if x == 0:
        return 0.0
    return round(x, -int(math.floor(math.log10(abs(x)))) + (sig - 1))


def parse_routes(gpx_path):
    """Return list of (route_name, [(ptname, lat, lon), ...])."""
    root = ET.parse(gpx_path).getroot()
    routes = []
    for rte in root.findall("g:rte", NS):
        name = rte.findtext("g:name", default="", namespaces=NS) or ""
        pts = []
        for p in rte.findall("g:rtept", NS):
            ptname = p.findtext("g:name", default="", namespaces=NS) or ""
            pts.append((ptname, float(p.get("lat")), float(p.get("lon"))))
        routes.append((name, pts))
    return routes


def load_include(path):
    """Load force-include waypoint names (one per line; # comments ignored)."""
    names = set()
    with open(path, encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if line and not line.startswith("#"):
                names.add(line)
    return names


def route_cumulatives(points):
    """Return (list of raw cumulative km per point, raw total km)."""
    cum = []
    dist = 0.0
    prev = None
    for _name, lat, lon in points:
        if prev is not None:
            dist += haversine(prev, (lat, lon))
        prev = (lat, lon)
        cum.append(dist)
    return cum, (dist if cum else 0.0)


def compute_bans(routes, cums, totals):
    """Locate "no night riding" bans and measure their length along the routes.

    A ban starts at a point matching BAN_START_RE and ends at the next point
    matching BAN_END_RE, scanning all route points in order (bans may span
    several routes, which connect end-to-end).

    Returns (bans, in_ban):
      bans   -- dict mapping the ban's start point (route_index, point_index)
                -> ban length in km (raw).
      in_ban -- set of (route_index, point_index) for every point inside a ban,
                from the start point up to and including the end point.
    """
    # Flat list of every point with its route/point index and raw cumulative.
    flat = []
    for ri, (_name, points) in enumerate(routes):
        for pi, (name, _lat, _lon) in enumerate(points):
            flat.append((ri, pi, strip_accents(name), cums[ri][pi]))

    bans = {}
    in_ban = set()
    i = 0
    while i < len(flat):
        ri, pi, name, cum_i = flat[i]
        if BAN_START_RE.search(name):
            for j in range(i + 1, len(flat)):
                rj, pj, name_j, cum_j = flat[j]
                if BAN_END_RE.search(name_j):
                    if rj == ri:
                        length = cum_j - cum_i
                    else:
                        length = (totals[ri] - cum_i) + cum_j
                        length += sum(totals[k] for k in range(ri + 1, rj))
                    bans[(ri, pi)] = length
                    for k in range(i, j + 1):
                        in_ban.add((flat[k][0], flat[k][1]))
                    break
        i += 1
    return bans, in_ban


def build_hints(route_index, points, cum, total_raw, include_set, bans, in_ban):
    """Select hint rows for one route.

    Returns (total_km, [(name, cum_km, remain_km, delta_km, ban_km, in_ban), ...]).
    Distances are rounded to 3 significant figures; delta and remaining are
    derived from the rounded cumulative values (matching the reference sheet).
    ban_km is set only on rows that start a "no night riding" ban; in_ban flags
    rows that fall inside a ban (for shading).
    """
    total_r = round_sig(total_raw, 3)
    rows = []
    prev_cum_r = None
    for pi, (name, _lat, _lon) in enumerate(points):
        if not (HINT_RE.match(name) or name in include_set):
            continue
        cum_r = round_sig(cum[pi], 3)
        remain_r = round_sig(total_r - cum_r, 3)
        delta_r = cum_r if prev_cum_r is None else round_sig(cum_r - prev_cum_r, 3)
        prev_cum_r = cum_r
        ban_km = bans.get((route_index, pi))
        ban_r = round(ban_km, 1) if ban_km is not None else None
        rows.append((name, cum_r, remain_r, delta_r, ban_r, (route_index, pi) in in_ban))
    return total_r, rows


def _fmt_general(x):
    """Excel 'General'-like: whole numbers without a decimal, else minimal."""
    if x is None:
        return ""
    return str(int(x)) if float(x).is_integer() else ("%g" % x)


def _fmt_1(x):
    """Excel '0.0' format: always one decimal place."""
    return "" if x is None else "%.1f" % x


# PDF fonts: prefer a Central-European-capable TrueType (Slovak/Czech diacritics
# like š/ž/ú/ř must render). Arial ships on macOS; DejaVu/Liberation on Linux.
# Fall back to the built-in Helvetica (WinAnsi) only as a last resort.
_PDF_REGULAR_FONTS = [
    ("Arial", "/System/Library/Fonts/Supplemental/Arial.ttf"),
    ("Arial", "/Library/Fonts/Arial.ttf"),
    ("DejaVuSans", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
    ("LiberationSans", "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf"),
]
_PDF_BOLD_FONTS = [
    ("Arial-Bold", "/System/Library/Fonts/Supplemental/Arial Bold.ttf"),
    ("Arial-Bold", "/Library/Fonts/Arial Bold.ttf"),
    ("DejaVuSans-Bold", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
    ("LiberationSans-Bold", "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf"),
]


def _register_pdf_fonts():
    """Register and return (regular, bold) font names for the PDF."""
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont

    def pick(candidates, fallback):
        for name, path in candidates:
            if os.path.isfile(path):
                pdfmetrics.registerFont(TTFont(name, path))
                return name
        return fallback

    return (pick(_PDF_REGULAR_FONTS, "Helvetica"),
            pick(_PDF_BOLD_FONTS, "Helvetica-Bold"))


def write_pdf(routes_data, out_path):
    """Render the Hints sheet to a portrait A4 PDF (routes_data as write_workbook).

    Reproduces the printed hint list: one continuous single-column table flowing
    across pages, with a bold route-header row (name + total km) followed by hint
    rows (name, cumulative, remaining, leg). The ban column carries the ban length
    in bold and is grey-shaded for every point that falls inside a night-riding ban.
    """
    from reportlab.lib.colors import Color
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.pdfbase.pdfmetrics import stringWidth
    from reportlab.platypus import (KeepTogether, SimpleDocTemplate, Spacer,
                                    Table, TableStyle)

    regular, bold = _register_pdf_fonts()
    ban_shade = Color(0.85, 0.85, 0.85)
    body_sz, head_sz = 10, 12
    pad = 2 + 5  # LEFTPADDING + RIGHTPADDING

    # Size every column to its widest cell so the table is only as wide as its
    # content -- a narrow strip that is easy to read on the handlebars. The route
    # header (name + total km) is bold/larger, the ban value is bold.
    name_w = 0.0
    num_w = [0.0, 0.0, 0.0, 0.0]  # cum, remaining, leg, ban
    for name, _npts, total_km, rows in routes_data:
        name_w = max(name_w, stringWidth(name, bold, head_sz))
        num_w[0] = max(num_w[0], stringWidth(_fmt_general(total_km), bold, head_sz))
        for ptname, cum_r, remain_r, delta_r, ban_r, _in_ban in rows:
            name_w = max(name_w, stringWidth(ptname, regular, body_sz))
            num_w[0] = max(num_w[0], stringWidth(_fmt_general(cum_r), regular, body_sz))
            num_w[1] = max(num_w[1], stringWidth(_fmt_1(remain_r), regular, body_sz))
            num_w[2] = max(num_w[2], stringWidth(_fmt_1(delta_r), regular, body_sz))
            num_w[3] = max(num_w[3], stringWidth(_fmt_1(ban_r), bold, body_sz))
    col_widths = [name_w + pad] + [w + pad for w in num_w]

    base_style = [
        ("FONTNAME", (0, 0), (-1, -1), regular),
        ("FONTSIZE", (0, 0), (-1, -1), body_sz),
        ("ALIGN", (1, 0), (-1, -1), "RIGHT"),   # numeric columns right-aligned
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 2),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
        ("TOPPADDING", (0, 0), (-1, -1), 0.5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 0.5),
    ]

    # One table per route, wrapped in KeepTogether so a segment is never split
    # across a page break -- it moves whole to the next page if it does not fit
    # (only a segment taller than a full page is forced to split).
    story = []
    for name, _npts, total_km, rows in routes_data:
        data = [[name, _fmt_general(total_km), "", "", ""]]
        style = list(base_style)
        style.append(("FONTNAME", (0, 0), (-1, 0), bold))
        style.append(("FONTSIZE", (0, 0), (-1, 0), head_sz))
        i = 1
        for ptname, cum_r, remain_r, delta_r, ban_r, in_ban in rows:
            data.append([ptname, _fmt_general(cum_r), _fmt_1(remain_r),
                         _fmt_1(delta_r), _fmt_1(ban_r)])
            if in_ban:
                style.append(("BACKGROUND", (4, i), (4, i), ban_shade))
            if ban_r is not None:
                style.append(("FONTNAME", (4, i), (4, i), bold))
            i += 1
        table = Table(data, colWidths=col_widths, hAlign="LEFT")
        table.setStyle(TableStyle(style))
        story.append(KeepTogether(table))
        story.append(Spacer(1, 10))  # gap between segments

    doc = SimpleDocTemplate(out_path, pagesize=A4,
                            leftMargin=8 * mm, rightMargin=8 * mm,
                            topMargin=12 * mm, bottomMargin=12 * mm,
                            title=os.path.basename(out_path))
    doc.build(story)


def write_workbook(routes_data, out_path):
    """routes_data: list of (name, npts, total_km, rows)."""
    wb = openpyxl.Workbook()

    right = Alignment(horizontal="right")

    toc = wb.active
    toc.title = "TOC"
    base = toc.cell(1, 1).font                    # workbook default font
    header_font = Font(name=base.name, size=base.size, bold=True)
    base_size = base.size or 11

    headers = [(2, "Route"), (3, "km"), (4, "Points")]
    for col, label in headers:
        c = toc.cell(1, col, label)
        c.font = header_font
        if col != 2:
            c.alignment = right
    toc_b_width = text_width("Route", base_size, base_size)
    r = 2
    for name, npts, total_km, _rows in routes_data:
        toc.cell(r, 2, name)      # B: route name
        toc.cell(r, 3, total_km)  # C: total length (km)
        toc.cell(r, 4, npts)      # D: number of route points
        toc_b_width = max(toc_b_width, text_width(str(name), base_size, base_size))
        r += 1
    # Only column B (route names) gets a fitted width; C/D keep the default.
    toc.column_dimensions["B"].width = toc_b_width

    hints = wb.create_sheet("Hints")
    default_font_name = hints.cell(1, 1).font.name  # keep the sheet's original font
    route_font = Font(name=default_font_name, size=13, bold=True)
    ban_len_font = Font(name=default_font_name, bold=True)
    ban_fill = PatternFill("solid", fgColor="D9D9D9")

    b_width = 0.0
    r = 2
    for name, _npts, total_km, rows in routes_data:
        hints.cell(r, 2, name).font = route_font
        hints.cell(r, 3, total_km).font = route_font
        b_width = max(b_width, text_width(str(name), 13, base_size))
        r += 1
        for ptname, cum_r, remain_r, delta_r, ban_r, in_ban in rows:
            hints.cell(r, 2, ptname)
            hints.cell(r, 3, cum_r)
            hints.cell(r, 4, remain_r)
            hints.cell(r, 5, delta_r)
            fcell = hints.cell(r, 6)
            if ban_r is not None:
                fcell.value = ban_r          # F: length of a no-night-riding ban
                fcell.font = ban_len_font    # ban length in bold
            if in_ban:
                fcell.fill = ban_fill        # shade only column F inside a ban
            b_width = max(b_width, text_width(str(ptname), base_size, base_size))
            r += 1
        r += 1  # blank spacer row between routes

    # Fit column B to the widest rendered text (no reserve; column C is
    # right-aligned so a gap always remains). Print in black & white.
    hints.column_dimensions["B"].width = b_width
    hints.page_setup.blackAndWhite = True

    wb.save(out_path)


def main(argv=None):
    ap = argparse.ArgumentParser(description="Generate a hint list xlsx from a GPX file.")
    ap.add_argument("gpx", help="input GPX file")
    ap.add_argument("-o", "--output", help="output xlsx path "
                    "(default: '<gpx-dir>/<gpx-stem> Hints.xlsx')")
    ap.add_argument("--include", metavar="FILE",
                    help="text file of waypoint names (one per line) to force-include")
    args = ap.parse_args(argv)

    if not os.path.isfile(args.gpx):
        ap.error(f"GPX file not found: {args.gpx}")

    out_path = args.output
    if not out_path:
        d = os.path.dirname(os.path.abspath(args.gpx))
        stem = os.path.splitext(os.path.basename(args.gpx))[0]
        out_path = os.path.join(d, f"{stem} Hints.xlsx")

    include_set = load_include(args.include) if args.include else set()

    routes = parse_routes(args.gpx)
    if not routes:
        print("No <rte> routes found in GPX.", file=sys.stderr)
        return 1

    # A route with more than 250 points cannot be loaded onto the GPS device.
    oversized = [(name, len(points)) for name, points in routes if len(points) > MAX_ROUTE_POINTS]
    if oversized:
        print(f"ERROR: the following segment(s) exceed {MAX_ROUTE_POINTS} route "
              f"points and cannot be used on the GPS:", file=sys.stderr)
        for name, n in oversized:
            print(f"  {name}: {n} points", file=sys.stderr)
        return 1

    cums = []
    totals = []
    for _name, points in routes:
        cum, total_raw = route_cumulatives(points)
        cums.append(cum)
        totals.append(total_raw)

    bans, in_ban = compute_bans(routes, cums, totals)

    routes_data = []
    for ri, (name, points) in enumerate(routes):
        total_km, rows = build_hints(ri, points, cums[ri], totals[ri],
                                     include_set, bans, in_ban)
        routes_data.append((name, len(points), total_km, rows))
        nbans = sum(1 for row in rows if row[4] is not None)
        print(f"{name:24s} total={total_km:>6} km  points={len(points):4d}  "
              f"hints={len(rows)}  bans={nbans}")

    pdf_path = os.path.splitext(out_path)[0] + ".pdf"

    write_workbook(routes_data, out_path)
    write_pdf(routes_data, pdf_path)
    print(f"\nWrote {out_path}")
    print(f"Wrote {pdf_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
