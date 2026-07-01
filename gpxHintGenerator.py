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
import xml.etree.ElementTree as ET

import openpyxl

GPX_NS = "http://www.topografix.com/GPX/1/1"
NS = {"g": GPX_NS}

# Ported from the old getHintList.bat grep. Applied to each route point name.
HINT_RE = re.compile(r"^[A-Z0-9] |^z[0-9][0-9] |^CP|^FINISH")

EARTH_RADIUS_KM = 6371.0


def haversine(a, b):
    """Great-circle distance in km between (lat, lon) tuples a and b."""
    lat1, lon1, lat2, lon2 = map(math.radians, [a[0], a[1], b[0], b[1]])
    d = (
        math.sin((lat2 - lat1) / 2) ** 2
        + math.cos(lat1) * math.cos(lat2) * math.sin((lon2 - lon1) / 2) ** 2
    )
    return 2 * EARTH_RADIUS_KM * math.asin(math.sqrt(d))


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


def build_hints(points, include_set):
    """Compute cumulative distances and select hint rows for one route.

    Returns (total_km, [(name, cum_km, remain_km, delta_km), ...]).
    Distances are rounded to 3 significant figures; delta and remaining are
    derived from the rounded cumulative values (matching the reference sheet).
    """
    cum = 0.0
    prev = None
    selected = []  # (name, cum_raw)
    for name, lat, lon in points:
        if prev is not None:
            cum += haversine(prev, (lat, lon))
        prev = (lat, lon)
        if HINT_RE.match(name) or name in include_set:
            selected.append((name, cum))

    total_r = round_sig(cum, 3)
    rows = []
    prev_cum_r = None
    for name, cum_raw in selected:
        cum_r = round_sig(cum_raw, 3)
        remain_r = round_sig(total_r - cum_r, 3)
        delta_r = cum_r if prev_cum_r is None else round_sig(cum_r - prev_cum_r, 3)
        prev_cum_r = cum_r
        rows.append((name, cum_r, remain_r, delta_r))
    return total_r, rows


def write_workbook(routes_data, out_path):
    """routes_data: list of (name, npts, total_km, rows)."""
    wb = openpyxl.Workbook()

    toc = wb.active
    toc.title = "TOC"
    r = 2
    for name, npts, total_km, _rows in routes_data:
        toc.cell(r, 2, name)      # B: route name
        toc.cell(r, 3, total_km)  # C: total length (km)
        toc.cell(r, 6, npts)      # F: number of route points
        r += 1

    hints = wb.create_sheet("Hints")
    r = 2
    for name, _npts, total_km, rows in routes_data:
        hints.cell(r, 2, name)
        hints.cell(r, 3, total_km)
        r += 1
        for ptname, cum_r, remain_r, delta_r in rows:
            hints.cell(r, 2, ptname)
            hints.cell(r, 3, cum_r)
            hints.cell(r, 4, remain_r)
            hints.cell(r, 5, delta_r)
            r += 1
        r += 1  # blank spacer row between routes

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

    routes_data = []
    for name, points in routes:
        total_km, rows = build_hints(points, include_set)
        routes_data.append((name, len(points), total_km, rows))
        print(f"{name:24s} total={total_km:>6} km  points={len(points):4d}  hints={len(rows)}")

    write_workbook(routes_data, out_path)
    print(f"\nWrote {out_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
