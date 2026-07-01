# gpxHintGenerator

Generate a printable **hint list** (route book) from a GPX file for long-distance
cycling / randonneuring events such as *1000 mil*.

Each route (a GPX `<rte>`) is condensed into a compact list of significant
waypoints with distances, written to an **Excel workbook** and a **portrait A4
PDF** ready to print and tape to the handlebars.

It replaces the old manual workflow of exporting route directions from Garmin
BaseCamp into the clipboard and filtering them with `grep`/`sed`.

## Features

- Reads a GPX file and processes every route (`<rte>`) it contains.
- Selects the *significant* waypoints along each route (see
  [Waypoint selection](#waypoint-selection)).
- Computes cumulative, remaining and per-leg distances along the route.
- Detects **riding bans** (e.g. "no night riding" sections) and reports their
  length, even when a ban spans several routes.
- Validates that no route exceeds the GPS device limit of **250 points**.
- Produces two outputs:
  - `*.xlsx` — a `TOC` summary sheet and a `Hints` detail sheet.
  - `*.pdf` — the printable hint list, one segment per block, black & white.

## Requirements

- Python 3.8+
- [`openpyxl`](https://openpyxl.readthedocs.io/) — Excel output
- [`reportlab`](https://www.reportlab.com/opensource/) — PDF output
- [`Pillow`](https://python-pillow.org/) *(optional)* — measures text with the
  real font so Excel columns are fitted precisely; a built-in fallback is used
  if it (or a suitable font) is unavailable.

Install everything with:

```bash
pip install -r requirements.txt
```

## Usage

```bash
python3 gpxHintGenerator.py <input.gpx> [-o OUTPUT.xlsx] [--include NAMES.txt]
```

| Option | Description |
| --- | --- |
| `gpx` | Input GPX file (positional, required). |
| `-o`, `--output` | Output `.xlsx` path. Defaults to `<gpx-dir>/<gpx-stem> Hints.xlsx`. |
| `--include FILE` | Text file of waypoint names to force-include (see below). |

The PDF is written next to the `.xlsx` with the same base name.

### Examples

```bash
# Write "2024-Jih Hints.xlsx" and "2024-Jih Hints.pdf" next to the GPX
python3 gpxHintGenerator.py "2024-Jih.gpx"

# Choose the output location explicitly
python3 gpxHintGenerator.py "2024-Jih.gpx" -o "out/hints.xlsx"

# Force-include extra waypoints
python3 gpxHintGenerator.py "2024-Jih.gpx" --include extra-points.txt
```

Console output summarises each route:

```
j01-Višňov               total= 108.0 km  points= 237  hints=14  bans=0
j02 Chata Hrešná         total=  50.7 km  points= 158  hints=9   bans=0
...
```

## Waypoint selection

A route point becomes a hint if **either** of the following holds:

1. Its name matches the selection filter (ported from the original `grep`):

   ```
   ^[A-Z0-9] | ^z[0-9][0-9] | ^CP | ^FINISH
   ```

   i.e. a name starting with an uppercase letter or digit followed by a space,
   or `z` + two digits + space, or `CP…`, or `FINISH…`.

2. Its exact name is listed in the `--include` file.

### The `--include` file

A plain-text file with one waypoint name per line. Blank lines and lines
starting with `#` are ignored. Any route point whose name matches a line is
added to the hint list even if it would not pass the selection filter — useful
for adding a start point, a shop, or any custom note.

> If a waypoint is the last hint of one route and the first hint of the next,
> it appears in **both** routes.

## Output format

### `TOC` sheet

One row per route with headers **Route**, **km** (total length) and **Points**
(number of route points).

### `Hints` sheet

For each route, a bold header row (route name + total km) followed by one row
per selected waypoint:

| Column | Meaning |
| --- | --- |
| B | Waypoint name |
| C | Cumulative distance from the route start (km) |
| D | Remaining distance to the route end (km) |
| E | Distance from the previous hint (km) |
| F | Length of a riding ban (only on the ban's first point) |

Distances in C–E are rounded to 3 significant figures; ban lengths in F are
rounded to one decimal place. The sheet is set to print in black & white.

### Riding bans

Some events forbid riding on certain sections (e.g. at night). A ban:

- **starts** at a point whose (accent-insensitive) name matches
  `ZAKAZ NOC` or `JIZDA.*ZAKAZ`, and
- **ends** at the next point matching `NOCNI JIZDA POV` or `JIZDA.*POVOL`.

The ban length — measured along the route path and **spanning route
boundaries** if necessary — is written in **column F** on the ban's starting
row. Every point inside a ban (start through end inclusive) is lightly shaded
grey in the PDF and in column F of the workbook.

## Distances

Distances are computed as the cumulative **great-circle (haversine)** distance
between consecutive route points. This is an approximation of the real road
distance (route legs are not perfectly straight) but reproduces reference route
totals to within roughly 0.5 km.

## Validation

A GPS route cannot hold more than **250 points**. If any route exceeds this, the
script prints the offending segment(s) and exits without writing any output —
such a route cannot be loaded onto the device and must be split.

## License

No license file is included yet; add one (e.g. MIT) before publishing if you
want to allow reuse.
