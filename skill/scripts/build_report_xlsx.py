# -*- coding: utf-8 -*-
"""Build a Jounce bumper (JB) static-test report workbook.

Reads the instrument export (one group = PositionValue / LoadValue columns),
rounds every value to 2 decimals, derives the remaining-height column from the
free height H0, writes the Spec control-point limit table, and draws the combo
"L-D curve" chart plus an identical zoomed copy underneath it.

Usage:
  python build_report_xlsx.py --src raw.xlsx --h0 103 \
      --spec "68,0,470,74;49,0,1044,157;24.4,2.5,15880,0"

Spec syntax: one point per segment, "H,Htol,F,Ftol" separated by ';'.
A JSON list is also accepted: '[{"h":68,"h_tol":0,"f":470,"f_tol":74}, ...]'.
"""
import argparse
import json
import os
import sys
from copy import copy

from openpyxl import load_workbook
from openpyxl.chart import Reference, ScatterChart, Series
from openpyxl.chart.layout import Layout, ManualLayout
from openpyxl.chart.marker import Marker
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

NUMFMT = "0.00"
COLORS = ("1F4E79", "C00000", "2E7D32", "7030A0")
PLOT_LAYOUT = dict(layoutTarget="inner", xMode="edge", yMode="edge",
                   x=0.0854395833333333, y=0.0762611111111111,
                   w=0.8727487268518519, h=0.8340474358974359)
LEGEND_LAYOUT = dict(xMode="edge", yMode="edge",
                     x=0.605, y=0.105, w=0.235, h=0.265)
ZOOM_LAYOUT = dict(layoutTarget="inner", xMode="edge", yMode="edge",
                   x=0.090, y=0.098, w=0.845, h=0.755)
THIN = Side(style="thin", color="808080")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HDR_FILL = PatternFill("solid", fgColor="DDEBF7")
CENTER = Alignment(horizontal="center", vertical="center")


def parse_spec(text):
    text = text.strip()
    if not text:
        sys.exit("error: --spec is required (ask the user for the control points)")
    if text.startswith("[") or text.startswith("{"):
        data = json.loads(text)
        if isinstance(data, dict):
            data = data.get("spec", [])
        return [dict(no=i + 1, h=float(d["h"]), h_tol=float(d.get("h_tol", 0)),
                     f=float(d["f"]), f_tol=float(d.get("f_tol", 0)))
                for i, d in enumerate(data)]
    points = []
    for chunk in text.split(";"):
        chunk = chunk.strip().replace("，", ",")
        if not chunk:
            continue
        parts = [float(x) for x in chunk.split(",")]
        if len(parts) != 4:
            sys.exit(f"error: bad spec segment {chunk!r}, expected H,Htol,F,Ftol")
        h, h_tol, f, f_tol = parts
        points.append(dict(no=len(points) + 1, h=h, h_tol=h_tol, f=f, f_tol=f_tol))
    if not points:
        sys.exit("error: --spec parsed to zero points")
    return points


def detect_groups(ws):
    """Return (header_row, [groups]) from PositionValue/LoadValue headers."""
    header_row, best = None, 0
    for r in range(1, min(ws.max_row, 30) + 1):
        hits = 0
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=r, column=c).value
            if isinstance(v, str) and v.strip().lower().replace(" ", "") == "positionvalue":
                hits += 1
        if hits > best:
            header_row, best = r, hits
    if not header_row:
        sys.exit("error: no PositionValue header row found in the workbook")

    groups = []
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=header_row, column=c).value
        if not (isinstance(v, str) and v.strip().lower().replace(" ", "") == "positionvalue"):
            continue
        title = None
        for rr in range(header_row - 1, 0, -1):
            tv = ws.cell(row=rr, column=c).value
            if isinstance(tv, str) and tv.strip():
                title = tv.strip()
                break
        title = title or f"Sample {len(groups) + 1}"
        groups.append(dict(pos=c, load=c + 1, rem=c + 2,
                           title=title, legend=short_title(title)))
    return header_row, groups


def short_title(text):
    """Legend label: drop the segments from the first CJK one on."""
    keep = []
    for part in text.split("-"):
        if any("\u4e00" <= ch <= "\u9fff" for ch in part):
            break
        keep.append(part)
    return "-".join(keep) if keep else text


def copy_style(frm, to):
    to.font = copy(frm.font)
    to.border = copy(frm.border)
    to.fill = copy(frm.fill)
    to.alignment = copy(frm.alignment)
    to.protection = copy(frm.protection)


def curve_points(ws, group, first_row):
    pts = []
    for r in range(first_row, ws.max_row + 1):
        h = ws.cell(row=r, column=group["rem"]).value
        f = ws.cell(row=r, column=group["load"]).value
        if isinstance(h, (int, float)) and isinstance(f, (int, float)):
            pts.append((float(h), float(f)))
    pts.sort(key=lambda t: t[0])
    return pts


def force_at(pts, h):
    if h <= pts[0][0]:
        return pts[0][1]
    if h >= pts[-1][0]:
        return pts[-1][1]
    for (h1, f1), (h2, f2) in zip(pts, pts[1:]):
        if h1 <= h <= h2:
            return f1 if h2 == h1 else f1 + (f2 - f1) * (h - h1) / (h2 - h1)
    return None


def spec_series(ws, first, last, h_col, f_col):
    ser = Series(Reference(ws, min_col=f_col, min_row=first, max_row=last),
                 Reference(ws, min_col=h_col, min_row=first, max_row=last),
                 title="Spec")
    ser.marker = Marker(symbol="circle", size=8,
                        spPr=GraphicalProperties(
                            solidFill="000000",
                            ln=LineProperties(solidFill="000000")))
    ser.graphicalProperties.line.noFill = True
    return ser


def make_chart(title, groups, ws, stats, spec_rows, spec_cols, bounds, plot_layout):
    """Combo chart: one smooth-line group per sample plus the Spec group."""
    charts = []
    for i, g in enumerate(groups):
        first, last = stats[g["title"]][0], stats[g["title"]][1]
        grp = ScatterChart()
        grp.scatterStyle = "lineMarker"
        ser = Series(Reference(ws, min_col=g["load"], min_row=first, max_row=last),
                     Reference(ws, min_col=g["rem"], min_row=first, max_row=last),
                     title=g["legend"])
        ser.smooth = True
        ser.marker = Marker(symbol="none")
        ser.graphicalProperties.line = LineProperties(
            solidFill=COLORS[i % len(COLORS)], w=22000)
        grp.series.append(ser)
        charts.append(grp)

    if spec_rows:
        grp = ScatterChart()
        grp.scatterStyle = "marker"
        grp.series.append(spec_series(ws, spec_rows[0], spec_rows[1],
                                      spec_cols[0], spec_cols[1]))
        charts.append(grp)

    chart = charts[0]
    chart.title = title
    chart.title.overlay = True
    chart.style = 13
    chart.layout = Layout(manualLayout=ManualLayout(**plot_layout))
    chart.x_axis.title = "Remaining height (mm)"
    chart.y_axis.title = "Load (N)"
    for ax, pos, lo, hi, unit in ((chart.x_axis, "b", *bounds[0]),
                                  (chart.y_axis, "l", *bounds[1])):
        ax.delete = False
        ax.axPos = pos
        ax.crosses = "autoZero"
        ax.tickLblPos = "nextTo"
        ax.majorTickMark = "out"
        ax.number_format = "0"
        ax.scaling.min = lo
        ax.scaling.max = hi
        ax.minorUnit = None
        ax.majorUnit = unit
    chart.legend.position = "r"
    chart.legend.overlay = False
    chart.legend.layout = Layout(manualLayout=ManualLayout(**LEGEND_LAYOUT))
    for extra in charts[1:]:
        chart += extra
    return chart


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--src", required=True)
    ap.add_argument("--dst", default=None)
    ap.add_argument("--sheet", default=None)
    ap.add_argument("--h0", type=float, required=True,
                    help="free height H0 in mm (ask the user every time)")
    ap.add_argument("--spec", required=True,
                    help="H,Htol,F,Ftol;... or a JSON list")
    ap.add_argument("--zoom", default=None,
                    help='JSON {"x_min":40,"x_max":80,"y_min":0,"y_max":1600}')
    ap.add_argument("--title", default="L-D curve")
    args = ap.parse_args()

    spec = parse_spec(args.spec)
    zoom = json.loads(args.zoom) if args.zoom else dict(
        x_min=40, x_max=80, x_major=10, y_min=0, y_max=1600, y_major=200)

    dst = args.dst
    if not dst:
        stem, ext = os.path.splitext(args.src)
        dst = f"{stem}-剩余高度{ext}"

    wb = load_workbook(args.src, data_only=False)
    ws = wb[args.sheet] if args.sheet else wb.worksheets[0]
    header_row, groups = detect_groups(ws)

    # measured data: 2 decimals + remaining height
    stats = {}
    for g in groups:
        hdr = ws.cell(row=header_row, column=g["rem"])
        hdr.value = "RemainingHeight"
        copy_style(ws.cell(row=header_row, column=g["load"]), hdr)
        hdr.number_format = "General"

        rows = []
        for r in range(header_row + 1, ws.max_row + 1):
            p = ws.cell(row=r, column=g["pos"]).value
            if not isinstance(p, (int, float)):
                continue
            l = ws.cell(row=r, column=g["load"]).value
            p2 = round(p, 2)
            l2 = round(l, 2) if isinstance(l, (int, float)) else l
            for col, val in ((g["pos"], p2), (g["load"], l2),
                             (g["rem"], round(args.h0 - p2, 2))):
                cell = ws.cell(row=r, column=col)
                cell.value = val
                copy_style(ws.cell(row=r, column=g["load"]), cell)
                cell.number_format = NUMFMT
            rows.append(r)
        if not rows:
            sys.exit(f"error: group {g['title']!r} has no numeric rows")
        stats[g["title"]] = (rows[0], rows[-1], len(rows))

    # spec control points: one row per limit, no centre point
    start_col = ws.max_column + 1
    ws.merge_cells(start_row=1, start_column=start_col,
                   end_row=1, end_column=start_col + 2)
    title_cell = ws.cell(row=1, column=start_col, value="Spec control points")
    title_cell.font = Font(bold=True, size=12)
    title_cell.alignment = Alignment(horizontal="left", vertical="center")

    for i, text in enumerate(("No.", "H (mm)", "F (N)")):
        cell = ws.cell(row=2, column=start_col + i, value=text)
        cell.font = Font(bold=True)
        cell.fill = HDR_FILL
        cell.border = BOX
        cell.alignment = CENTER

    limits = []
    for sp in spec:
        for dh, df in ((-1, -1), (1, 1)):
            limits.append((sp["no"],
                           round(sp["h"] + dh * sp["h_tol"], 2),
                           round(sp["f"] + df * sp["f_tol"], 2)))

    for i, (no, h, f) in enumerate(limits):
        r = 3 + i
        for j, val in enumerate((no, h, f)):
            cell = ws.cell(row=r, column=start_col + j, value=val)
            cell.border = BOX
            cell.alignment = CENTER

    spec_first = 3
    spec_last = spec_first + len(limits) - 1
    spec_cols = (start_col + 1, start_col + 2)
    for j in range(3):
        ws.column_dimensions[get_column_letter(start_col + j)].width = 12

    # evaluation, printed only
    print("=== spec check (tolerance box) ===")
    for g in groups:
        pts = curve_points(ws, g, header_row + 1)
        print(f"{g['title']}: remaining height {pts[0][0]:.2f}..{pts[-1][0]:.2f} mm, "
              f"load {pts[0][1]:.1f}..{pts[-1][1]:.1f} N")
        for sp in spec:
            h_lo = max(pts[0][0], sp["h"] - sp["h_tol"])
            h_hi = min(pts[-1][0], sp["h"] + sp["h_tol"])
            if h_lo > h_hi:
                print(f"  #{sp['no']}: curve does not reach H={sp['h']} -> FAIL")
                continue
            f_min = min(force_at(pts, h_lo), force_at(pts, h_hi))
            f_max = max(force_at(pts, h_lo), force_at(pts, h_hi))
            box_lo, box_hi = sp["f"] - sp["f_tol"], sp["f"] + sp["f_tol"]
            ok = not (f_max < box_lo or f_min > box_hi)
            print(f"  #{sp['no']}: H {sp['h']}+-{sp['h_tol']} -> curve F in "
                  f"[{f_min:.1f}, {f_max:.1f}] N vs box {box_lo:.0f}..{box_hi:.0f} N "
                  f"-> {'PASS' if ok else 'FAIL'}")

    # charts
    main_bounds = ((0, None, None), (0, None, None))
    zoom_bounds = ((zoom["x_min"], zoom["x_max"], zoom.get("x_major")),
                   (zoom["y_min"], zoom["y_max"], zoom.get("y_major")))

    chart_row0 = 2 + 2 * len(spec)
    col0 = start_col - 1

    main_chart = make_chart(args.title, groups, ws, stats,
                            (spec_first, spec_last), spec_cols,
                            main_bounds, PLOT_LAYOUT)
    ws.add_chart(main_chart, OneCellAnchor(
        _from=AnchorMarker(col=col0, row=chart_row0),
        ext=XDRPositiveSize2D(cx=8640000, cy=4680000)))

    zoom_chart = make_chart(f"{args.title} (zoom)", groups, ws, stats,
                            (spec_first, spec_last), spec_cols,
                            zoom_bounds, ZOOM_LAYOUT)
    ws.add_chart(zoom_chart, OneCellAnchor(
        _from=AnchorMarker(col=col0, row=chart_row0 + 27),
        ext=XDRPositiveSize2D(cx=8640000, cy=3420000)))

    wb.save(dst)

    # ---- post-save verification -------------------------------------------
    check = load_workbook(dst, data_only=True)
    cws = check[ws.title]
    problems = 0
    for g in groups:
        for r in range(stats[g["title"]][0], stats[g["title"]][1] + 1):
            p = cws.cell(row=r, column=g["pos"]).value
            rem = cws.cell(row=r, column=g["rem"]).value
            if not isinstance(p, (int, float)):
                continue
            if round(p, 2) != p or round(rem, 2) != rem:
                problems += 1
            if abs(rem - round(args.h0 - p, 2)) > 1e-9:
                problems += 1
    if len(cws._charts) != 2:
        problems += 1
    print(f"verified: {problems} problems, {len(cws._charts)} charts, saved {dst}")
    for k, v in stats.items():
        print(f"  {k}: rows {v[0]}-{v[1]} ({v[2]} points)")


if __name__ == "__main__":
    main()
