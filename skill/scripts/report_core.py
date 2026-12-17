# -*- coding: utf-8 -*-
"""Core report builder shared by the local app and the command line.

build_report() reads an instrument export (one group = PositionValue /
LoadValue columns), rounds every value to 2 decimals, derives RemainingHeight
from the free height H0, writes the Spec limit table, draws the combo
"L-D curve" chart and an identical zoomed copy underneath, and returns the
evaluation data the web UI needs.

The workbook never carries Pass/Fail: the verdict is returned to the caller.
"""
import math
import os
import re
from copy import copy

from openpyxl import Workbook, load_workbook
from openpyxl.chart import Reference, ScatterChart, Series
from openpyxl.chart.layout import Layout, ManualLayout
from openpyxl.chart.marker import Marker
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.comments import Comment
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

NUMFMT = "0.00"
COLORS = ("1F4E79", "C00000", "2E7D32", "7030A0", "B26A00",
          "0F766E", "BE185D", "4B5563", "1D4ED8", "D97706",
          "65A30D", "7E22CE", "0E7490", "9F1239", "57534E")


def major_step(span):
    target = span / 6
    scale = 10 ** math.floor(math.log10(target))
    return next((step * scale for step in (1, 2, 2.5, 5)
                 if step * scale >= target), 10 * scale)


def auto_bounds(maximum):
    top = maximum * 1.05 if maximum and maximum > 0 else 1
    step = major_step(top)
    return 0, math.ceil(top / step) * step, step


def zoom_axis(lower, upper, major=None):
    span = upper - lower
    if not math.isfinite(span) or span < 0.001:
        raise ReportError("放大图最大值须大于最小值，范围至少为 0.001")
    return lower, upper, major or major_step(span)


def zoom_override(window):
    try:
        x_min, x_max, y_min, y_max = (
            float(window[key]) for key in ("x0", "x1", "y0", "y1"))
    except (KeyError, ValueError, TypeError, OverflowError) as exc:
        raise ReportError("放大图坐标格式不正确") from exc
    return zoom_axis(x_min, x_max), zoom_axis(y_min, y_max)


def absorption_work(displacements, forces):
    """Integrate loading up to the first point at peak compression."""
    peak = displacements.index(max(displacements))
    segments = zip(displacements[:peak], displacements[1:peak + 1],
                   forces[:peak], forces[1:peak + 1])
    return round(math.fsum((left_force + right_force) / 2 * (right - left)
                           for left, right, left_force, right_force in segments
                           if right > left) / 1000, 2)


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
DEFAULT_ZOOM = dict(x_min=40, x_max=80, y_min=0, y_max=1600)

# stiffness options -----------------------------------------------------------
STIFF_SPAN = 5
STIFF_METHODS = ("tangent", "secant")
STIFF_NOTES = {
    "tangent": (
        "切线刚度（跨 5 点差商）\n"
        "K = (F[i+5] − F[i]) / (位移[i+5] − 位移[i])\n"
        "• 用相距 5 个采样点（约 0.5 mm）的两点求平均斜率，抑制逐点差商的噪声\n"
        "• 单位 N/mm\n"
        "• 末尾 5 行没有后续点，留空"
    ),
    "secant": (
        "割线刚度\n"
        "K = 力值 / 位移（相对原点）\n"
        "• 每个点直接用力值除以它自己的位移\n"
        "• 单位 N/mm\n"
        "• 位移为 0 的点无法计算，留空"
    ),
}


def stiffness_values(xs, fs, method):
    """Tangent (5-point span) or secant stiffness for one sample."""
    if method not in STIFF_METHODS:
        raise ReportError("刚度算法只能是 tangent 或 secant")
    n = len(xs)
    out = [None] * n
    if method == "tangent":
        for i in range(n - STIFF_SPAN):
            dx = xs[i + STIFF_SPAN] - xs[i]
            if dx > 1e-9:
                out[i] = (fs[i + STIFF_SPAN] - fs[i]) / dx
    else:
        for i in range(n):
            if xs[i] > 1e-9:
                out[i] = fs[i] / xs[i]
    return out


def stiffness_zoom(curves, h0, axis="remaining", threshold=200.0, sustain=3):
    """Stiffness zoom window, in the units of the chart x axis.

    remaining height: from the free height down to where stiffness passes the
    threshold; displacement: from 0 up to the same crossing.
    """
    crossing = None
    for data in curves:
        pts = [(x, k) for x, k in data if k is not None]
        pts.sort(key=lambda t: -t[0] if axis == "remaining" else t[0])
        for i in range(len(pts) - sustain):
            if all(pts[j][1] >= threshold for j in range(i, i + sustain)):
                x = pts[i][0]
                if crossing is None:
                    crossing = x
                elif axis == "remaining":
                    crossing = min(crossing, x)
                else:
                    crossing = max(crossing, x)
                break
    if crossing is None:
        return None
    if axis == "remaining":
        x_min, x_max = math.floor(crossing), math.ceil(h0)
        top = [k for data in curves for x, k in data if k is not None and x >= x_min]
    else:
        x_min, x_max = 0.0, float(math.ceil(crossing))
        top = [k for data in curves for x, k in data if k is not None and x <= x_max]
    y_max = max(top) if top else threshold
    y_max = max(250.0, math.ceil(y_max / 50.0) * 50.0)
    return (x_min, x_max, 0.0, y_max)


def _make_room_for_stiffness(ws, groups):
    """Give each group a Stiffness column right of RemainingHeight."""
    occupied = set()
    for g in groups:
        occupied.update((g["pos"], g["load"], g["rem"]))
    for g in sorted(groups, key=lambda x: -x["pos"]):
        target = g["pos"] + 3
        if target in occupied:
            ws.insert_cols(target)
            for other in groups:
                for key in ("pos", "load", "rem", "stiff"):
                    if key in other and other[key] >= target:
                        other[key] += 1
            occupied = {c + 1 if c >= target else c for c in occupied}
        g["stiff"] = target
        occupied.add(target)


class ReportError(Exception):
    """A problem the user can fix (bad file, missing column, bad spec...)."""


def short_title(text):
    """Legend label: drop the segments from the first CJK one on."""
    keep = []
    for part in text.split("-"):
        if any("\u4e00" <= ch <= "\u9fff" for ch in part):
            break
        keep.append(part)
    return "-".join(keep) if keep else text


def normalise_spec(spec):
    """Accept [{h,h_tol,f,f_tol}] or [[h,htol,f,ftol]] and return dicts."""
    out = []
    for i, item in enumerate(spec):
        if isinstance(item, dict):
            h, h_tol = float(item["h"]), float(item.get("h_tol") or 0)
            f, f_tol = float(item["f"]), float(item.get("f_tol") or 0)
        else:
            if len(item) != 4:
                raise ReportError(f"第 {i + 1} 个控制点必须填 4 个数（H、H公差、F、F公差）")
            h, h_tol, f, f_tol = (float(x) for x in item)
        if h_tol < 0 or f_tol < 0:
            raise ReportError(f"第 {i + 1} 个控制点的公差不能为负")
        if h_tol > 0 and f_tol > 0:
            raise ReportError(
                f"第 {i + 1} 个控制点同时填了剩余高度公差和力公差；"
                "一个控制点只能给其中一个方向的公差，请删掉其中一个")
        out.append(dict(no=i + 1, h=h, h_tol=h_tol, f=f, f_tol=f_tol))
    if not out:
        raise ReportError("至少需要一个 Spec 控制点")
    return out


def _numeric_rows(ws, col, max_row):
    return [r for r in range(1, max_row + 1)
            if isinstance(ws.cell(row=r, column=col).value, (int, float))]


def _position_like(ws, col, rows):
    """Displacement columns move monotonically (up or down) and never flip back."""
    vals = [ws.cell(row=r, column=col).value for r in rows]
    if len(vals) < 2:
        return False
    up = sum(1 for a, b in zip(vals, vals[1:]) if b >= a - 1e-9)
    down = sum(1 for a, b in zip(vals, vals[1:]) if b <= a + 1e-9)
    steps = len(vals) - 1
    return (up >= 0.95 * steps or down >= 0.95 * steps) and abs(vals[-1] - vals[0]) > 0


HEADER_WORDS = ("position", "load", "remaining", "位置", "力值", "位移", "荷重", "载荷", "mm")


def _merged_value(ws, row, col):
    """Value of the top-left cell when (row, col) sits inside a merged range."""
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
            return ws.cell(row=rng.min_row, column=rng.min_col).value
    return None


def _looks_like_header(text):
    low = text.strip().lower().replace(" ", "")
    if low in ("n", "(n)", "n)", "mm", "(mm)", "kn"):
        return True
    return any(word in low for word in HEADER_WORDS)


def _row1_title(ws, pos_c):
    """Sample names always live in the first row of the data sheet."""
    for col in (pos_c, pos_c + 1):
        for value in (ws.cell(row=1, column=col).value, _merged_value(ws, 1, col)):
            if isinstance(value, str) and value.strip() and not _looks_like_header(value):
                return value.strip()
    return None


def _looks_like_remaining(ws, col, first_row):
    for r in range(max(1, first_row - 3), first_row):
        v = ws.cell(row=r, column=col).value
        if isinstance(v, str) and v.strip().lower().replace(" ", "") in (
                "remainingheight", "剩余高度"):
            return True
    return False


def _title_above(ws, col, first_row):
    for r in range(first_row - 1, 0, -1):
        v = ws.cell(row=r, column=col).value
        if not (isinstance(v, str) and v.strip()):
            continue
        if _looks_like_header(v):
            continue          # a column header / unit, not a sample title
        return v.strip()
    return None


def _header_hint(ws, col, first_row):
    """Guess a column's role from unit/name text above the data ("mm", "N")."""
    for r in range(max(1, first_row - 4), first_row):
        v = ws.cell(row=r, column=col).value
        if not isinstance(v, str):
            continue
        t = v.strip().lower()
        if "mm" in t or "位移" in v or "position" in t:
            return "pos"
        if "力" in v or "load" in t or "(n" in t or "n)" in t:
            return "load"
    return None


def _scan_groups(ws):
    """Column pairs (position, load) found from the values, without editing."""
    max_row = ws.max_row
    if max_row < 2:
        return []

    profile = {c: _numeric_rows(ws, c, max_row)
               for c in range(1, ws.max_column + 1)}
    min_count = max(10, int(max_row * 0.05))
    numeric_cols = [c for c in sorted(profile) if len(profile[c]) >= min_count]
    if not numeric_cols:
        return []

    # adjacent numeric columns form one run; each run is split into pairs
    runs = []
    for c in numeric_cols:
        if runs and c == runs[-1][-1] + 1:
            runs[-1].append(c)
        else:
            runs.append([c])

    groups = []
    for run in runs:
        i = 0
        while i < len(run) - 1:
            pos_c, load_c = run[i], run[i + 1]
            common = [r for r in profile[pos_c] if r in set(profile[load_c])]
            if len(common) < min_count:
                i += 1
                continue
            first, last = common[0], common[-1]
            if _looks_like_remaining(ws, pos_c, first):
                i += 1
                continue
            # the first column of a group is the displacement, the second the
            # load; a monotonic column or a mm/N header confirms the pair
            hint_pos = _header_hint(ws, pos_c, first)
            hint_load = _header_hint(ws, load_c, first)
            if (_position_like(ws, pos_c, common)
                    or hint_pos == "pos" or hint_load == "load"):
                title = (_row1_title(ws, pos_c)
                         or _title_above(ws, pos_c, first)
                         or f"Sample {len(groups) + 1}")
                groups.append(dict(pos=pos_c, load=load_c, rem=pos_c + 2,
                                   title=title, legend=short_title(title),
                                   first_row=first, last_row=last))
                i += 2
            else:
                i += 1

    # two groups can carry the same title (e.g. one merged title across the
    # sheet); make them unique so results are keyed safely
    counts = {}
    for g in groups:
        counts[g["title"]] = counts.get(g["title"], 0) + 1
        if counts[g["title"]] > 1:
            g["title"] = f"{g['title']} ({counts[g['title']]})"
            g["legend"] = short_title(g["title"])
    return groups


def _finalise(ws, groups):
    _make_room_for_remaining(ws, groups)
    for g in groups:
        g["header_row"] = g["first_row"] - 1 if g["first_row"] > 1 else None
    return groups


def detect_groups(ws):
    """Column pairs for one sheet; raises when nothing usable is found."""
    groups = _scan_groups(ws)
    if not groups:
        profile = {c: _numeric_rows(ws, c, ws.max_row)
                   for c in range(1, ws.max_column + 1)}
        min_count = max(10, int(ws.max_row * 0.05))
        numeric_cols = [c for c in sorted(profile) if len(profile[c]) >= min_count]
        if not numeric_cols:
            raise ReportError(
                "表里没有找到成列的数值数据；请确认上传的是仪器导出的原始记录"
                "（不是截图或加密文件）")
        found = "、".join(get_column_letter(c) for c in numeric_cols[:8])
        raise ReportError(
            f"识别到数值列 {found}，但配不出「位移 + 力值」的组合。"
            "请确认每组第一列是位移、第二列是力值，且两者相邻")

    return _finalise(ws, groups)


def pick_data_sheet(wb, sheet=None):
    """Return (worksheet, groups) for the sheet that holds the test data."""
    if sheet:
        ws = wb[sheet]
        return ws, detect_groups(ws)
    for ws in wb.worksheets:
        groups = _scan_groups(ws)
        if groups:
            _finalise(ws, groups)
            return ws, groups
    raise ReportError(
        "所有工作表里都没有找到可用的测试数据；每组需要两列相邻数据："
        "第一列位移、第二列力值")


def _make_room_for_remaining(ws, groups):
    """Give each group a RemainingHeight column without overwriting a neighbour."""
    occupied = set()
    for g in groups:
        occupied.update((g["pos"], g["load"]))
    for g in sorted(groups, key=lambda x: -x["pos"]):
        target = g["pos"] + 2
        if target in occupied:
            ws.insert_cols(target)
            for other in groups:
                for key in ("pos", "load"):
                    if other[key] >= target:
                        other[key] += 1
            occupied = {c + 1 if c >= target else c for c in occupied}
        g["rem"] = target
        occupied.add(target)


def copy_style(frm, to):
    to.font = copy(frm.font)
    to.border = copy(frm.border)
    to.fill = copy(frm.fill)
    to.alignment = copy(frm.alignment)
    to.protection = copy(frm.protection)


def curve_points(ws, group, first_row, x_key="rem"):
    pts = []
    for r in range(first_row, ws.max_row + 1):
        x = ws.cell(row=r, column=group[x_key]).value
        f = ws.cell(row=r, column=group["load"]).value
        if isinstance(x, (int, float)) and isinstance(f, (int, float)):
            pts.append((float(x), float(f)))
    pts.sort(key=lambda t: t[0])
    return pts


def force_at(pts, h):
    if not pts:
        return None
    if h <= pts[0][0]:
        return pts[0][1]
    if h >= pts[-1][0]:
        return pts[-1][1]
    for (h1, f1), (h2, f2) in zip(pts, pts[1:]):
        if h1 <= h <= h2:
            return f1 if h2 == h1 else f1 + (f2 - f1) * (h - h1) / (h2 - h1)
    return None


def height_at(pts, f):
    """x at which the curve reaches load f (inverse lookup).

    Works for both chart orientations: points sorted by remaining height make
    the load fall with x, points sorted by displacement make it rise.
    """
    if not pts:
        return None
    i_max = max(range(len(pts)), key=lambda i: pts[i][1])
    i_min = min(range(len(pts)), key=lambda i: pts[i][1])
    f_max, f_min = pts[i_max][1], pts[i_min][1]
    if f > f_max + 1e-9:            # the curve never reaches this load
        return None
    if f >= f_max - 1e-9:
        return pts[i_max][0]
    if f <= f_min + 1e-9:
        return pts[i_min][0]
    for (x1, f1), (x2, f2) in zip(pts, pts[1:]):
        lo, hi = (f1, f2) if f1 <= f2 else (f2, f1)
        if lo <= f <= hi:
            if f1 == f2:
                return x1
            t = (f - f1) / (f2 - f1)
            return x1 + t * (x2 - x1)
    return None


def evaluate(pts, spec):
    """Is each tolerance box crossed by the curve?

    A control point carries a tolerance on one axis only. The value on the
    other axis is looked up on the curve, and it is only reported when that
    axis actually has a tolerance — otherwise there is nothing to judge there
    and the UI shows a dash.
    """
    out = []
    for sp in spec:
        h_lo = max(pts[0][0], sp["h"] - sp["h_tol"])
        h_hi = min(pts[-1][0], sp["h"] + sp["h_tol"])
        box_lo, box_hi = sp["f"] - sp["f_tol"], sp["f"] + sp["f_tol"]
        if h_lo > h_hi:
            out.append(dict(no=sp["no"], ok=False, f_at=None, f_range=None,
                            h_at=None,
                            h_ok=False if sp["h_tol"] > 0 else None,
                            box=[round(box_lo, 2), round(box_hi, 2)],
                            note="曲线未到该高度",
                            reason="曲线没有到达这个剩余高度"))
            continue
        f_a, f_b = force_at(pts, h_lo), force_at(pts, h_hi)
        f_min, f_max = min(f_a, f_b), max(f_a, f_b)
        ok = not (f_max < box_lo or f_min > box_hi)

        # 只有该方向有公差时才给出"实测值"，否则没有判断依据
        # （两个方向都没公差的点属于精确点，仍显示该高度处的力值）
        f_at = None
        if sp["f_tol"] > 0 or sp["h_tol"] == 0:
            if pts[0][0] <= sp["h"] <= pts[-1][0]:
                f_at = force_at(pts, sp["h"])

        h_at = h_ok = note = None
        if sp["h_tol"] > 0:
            h_at = height_at(pts, sp["f"])
            h_ok = h_at is not None and abs(h_at - sp["h"]) <= sp["h_tol"] + 1e-9
            ok = ok and h_ok
            if h_at is None:
                note = "曲线未达到该力值"

        out.append(dict(no=sp["no"], ok=ok,
                        f_at=round(f_at, 2) if f_at is not None else None,
                        f_range=[round(f_min, 2), round(f_max, 2)],
                        box=[round(round(box_lo, 2), 2), round(box_hi, 2)],
                        h_at=round(h_at, 2) if h_at is not None else None,
                        h_ok=h_ok, note=note,
                        reason=None))
    return out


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


def make_chart(title, groups, ws, stats, bounds, plot_layout,
               y_title="Load (N)", y_col="load", spec=None,
               x_key="rem", x_label="Remaining height (mm)"):
    charts = []
    for i, g in enumerate(groups):
        first, last = stats[g["title"]][0], stats[g["title"]][1]
        grp = ScatterChart()
        grp.scatterStyle = "lineMarker"
        ser = Series(Reference(ws, min_col=g[y_col], min_row=first, max_row=last),
                     Reference(ws, min_col=g[x_key], min_row=first, max_row=last),
                     title=g["legend"])
        ser.smooth = True
        ser.marker = Marker(symbol="none")
        ser.graphicalProperties.line = LineProperties(
            solidFill=COLORS[i % len(COLORS)], w=22000)
        grp.series.append(ser)
        charts.append(grp)

    if spec:
        spec_rows, spec_cols = spec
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
    chart.x_axis.title = x_label
    chart.y_axis.title = y_title
    for ax, pos, lo, hi, unit in ((chart.x_axis, "b", *bounds[0]),
                                  (chart.y_axis, "l", *bounds[1])):
        ax.delete = False
        ax.axPos = pos
        ax.crosses = "autoZero"
        ax.tickLblPos = "nextTo"
        ax.majorTickMark = "out"
        ax.number_format = "0.########"
        ax.scaling.min = lo
        ax.scaling.max = hi
        ax.minorUnit = unit / 5 if unit is not None else None
        if unit is not None:
            ax.minorTickMark = "out"
        ax.majorUnit = unit
    is_displacement = x_key == "pos"
    chart.legend.position = "l" if is_displacement else "r"
    chart.legend.overlay = True
    legend_layout = {**LEGEND_LAYOUT, "x": 0.105} if is_displacement else LEGEND_LAYOUT
    chart.legend.layout = Layout(manualLayout=ManualLayout(**legend_layout))
    for extra in charts[1:]:
        chart += extra
    return chart


def build_report(src_path, dst_path, h0, spec, sheet=None,
                 title="L-D curve", zoom=None, stiffness=None, axis="remaining",
                 zoom_windows=None):
    """Build the report workbook and return the evaluation payload.

    axis="remaining" plots against the remaining height (H0 - displacement);
    axis="displacement" plots against the raw displacement. Spec values are
    read in the same units as the chosen axis.
    """
    h0 = float(h0)
    if not h0 > 0:
        raise ReportError("自由高度必须大于 0")
    axis = "displacement" if axis == "displacement" else "remaining"
    spec = normalise_spec(spec)
    zoom = dict(zoom or DEFAULT_ZOOM)
    zoom_windows = zoom_windows or {}
    if stiffness:
        method = stiffness.get("method") if isinstance(stiffness, dict) else None
        if method not in STIFF_METHODS:
            raise ReportError("刚度算法只能是 tangent 或 secant")
        stiffness = {"method": method}
    else:
        stiffness = None

    x_key = "rem" if axis == "remaining" else "pos"
    x_label = "Remaining height (mm)" if axis == "remaining" else "Displacement (mm)"
    x_header = "H (mm)" if axis == "remaining" else "D (mm)"

    wb = load_workbook(src_path, data_only=False)
    ws, groups = pick_data_sheet(wb, sheet)
    sheet_name = ws.title
    # 只保留带测试数据的那张表，其它工作表直接删掉
    for other in list(wb.worksheets):
        if other is not ws:
            wb.remove(other)

    if stiffness:
        _make_room_for_stiffness(ws, groups)

    stats = {}
    work_by_sample = {}
    probe_rows = {}
    curves = []
    for g in groups:
        if g["header_row"]:
            hdr = ws.cell(row=g["header_row"], column=g["rem"])
            hdr.value = "RemainingHeight"
            copy_style(ws.cell(row=g["header_row"], column=g["load"]), hdr)
            hdr.number_format = "General"
            if stiffness:
                shdr = ws.cell(row=g["header_row"], column=g["stiff"],
                               value="Stiffness")
                copy_style(ws.cell(row=g["header_row"], column=g["load"]), shdr)
                shdr.number_format = "General"
                shdr.comment = Comment(STIFF_NOTES[stiffness["method"]],
                                       "JB report")

        row_vals, xs, fs = [], [], []
        for r in range(g["first_row"], g["last_row"] + 1):
            p = ws.cell(row=r, column=g["pos"]).value
            if not isinstance(p, (int, float)):
                continue
            l = ws.cell(row=r, column=g["load"]).value
            p2 = round(p, 2)
            l2 = round(l, 2) if isinstance(l, (int, float)) else l
            for col, val in ((g["pos"], p2), (g["load"], l2),
                             (g["rem"], round(h0 - p2, 2))):
                cell = ws.cell(row=r, column=col)
                cell.value = val
                copy_style(ws.cell(row=r, column=g["load"]), cell)
                cell.number_format = NUMFMT
            row_vals.append((r, p2, l2))
            xs.append(p2)
            fs.append(float(l2))
        if not row_vals:
            raise ReportError(f"样件「{g['title']}」没有数值行")

        if stiffness:
            ks = stiffness_values(xs, fs, stiffness["method"])
            for (r, _, _), k in zip(row_vals, ks):
                cell = ws.cell(row=r, column=g["stiff"])
                cell.value = round(k, 2) if k is not None else None
                cell.number_format = NUMFMT
            curves.append([(round(h0 - x, 2) if axis == "remaining" else round(x, 2), k)
                           for x, k in zip(xs, ks)])

        stats[g["title"]] = (row_vals[0][0], row_vals[-1][0], len(row_vals))
        total = work_by_sample[g["title"]] = absorption_work(xs, fs)
        # Keep acquisition order for integration, even when the plot sorts by height.
        peak = xs.index(max(xs))
        work = 0.0
        rows = []
        for i, (d, f) in enumerate(zip(xs, fs)):
            if 0 < i <= peak and d > xs[i-1]:
                work += (fs[i-1] + f) * (d - xs[i-1]) / 2000
            k = ks[i] if stiffness else None
            rows.append(dict(d=d, h=round(h0-d, 2), f=f,
                             k=round(k, 2) if k is not None else None,
                             work=total if i >= peak else round(work, 2)))
        probe_rows[g["title"]] = rows

    start_col = ws.max_column + 1
    ws.merge_cells(start_row=1, start_column=start_col,
                   end_row=1, end_column=start_col + 2)
    title_cell = ws.cell(row=1, column=start_col, value="Spec control points")
    title_cell.font = Font(bold=True, size=12)
    title_cell.alignment = Alignment(horizontal="left", vertical="center")

    for i, text in enumerate(("No.", x_header, "F (N)")):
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

    energy_col = start_col + 4
    for offset, heading in enumerate(("Sample", "Absorption work (J)")):
        cell = ws.cell(2, energy_col + offset, heading)
        cell.font = Font(bold=True)
        cell.fill = HDR_FILL
        cell.border = BOX
        ws.column_dimensions[get_column_letter(energy_col + offset)].width = 24
    for row, (name, work) in enumerate(work_by_sample.items(), 3):
        ws.cell(row, energy_col, name).data_type = "s"
        ws.cell(row, energy_col + 1, work).number_format = NUMFMT

    chart_row0 = 2 + max(2 * len(spec), len(groups))
    col0 = start_col - 1

    data_x, data_y = [], []
    for g in groups:
        for x, y in curve_points(ws, g, g["first_row"], x_key):
            data_x.append(x)
            data_y.append(y)
    spec_x = [h for (_no, h, _f) in limits]
    spec_y = [f for (_no, _h, f) in limits]

    x_right = max(data_x + spec_x) if (data_x or spec_x) else None
    y_top = max(data_y + spec_y) if (data_y or spec_y) else None
    main_bounds = auto_bounds(x_right), auto_bounds(y_top)
    if "ld" in zoom_windows:
        zoom_bounds = zoom_override(zoom_windows["ld"])
    else:
        zx0, zx1 = zoom["x_min"], zoom["x_max"]
        if axis == "displacement":
            zx0 = max(0.0, h0 - zoom["x_max"])
            zx1 = max(zx0 + 1.0, h0 - zoom["x_min"])
        zoom_bounds = (zoom_axis(zx0, zx1, zoom.get("x_major")),
                       zoom_axis(zoom["y_min"], zoom["y_max"], zoom.get("y_major")))
    zoom_out = {"x_min": zoom_bounds[0][0], "x_max": zoom_bounds[0][1],
                "x_major": zoom_bounds[0][2], "y_min": zoom_bounds[1][0],
                "y_max": zoom_bounds[1][1], "y_major": zoom_bounds[1][2]}

    ws.add_chart(make_chart(title, groups, ws, stats, main_bounds, PLOT_LAYOUT,
                            spec=((spec_first, spec_last), spec_cols),
                            x_key=x_key, x_label=x_label),
                 OneCellAnchor(_from=AnchorMarker(col=col0, row=chart_row0),
                               ext=XDRPositiveSize2D(cx=8640000, cy=4680000)))
    ws.add_chart(make_chart(f"{title} (zoom)", groups, ws, stats, zoom_bounds,
                            ZOOM_LAYOUT,
                            spec=((spec_first, spec_last), spec_cols),
                            x_key=x_key, x_label=x_label),
                 OneCellAnchor(_from=AnchorMarker(col=col0, row=chart_row0 + 27),
                               ext=XDRPositiveSize2D(cx=8640000, cy=3420000)))

    stiff_info = None
    stiff_payload = None
    if stiffness:
        z = stiffness_zoom(curves, h0, axis=axis)
        if z is None:
            lo = min((x for c in curves for x, k in c if k is not None), default=0)
            if axis == "remaining":
                z = (math.floor(lo), math.ceil(h0), 0.0, 300.0)
            else:
                z = (0.0, math.ceil(max(lo, 1.0)), 0.0, 300.0)
        x_min, x_max, y_min, y_max = z
        base = chart_row0 + 27 + 21
        k_all = [k for c in curves for _x, k in c if k is not None]
        stiff_bounds = main_bounds[0], auto_bounds(max(k_all, default=0))
        stiff_zoom_bounds = (zoom_override(zoom_windows["stiff"]) if "stiff" in zoom_windows
                             else (zoom_axis(x_min, max(x_min + 1, x_max)),
                                   zoom_axis(y_min, y_max)))
        stiff_payload = [stiff_bounds[0][0], stiff_bounds[0][1],
                         stiff_bounds[1][0], stiff_bounds[1][1]]
        ws.add_chart(make_chart("Stiffness curve", groups, ws, stats,
                                stiff_bounds, PLOT_LAYOUT,
                                y_title="Stiffness (N/mm)", y_col="stiff",
                                x_key=x_key, x_label=x_label),
                     OneCellAnchor(_from=AnchorMarker(col=col0, row=base),
                                   ext=XDRPositiveSize2D(cx=8640000, cy=4680000)))
        ws.add_chart(make_chart("Stiffness curve (zoom)", groups, ws, stats,
                                stiff_zoom_bounds,
                                ZOOM_LAYOUT,
                                y_title="Stiffness (N/mm)", y_col="stiff",
                                x_key=x_key, x_label=x_label),
                     OneCellAnchor(_from=AnchorMarker(col=col0, row=base + 27),
                                   ext=XDRPositiveSize2D(cx=8640000, cy=3420000)))
        stiff_info = {"method": stiffness["method"],
                      "zoom": [*stiff_zoom_bounds[0][:2], *stiff_zoom_bounds[1][:2]],
                      "curves": {}}
        stiff_info["rows"] = {}
        for g in groups:
            name = g["title"]
            valid = [row for row in probe_rows[name] if row["k"] is not None]
            sampled = valid[::max(1, len(valid) // 500)]
            stiff_info["rows"][name] = sampled
            stiff_info["curves"][name] = [
                [row["h" if axis == "remaining" else "d"], row["k"]] for row in sampled
            ]

    wb.save(dst_path)

    # re-open and check the invariants before telling the caller it worked
    check = load_workbook(dst_path, data_only=True)
    cws = check[ws.title]
    problems = []
    for g in groups:
        first, last = stats[g["title"]][0], stats[g["title"]][1]
        for r in range(first, last + 1):
            p = cws.cell(row=r, column=g["pos"]).value
            rem = cws.cell(row=r, column=g["rem"]).value
            if not isinstance(p, (int, float)):
                continue
            if round(p, 2) != p or not isinstance(rem, (int, float)) or round(rem, 2) != rem:
                problems.append(f"{g['title']} r{r}: 不是两位小数")
            elif abs(rem - round(h0 - p, 2)) > 1e-9:
                problems.append(f"{g['title']} r{r}: 剩余高度不等于 H0-位移")
    chart_count = len(cws._charts)
    expected = 4 if stiffness else 2
    if chart_count != expected:
        problems.append(f"图表数量异常：{chart_count}（应为 {expected}）")

    # payload for the UI
    payload = dict(groups=[], spec=spec, results={}, zoom=zoom_out,
                   h0=h0, limits=limits, problems=problems, sheet=sheet_name,
                   stiffness=stiff_info, axis=axis, x_label=x_label,
                   bounds={"main": [*main_bounds[0][:2], *main_bounds[1][:2]],
                           "stiff": stiff_payload})
    for g in groups:
        pts = curve_points(ws, g, g["first_row"], x_key)
        step = max(1, len(pts) // 500)
        coord = "h" if axis == "remaining" else "d"
        ordered = sorted(probe_rows[g["title"]], key=lambda row: row[coord])
        sampled = ordered[::step]
        if sampled[-1] is not ordered[-1]:
            sampled.append(ordered[-1])
        payload["groups"].append(dict(
            name=g["title"],
            legend=g["legend"],
            points=len(pts),
            rows=sampled,
            curve=[[row[coord], row["f"]] for row in sampled],
            max_disp=round(max(p[0] for p in pts), 2),
            min_rem=round(min(p[0] for p in pts), 2),
            peak_load=round(max(p[1] for p in pts), 2),
            absorption_work=work_by_sample[g["title"]],
        ))
        payload["results"][g["title"]] = evaluate(pts, spec)
    return payload


# ------------------------------------------------------------ file names --
_BAD_FILENAME = re.compile(r'[\\/:*?"<>|\x00-\x1f]')


def safe_filename(name, fallback="sample", limit=120):
    """Make a display name usable as a Windows file name (keeps the original for cells)."""
    cleaned = _BAD_FILENAME.sub("-", str(name or "")).strip()
    cleaned = cleaned[:limit].rstrip(" .")
    return cleaned or fallback


# ------------------------------------------------------------ simulation --
DISP_FORCE_MEMBER = "Pics/disp_force.txt"


def read_disp_force_member(zip_path, member=DISP_FORCE_MEMBER):
    """Return the text of Pics/disp_force.txt stored inside a simulation zip."""
    import zipfile
    try:
        with zipfile.ZipFile(zip_path) as zf:
            names = {n.lower(): n for n in zf.namelist()}
            key = member.lower()
            if key not in names:
                raise ReportError(
                    f"压缩包里没有 {member}；请上传模拟软件导出的结果压缩包")
            raw = zf.read(names[key])
    except zipfile.BadZipFile:
        raise ReportError("不是有效的 zip 文件")
    for enc in ("utf-8-sig", "utf-8", "gbk", "latin-1"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    raise ReportError("无法解码 disp_force.txt（未知编码）")


def parse_disp_force(text):
    """Parse 'XYDATA / two numeric columns / ENDATA' into [(disp, load)]."""
    points = []
    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        upper = line.upper()
        if upper.startswith("XYDATA") or upper.startswith("ENDATA"):
            continue
        parts = line.replace(",", " ").replace("\t", " ").split()
        if len(parts) < 2:
            continue
        try:
            x, y = float(parts[0]), float(parts[1])
        except ValueError:
            continue
        if math.isfinite(x) and math.isfinite(y):
            points.append((x, y))
    if len(points) < 3:
        raise ReportError("disp_force.txt 里没有解析到有效数据（需要两列：位移、力值）")
    return points


def write_disp_force_workbook(path, points, sample_name):
    """Lay simulation data out the way build_report() expects an export."""
    wb = Workbook()
    ws = wb.active
    ws.title = "原始数据"
    ws.cell(row=1, column=1, value=sample_name)
    ws.cell(row=2, column=1, value="mm")
    ws.cell(row=2, column=2, value="N")
    for i, (x, y) in enumerate(points):
        ws.cell(row=3 + i, column=1, value=x)
        ws.cell(row=3 + i, column=2, value=y)
    wb.save(path)
    return path
