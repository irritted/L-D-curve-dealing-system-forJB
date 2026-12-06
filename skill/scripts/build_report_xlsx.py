# -*- coding: utf-8 -*-
"""Build a Jounce bumper (JB) static-test report workbook.

Thin command-line wrapper around ``report_core.py`` (the same module the local
web app uses), so the skill and the app always produce identical workbooks.

Usage:
  python build_report_xlsx.py --src raw.xlsx --h0 103 \
      --spec "68,0,470,74;49,0,1044,157;24.4,2.5,15880,0"

  # displacement axis, with a stiffness column + charts
  python build_report_xlsx.py --src raw.xlsx --h0 76.7 --axis displacement \
      --stiffness tangent --spec "65.2,1.5,35657,0"

Spec syntax: one point per segment, "H,Htol,F,Ftol" separated by ';'
(a JSON list is also accepted). On the displacement axis the first number is
the displacement instead of the remaining height.
"""
import argparse
import json
import os
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import report_core as rc  # noqa: E402


def parse_spec(text):
    text = (text or "").strip()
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
        chunk = chunk.strip()
        if not chunk:
            continue
        parts = [float(x) for x in chunk.replace("，", ",").split(",")]
        if len(parts) == 2:
            parts += [0.0, 0.0]
        elif len(parts) == 3:
            parts += [0.0]
        if len(parts) != 4:
            sys.exit(f"error: cannot parse spec point {chunk!r} (want H,Htol,F,Ftol)")
        h, h_tol, f, f_tol = parts
        if h_tol > 0 and f_tol > 0:
            sys.exit(f"error: spec point {chunk!r} gives a tolerance on both axes; "
                     "one row may only carry one direction")
        points.append(dict(no=len(points) + 1, h=h, h_tol=h_tol, f=f, f_tol=f_tol))
    if not points:
        sys.exit("error: --spec is empty")
    return points


def main():
    ap = argparse.ArgumentParser(description="JB static report builder")
    ap.add_argument("--src", required=True, help="instrument export (.xlsx), read-only")
    ap.add_argument("--h0", type=float, required=True, help="free height in mm")
    ap.add_argument("--spec", required=True, help="H,Htol,F,Ftol;... or a JSON list")
    ap.add_argument("--dst", help="output path (default: <src>-剩余高度.xlsx)")
    ap.add_argument("--sheet", help="worksheet name (default: first sheet with data)")
    ap.add_argument("--axis", choices=("remaining", "displacement"),
                    default="remaining",
                    help="chart x axis: remaining height (default) or displacement")
    ap.add_argument("--stiffness", choices=("tangent", "secant"),
                    help="also write a Stiffness column and two stiffness charts")
    ap.add_argument("--zoom", help='zoom window JSON, e.g. {"x_min":40,"x_max":80,'
                                   '"y_min":0,"y_max":1600}')
    ap.add_argument("--title", default="L-D curve")
    ap.add_argument("--sample", help="simulation input: sample name (e.g. KZ26082-04#)")
    ap.add_argument("--json", action="store_true", help="print a JSON verdict summary")
    args = ap.parse_args()

    if not os.path.isfile(args.src):
        sys.exit(f"error: source file not found: {args.src}")

    is_sim = args.src.lower().endswith((".zip", ".txt"))
    workdir = None
    if is_sim:
        if not args.sample:
            sys.exit("error: simulation input needs --sample (样件名，例如 KZ26082-04#)")
        if args.src.lower().endswith(".zip"):
            text = rc.read_disp_force_member(args.src)
        else:
            raw = open(args.src, "rb").read()
            text = None
            for enc in ("utf-8-sig", "utf-8", "gbk", "latin-1"):
                try:
                    text = raw.decode(enc)
                    break
                except UnicodeDecodeError:
                    continue
            if text is None:
                sys.exit("error: cannot decode disp_force.txt")
        points = rc.parse_disp_force(text)
        workdir = tempfile.mkdtemp(prefix="sim-")
        src = os.path.join(workdir, "input.xlsx")
        rc.write_disp_force_workbook(src, points, args.sample)
        dst = args.dst or (rc.safe_filename(args.sample) + "-剩余高度.xlsx")
        print(f"simulation: {len(points)} points -> sample {args.sample}")
    else:
        src = args.src
        dst = args.dst or os.path.splitext(args.src)[0] + "-剩余高度.xlsx"

    if os.path.abspath(dst) == os.path.abspath(args.src):
        sys.exit("error: refusing to overwrite the original record")

    zoom = json.loads(args.zoom) if args.zoom else None
    stiffness = {"method": args.stiffness} if args.stiffness else None

    try:
        payload = rc.build_report(src, dst, args.h0, parse_spec(args.spec),
                                  sheet=args.sheet, title=args.title, zoom=zoom,
                                  stiffness=stiffness, axis=args.axis)
    except rc.ReportError as exc:
        sys.exit(f"error: {exc}")

    x_label = payload["x_label"]
    x_name = x_label.split(" (")[0]
    x_sym = "D" if payload["axis"] == "displacement" else "H"
    print(f"saved: {dst}")
    print(f"axis: {payload['axis']}  ({x_label})   worksheet: {payload['sheet']}")
    if payload.get("stiffness"):
        print(f"stiffness: {payload['stiffness']['method']}")
    print(f"problems: {len(payload['problems'])}")
    for line in payload["problems"][:10]:
        print(f"  ! {line}")

    spec = payload["spec"]
    for group in payload["groups"]:
        print(f"\n{group['name']}  ({group['points']} points, absorption work {group['absorption_work']:.2f} J)")
        for row in payload["results"][group["name"]]:
            point = spec[row["no"] - 1]
            verdict = "PASS" if row["ok"] else "FAIL"
            detail = ""
            if row["f_at"] is not None:
                detail = f"  load at {x_sym}={point['h']} is {row['f_at']} N"
            elif row["h_at"] is not None:
                detail = f"  {x_name} at F={point['f']} is {row['h_at']} mm"
            elif row.get("note"):
                detail = f"  {row['note']}"
            print(f"  #{row['no']}: {verdict}{detail}")

    if args.json:
        print(json.dumps({"axis": payload["axis"], "sheet": payload["sheet"],
                          "problems": payload["problems"],
                          "absorption_work_j": {g["name"]: g["absorption_work"]
                                                for g in payload["groups"]},
                          "verdicts": {k: [r["ok"] for r in v]
                                       for k, v in payload["results"].items()}},
                         ensure_ascii=False))


if __name__ == "__main__":
    main()
