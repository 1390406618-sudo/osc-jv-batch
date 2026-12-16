#!/usr/bin/env python3
"""Batch analysis of organic solar cell J-V measurements.

Parses the raw ``.xlsx`` export produced by a solar simulator (one device
block every 7 columns, first cell ``No.``) and writes a ``.docx`` report with:

* whole-batch and main-cluster statistics (mean +/- sd / median / max)
  for PCE, FF, Voc and Jsc;
* automatic flagging of anomalous points:
    - Mode A, S-shaped curve / extraction barrier: ``Vmax < 0.70 V``
    - Mode B, shunting / leakage: ``Rsh < 300 ohm*cm^2``
    - other low outliers: PCE more than 1.5 points below the batch median;
* the fill-factor gap to a target PCE for the champion point and for the
  main-cluster median point.

Device area is read from each block in the export file; series/shunt
resistances are converted from ohm to ohm*cm^2 with that area.

Usage:
    python3 jv_batch.py input.xlsx [output.docx] [--target 20.0]
    python3 jv_batch.py input.xlsx --labels labels.csv

The optional labels CSV maps point-number ranges to experimental
conditions (the simulator export itself carries no condition labels),
one range per row::

    start,end,condition
    1,12,control
    13,24,treatment A

With labels, the report adds a per-condition table (n, flagged count,
PCE/FF mean +/- sd and median, median Rs) so conditions are compared
on their full point sets, not on champions. Points not covered by any
range are reported as unlabelled; overlapping ranges are an error.

The main cluster is the set of points left after removing all flagged
anomalies, so batch quality is judged on the cluster rather than on the
champion alone.
"""

import argparse
import csv
import statistics as st
import sys

import openpyxl
from docx import Document

# Row indices (1-based) of the summary values inside one device block.
ROWS = {"voc": 30, "vmax": 33, "pce": 34, "ff": 35, "jsc": 36,
        "rs_ohm": 39, "rsh_ohm": 40}

# Anomaly thresholds (tunable).
VMAX_S_SHAPE = 0.70        # V; below this the curve is treated as S-shaped
RSH_LEAK = 300             # ohm*cm^2; below this the point is treated as leaky
LOW_OUTLIER_DROP = 1.5     # PCE points below the batch median


def parse(path, default_area=0.04):
    """Return a list of device dicts parsed from a simulator export."""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    blocks = []
    for ws in wb.worksheets:
        grid = {}
        for row in ws.iter_rows():
            for c in row:
                if c.value is not None:
                    grid[(c.row, c.column)] = c.value

        def g(r, c):
            return grid.get((r, c))

        for c0 in range(1, ws.max_column + 1, 7):
            if g(1, c0) != "No.":
                continue
            b = {"no": g(1, c0 + 1), "name": g(3, c0 + 1),
                 "area": g(8, c0 + 1), "timestamp": str(g(15, c0 + 1))}
            for k, r in ROWS.items():
                b[k] = g(r, c0 + 1)
            if not all(isinstance(b[k], (int, float)) for k in ROWS):
                continue
            area = b["area"] if isinstance(b["area"], (int, float)) else default_area
            b["rs"] = b["rs_ohm"] * area
            b["rsh"] = b["rsh_ohm"] * area
            blocks.append(b)
    return blocks


def load_labels(path):
    """Read a labels CSV -> list of (start, end, condition), range-checked."""
    ranges = []
    with open(path, newline="", encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            try:
                start, end = int(row["start"]), int(row["end"])
                cond = (row["condition"] or "").strip()
            except (KeyError, TypeError, ValueError):
                sys.exit(f"Bad labels row {row!r}: expected start,end,condition")
            if start > end or not cond:
                sys.exit(f"Bad labels row {row!r}: need start <= end and a condition")
            ranges.append((start, end, cond))
    if not ranges:
        sys.exit(f"No label ranges found in {path}")
    ranges.sort()
    for (s1, e1, _), (s2, _, _) in zip(ranges, ranges[1:]):
        if s2 <= e1:
            sys.exit(f"Overlapping label ranges in {path}: {s1}-{e1} and {s2}-...")
    return ranges


def apply_labels(blocks, ranges):
    """Tag each block with its condition; return unlabelled point numbers."""
    unlabelled = []
    for b in blocks:
        b["condition"] = next(
            (c for s, e, c in ranges if isinstance(b["no"], (int, float))
             and s <= b["no"] <= e), "")
        if not b["condition"]:
            unlabelled.append(b["no"])
    return unlabelled


def classify(blocks):
    """Flag anomalous points in place; return the batch median PCE."""
    med = st.median(b["pce"] for b in blocks)
    for b in blocks:
        if b["vmax"] < VMAX_S_SHAPE:
            b["flag"] = "Mode A: S-shaped / extraction barrier"
        elif b["rsh"] < RSH_LEAK:
            b["flag"] = "Mode B: shunting / leakage"
        elif b["pce"] < med - LOW_OUTLIER_DROP:
            b["flag"] = "Low outlier, check manually"
        else:
            b["flag"] = ""
    return med


def stats(bs, key):
    """(mean+/-sd, median, max) formatted strings for one quantity."""
    v = [b[key] for b in bs]
    mean_sd = f"{st.mean(v):.2f}±{st.pstdev(v):.2f}" if len(v) > 1 else f"{v[0]:.2f}"
    return mean_sd, f"{st.median(v):.2f}", f"{max(v):.2f}"


def build_report(blocks, inp, target, label_ranges=None):
    med = classify(blocks)
    unlabelled = apply_labels(blocks, label_ranges) if label_ranges else []
    main_cl = [b for b in blocks if not b["flag"]]
    flagged = [b for b in blocks if b["flag"]]
    champ = max(blocks, key=lambda b: b["pce"])

    doc = Document()
    doc.add_heading("J-V Batch Report", level=1)
    doc.add_paragraph(
        f"Input: {inp} | devices n={len(blocks)} | area from export file "
        f"({blocks[0]['area']} cm²) | target PCE {target}%")

    doc.add_heading("Statistics (mean±sd / median / max)", level=2)
    t = doc.add_table(rows=1, cols=4)
    t.style = "Light Grid Accent 1"
    for i, h in enumerate(["Set", "PCE (%)", "FF (%)", "Voc (V) / Jsc (mA/cm²)"]):
        t.rows[0].cells[i].text = h
    for label, bs in [(f"Whole batch n={len(blocks)}", blocks),
                      (f"Main cluster n={len(main_cl)}", main_cl)]:
        if not bs:
            continue
        p, f = stats(bs, "pce"), stats(bs, "ff")
        voc, jsc = stats(bs, "voc"), stats(bs, "jsc")
        cells = t.add_row().cells
        cells[0].text = label
        cells[1].text = f"{p[0]} / {p[1]} / {p[2]}"
        cells[2].text = f"{f[0]} / {f[1]} / {f[2]}"
        cells[3].text = f"Voc {voc[0]}; Jsc {jsc[0]}"
    if main_cl:
        doc.add_paragraph(
            f"Main-cluster median Rs {st.median(b['rs'] for b in main_cl):.2f} Ω·cm², "
            f"median Rsh {st.median(b['rsh'] for b in main_cl):.0f} Ω·cm².")

    if label_ranges:
        doc.add_heading("Per-condition statistics", level=2)
        tc = doc.add_table(rows=1, cols=5)
        tc.style = "Light Grid Accent 1"
        for i, h in enumerate(["Condition (points)", "n / flagged",
                               "PCE (%) mean±sd / median / max",
                               "FF (%) mean±sd / median",
                               "Voc (V) / Jsc mean; median Rs (Ω·cm²)"]):
            tc.rows[0].cells[i].text = h
        for s, e, cond in label_ranges:
            bs = [b for b in blocks if b.get("condition") == cond
                  and isinstance(b["no"], (int, float)) and s <= b["no"] <= e]
            cells = tc.add_row().cells
            cells[0].text = f"{cond} ({s}-{e})"
            if not bs:
                cells[1].text = "0 / -"
                cells[2].text = cells[3].text = cells[4].text = "no points parsed"
                continue
            p, f = stats(bs, "pce"), stats(bs, "ff")
            cells[1].text = f"{len(bs)} / {sum(1 for b in bs if b['flag'])}"
            cells[2].text = f"{p[0]} / {p[1]} / {p[2]}"
            cells[3].text = f"{f[0]} / {f[1]}"
            cells[4].text = (f"{st.mean(b['voc'] for b in bs):.3f} / "
                             f"{st.mean(b['jsc'] for b in bs):.2f}; "
                             f"{st.median(b['rs'] for b in bs):.2f}")
        if unlabelled:
            doc.add_paragraph(
                f"Unlabelled points (no condition range covers them): "
                f"{', '.join(str(n) for n in unlabelled)}. They are in the "
                f"whole-batch statistics but in no condition row.")

    doc.add_heading("Champion and FF gap to target", level=2)
    doc.add_paragraph(
        f"Champion: point {champ['no']}, {champ['voc']:.4f} V / "
        f"{champ['jsc']:.2f} mA/cm² / FF {champ['ff']:.2f}% / "
        f"PCE {champ['pce']:.2f}%, Rs {champ['rs']:.2f} Ω·cm².")
    cases = [("Champion", champ["voc"], champ["jsc"], champ["ff"])]
    if main_cl:
        cases.append(("Main-cluster median",
                      st.median(b["voc"] for b in main_cl),
                      st.median(b["jsc"] for b in main_cl),
                      st.median(b["ff"] for b in main_cl)))
    for label, voc, jsc, ff in cases:
        need = target / (voc * jsc) * 100
        doc.add_paragraph(
            f"{label}: reaching {target}% at its Voc/Jsc requires "
            f"FF {need:.1f}% (now {ff:.2f}%, gap {need - ff:+.1f} points).")

    doc.add_heading(f"Flagged points ({len(flagged)})", level=2)
    if flagged:
        headers = ["Point"] + (["Condition"] if label_ranges else []) + [
            "Flag", "Voc (V)", "Jsc", "FF (%) / PCE (%)",
            "Vmax (V) / Rs / Rsh (Ω·cm²)"]
        t2 = doc.add_table(rows=1, cols=len(headers))
        t2.style = "Light Grid Accent 1"
        for i, h in enumerate(headers):
            t2.rows[0].cells[i].text = h
        for b in flagged:
            vals = [str(b["no"])] + ([b.get("condition") or "unlabelled"]
                                     if label_ranges else []) + [
                b["flag"], f"{b['voc']:.4f}", f"{b['jsc']:.2f}",
                f"{b['ff']:.2f} / {b['pce']:.2f}",
                f"{b['vmax']:.2f} / {b['rs']:.2f} / {b['rsh']:.0f}"]
            c = t2.add_row().cells
            for i, v in enumerate(vals):
                c[i].text = v
    else:
        doc.add_paragraph("None.")

    doc.add_paragraph(
        "Note: condition labels come from the labels CSV, not the export "
        "file; check the point ranges against the lab notebook before "
        "reading group differences as condition effects."
        if label_ranges else
        "Note: condition labels and point-to-substrate mapping are not in the "
        "export file; pass --labels labels.csv (start,end,condition) to get "
        "per-condition statistics, and join with the lab notebook before "
        "reading group differences as condition effects.")
    return doc, med, main_cl, flagged, champ


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("input", help="simulator-exported .xlsx file")
    ap.add_argument("output", nargs="?", help="output .docx (default: <input>_report.docx)")
    ap.add_argument("--target", type=float, default=20.0,
                    help="target PCE in %% for the FF-gap calculation (default 20.0)")
    ap.add_argument("--default-area", type=float, default=0.04,
                    help="fallback device area in cm^2 if a block lacks one")
    ap.add_argument("--labels", metavar="CSV",
                    help="condition labels CSV with header start,end,condition "
                         "mapping point-number ranges to conditions")
    args = ap.parse_args(argv)

    out = args.output or args.input.rsplit(".", 1)[0] + "_report.docx"
    blocks = parse(args.input, default_area=args.default_area)
    if not blocks:
        sys.exit("No device blocks parsed: expected the raw simulator export "
                 "format (one block every 7 columns, first cell 'No.').")
    label_ranges = load_labels(args.labels) if args.labels else None
    doc, med, main_cl, flagged, champ = build_report(
        blocks, args.input, args.target, label_ranges=label_ranges)
    doc.save(out)
    print(f"n={len(blocks)} main_cluster={len(main_cl)} flagged={len(flagged)} "
          f"PCE_median={med:.2f} champion=point {champ['no']} {champ['pce']:.2f}% -> {out}")


if __name__ == "__main__":
    main()
