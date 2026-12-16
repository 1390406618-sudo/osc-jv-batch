#!/usr/bin/env python3
"""Generate a synthetic simulator export for trying out jv_batch.py.

Writes example_export.xlsx next to this script: 24 healthy devices plus
2 S-shaped (Mode A) and 1 leaky (Mode B) point, in the same block layout
the parser expects. All numbers are synthetic.
"""

import random
from pathlib import Path

import openpyxl

random.seed(42)
AREA = 0.04


def device(kind):
    voc = random.gauss(0.90, 0.01)
    jsc = random.gauss(26.5, 0.8)
    ff = random.gauss(79.0, 1.5)
    vmax = voc - 0.13
    rs = random.gauss(2.0, 0.4)
    rsh = random.gauss(4000, 800)
    if kind == "A":      # S-shaped / extraction barrier
        vmax = random.uniform(0.51, 0.68)
        voc -= 0.06
        ff -= 9
        rs = random.uniform(3.2, 5.8)
    elif kind == "B":    # shunting / leakage
        rsh = 205
        ff -= 7
    pce = voc * jsc * ff / 100
    return voc, vmax, pce, ff, jsc, rs / AREA, rsh / AREA


def main():
    kinds = ["ok"] * 24 + ["A", "A", "B"]
    random.shuffle(kinds)
    wb = openpyxl.Workbook()
    ws = wb.active
    rows = {"voc": 30, "vmax": 33, "pce": 34, "ff": 35, "jsc": 36,
            "rs_ohm": 39, "rsh_ohm": 40}
    for i, kind in enumerate(kinds):
        c0 = 1 + i * 7
        voc, vmax, pce, ff, jsc, rs_ohm, rsh_ohm = device(kind)
        ws.cell(row=1, column=c0, value="No.")
        ws.cell(row=1, column=c0 + 1, value=i + 1)
        ws.cell(row=3, column=c0 + 1, value="synthetic")
        ws.cell(row=8, column=c0 + 1, value=AREA)
        ws.cell(row=15, column=c0 + 1, value="2026-01-01 22:00:00")
        for key, val in zip(rows, [voc, vmax, pce, ff, jsc, rs_ohm, rsh_ohm]):
            ws.cell(row=rows[key], column=c0 + 1, value=val)
    out = Path(__file__).with_name("example_export.xlsx")
    wb.save(out)
    print(f"wrote {out} ({len(kinds)} devices)")


if __name__ == "__main__":
    main()
