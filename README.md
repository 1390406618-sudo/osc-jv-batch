# osc-jv-batch

Batch analysis of organic solar cell (OSC) J–V measurements, from the raw
solar-simulator export to a ready-to-read report in one command.

If you measure dozens of devices per batch (e.g. 4 points × 3 substrates per
condition), judging a batch by its champion cell alone is misleading. This
tool reads the simulator's raw `.xlsx` export and produces a `.docx` report
that separates the **main cluster** of healthy devices from **anomalous
points**, so process changes are judged on mean / median / spread — not on
one lucky pixel.

## What it does

- Parses the raw simulator export (one device block every 7 columns) —
  no manual copy-pasting into spreadsheets.
- Whole-batch and main-cluster statistics (mean ± sd / median / max) for
  PCE, FF, Voc, Jsc, plus median Rs / Rsh of the main cluster.
- Automatic anomaly flagging by failure mode:
  - **Mode A — S-shaped curve / extraction barrier** (`Vmax < 0.70 V`):
    points to an interface/contact problem rather than the active layer.
  - **Mode B — shunting / leakage** (`Rsh < 300 Ω·cm²`).
  - **Low outliers** more than 1.5 PCE points below the batch median.
- Fill-factor gap analysis: at the champion's (and the cluster median's)
  Voc/Jsc, what FF would be needed to reach a target PCE — i.e. whether
  FF alone can close the gap or Voc/Jsc must move too.
- Resistances converted from Ω to Ω·cm² using the device area stored in
  the export file.
- Optional per-condition statistics: pass `--labels labels.csv` mapping
  point-number ranges to conditions (the export carries no labels), and
  the report adds a per-condition table — n, flagged count, PCE/FF
  mean ± sd and median, median Rs — so conditions are compared on their
  full point sets (e.g. 12 points = 3 substrates × 4), not champions.
  Uncovered points are listed as unlabelled; overlapping ranges error out.

## Quick start

```bash
pip install -r requirements.txt
python3 jv_batch.py your_export.xlsx
# -> your_export_report.docx
python3 jv_batch.py your_export.xlsx report.docx --target 20.0
python3 jv_batch.py your_export.xlsx --labels labels.csv
```

`labels.csv` is one point range per row (see
`examples/labels_example.csv`):

```csv
start,end,condition
1,12,control
13,24,treatment A
```

Try it on synthetic data first:

```bash
python3 examples/make_example.py        # writes examples/example_export.xlsx
python3 jv_batch.py examples/example_export.xlsx
```

## Input format

The parser expects the summary layout produced by common solar-simulator
software: device blocks side by side, one block every 7 columns, first cell
`No.`, with Voc / Vmax / PCE / FF / Jsc / Rs / Rsh at fixed rows inside each
block (see `ROWS` in `jv_batch.py`). If your simulator exports a different
layout, adjust `ROWS` and the block stride — contributions for other
exporters are welcome.

## Notes and limits

- Condition labels and point-to-substrate mapping are not present in the
  simulator export; supply them with `--labels` and check the ranges
  against your lab notebook before reading group differences as
  condition effects.
- Thresholds (`VMAX_S_SHAPE`, `RSH_LEAK`, `LOW_OUTLIER_DROP`) are starting
  values tuned on high-efficiency OSC batches; adjust them to your device stack.
- Statistics use population standard deviation.

## 中文说明

有机太阳能电池 J–V 批处理工具：把太阳模拟器导出的原始 xlsx 一键变成
docx 报告——全批/主簇统计（均值±标准差/中位/最高）、异常点按失效模式
分类（模式 A：S 形/界面提取势垒；模式 B：漏电；低值待查）、以及距
目标 PCE 的 FF 缺口。用法见上方 Quick start；阈值在 `jv_batch.py` 顶部
可调。导出文件里没有条件标签，可用 `--labels labels.csv`
（start,end,condition 点位区间）补上，报告会多一张分条件统计表
（每条件 n、异常点数、PCE/FF 均值±标准差与中位、Rs 中位），
按整组点位比条件而不是比冠军点；区间须与实验记录核对后再读作条件效应。

## License

MIT — see [LICENSE](LICENSE).
