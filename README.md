# Reproducing the estrogen-related biomarker figure

This folder contains the Python script and the generated PNG/SVG figure for the bachelor project. The script reads the three group tables in `mmc6.xlsx` and creates the figure without changing the source workbook.

## Input data

Place the project workbook `mmc6.xlsx` in this folder before running the script. It must contain these worksheets:

- `Supplementary table 1A_Control`
- `Supplementary table 1B_CAD`
- `Supplementary table 1C_CMD`

The workbook is not included in this repository package. The script uses the `Biomarker`, `NPX_sd`, `beta`, `std.error`, `scaled_beta`, `p.value`, and `fdr_adjusted_pval` columns. If a required worksheet, column, biomarker, or value is missing, the script stops; it does not fill in missing values.

## Reproduce the figure

Use Python 3.10 or later. Install the two required packages, put `mmc6.xlsx` beside the script, and run:

```bash
python -m pip install -r requirements.txt
python plot_estrogen_candidates.py
```

The script writes:

- `estrogen_candidate_sex_comparison.png` — high-resolution raster figure (3600 × 1480 pixels, 600 dpi)
- `estrogen_candidate_sex_comparison.svg` — editable vector figure
- `figure_caption.txt` — suggested caption to place below the figure in the thesis

## Suggested figure caption

The caption has been moved out of the graphic. Use the text in `figure_caption.txt` below the figure in the thesis.

## How the plotted values are produced

- The six estrogen-related candidates are listed explicitly in `plot_estrogen_candidates.py`: ESR1, SHBG, COMT, SULT1A1, HSD17B3, and HSD17B14.
- The source `scaled_beta` is plotted for each candidate in the Control, CAD, and CMD tables. Positive values are interpreted as higher circulating protein abundance in females; negative values as higher abundance in males.
- The source `std.error` is divided by `NPX_sd` to place the standard error on the scaled-beta axis. The horizontal bars show ±1 scaled standard error (SE), not a 95% confidence interval.
- The source `p.value` and `fdr_adjusted_pval` are shown separately. An asterisk and filled point indicate nominal, unadjusted p < 0.05. FDR q < 0.05 is the multiple-testing threshold; none of the six candidates meets it in the displayed groups.
- The script checks that `scaled_beta` agrees with `beta / NPX_sd` before plotting. No estimates or statistical values are imputed.
- The displayed protein abbreviations are ERα, SHBG, COMT, SULT1A1, 17βHSD3, and 17βHSD14. Full protein names are shown once, in the Control panel.

## Group sizes

The sample sizes and sex distributions displayed above each panel are transcribed from Table 1 of Y. Liu et al., *Sex differences in proteomics of cardiovascular disease – Results from the Yale-CMD registry*, *IJC Heart & Vasculature* 58 (2025), 101667:

| Group | Total N | Men, n (%) | Women, n (%) |
|---|---:|---:|---:|
| Control | 44 | 17 (38.6%) | 27 (61.4%) |
| CAD | 22 | 11 (50.0%) | 11 (50.0%) |
| CMD | 25 | 3 (12.0%) | 22 (88.0%) |

## Software

The figure is created with Python, `openpyxl` (Excel data reading), and Pillow (PNG rendering). SVG is written directly by the script. No statistical model is refitted by the plotting script; it visualizes the coefficients and p/q values already reported in `mmc6.xlsx`.

## Source article

Y. Liu et al., *Sex differences in proteomics of cardiovascular disease – Results from the Yale-CMD registry*, *IJC Heart & Vasculature* 58 (2025), article 101667. Table 1 is the source for group sizes; the `mmc6.xlsx` workbook is the source for plotted biomarker statistics.
