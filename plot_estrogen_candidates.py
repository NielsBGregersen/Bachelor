"""Build a forest-style figure from the three mmc6.xlsx group tables."""

from pathlib import Path
import html
import math
import openpyxl
from PIL import Image, ImageDraw, ImageFont


ROOT = Path(__file__).parent
WORKBOOK = ROOT / "mmc6.xlsx"
SVG_OUTPUT = ROOT / "estrogen_candidate_sex_comparison.svg"
PNG_OUTPUT = ROOT / "estrogen_candidate_sex_comparison.png"

GROUPS = [
    ("Supplementary table 1A_Control", "Control"),
    ("Supplementary table 1B_CAD", "CAD"),
    ("Supplementary table 1C_CMD", "CMD"),
]
BIOMARKERS = ["ESR1", "SHBG", "COMT", "SULT1A1", "HSD17B3", "HSD17B14"]
PROTEIN_LABELS = {
    "ESR1": ("ERα", "Estrogen receptor alpha"),
    "SHBG": ("SHBG", "Sex hormone-binding globulin"),
    "COMT": ("COMT", "Catechol-O-methyltransferase"),
    "SULT1A1": ("SULT1A1", "Sulfotransferase 1A1"),
    "HSD17B3": ("17βHSD3", "17β-hydroxysteroid dehydrogenase type 3"),
    "HSD17B14": ("17βHSD14", "17β-hydroxysteroid dehydrogenase type 14"),
}
GROUP_COUNTS = {
    "Control": {"total": 44, "male": 17, "female": 27},
    "CAD": {"total": 22, "male": 11, "female": 11},
    "CMD": {"total": 25, "male": 3, "female": 22},
}

# The source reports raw beta, its standard error, and NPX standard deviation.
# Dividing beta and its SE by the same NPX SD puts both on the scaled-beta axis.
book = openpyxl.load_workbook(WORKBOOK, data_only=True, read_only=True)
data = {}
for sheet_name, group_name in GROUPS:
    rows = book[sheet_name].iter_rows(values_only=True)
    headers = next(rows)
    col = {name: i for i, name in enumerate(headers)}
    required = ["Biomarker", "NPX_sd", "beta", "std.error", "scaled_beta", "p.value", "fdr_adjusted_pval"]
    missing = [name for name in required if name not in col]
    if missing:
        raise ValueError(f"Missing columns in {sheet_name}: {missing}")
    by_biomarker = {row[col["Biomarker"]]: row for row in rows}
    data[group_name] = {}
    for biomarker in BIOMARKERS:
        if biomarker not in by_biomarker:
            raise ValueError(f"{biomarker} is missing from {sheet_name}; no value was imputed.")
        row = by_biomarker[biomarker]
        record = {key: row[col[key]] for key in required[1:]}
        if any(value is None for value in record.values()):
            raise ValueError(f"A required value for {biomarker} is missing in {sheet_name}; no value was imputed.")
        if not math.isclose(float(record["scaled_beta"]), float(record["beta"]) / float(record["NPX_sd"]), rel_tol=1e-8):
            raise ValueError(f"Scaled beta does not reconcile for {biomarker} in {sheet_name}.")
        data[group_name][biomarker] = record


W, H = 1800, 980
PANEL_W, GAP = 568, 18
PANEL_X = [30, 616, 1202]
PANEL_TOP, PANEL_BOTTOM = 137, 756
PLOT_LEFT_OFFSET, PLOT_WIDTH = 137, 220
AXIS_MIN, AXIS_MAX = -2.0, 2.0
ROW_CENTERS = [292, 352, 412, 472, 532, 592]

COLORS = {
    "ink": "#20272E",
    "muted": "#64717B",
    "grid": "#DDE3E7",
    "line": "#E7EBEE",
    "panel": "#FFFFFF",
    "border": "#D6DEE3",
    "male": "#2877B5",
    "female": "#E85D2A",
    "male_bg": "#F0F6FB",
    "female_bg": "#FDF3EF",
    "white": "#FFFFFF",
}

def find_font(paths):
    for candidate in paths:
        if Path(candidate).is_file():
            return candidate
    raise FileNotFoundError("No compatible TrueType font found. Install Arial, Liberation Sans, or DejaVu Sans.")


FONT_REG = find_font([
    "/System/Library/Fonts/Supplemental/Arial.ttf",
    "/Library/Fonts/Arial.ttf",
    "C:/Windows/Fonts/arial.ttf",
    "/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
])
FONT_BOLD = find_font([
    "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
    "/Library/Fonts/Arial Bold.ttf",
    "C:/Windows/Fonts/arialbd.ttf",
    "/usr/share/fonts/truetype/liberation2/LiberationSans-Bold.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
])
FONT_SIZES = {"title": 27, "subtitle": 15, "panel": 20, "meta": 11, "head": 11,
              "symbol": 15, "name": 9, "value": 11, "axis": 10, "note": 13, "source": 10}
fonts = {
    "title": ImageFont.truetype(FONT_BOLD, FONT_SIZES["title"]),
    "subtitle": ImageFont.truetype(FONT_REG, FONT_SIZES["subtitle"]),
    "panel": ImageFont.truetype(FONT_BOLD, FONT_SIZES["panel"]),
    "meta": ImageFont.truetype(FONT_REG, FONT_SIZES["meta"]),
    "head": ImageFont.truetype(FONT_BOLD, FONT_SIZES["head"]),
    "symbol": ImageFont.truetype(FONT_BOLD, FONT_SIZES["symbol"]),
    "name": ImageFont.truetype(FONT_REG, FONT_SIZES["name"]),
    "value": ImageFont.truetype(FONT_REG, FONT_SIZES["value"]),
    "axis": ImageFont.truetype(FONT_REG, FONT_SIZES["axis"]),
    "note": ImageFont.truetype(FONT_REG, FONT_SIZES["note"]),
    "source": ImageFont.truetype(FONT_REG, FONT_SIZES["source"]),
}

image = Image.new("RGB", (W, H), "white")
draw = ImageDraw.Draw(image)
svg = [f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{H}" viewBox="0 0 {W} {H}">',
       '<rect width="100%" height="100%" fill="#FFFFFF"/>',
       '<style>text{font-family:Arial,Helvetica,sans-serif;fill:#20272E;font-variant-numeric:tabular-nums}</style>']


def rect(x, y, width, height, fill, stroke="none", stroke_width=1, radius=0):
    draw.rounded_rectangle((x, y, x + width, y + height), radius=radius, fill=fill,
                           outline=None if stroke == "none" else stroke, width=max(1, round(stroke_width)))
    svg.append(f'<rect x="{x}" y="{y}" width="{width}" height="{height}" rx="{radius}" fill="{fill}" stroke="{stroke}" stroke-width="{stroke_width}"/>')


def line(x1, y1, x2, y2, color, width=1):
    draw.line((x1, y1, x2, y2), fill=color, width=max(1, round(width)))
    svg.append(f'<line x1="{x1:.2f}" y1="{y1:.2f}" x2="{x2:.2f}" y2="{y2:.2f}" stroke="{color}" stroke-width="{width}"/>')


def circle(cx, cy, radius, fill, stroke, stroke_width=1.5):
    draw.ellipse((cx - radius, cy - radius, cx + radius, cy + radius), fill=fill,
                 outline=stroke, width=max(1, round(stroke_width)))
    svg.append(f'<circle cx="{cx:.2f}" cy="{cy:.2f}" r="{radius}" fill="{fill}" stroke="{stroke}" stroke-width="{stroke_width}"/>')


def text(x, y, content, font_key="value", color=None, anchor="mm"):
    color = color or COLORS["ink"]
    font = fonts[font_key]
    draw.text((x, y), content, font=font, fill=color, anchor=anchor)
    escaped = html.escape(content)
    text_anchor = {"mm": "middle", "lm": "start", "rm": "end"}[anchor]
    svg.append(f'<text x="{x:.2f}" y="{y:.2f}" text-anchor="{text_anchor}" dominant-baseline="middle" style="font-size:{FONT_SIZES[font_key]}px;font-weight:{700 if font_key in ("title", "panel", "head", "symbol") else 400};fill:{color}">{escaped}</text>')


def fmt(value, digits=3):
    return f"{value:+.{digits}f}"


def fmt_p(value):
    return f"{value:.4g}"


def fmt_q(value):
    return f"{value:.3g}"


text(W / 2, 35, "Sex differences in estrogen-related plasma biomarkers", "title")
text(W / 2, 66, "Control, coronary artery disease (CAD) and coronary microvascular dysfunction (CMD)", "subtitle", COLORS["muted"])
text(W / 2, 96, "Positive scaled β = higher circulating protein abundance in females; negative scaled β = higher abundance in males", "subtitle", COLORS["muted"])

for (_, group_name), x0 in zip(GROUPS, PANEL_X):
    rect(x0, PANEL_TOP, PANEL_W, PANEL_BOTTOM - PANEL_TOP, COLORS["panel"], COLORS["border"], 1.4, 10)
    counts = GROUP_COUNTS[group_name]
    male_pct = counts["male"] / counts["total"] * 100
    female_pct = counts["female"] / counts["total"] * 100
    text(x0 + PANEL_W / 2, 163, group_name, "panel")
    count_text = f"N={counts['total']}  ·  Men {counts['male']} ({male_pct:.1f}%)  ·  Women {counts['female']} ({female_pct:.1f}%)"
    text(x0 + PANEL_W / 2, 190, count_text, "meta", COLORS["muted"])

    text(x0 + PLOT_LEFT_OFFSET / 2, 222, "PROTEIN", "head", COLORS["muted"])
    text(x0 + 405, 222, "scaled β", "head", COLORS["muted"])
    text(x0 + 462, 222, "p", "head", COLORS["muted"])
    text(x0 + 520, 222, "FDR q", "head", COLORS["muted"])

    plot_left = x0 + PLOT_LEFT_OFFSET
    plot_right = plot_left + PLOT_WIDTH
    zero_x = plot_left + (0 - AXIS_MIN) / (AXIS_MAX - AXIS_MIN) * PLOT_WIDTH
    # Light directional bands make the sign convention visible in every panel.
    rect(plot_left, 244, zero_x - plot_left, 382, COLORS["male_bg"])
    rect(zero_x, 244, plot_right - zero_x, 382, COLORS["female_bg"])
    for tick in [-2, -1, 0, 1, 2]:
        tx = plot_left + (tick - AXIS_MIN) / (AXIS_MAX - AXIS_MIN) * PLOT_WIDTH
        line(tx, 244, tx, 626, "#9AA5AD" if tick == 0 else COLORS["grid"], 1.6 if tick == 0 else 1)
        text(tx, 647, f"{tick:+d}" if tick else "0", "axis", COLORS["muted"])

    for i, (biomarker, y) in enumerate(zip(BIOMARKERS, ROW_CENTERS)):
        record = data[group_name][biomarker]
        beta = float(record["scaled_beta"])
        scaled_se = float(record["std.error"]) / float(record["NPX_sd"])
        pvalue = float(record["p.value"])
        qvalue = float(record["fdr_adjusted_pval"])
        point_x = plot_left + (beta - AXIS_MIN) / (AXIS_MAX - AXIS_MIN) * PLOT_WIDTH
        lo_x = plot_left + (beta - scaled_se - AXIS_MIN) / (AXIS_MAX - AXIS_MIN) * PLOT_WIDTH
        hi_x = plot_left + (beta + scaled_se - AXIS_MIN) / (AXIS_MAX - AXIS_MIN) * PLOT_WIDTH
        color = COLORS["female"] if beta > 0 else COLORS["male"] if beta < 0 else COLORS["muted"]
        fill = color if pvalue < 0.05 else COLORS["white"]
        if i < len(BIOMARKERS) - 1:
            line(x0 + 12, y + 29, x0 + PANEL_W - 12, y + 29, COLORS["line"], 1)

        symbol, protein_name = PROTEIN_LABELS[biomarker]
        label_center = x0 + PLOT_LEFT_OFFSET / 2
        text(label_center, y - (6 if group_name == "Control" else 0), symbol, "symbol", COLORS["ink"])
        # Show the full protein names once, under their abbreviations in Control.
        if group_name == "Control":
            if biomarker == "SHBG":
                name_lines = ["Sex hormone-binding", "globulin"]
            elif biomarker == "COMT":
                name_lines = ["Catechol-O-methyl", "transferase"]
            elif biomarker == "HSD17B3":
                name_lines = ["17β-hydroxysteroid", "dehydrogenase type 3"]
            elif biomarker == "HSD17B14":
                name_lines = ["17β-hydroxysteroid", "dehydrogenase type 14"]
            else:
                name_lines = [protein_name]
            for j, nm in enumerate(name_lines):
                text(label_center, y + 11 + j * 10, nm, "name", COLORS["muted"])

        line(lo_x, y, hi_x, y, color, 3.2)
        line(lo_x, y - 4, lo_x, y + 4, color, 1.4)
        line(hi_x, y - 4, hi_x, y + 4, color, 1.4)
        circle(point_x, y, 5.2, fill, color, 2)

        text(x0 + 405, y, fmt(beta), "value")
        text(x0 + 462, y, fmt_p(pvalue) + ("*" if pvalue < 0.05 else ""), "value")
        text(x0 + 520, y, fmt_q(qvalue), "value")

    text(plot_left + PLOT_WIDTH / 4, 670, "← Higher in males", "axis", COLORS["male"])
    text(plot_left + 3 * PLOT_WIDTH / 4, 670, "Higher in females →", "axis", COLORS["female"])
    text(plot_left + PLOT_WIDTH / 2, 700, "Scaled β (standardized coefficient)", "axis", COLORS["muted"])

# Compact legend and transparent statistical notes.
circle(700, 786, 5.5, COLORS["female"], COLORS["female"], 1.5)
text(714, 786, "Higher in females", "axis", COLORS["ink"], "lm")
circle(820, 786, 5.5, COLORS["male"], COLORS["male"], 1.5)
text(834, 786, "Higher in males", "axis", COLORS["ink"], "lm")
circle(930, 786, 5.5, COLORS["white"], COLORS["muted"], 1.5)
text(944, 786, "p ≥ 0.05", "axis", COLORS["ink"], "lm")
circle(1000, 786, 5.5, COLORS["female"], COLORS["female"], 1.5)
text(1014, 786, "p < 0.05 (nominal)", "axis", COLORS["ink"], "lm")

text(W / 2, 824, "Dots show scaled β; horizontal bars show ±1 scaled standard error (SE).  * indicates unadjusted p < 0.05.", "note", COLORS["ink"])
text(W / 2, 850, "No selected biomarker reached FDR-adjusted q < 0.05. P-values and FDR q-values are displayed for every group.", "note", COLORS["ink"])
text(W / 2, 879, "Protein labels use commonly used protein abbreviations (e.g., ESR1 gene symbol → ERα protein name).", "source", COLORS["muted"])
text(W / 2, 902, "Effect estimates and p/q values: mmc6.xlsx, Supplementary Tables 1A–1C. Group sizes: Liu et al., Table 1.", "source", COLORS["muted"])
text(W / 2, 925, "All six selected biomarkers are shown in all three groups; no missing values were estimated or imputed.", "source", COLORS["muted"])

svg.append("</svg>")
SVG_OUTPUT.write_text("\n".join(svg), encoding="utf-8")
image.save(PNG_OUTPUT, dpi=(300, 300), optimize=True)
print(SVG_OUTPUT)
print(PNG_OUTPUT)
