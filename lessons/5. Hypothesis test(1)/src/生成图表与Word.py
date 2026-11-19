import csv
import math
import re
from pathlib import Path

import matplotlib

matplotlib.use("Agg")

import matplotlib.pyplot as plt
import numpy as np
from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from scipy import stats


ROOT = Path(__file__).resolve().parent
DATA = ROOT / "V3" / "data" / "heart-disease-hypothesis.csv"
ARTICLE = ROOT / "心脏病证据与最大运动心率_柳叶刀体例.md"
FIGURES = ROOT / "figures"
WORD = ROOT / "心脏病证据与最大运动心率_柳叶刀体例.docx"
WORD_ALTERNATE = ROOT / "心脏病证据与最大运动心率_柳叶刀体例_背景扩充版.docx"
ALPHA = 0.05
COLORS = {0: "#174A6E", 1: "#A93442"}
FONT_CANDIDATES = [
    Path(r"C:\Windows\Fonts\msyh.ttc"),
    Path(r"C:\Windows\Fonts\simhei.ttf"),
    Path(r"C:\Windows\Fonts\simsun.ttc"),
]


def configure_fonts():
    for font_path in FONT_CANDIDATES:
        if font_path.exists():
            from matplotlib import font_manager

            font_name = font_manager.FontProperties(fname=str(font_path)).get_name()
            plt.rcParams["font.family"] = font_name
            break
    plt.rcParams["axes.unicode_minus"] = False
    plt.rcParams["figure.dpi"] = 160
    plt.rcParams["savefig.dpi"] = 300


def read_data():
    with DATA.open(encoding="utf-8-sig", newline="") as file:
        rows = list(csv.DictReader(file))
    if not rows:
        raise ValueError(f"数据文件为空：{DATA}")

    required = {
        "record_id",
        "site",
        "age",
        "sex",
        "thalach",
        "num",
        "disease",
    }
    missing_columns = required.difference(rows[0])
    if missing_columns:
        raise ValueError(f"数据缺少必要字段：{sorted(missing_columns)}")
    if len({row["record_id"] for row in rows}) != len(rows):
        raise ValueError("record_id 存在重复值，停止分析以避免重复计数。")

    for row in rows:
        disease_from_num = int(float(row["num"]) > 0)
        if int(float(row["disease"])) != disease_from_num:
            raise ValueError(
                f"disease 与 num>0 不一致：record_id={row['record_id']}"
            )
    return rows


def complete_rows(rows, fields):
    return [row for row in rows if all(row[field] != "" for field in fields)]


def outcome_values(rows, disease):
    return np.asarray(
        [
            float(row["thalach"])
            for row in rows
            if int(float(row["num"]) > 0) == disease and row["thalach"] != ""
        ],
        dtype=float,
    )


def welch_difference(case_values, control_values):
    test = stats.ttest_ind(
        case_values,
        control_values,
        equal_var=False,
        alternative="two-sided",
    )
    difference = float(np.mean(case_values) - np.mean(control_values))
    case_term = np.var(case_values, ddof=1) / len(case_values)
    control_term = np.var(control_values, ddof=1) / len(control_values)
    se = math.sqrt(case_term + control_term)
    df = (case_term + control_term) ** 2 / (
        case_term**2 / (len(case_values) - 1)
        + control_term**2 / (len(control_values) - 1)
    )
    critical = stats.t.ppf(1 - ALPHA / 2, df)
    return {
        "estimate": difference,
        "low": difference - critical * se,
        "high": difference + critical * se,
        "p": float(test.pvalue),
        "df": float(df),
        "n_case": len(case_values),
        "n_control": len(control_values),
    }


def mann_whitney_difference(case_values, control_values, bootstrap_replicates=20000):
    """Mann–Whitney U test plus a bootstrap CI for probability superiority."""
    test = stats.mannwhitneyu(
        case_values,
        control_values,
        alternative="two-sided",
        method="asymptotic",
        use_continuity=True,
    )
    n_case = len(case_values)
    n_control = len(control_values)
    u_case = float(test.statistic)
    theta = u_case / (n_case * n_control)

    # Stratified participant-level bootstrap for P(case > control) + 0.5 P(tie).
    # The empirical outcome supports are small, so multinomial counts avoid
    # repeatedly constructing the full pairwise comparison matrix.
    case_support, case_counts = np.unique(case_values, return_counts=True)
    control_support, control_counts = np.unique(control_values, return_counts=True)
    rng = np.random.default_rng(20261104)
    case_boot = rng.multinomial(
        n_case, case_counts / n_case, size=bootstrap_replicates
    )
    control_boot = rng.multinomial(
        n_control, control_counts / n_control, size=bootstrap_replicates
    )
    less_masks = (control_support[None, :] < case_support[:, None]).astype(float)
    tie_masks = (control_support[None, :] == case_support[:, None]).astype(float)
    less_counts = control_boot @ less_masks.T
    tie_counts = control_boot @ tie_masks.T
    superiority_scores = (less_counts + 0.5 * tie_counts) / n_control
    theta_boot = np.sum(case_boot * superiority_scores, axis=1) / n_case
    theta_low, theta_high = np.quantile(theta_boot, [0.025, 0.975])

    return {
        "u_case": u_case,
        "theta": theta,
        "theta_low": float(theta_low),
        "theta_high": float(theta_high),
        "rank_biserial": 2 * theta - 1,
        "rank_biserial_low": 2 * float(theta_low) - 1,
        "rank_biserial_high": 2 * float(theta_high) - 1,
        "p": float(test.pvalue),
        "n_case": n_case,
        "n_control": n_control,
    }


def adjusted_difference(rows):
    model_rows = complete_rows(
        rows, ["thalach", "num", "age", "sex", "site"]
    )
    sites = sorted({row["site"] for row in model_rows})
    design = np.asarray(
        [
            [
                1.0,
                float(float(row["num"]) > 0),
                float(row["age"]),
                float(row["sex"]),
            ]
            + [float(row["site"] == site) for site in sites[1:]]
            for row in model_rows
        ],
        dtype=float,
    )
    outcome = np.asarray(
        [float(row["thalach"]) for row in model_rows], dtype=float
    )
    n, parameter_count = design.shape
    if np.linalg.matrix_rank(design) != parameter_count:
        raise ValueError("调整模型的设计矩阵不满秩。")
    if n <= parameter_count:
        raise ValueError("调整模型的完整病例数不足。")

    xtx_inverse = np.linalg.inv(design.T @ design)
    beta = xtx_inverse @ design.T @ outcome
    residuals = outcome - design @ beta
    leverage = np.einsum("ij,jk,ik->i", design, xtx_inverse, design)
    if np.any(leverage >= 1):
        raise ValueError("调整模型存在杠杆值 >= 1，无法计算 HC3 标准误。")

    hc3_weights = (residuals / (1 - leverage)) ** 2
    meat = design.T @ (design * hc3_weights[:, None])
    covariance = xtx_inverse @ meat @ xtx_inverse
    se = math.sqrt(float(covariance[1, 1]))
    df = n - parameter_count
    estimate = float(beta[1])
    statistic = estimate / se
    p_value = float(2 * stats.t.sf(abs(statistic), df))
    critical = stats.t.ppf(1 - ALPHA / 2, df)
    return {
        "estimate": estimate,
        "low": estimate - critical * se,
        "high": estimate + critical * se,
        "p": p_value,
        "df": df,
        "n": n,
    }


def center_results(rows):
    sites = sorted({row["site"] for row in rows})
    summaries = []
    for site in sites:
        case = np.asarray(
            [
                float(row["thalach"])
                for row in rows
                if row["site"] == site
                and float(row["num"]) > 0
                and row["thalach"] != ""
            ],
            dtype=float,
        )
        control = np.asarray(
            [
                float(row["thalach"])
                for row in rows
                if row["site"] == site
                and float(row["num"]) == 0
                and row["thalach"] != ""
            ],
            dtype=float,
        )
        summaries.append(
            {"site": site, **welch_difference(case, control)}
        )
    return summaries


def save_figure(fig, filename):
    FIGURES.mkdir(parents=True, exist_ok=True)
    fig.savefig(FIGURES / filename, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def figure_flow(rows):
    total = len(rows)
    cases = sum(float(row["num"]) > 0 for row in rows)
    controls = total - cases
    case_missing = sum(
        float(row["num"]) > 0 and row["thalach"] == "" for row in rows
    )
    control_missing = sum(
        float(row["num"]) == 0 and row["thalach"] == "" for row in rows
    )

    fig, ax = plt.subplots(figsize=(10.5, 6.2))
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)
    ax.axis("off")

    def box(x, y, width, height, text, color, fontsize=11):
        patch = plt.Rectangle(
            (x, y),
            width,
            height,
            facecolor=color,
            edgecolor="#32465A",
            linewidth=1.2,
            joinstyle="round",
        )
        ax.add_patch(patch)
        ax.text(
            x + width / 2,
            y + height / 2,
            text,
            ha="center",
            va="center",
            fontsize=fontsize,
            color="#172B3A",
            linespacing=1.45,
        )

    def arrow(x1, y1, x2, y2):
        ax.annotate(
            "",
            xy=(x2, y2),
            xytext=(x1, y1),
            arrowprops={"arrowstyle": "->", "lw": 1.5, "color": "#64788A"},
        )

    box(3.2, 8.0, 3.6, 1.15, f"V3 多中心记录\n总计 N={total}", "#E8EEF3", 12)
    box(0.7, 5.2, 3.8, 1.55, f"有疾病证据\nnum > 0；n={cases}", "#F5E5E7", 12)
    box(5.5, 5.2, 3.8, 1.55, f"无疾病证据\nnum = 0；n={controls}", "#E2ECF3", 12)
    box(
        0.7,
        1.7,
        3.8,
        2.0,
        f"主要结局缺失：n={case_missing}\n"
        f"纳入主要分析：n={cases-case_missing}",
        "#F8F3F3",
    )
    box(
        5.5,
        1.7,
        3.8,
        2.0,
        f"主要结局缺失：n={control_missing}\n"
        f"纳入主要分析：n={controls-control_missing}",
        "#F1F5F8",
    )
    arrow(4.0, 8.0, 2.6, 6.75)
    arrow(6.0, 8.0, 7.4, 6.75)
    arrow(2.6, 5.2, 2.6, 3.7)
    arrow(7.4, 5.2, 7.4, 3.7)
    ax.text(
        5,
        0.75,
        "分析对象：thalach 非缺失的受试者",
        ha="center",
        fontsize=10,
        color="#394B59",
    )
    fig.suptitle("研究对象流程", fontsize=16, fontweight="bold", y=0.98)
    save_figure(fig, "figure1_participant_flow.png")


def figure_distribution(rows):
    control = outcome_values(rows, 0)
    case = outcome_values(rows, 1)
    groups = [
        ("无疾病证据", control, COLORS[0]),
        ("有疾病证据", case, COLORS[1]),
    ]

    fig, axes = plt.subplots(1, 2, figsize=(12.2, 5.2))
    bins = np.arange(60, 211, 8)
    for label, values, color in groups:
        axes[0].hist(
            values,
            bins=bins,
            density=True,
            alpha=0.40,
            color=color,
            edgecolor=color,
            linewidth=0.8,
            label=f"{label}（n={len(values)}）",
        )
    axes[0].set_xlabel("最大运动心率（次/分钟）")
    axes[0].set_ylabel("密度")
    axes[0].set_title("A  分布")
    axes[0].legend(frameon=False, fontsize=9)
    axes[0].grid(axis="y", alpha=0.18)

    violin = axes[1].violinplot(
        [control, case],
        positions=[1, 2],
        widths=0.72,
        showmeans=False,
        showmedians=True,
        showextrema=False,
    )
    for body, color in zip(violin["bodies"], [COLORS[0], COLORS[1]]):
        body.set_facecolor(color)
        body.set_edgecolor(color)
        body.set_alpha(0.42)
    violin["cmedians"].set_color("#182C3A")
    violin["cmedians"].set_linewidth(1.7)

    for position, values, color in zip([1, 2], [control, case], [COLORS[0], COLORS[1]]):
        mean = float(np.mean(values))
        mean_ci = stats.t.interval(
            0.95,
            len(values) - 1,
            loc=mean,
            scale=stats.sem(values),
        )
        axes[1].errorbar(
            position,
            mean,
            yerr=[[mean - mean_ci[0]], [mean_ci[1] - mean]],
            fmt="o",
            markersize=6,
            color=color,
            ecolor=color,
            capsize=4,
            linewidth=1.4,
            zorder=4,
        )
    axes[1].set_xticks([1, 2], ["无疾病证据", "有疾病证据"])
    axes[1].set_ylabel("最大运动心率（次/分钟）")
    axes[1].set_title("B  分布与均值")
    axes[1].grid(axis="y", alpha=0.18)
    axes[1].text(
        0.02,
        0.02,
        "小提琴中线：中位数；圆点及误差线：均值及 95% CI",
        transform=axes[1].transAxes,
        fontsize=8,
        color="#394B59",
    )
    fig.suptitle("疾病证据分组的最大运动心率", fontsize=15, fontweight="bold")
    fig.tight_layout(rect=(0, 0, 1, 0.94))
    save_figure(fig, "figure2_outcome_distribution.png")


def figure_site_composition(rows):
    sites = sorted({row["site"] for row in rows})
    control_counts = [
        sum(
            row["site"] == site
            and float(row["num"]) == 0
            and row["thalach"] != ""
            for row in rows
        )
        for site in sites
    ]
    case_counts = [
        sum(
            row["site"] == site
            and float(row["num"]) > 0
            and row["thalach"] != ""
            for row in rows
        )
        for site in sites
    ]
    positions = np.arange(len(sites))
    width = 0.36

    fig, ax = plt.subplots(figsize=(9.5, 5.2))
    bars_control = ax.bar(
        positions - width / 2,
        control_counts,
        width,
        color=COLORS[0],
        label="无疾病证据",
    )
    bars_case = ax.bar(
        positions + width / 2,
        case_counts,
        width,
        color=COLORS[1],
        label="有疾病证据",
    )
    ax.bar_label(bars_control, padding=3, fontsize=9)
    ax.bar_label(bars_case, padding=3, fontsize=9)
    ax.set_xticks(positions, sites)
    ax.set_ylabel("主要分析人数")
    ax.set_title("各中心主要分析样本的疾病证据分组构成", fontweight="bold")
    ax.legend(frameon=False)
    ax.grid(axis="y", alpha=0.18)
    ax.set_ylim(0, max(control_counts + case_counts) * 1.18)
    fig.tight_layout()
    save_figure(fig, "figure3_site_composition.png")


def figure_forest(rows):
    pooled_control = outcome_values(rows, 0)
    pooled_case = outcome_values(rows, 1)
    overall = welch_difference(pooled_case, pooled_control)
    centers = center_results(rows)
    adjusted = adjusted_difference(rows)

    estimates = [
        {
            "label": "调整后总体",
            **adjusted,
            "n_label": f"{adjusted['n']}",
            "color": "#28704F",
        }
    ]
    for item in centers:
        estimates.append(
            {
                "label": item["site"],
                **item,
                "n_label": f"{item['n_case']} / {item['n_control']}",
                "color": "#6C7884",
            }
        )
    estimates.append(
        {
            "label": "未调整总体",
            **overall,
            "n_label": f"{overall['n_case']} / {overall['n_control']}",
            "color": "#A93442",
        }
    )


    fig, ax = plt.subplots(figsize=(10.4, 6.2))
    y_positions = np.arange(len(estimates))[::-1]
    for y, item in zip(y_positions, estimates):
        estimate = item["estimate"]
        low = item["low"]
        high = item["high"]
        ax.errorbar(
            estimate,
            y,
            xerr=[[estimate - low], [high - estimate]],
            fmt="s",
            color=item["color"],
            ecolor=item["color"],
            markersize=6,
            capsize=3,
            linewidth=1.5,
        )
        ax.text(
            1.03,
            y,
            item["n_label"],
            transform=ax.get_yaxis_transform(),
            va="center",
            ha="left",
            fontsize=8.5,
            color="#34495A",
        )

    ax.axvline(0, color="#263746", linewidth=1, linestyle="--")
    ax.set_yticks(y_positions, [item["label"] for item in estimates])
    ax.set_xlim(-42, 10)
    ax.set_ylim(-0.7, len(estimates) - 0.3)
    ax.set_xlabel("均值差（有疾病证据组 − 无疾病证据组；次/分钟）")
    ax.set_title("总体与中心分层效应估计", fontsize=15, fontweight="bold")
    ax.grid(axis="x", alpha=0.18)
    ax.text(
        1.03,
        1.015,
        "n（疾病组 / 无疾病组）",
        transform=ax.transAxes,
        ha="left",
        va="bottom",
        fontsize=8,
        color="#34495A",
    )
    fig.subplots_adjust(left=0.23, right=0.78, top=0.87, bottom=0.15)
    save_figure(fig, "figure4_forest_plot.png")

    print(
        "森林图估计：",
        [
            (
                item["label"],
                round(item["estimate"], 3),
                round(item["low"], 3),
                round(item["high"], 3),
            )
            for item in estimates
        ],
    )


def figure_test_comparison(rows, welch_result=None, rank_result=None):
    control = outcome_values(rows, 0)
    case = outcome_values(rows, 1)
    welch = welch_result or welch_difference(case, control)
    rank = rank_result or mann_whitney_difference(case, control)

    fig, axes = plt.subplots(1, 2, figsize=(12.4, 4.8))
    ax = axes[0]
    ax.errorbar(
        welch["estimate"],
        0,
        xerr=[[welch["estimate"] - welch["low"]],
              [welch["high"] - welch["estimate"]]],
        fmt="o",
        markersize=8,
        color=COLORS[1],
        ecolor=COLORS[1],
        capsize=5,
        linewidth=2,
    )
    ax.axvline(0, color="#263746", linewidth=1, linestyle="--")
    ax.set_xlim(-30, 4)
    ax.set_ylim(-0.8, 0.8)
    ax.set_yticks([])
    ax.set_xlabel("均值差（次/分钟；疾病组 − 无疾病组）")
    ax.set_title("A  Welch t 检验：均值差（95% CI）")
    ax.text(
        0.03, 0.08,
        f"估计值 {welch['estimate']:.2f} [{welch['low']:.2f}, {welch['high']:.2f}]\n"
        f"双侧 p={welch['p']:.2e}",
        transform=ax.transAxes,
        fontsize=9,
        color="#394B59",
    )
    ax.grid(axis="x", alpha=0.2)

    ax = axes[1]
    ax.errorbar(
        rank["theta"],
        0,
        xerr=[[rank["theta"] - rank["theta_low"]],
              [rank["theta_high"] - rank["theta"]]],
        fmt="o",
        markersize=8,
        color="#28704F",
        ecolor="#28704F",
        capsize=5,
        linewidth=2,
    )
    ax.axvline(0.5, color="#263746", linewidth=1, linestyle="--")
    ax.set_xlim(0, 0.7)
    ax.set_ylim(-0.8, 0.8)
    ax.set_yticks([])
    ax.set_xlabel("概率优势 θ（0·5 为无方向优势）")
    ax.set_title("B  Mann–Whitney U：秩效应（95% bootstrap CI）")
    ax.text(
        0.03, 0.08,
        f"θ={rank['theta']:.3f} [{rank['theta_low']:.3f}, {rank['theta_high']:.3f}]\n"
        f"U={rank['u_case']:,.0f}；双侧 p={rank['p']:.2e}",
        transform=ax.transAxes,
        fontsize=9,
        color="#394B59",
    )
    ax.grid(axis="x", alpha=0.2)

    fig.suptitle("两种检验的效应量与不确定性（同一分析样本）", fontsize=14,
                 fontweight="bold")
    fig.text(
        0.5, 0.015,
        "θ = P(疾病组最大运动心率更高) + ½P(两组相同)；两面板使用不同效应量尺度。",
        ha="center", fontsize=8.5, color="#394B59",
    )
    fig.tight_layout(rect=(0, 0.07, 1, 0.92))
    save_figure(fig, "figure5_test_comparison.png")
    return welch, rank

def set_cell_shading(cell, fill):
    shading = OxmlElement("w:shd")
    shading.set(qn("w:fill"), fill)
    cell._tc.get_or_add_tcPr().append(shading)


def set_run_font(
    run,
    size=9.2,
    bold=None,
    italic=None,
    color=None,
    latin_font="Georgia",
    east_asia_font="SimSun",
):
    run.font.name = latin_font
    rpr = run._element.get_or_add_rPr()
    rpr.rFonts.set(qn("w:ascii"), latin_font)
    rpr.rFonts.set(qn("w:hAnsi"), latin_font)
    rpr.rFonts.set(qn("w:eastAsia"), east_asia_font)
    run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if color is not None:
        run.font.color.rgb = RGBColor(*color)


def add_markdown_runs(paragraph, text, size=9.2, bold_color=None):
    token_pattern = re.compile(r"(\*\*.*?\*\*|`.*?`|\*.*?\*)")
    cursor = 0
    for match in token_pattern.finditer(text):
        if match.start() > cursor:
            set_run_font(paragraph.add_run(text[cursor : match.start()]), size)
        token = match.group(0)
        if token.startswith("**"):
            set_run_font(
                paragraph.add_run(token[2:-2]),
                size,
                bold=True,
                color=bold_color,
            )
        elif token.startswith("`"):
            set_run_font(paragraph.add_run(token[1:-1]), size)
        else:
            set_run_font(paragraph.add_run(token[1:-1]), size, italic=True)
        cursor = match.end()
    if cursor < len(text):
        set_run_font(paragraph.add_run(text[cursor:]), size)


def format_table(table):
    table.style = "Table Grid"
    table.autofit = True
    table_properties = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "bottom", "insideH"):
        border = OxmlElement(f"w:{edge}")
        border.set(qn("w:val"), "single")
        border.set(qn("w:sz"), "5" if edge != "insideH" else "3")
        border.set(qn("w:space"), "0")
        border.set(qn("w:color"), "8A8A8A")
        borders.append(border)
    for edge in ("left", "right", "insideV"):
        border = OxmlElement(f"w:{edge}")
        border.set(qn("w:val"), "nil")
        borders.append(border)
    table_properties.append(borders)

    for row_index, row in enumerate(table.rows):
        for cell in row.cells:
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.space_after = Pt(1)
                for run in paragraph.runs:
                    set_run_font(
                        run,
                        size=8.1,
                        bold=(row_index == 0 or run.bold),
                        color=(128, 34, 49) if row_index == 0 else None,
                    )
            if row_index == 0:
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def markdown_cells(line):
    return [cell.strip() for cell in line.strip().strip("|").split("|")]


def add_page_number(paragraph):
    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), "PAGE")
    paragraph._p.append(field)


def set_section_columns(section, count):
    columns = section._sectPr.xpath("./w:cols")
    if columns:
        column_properties = columns[0]
    else:
        column_properties = OxmlElement("w:cols")
        section._sectPr.append(column_properties)
    column_properties.set(qn("w:num"), str(count))
    column_properties.set(qn("w:space"), "420")
    column_properties.set(qn("w:equalWidth"), "1")


def add_paragraph_rule(paragraph, edge="bottom", color="9A2638", size="10"):
    ppr = paragraph._p.get_or_add_pPr()
    borders = ppr.find(qn("w:pBdr"))
    if borders is None:
        borders = OxmlElement("w:pBdr")
        ppr.append(borders)
    border = OxmlElement(f"w:{edge}")
    border.set(qn("w:val"), "single")
    border.set(qn("w:sz"), size)
    border.set(qn("w:space"), "4")
    border.set(qn("w:color"), color)
    borders.append(border)


def set_cell_margins(cell, top=90, start=120, bottom=90, end=120):
    cell_properties = cell._tc.get_or_add_tcPr()
    margins = OxmlElement("w:tcMar")
    for edge, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        margin = OxmlElement(f"w:{edge}")
        margin.set(qn("w:w"), str(value))
        margin.set(qn("w:type"), "dxa")
        margins.append(margin)
    cell_properties.append(margins)


def is_markdown_table(lines, index):
    return (
        index + 1 < len(lines)
        and lines[index].strip().startswith("|")
        and re.fullmatch(r"[|\-: ]+", lines[index + 1].strip()) is not None
    )


def read_markdown_table(lines, index):
    rows = []
    while index < len(lines) and lines[index].strip().startswith("|"):
        line = lines[index].strip()
        if not re.fullmatch(r"[|\-: ]+", line):
            rows.append(markdown_cells(line))
        index += 1
    return rows, index


def add_manuscript_heading(document, title, level):
    paragraph = document.add_paragraph()
    paragraph.paragraph_format.keep_with_next = True
    paragraph.paragraph_format.space_before = Pt(8 if level == 1 else 5)
    paragraph.paragraph_format.space_after = Pt(3)
    if level == 1:
        paragraph.paragraph_format.keep_with_next = True
        set_run_font(paragraph.add_run(title.upper()), 11.2, bold=True, color=(133, 34, 49))
        add_paragraph_rule(paragraph, "bottom", "A52A3B", "5")
    else:
        set_run_font(paragraph.add_run(title), 9.6, bold=True, color=(133, 34, 49))
    return paragraph


def markdown_to_word():
    if not ARTICLE.exists():
        raise FileNotFoundError(f"找不到文章 Markdown：{ARTICLE}")
    lines = ARTICLE.read_text(encoding="utf-8").splitlines()
    document = Document()
    title_section = document.sections[0]
    title_section.page_width = Inches(8.27)
    title_section.page_height = Inches(11.1)
    title_section.top_margin = Inches(0.62)
    title_section.bottom_margin = Inches(0.57)
    title_section.left_margin = Inches(0.62)
    title_section.right_margin = Inches(0.62)
    title_section.header_distance = Inches(0.28)
    title_section.footer_distance = Inches(0.28)
    set_section_columns(title_section, 1)

    normal = document.styles["Normal"]
    normal.font.name = "Georgia"
    normal._element.rPr.rFonts.set(qn("w:ascii"), "Georgia")
    normal._element.rPr.rFonts.set(qn("w:hAnsi"), "Georgia")
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "SimSun")
    normal.font.size = Pt(9.2)
    normal.paragraph_format.line_spacing = 1.13
    normal.paragraph_format.space_after = Pt(3.2)

    for style_name, size, color in (
        ("Heading 1", 11.2, (133, 34, 49)),
        ("Heading 2", 9.6, (133, 34, 49)),
        ("Heading 3", 9.2, (70, 70, 70)),
    ):
        style = document.styles[style_name]
        style.font.name = "Georgia"
        style._element.rPr.rFonts.set(qn("w:ascii"), "Georgia")
        style._element.rPr.rFonts.set(qn("w:hAnsi"), "Georgia")
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "SimHei")
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = RGBColor(*color)

    lines = [line.rstrip() for line in lines]
    title_index = next(
        (i for i, line in enumerate(lines) if line.startswith("# ")), None
    )
    intro_index = next(
        (i for i, line in enumerate(lines) if line.strip() == "## 引言"), None
    )
    if title_index is None or intro_index is None:
        raise ValueError("文章必须包含一级标题和“引言”章节。")

    title_paragraph = document.add_paragraph()
    title_paragraph.paragraph_format.space_after = Pt(5)
    set_run_font(
        title_paragraph.add_run("ARTICLES  |  原始研究"),
        size=8.2,
        bold=True,
        color=(133, 34, 49),
        latin_font="Arial",
        east_asia_font="SimHei",
    )
    add_paragraph_rule(title_paragraph, "bottom", "A52A3B", "12")

    title_text = lines[title_index][2:].strip()
    title = document.add_paragraph()
    title.paragraph_format.space_before = Pt(13)
    title.paragraph_format.space_after = Pt(14)
    title.paragraph_format.keep_with_next = True
    set_run_font(
        title.add_run(title_text),
        size=22,
        bold=True,
        color=(25, 25, 25),
        latin_font="Arial",
        east_asia_font="SimHei",
    )

    first_page_lines = lines[title_index + 1 : intro_index]
    current_section = ""
    index = 0
    while index < len(first_page_lines):
        line = first_page_lines[index].strip()
        if not line or line == "---":
            index += 1
            continue
        if line == "## Research in context":
            label = document.add_paragraph()
            label.paragraph_format.space_before = Pt(7)
            label.paragraph_format.space_after = Pt(4)
            set_run_font(
                label.add_run("Research in context"),
                size=11.2,
                bold=True,
                color=(133, 34, 49),
                latin_font="Arial",
                east_asia_font="SimHei",
            )
            panel = document.add_table(rows=1, cols=1)
            panel_borders = OxmlElement("w:tblBorders")
            for edge in ("top", "bottom", "left", "right", "insideH", "insideV"):
                border = OxmlElement(f"w:{edge}")
                border.set(qn("w:val"), "nil")
                panel_borders.append(border)
            panel._tbl.tblPr.append(panel_borders)
            cell = panel.cell(0, 0)
            set_cell_shading(cell, "F2F2F0")
            set_cell_margins(cell, top=110, start=145, bottom=110, end=145)
            cell.text = ""
            cell_index = index + 1
            while cell_index < len(first_page_lines):
                context_line = first_page_lines[cell_index].strip()
                if context_line.startswith("#"):
                    break
                if context_line:
                    paragraph = (
                        cell.paragraphs[0]
                        if not cell.paragraphs[0].text
                        else cell.add_paragraph()
                    )
                    paragraph.paragraph_format.space_after = Pt(2)
                    paragraph.paragraph_format.line_spacing = 1.04
                    add_markdown_runs(
                        paragraph,
                        context_line,
                        size=8.4,
                        bold_color=(133, 34, 49),
                    )
                cell_index += 1
            index = cell_index
            continue
        heading = re.match(r"^#{1,3}\s+(.*)$", line)
        if heading:
            current_section = heading.group(1)
            if current_section == "Summary":
                label = document.add_paragraph()
                label.paragraph_format.space_before = Pt(2)
                label.paragraph_format.space_after = Pt(5)
                set_run_font(
                    label.add_run("Summary"),
                    size=13,
                    bold=True,
                    color=(133, 34, 49),
                    latin_font="Arial",
                    east_asia_font="SimHei",
                )
                add_paragraph_rule(label, "bottom", "A52A3B", "6")
            index += 1
            continue

        if line.startswith("**资助**"):
            index += 1
            continue
        paragraph = document.add_paragraph()
        paragraph.paragraph_format.line_spacing = 1.08
        paragraph.paragraph_format.space_after = Pt(3)
        add_markdown_runs(
            paragraph,
            line,
            size=8.9,
            bold_color=(133, 34, 49) if current_section == "Summary" else None,
        )
        index += 1

    body_section = document.add_section(WD_SECTION.NEW_PAGE)
    body_section.page_width = Inches(8.27)
    body_section.page_height = Inches(11.1)
    body_section.top_margin = Inches(0.62)
    body_section.bottom_margin = Inches(0.57)
    body_section.left_margin = Inches(0.62)
    body_section.right_margin = Inches(0.62)
    body_section.header_distance = Inches(0.28)
    body_section.footer_distance = Inches(0.28)
    set_section_columns(body_section, 2)

    index = intro_index
    while index < len(lines):
        line = lines[index].strip()
        if not line or line == "---":
            index += 1
            continue

        heading = re.match(r"^(#{1,3})\s+(.*)$", line)
        if heading:
            title_text = heading.group(2)
            level = len(heading.group(1))
            if level == 1:
                add_manuscript_heading(document, title_text, 1)
            else:
                add_manuscript_heading(document, title_text, 2)
            index += 1
            continue

        if line.startswith("**表") and index + 1 < len(lines):
            lookahead = index + 1
            while lookahead < len(lines) and not lines[lookahead].strip():
                lookahead += 1
            if is_markdown_table(lines, lookahead):
                caption = line
                rows, after_table = read_markdown_table(lines, lookahead)
                footnote = ""
                if after_table < len(lines):
                    possible_note = lines[after_table].strip()
                    if possible_note and not possible_note.startswith(("#", "![", "**表")):
                        footnote = possible_note
                        after_table += 1
                table_section = document.add_section(WD_SECTION.CONTINUOUS)
                table_section.page_width = Inches(8.27)
                table_section.page_height = Inches(11.1)
                table_section.top_margin = Inches(0.62)
                table_section.bottom_margin = Inches(0.57)
                table_section.left_margin = Inches(0.62)
                table_section.right_margin = Inches(0.62)
                table_section.header_distance = Inches(0.28)
                table_section.footer_distance = Inches(0.28)
                set_section_columns(table_section, 1)

                caption_paragraph = document.add_paragraph()
                caption_paragraph.paragraph_format.keep_with_next = True
                caption_paragraph.paragraph_format.space_before = Pt(5)
                caption_paragraph.paragraph_format.space_after = Pt(3)
                add_markdown_runs(
                    caption_paragraph,
                    caption,
                    size=9,
                    bold_color=(133, 34, 49),
                )
                column_count = max(map(len, rows))
                table = document.add_table(rows=0, cols=column_count)
                for row_data in rows:
                    cells = table.add_row().cells
                    for cell_index, cell in enumerate(cells):
                        value = row_data[cell_index] if cell_index < len(row_data) else ""
                        add_markdown_runs(
                            cell.paragraphs[0],
                            value,
                            size=8.1,
                            bold_color=(133, 34, 49),
                        )
                        set_cell_margins(cell, top=55, bottom=55, start=75, end=75)
                format_table(table)
                if footnote:
                    note = document.add_paragraph()
                    note.paragraph_format.space_after = Pt(6)
                    add_markdown_runs(note, footnote, size=7.8)

                body_section = document.add_section(WD_SECTION.CONTINUOUS)
                body_section.page_width = Inches(8.27)
                body_section.page_height = Inches(11.1)
                body_section.top_margin = Inches(0.62)
                body_section.bottom_margin = Inches(0.57)
                body_section.left_margin = Inches(0.62)
                body_section.right_margin = Inches(0.62)
                body_section.header_distance = Inches(0.28)
                body_section.footer_distance = Inches(0.28)
                set_section_columns(body_section, 2)
                index = after_table
                continue

        image_match = re.fullmatch(r"!\[(.*?)\]\((.*?)\)", line)
        if image_match:
            image_path = (ROOT / image_match.group(2).replace("/", "\\")).resolve()
            if not image_path.exists():
                raise FileNotFoundError(f"找不到文章图表：{image_path}")
            caption = ""
            next_index = index + 1
            while next_index < len(lines) and not lines[next_index].strip():
                next_index += 1
            if next_index < len(lines) and lines[next_index].strip().startswith("*"):
                caption = lines[next_index].strip()
                next_index += 1

            figure_section = document.add_section(WD_SECTION.CONTINUOUS)
            figure_section.page_width = Inches(8.27)
            figure_section.page_height = Inches(11.1)
            figure_section.top_margin = Inches(0.62)
            figure_section.bottom_margin = Inches(0.57)
            figure_section.left_margin = Inches(0.62)
            figure_section.right_margin = Inches(0.62)
            figure_section.header_distance = Inches(0.28)
            figure_section.footer_distance = Inches(0.28)
            set_section_columns(figure_section, 1)

            image_paragraph = document.add_paragraph()
            image_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            image_paragraph.paragraph_format.keep_together = True
            image_paragraph.paragraph_format.space_before = Pt(5)
            image_paragraph.paragraph_format.space_after = Pt(1)
            image_paragraph.add_run().add_picture(
                str(image_path), width=Inches(6.6)
            )
            caption_paragraph = document.add_paragraph()
            caption_paragraph.paragraph_format.keep_together = True
            caption_paragraph.paragraph_format.space_before = Pt(1)
            caption_paragraph.paragraph_format.space_after = Pt(7)
            add_markdown_runs(
                caption_paragraph,
                caption,
                size=8.4,
                bold_color=(133, 34, 49),
            )

            body_section = document.add_section(WD_SECTION.CONTINUOUS)
            body_section.page_width = Inches(8.27)
            body_section.page_height = Inches(11.1)
            body_section.top_margin = Inches(0.62)
            body_section.bottom_margin = Inches(0.57)
            body_section.left_margin = Inches(0.62)
            body_section.right_margin = Inches(0.62)
            body_section.header_distance = Inches(0.28)
            body_section.footer_distance = Inches(0.28)
            set_section_columns(body_section, 2)
            index = next_index
            continue

        paragraph = document.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        paragraph.paragraph_format.keep_together = False
        paragraph.paragraph_format.widow_control = True
        paragraph.paragraph_format.space_after = Pt(3)
        paragraph.paragraph_format.line_spacing = 1.1
        if line.startswith("*") and line.endswith("*") and not line.startswith("**"):
            paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
            add_markdown_runs(paragraph, line, size=8.2)
        else:
            add_markdown_runs(paragraph, line, size=9.0)
        index += 1

    for section in document.sections:
        header = section.header.paragraphs[0]
        header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        header.paragraph_format.space_after = Pt(1)
        set_run_font(
            header.add_run("Articles  |  多中心心脏病数据分析"),
            size=7.2,
            color=(110, 110, 110),
            latin_font="Arial",
            east_asia_font="SimHei",
        )
        add_paragraph_rule(header, "bottom", "B7B7B7", "3")
        footer = section.footer.paragraphs[0]
        footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
        footer.paragraph_format.space_before = Pt(1)
        set_run_font(footer.add_run("·  "), size=8, color=(133, 34, 49))
        add_page_number(footer)
        set_run_font(footer.add_run("  ·"), size=8, color=(133, 34, 49))

    document.core_properties.title = "多中心心脏病数据中疾病证据与最大运动心率的关联"
    document.core_properties.subject = "V3 多中心数据的横断面统计分析"
    try:
        document.save(WORD)
        output_path = WORD
    except PermissionError:
        document.save(WORD_ALTERNATE)
        output_path = WORD_ALTERNATE
        print(f"原 Word 文件正被其他程序占用，已另存为：{WORD_ALTERNATE}")
    print(f"Word 文件已生成：{output_path}")


def main():
    configure_fonts()
    rows = read_data()
    analysis_rows = complete_rows(rows, ["thalach", "num"])
    control = outcome_values(analysis_rows, 0)
    case = outcome_values(analysis_rows, 1)
    result = welch_difference(case, control)
    rank_result = mann_whitney_difference(case, control)
    adjusted = adjusted_difference(rows)
    missing_outcome = sum(row["thalach"] == "" for row in rows)

    print(
        f"原始 N={len(rows)}；thalach 缺失={missing_outcome}；"
        f"主要分析 n={len(analysis_rows)}；"
        f"疾病组 n={len(case)}；无疾病组 n={len(control)}"
    )
    print(
        f"Welch 均值差={result['estimate']:.4f}，"
        f"95% CI [{result['low']:.4f}, {result['high']:.4f}]，"
        f"p={result['p']:.6g}"
    )
    print(
        f"Mann–Whitney U={rank_result['u_case']:.0f}；"
        f"概率优势 θ={rank_result['theta']:.4f}，"
        f"bootstrap 95% CI [{rank_result['theta_low']:.4f}, "
        f"{rank_result['theta_high']:.4f}]；"
        f"秩二列相关={rank_result['rank_biserial']:.4f}，"
        f"双侧 p={rank_result['p']:.6g}"
    )
    print(
        f"调整后均值差={adjusted['estimate']:.4f}，"
        f"HC3 95% CI [{adjusted['low']:.4f}, {adjusted['high']:.4f}]，"
        f"p={adjusted['p']:.6g}"
    )

    FIGURES.mkdir(exist_ok=True)
    figure_flow(rows)
    figure_distribution(analysis_rows)
    figure_site_composition(analysis_rows)
    figure_forest(rows)
    figure_test_comparison(analysis_rows, result, rank_result)
    markdown_to_word()


if __name__ == "__main__":
    main()
