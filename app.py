import io
import math
import html
from datetime import datetime
from typing import Optional

import matplotlib.pyplot as plt

import numpy as np
import pandas as pd
import plotly.express as px
import streamlit as st
from scipy.stats import beta, binomtest, hypergeom
from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT, TA_CENTER
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image,
    PageBreak, KeepTogether,
)

st.set_page_config(
    page_title="TOE Audit Sampling Analytics",
    page_icon="📊",
    layout="wide",
)

# -----------------------------
# TOE classification and helpers
# -----------------------------
def normalize_code(value) -> str:
    if pd.isna(value):
        return ""
    return str(value).strip().upper().replace(" ", "")


def classify_code(code: str) -> str:
    """TOE coding: p=Pass, any E=Exception, any R=Enhancement, N/A=Not applicable."""
    if code == "" or code in {"NAN", "NONE"}:
        return "Missing"
    if code in {"N/A", "NA", "NOTAPPLICABLE"}:
        return "Not applicable"
    # Exception takes priority if a cell happens to contain both markers.
    if "E" in code:
        return "Exception"
    if "R" in code:
        return "Enhancement opportunity"
    if code in {"P", "PASS"}:
        return "Pass"
    return "Unrecognized"


def clopper_pearson_interval(x: int, n: int, confidence: float):
    tail = 1 - confidence
    lower = 0.0 if x == 0 else beta.ppf(tail / 2, x, n - x + 1)
    upper = 1.0 if x == n else beta.ppf(1 - tail / 2, x + 1, n - x)
    return float(lower), float(upper)


def finite_population_upper_bound(x: int, n: int, population: int, confidence: float):
    """Exact one-sided upper bound for total population deviation proportion under SRSWOR."""
    low, high = 0, population
    while low < high:
        mid = (low + high + 1) // 2
        p_value = hypergeom.cdf(x, population, mid, n)
        if p_value >= 1 - confidence:
            low = mid
        else:
            high = mid - 1
    return low / population


def hypergeom_two_sided_pvalue(x: int, n: int, population: int, deviations: int):
    support_low = max(0, n - (population - deviations))
    support_high = min(n, deviations)
    observed_probability = hypergeom.pmf(x, population, deviations, n)
    support = np.arange(support_low, support_high + 1)
    probabilities = hypergeom.pmf(support, population, deviations, n)
    return float(min(1.0, probabilities[probabilities <= observed_probability + 1e-12].sum()))


def read_excel_sheets(uploaded_file):
    data = uploaded_file.getvalue()
    excel = pd.ExcelFile(io.BytesIO(data))
    required = {"Testing Results", "Testing Attributes"}
    missing = required - set(excel.sheet_names)
    if missing:
        raise ValueError(f"Workbook is missing required worksheet(s): {', '.join(sorted(missing))}")
    results = pd.read_excel(io.BytesIO(data), sheet_name="Testing Results")
    attributes = pd.read_excel(io.BytesIO(data), sheet_name="Testing Attributes")
    return results, attributes


def build_analysis(results_raw: pd.DataFrame, attributes_raw: pd.DataFrame, sample_id_col: str,
                   method_col: Optional[str], default_method: str):
    if sample_id_col not in results_raw.columns:
        raise ValueError(f"Sample identifier column '{sample_id_col}' was not found.")
    if not {"Letter", "Details"}.issubset(attributes_raw.columns):
        raise ValueError("Testing Attributes must contain columns named 'Letter' and 'Details'.")

    attribute_map = (
        attributes_raw[["Letter", "Details"]]
        .dropna(subset=["Letter"])
        .copy()
    )
    attribute_map["Letter"] = attribute_map["Letter"].astype(str).str.strip()
    attribute_map["Details"] = attribute_map["Details"].fillna("").astype(str)
    attribute_map = attribute_map[attribute_map["Letter"] != ""]

    if attribute_map.empty:
        raise ValueError("No control attributes were found in Testing Attributes.")

    attribute_letters = attribute_map["Letter"].tolist()
    missing_columns = [letter for letter in attribute_letters if letter not in results_raw.columns]
    if missing_columns:
        raise ValueError("Attribute columns missing from Testing Results: " + ", ".join(missing_columns))

    data = results_raw.copy()
    data[sample_id_col] = data[sample_id_col].astype(str).str.strip()

    if method_col and method_col in data.columns:
        data["_method"] = data[method_col].astype(str).str.strip().str.lower()
    else:
        data["_method"] = default_method.lower()

    allowed = {"random", "systematic", "judgmental"}
    invalid_methods = sorted(set(data["_method"].dropna()) - allowed)
    if invalid_methods:
        raise ValueError(
            "Unknown selection method(s): " + ", ".join(invalid_methods) +
            ". Use Random, Systematic, or Judgmental."
        )

    for letter in attribute_letters:
        data[letter] = data[letter].map(normalize_code)
        data[letter + "_Outcome"] = data[letter].map(classify_code)

    summary_rows = []
    for _, attr in attribute_map.iterrows():
        letter, detail = attr["Letter"], attr["Details"]
        outcome = data[letter + "_Outcome"]
        passed = int((outcome == "Pass").sum())
        exceptions = int((outcome == "Exception").sum())
        enhancement = int((outcome == "Enhancement opportunity").sum())
        not_applicable = int((outcome == "Not applicable").sum())
        missing = int((outcome == "Missing").sum())
        unrecognized = int((outcome == "Unrecognized").sum())
        applicable_n = passed + exceptions + enhancement
        summary_rows.append({
            "Attribute": letter,
            "Attribute details": detail,
            "Pass": passed,
            "Exceptions": exceptions,
            "Enhancement opportunities": enhancement,
            "N/A": not_applicable,
            "Applicable tested": applicable_n,
            "Missing": missing,
            "Unrecognized": unrecognized,
            "Exception rate": exceptions / applicable_n if applicable_n else np.nan,
            "Compliance rate": passed / applicable_n if applicable_n else np.nan,
        })

    summary = pd.DataFrame(summary_rows)

    code_rows = []
    for letter in attribute_letters:
        for code, count in data[letter].value_counts().items():
            if "E" in str(code) or "R" in str(code):
                code_rows.append({"Attribute": letter, "Code": code, "Count": int(count)})
    exception_codes = pd.DataFrame(code_rows, columns=["Attribute", "Code", "Count"])
    return data, attribute_map, summary, exception_codes


def run_inference(data, attribute_map, applicable_populations, confidence, tdr, expected, design):
    methods = set(data["_method"].dropna())
    probability_methods = methods.intersection({"random", "systematic"})
    if not probability_methods:
        return pd.DataFrame(), "No probability-selected samples were identified. Inferential analysis is unavailable."

    if len(probability_methods) > 1:
        return pd.DataFrame(), (
            "Both Random and Systematic samples are present. This version does not pool different probability "
            "designs automatically. Please analyze a single design at a time or develop a design-specific estimator."
        )

    probability_data = data[data["_method"].isin(probability_methods)].copy()
    method = next(iter(probability_methods))
    if method == "systematic":
        method_note = (
            "Systematic sampling is treated using the selected probability model only if the selection used a "
            "random start and there is no material periodicity in the population."
        )
    else:
        method_note = "Random-sample inference assumes simple random selection without replacement for finite SRS."

    rows = []
    alpha = 1 - confidence
    for _, attr in attribute_map.iterrows():
        letter = attr["Letter"]
        outcomes = probability_data[letter + "_Outcome"]
        # N/A is excluded from the applicable denominator; R is included as non-exception.
        valid = outcomes.isin(["Pass", "Exception", "Enhancement opportunity"])
        n = int(valid.sum())
        x = int((outcomes[valid] == "Exception").sum())
        na_count = int((outcomes == "Not applicable").sum())
        if n == 0:
            continue

        observed = x / n
        ci_low, ci_high = clopper_pearson_interval(x, n, confidence)

        if design == "finite_srs":
            attribute_population = int(applicable_populations[letter])
            if n > attribute_population:
                raise ValueError(
                    f"Attribute {letter}: applicable probability sample size ({n}) exceeds "
                    f"the applicable population ({attribute_population})."
                )
            acceptable_deviations = math.floor(tdr * attribute_population + 1e-12)
            p_tdr = float(hypergeom.sf(x - 1, attribute_population, acceptable_deviations, n)) if x > 0 else 1.0
            expected_deviations = math.floor(expected * attribute_population + 1e-12)
            p_expected = hypergeom_two_sided_pvalue(x, n, attribute_population, expected_deviations)
            upper = finite_population_upper_bound(x, n, attribute_population, confidence)
            model = "Hypergeometric"
        else:
            p_tdr = float(binomtest(x, n, tdr, alternative="greater").pvalue)
            p_expected = float(binomtest(x, n, expected, alternative="two-sided").pvalue)
            upper = float(beta.ppf(confidence, x + 1, n - x)) if x < n else 1.0
            model = "Exact binomial"

        rows.append({
            "Attribute": letter,
            "Attribute details": attr["Details"],
            "Applicable population": int(applicable_populations[letter]) if design == "finite_srs" else np.nan,
            "Probability sample n": n,
            "N/A in probability sample": na_count,
            "Exceptions x": x,
            "Observed exception rate": observed,
            "Binomial CI lower": ci_low,
            "Binomial CI upper": ci_high,
            "Upper deviation bound": upper,
            "P-value vs TDR": p_tdr,
            "P-value vs expected": p_expected,
            "Model": model,
        })

    inference = pd.DataFrame(rows)
    if inference.empty:
        return inference, "No applicable probability-sample results were available for inferential analysis."

    inference["Adjusted p-value vs TDR"] = np.minimum(
        inference["P-value vs TDR"] * len(inference), 1.0
    )
    inference["TDR test conclusion"] = np.where(
        inference["Adjusted p-value vs TDR"] < alpha,
        "Evidence deviation rate exceeds TDR",
        "Insufficient evidence that rate exceeds TDR",
    )
    inference["Expected-rate conclusion"] = np.where(
        inference["P-value vs expected"] < alpha,
        "Statistically different from expected",
        "No significant difference detected",
    )
    inference["Upper-bound assessment"] = np.where(
        inference["Upper deviation bound"] <= tdr,
        "Upper bound within TDR",
        "Cannot demonstrate rate is within TDR",
    )
    return inference, method_note


# -----------------------------
# PDF report generation
# -----------------------------
def create_pdf_report(report_title, population, confidence, tdr, expected, design_label,
                      results_raw, summary, exception_codes, inference, inference_note,
                      selection_method_label):
    """Create a polished, print-ready PDF report from the current analysis."""
    buffer = io.BytesIO()
    page_size = landscape(A4)
    doc = SimpleDocTemplate(
        buffer, pagesize=page_size,
        rightMargin=16 * mm, leftMargin=16 * mm,
        topMargin=20 * mm, bottomMargin=17 * mm,
        title=f"TOE Sampling Analytics - {report_title}",
        author="TOE Audit Sampling Analytics",
    )

    navy = colors.HexColor("#17324D")
    teal = colors.HexColor("#168C8C")
    pale = colors.HexColor("#EAF2F6")
    light = colors.HexColor("#F4F7F9")
    muted = colors.HexColor("#5B6B78")
    white = colors.white

    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(
        name="ReportTitle", parent=styles["Title"], fontName="Helvetica-Bold",
        fontSize=21, leading=25, textColor=navy, alignment=TA_LEFT, spaceAfter=4,
    ))
    styles.add(ParagraphStyle(
        name="SubTitleCustom", parent=styles["Normal"], fontSize=9,
        leading=13, textColor=muted, spaceAfter=10,
    ))
    styles.add(ParagraphStyle(
        name="SectionCustom", parent=styles["Heading2"], fontName="Helvetica-Bold",
        fontSize=12, leading=15, textColor=navy, spaceBefore=9, spaceAfter=6,
    ))
    styles.add(ParagraphStyle(
        name="BodyCustom", parent=styles["BodyText"], fontSize=8.5,
        leading=12, textColor=colors.HexColor("#263746"), spaceAfter=4,
    ))
    styles.add(ParagraphStyle(
        name="SmallCustom", parent=styles["BodyText"], fontSize=7,
        leading=9, textColor=muted,
    ))
    styles.add(ParagraphStyle(
        name="TableCustom", parent=styles["BodyText"], fontSize=7,
        leading=8.5, textColor=colors.HexColor("#263746"),
    ))
    styles.add(ParagraphStyle(
        name="TableHeaderCustom", parent=styles["BodyText"], fontName="Helvetica-Bold",
        fontSize=7, leading=8, textColor=white,
    ))

    def para(value, style="TableCustom"):
        if pd.isna(value):
            value = "—"
        return Paragraph(html.escape(str(value)).replace("\n", "<br/>"), styles[style])

    def pct(value):
        return "—" if pd.isna(value) else f"{value:.1%}"

    def pval(value):
        return "—" if pd.isna(value) else f"{value:.4f}"

    total_exceptions = int(summary["Exceptions"].sum())
    total_applicable = int(summary["Applicable tested"].sum())
    total_na = int(summary["N/A"].sum())
    total_enhancement = int(summary["Enhancement opportunities"].sum())
    overall_rate = total_exceptions / total_applicable if total_applicable else float("nan")
    overall_compliance = int(summary["Pass"].sum()) / total_applicable if total_applicable else float("nan")

    story = []
    story.append(Paragraph("TEST OF OPERATING EFFECTIVENESS", styles["ReportTitle"]))
    story.append(Paragraph(
        f"<b>{html.escape(str(report_title))}</b> &nbsp; | &nbsp; Sampling analytics report &nbsp; | &nbsp; "
        f"Generated {datetime.now().strftime('%d %B %Y')}", styles["SubTitleCustom"]
    ))

    metric_data = [[
        para("POPULATION", "SmallCustom"), para("SAMPLES TESTED", "SmallCustom"),
        para("EXCEPTIONS", "SmallCustom"), para("EXCEPTION RATE", "SmallCustom"),
        para("COMPLIANCE RATE", "SmallCustom"), para("ENHANCEMENTS", "SmallCustom"),
        para("NOT APPLICABLE", "SmallCustom"),
    ], [
        para(f"{population:,}", "ReportTitle"), para(f"{len(results_raw):,}", "ReportTitle"),
        para(f"{total_exceptions:,}", "ReportTitle"), para(pct(overall_rate), "ReportTitle"),
        para(pct(overall_compliance), "ReportTitle"), para(f"{total_enhancement:,}", "ReportTitle"),
        para(f"{total_na:,}", "ReportTitle"),
    ]]
    metrics = Table(metric_data, colWidths=[(page_size[0]-32*mm)/7]*7, rowHeights=[8*mm, 17*mm])
    metrics.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,-1), light),
        ("BOX", (0,0), (-1,-1), 0.5, colors.HexColor("#D7E1E8")),
        ("INNERGRID", (0,0), (-1,-1), 0.4, colors.HexColor("#D7E1E8")),
        ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
        ("LEFTPADDING", (0,0), (-1,-1), 7), ("RIGHTPADDING", (0,0), (-1,-1), 5),
        ("TOPPADDING", (0,0), (-1,-1), 4), ("BOTTOMPADDING", (0,0), (-1,-1), 4),
    ]))
    story.extend([metrics, Spacer(1, 5*mm)])

    story.append(Paragraph("Executive snapshot", styles["SectionCustom"]))
    snapshot = (
        f"The analysis covers <b>{len(results_raw):,} tested samples</b> against a stated population of "
        f"<b>{population:,}</b> across <b>{len(summary)}</b> control attributes. Across all attribute-level "
        f"testing outcomes, {total_exceptions:,} exception(s) were recorded, representing an aggregate "
        f"exception rate of {pct(overall_rate)} on applicable tested outcomes. This aggregate is descriptive "
        f"and should not be interpreted as a population-wide rate where attributes overlap or have different applicability."
    )
    story.append(Paragraph(snapshot, styles["BodyCustom"]))

    story.append(Paragraph("Engagement and sampling parameters", styles["SectionCustom"]))
    params = [
        [para("Total population", "TableHeaderCustom"), para("Confidence level", "TableHeaderCustom"),
         para("Tolerable deviation rate", "TableHeaderCustom"), para("Expected deviation rate", "TableHeaderCustom"),
         para("Statistical model", "TableHeaderCustom"), para("Selection method", "TableHeaderCustom")],
        [para(f"{population:,}"), para(f"{confidence:.0%}"), para(f"{tdr:.1%}"),
         para(f"{expected:.1%}"), para(design_label), para(selection_method_label)],
    ]
    pt = Table(params, colWidths=[34*mm, 30*mm, 36*mm, 36*mm, 62*mm, 54*mm])
    pt.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,0), navy), ("BACKGROUND", (0,1), (-1,1), pale),
        ("GRID", (0,0), (-1,-1), 0.4, colors.HexColor("#D7E1E8")),
        ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
        ("LEFTPADDING", (0,0), (-1,-1), 6), ("RIGHTPADDING", (0,0), (-1,-1), 6),
        ("TOPPADDING", (0,0), (-1,-1), 6), ("BOTTOMPADDING", (0,0), (-1,-1), 6),
    ]))
    story.append(pt)

    # Attribute-level results table.
    story.append(Paragraph("Attribute-level testing results", styles["SectionCustom"]))
    headers = ["Attribute", "Control attribute / details", "Pass", "Exceptions", "Enhancement", "N/A", "Applicable tested", "Exception rate", "Compliance"]
    rows = [[para(h, "TableHeaderCustom") for h in headers]]
    for _, r in summary.iterrows():
        rows.append([
            para(r["Attribute"]), para(r["Attribute details"]), para(f"{int(r['Pass']):,}"),
            para(f"{int(r['Exceptions']):,}"), para(f"{int(r['Enhancement opportunities']):,}"),
            para(f"{int(r['N/A']):,}"), para(f"{int(r['Applicable tested']):,}"),
            para(pct(r["Exception rate"])), para(pct(r["Compliance rate"])),
        ])
    widths = [18*mm, 75*mm, 16*mm, 20*mm, 23*mm, 14*mm, 25*mm, 23*mm, 22*mm]
    at = Table(rows, colWidths=widths, repeatRows=1, hAlign="LEFT")
    at.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,0), navy),
        ("ROWBACKGROUNDS", (0,1), (-1,-1), [white, light]),
        ("GRID", (0,0), (-1,-1), 0.35, colors.HexColor("#D7E1E8")),
        ("VALIGN", (0,0), (-1,-1), "TOP"),
        ("ALIGN", (2,1), (-1,-1), "CENTER"),
        ("LEFTPADDING", (0,0), (-1,-1), 5), ("RIGHTPADDING", (0,0), (-1,-1), 5),
        ("TOPPADDING", (0,0), (-1,-1), 5), ("BOTTOMPADDING", (0,0), (-1,-1), 5),
    ]))
    story.append(at)

    # Visual summary chart.
    chart_summary = summary.copy()
    chart_summary["Exception rate"] = pd.to_numeric(chart_summary["Exception rate"], errors="coerce")
    fig, axes = plt.subplots(1, 2, figsize=(10.5, 1.8), dpi=160)
    fig.patch.set_facecolor("white")
    axes[0].bar(chart_summary["Attribute"].astype(str), chart_summary["Exceptions"], color="#168C8C")
    axes[0].set_title("Exceptions by attribute", fontsize=10, color="#17324D", pad=10)
    axes[0].set_ylabel("Exception count", fontsize=8)
    axes[0].tick_params(axis="both", labelsize=8)
    axes[0].grid(axis="y", alpha=0.2)
    rate_values = chart_summary["Exception rate"].fillna(0) * 100
    axes[1].bar(chart_summary["Attribute"].astype(str), rate_values, color="#4B7A9B")
    axes[1].set_title("Exception rate by attribute", fontsize=10, color="#17324D", pad=10)
    axes[1].set_ylabel("Exception rate (%)", fontsize=8)
    axes[1].tick_params(axis="both", labelsize=8)
    axes[1].grid(axis="y", alpha=0.2)
    fig.tight_layout()
    chart_buffer = io.BytesIO()
    fig.savefig(chart_buffer, format="png", bbox_inches="tight", facecolor="white")
    plt.close(fig)
    chart_buffer.seek(0)
    story.append(KeepTogether([Paragraph("Visual overview", styles["SectionCustom"]), Image(chart_buffer, width=170*mm, height=25*mm)]))

    if not exception_codes.empty:
        story.append(Paragraph("Exception and enhancement code breakdown", styles["SectionCustom"]))
        code_rows = [[para("Attribute", "TableHeaderCustom"), para("Code", "TableHeaderCustom"), para("Count", "TableHeaderCustom")]]
        for _, r in exception_codes.iterrows():
            code_rows.append([para(r["Attribute"]), para(r["Code"]), para(f"{int(r['Count']):,}")])
        ct = Table(code_rows, colWidths=[30*mm, 40*mm, 30*mm], repeatRows=1)
        ct.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,0), navy), ("ROWBACKGROUNDS", (0,1), (-1,-1), [white, light]),
            ("GRID", (0,0), (-1,-1), 0.35, colors.HexColor("#D7E1E8")),
            ("ALIGN", (2,1), (2,-1), "CENTER"),
            ("LEFTPADDING", (0,0), (-1,-1), 6), ("RIGHTPADDING", (0,0), (-1,-1), 6),
            ("TOPPADDING", (0,0), (-1,-1), 5), ("BOTTOMPADDING", (0,0), (-1,-1), 5),
        ]))
        story.append(ct)

    story.append(Paragraph("Statistical analysis", styles["SectionCustom"]))
    story.append(Paragraph(html.escape(inference_note), styles["BodyCustom"]))
    if not inference.empty:
        inf_headers = ["Attribute", "n", "x", "Observed rate", "Confidence interval", "Upper deviation bound", "Adjusted p-value vs TDR", "P-value vs expected", "Upper-bound assessment"]
        inf_rows = [[para(h, "TableHeaderCustom") for h in inf_headers]]
        for _, r in inference.iterrows():
            ci = f"{pct(r['Binomial CI lower'])} – {pct(r['Binomial CI upper'])}"
            inf_rows.append([
                para(r["Attribute"]), para(int(r["Probability sample n"])), para(int(r["Exceptions x"])),
                para(pct(r["Observed exception rate"])), para(ci), para(pct(r["Upper deviation bound"])),
                para(pval(r["Adjusted p-value vs TDR"])), para(pval(r["P-value vs expected"])),
                para(r["Upper-bound assessment"]),
            ])
        inf_widths = [17*mm, 12*mm, 12*mm, 24*mm, 31*mm, 31*mm, 32*mm, 30*mm, 61*mm]
        it = Table(inf_rows, colWidths=inf_widths, repeatRows=1)
        it.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,0), navy), ("ROWBACKGROUNDS", (0,1), (-1,-1), [white, light]),
            ("GRID", (0,0), (-1,-1), 0.35, colors.HexColor("#D7E1E8")),
            ("VALIGN", (0,0), (-1,-1), "TOP"),
            ("LEFTPADDING", (0,0), (-1,-1), 4), ("RIGHTPADDING", (0,0), (-1,-1), 4),
            ("TOPPADDING", (0,0), (-1,-1), 5), ("BOTTOMPADDING", (0,0), (-1,-1), 5),
        ]))
        story.append(it)
        story.append(Spacer(1, 3*mm))
        story.append(Paragraph(
            "Interpretation note: A non-significant test does not prove that a control is effective. "
            "Consider the upper deviation bound, exception severity, root cause, population completeness, "
            "sample representativeness, and compensating controls before reaching an audit conclusion.",
            styles["BodyCustom"]
        ))
    else:
        story.append(Paragraph("No inferential results are available for the current sample selection.", styles["BodyCustom"]))

    story.append(Paragraph("Definitions and methodology", styles["SectionCustom"]))
    methodology = [
        "Pass: a cell coded p. Exception: any cell containing E. Enhancement opportunity: any cell containing R.",
        "N/A is counted separately and excluded from the applicable tested denominator. Exception rate = Exceptions / (Pass + Exceptions + Enhancement opportunities).",
        "Random-sample inference assumes probability selection. Finite-population SRS uses a hypergeometric model; the large-population option uses exact binomial procedures.",
        "Systematic sampling requires a random start and no material periodicity. Judgmental samples are descriptive only and excluded from population-level inference.",
        "This version does not automatically pool Random and Systematic samples and does not support complex stratified, cluster, PPS, or unequal-probability designs.",
        "The Clopper–Pearson interval shown is binomial. For finite-population SRS, the separately reported hypergeometric upper deviation bound is used for the TDR assessment.",
        "Statistical outputs support, but do not replace, professional audit judgment. Validate population definitions, attribute applicability, and sample selection before relying on results.",
    ]
    for item in methodology:
        story.append(Paragraph(f"• {html.escape(item)}", styles["SmallCustom"]))

    def add_page(canvas, document):
        canvas.saveState()
        w, h = page_size
        canvas.setStrokeColor(colors.HexColor("#D7E1E8"))
        canvas.setLineWidth(0.5)
        canvas.line(16*mm, 13*mm, w-16*mm, 13*mm)
        canvas.setFont("Helvetica", 7)
        canvas.setFillColor(muted)
        canvas.drawString(16*mm, 8*mm, "TOE Audit Sampling Analytics | For audit working-paper support")
        canvas.drawRightString(w-16*mm, 8*mm, f"Page {document.page}")
        canvas.restoreState()

    doc.build(story, onFirstPage=add_page, onLaterPages=add_page)
    buffer.seek(0)
    return buffer.getvalue()


# -----------------------------
# User interface
# -----------------------------
st.title("📊 TOE Audit Sampling Analytics")
st.caption("Test of Operating Effectiveness • Attribute Sampling • Exception Analysis")

with st.sidebar:
    st.header("Engagement parameters")
    report_title = st.text_input("Engagement / process name", value="TOE Testing Results")
    population = st.number_input("Total population", min_value=1, value=1000, step=1)
    confidence = st.selectbox("Confidence level", [0.90, 0.95, 0.99], index=1)
    tdr_pct = st.number_input("Tolerable deviation rate (%)", min_value=0.1, max_value=99.9, value=5.0, step=0.5)
    expected_pct = st.number_input("Expected deviation rate (%)", min_value=0.0, max_value=99.0, value=2.0, step=0.5)
    design_label = st.selectbox(
        "Statistical model",
        ["Finite population – hypergeometric", "Large population – exact binomial"],
    )
    design = "finite_srs" if design_label.startswith("Finite") else "binomial"

st.markdown(
    "**TOE coding:** `p` = Pass • any cell containing `E` = Exception • "
    "any cell containing `R` = Enhancement opportunity • `N/A` = Not applicable"
)

uploaded = st.file_uploader(
    "Upload your completed TOE Excel workbook",
    type=["xlsx"],
    help="The workbook must contain 'Testing Results' and 'Testing Attributes' worksheets.",
)

if uploaded is None:
    st.info("Upload your TOE workbook to begin. Your workbook is processed in this app session; it is not saved as part of the GitHub repository.")
    st.stop()

try:
    results_raw, attributes_raw = read_excel_sheets(uploaded)
except Exception as exc:
    st.error(str(exc))
    st.stop()

if "Sample #" not in results_raw.columns:
    st.error("The 'Testing Results' worksheet must contain a 'Sample #' column.")
    st.stop()

st.subheader("1. Confirm uploaded workbook")
c1, c2 = st.columns(2)
with c1:
    st.metric("Rows in Testing Results", len(results_raw))
with c2:
    st.metric("Attributes identified", len(attributes_raw.dropna(subset=["Letter"])))

with st.expander("Preview Testing Results", expanded=False):
    st.dataframe(results_raw, use_container_width=True)
with st.expander("Preview Testing Attributes", expanded=False):
    st.dataframe(attributes_raw, use_container_width=True)

st.subheader("2. Sampling details")
sample_count = st.number_input(
    "Number of samples tested (rows in workbook)",
    min_value=1,
    max_value=max(1, len(results_raw)),
    value=max(1, len(results_raw)),
    step=1,
)
if int(sample_count) != len(results_raw):
    st.warning(
        f"You entered {sample_count} samples, but the worksheet contains {len(results_raw)} rows. "
        "The analysis will use the worksheet rows. Please reconcile this before proceeding."
    )
if len(results_raw) > population:
    st.error("The number of rows in the testing worksheet exceeds the stated population.")
    st.stop()

if "SelectionMethod" in results_raw.columns:
    method_col = "SelectionMethod"
    st.caption("Selection method is read from the SelectionMethod column in your workbook.")
    st.dataframe(results_raw[["Sample #", "SelectionMethod"]], use_container_width=True)
else:
    method_col = None
    default_method = st.selectbox(
        "Selection method (if the workbook has no SelectionMethod column)",
        ["Random", "Systematic", "Judgmental"],
        index=0,
    )
    st.caption(
        "For mixed selection methods, add a `SelectionMethod` column to Testing Results and identify each sample. "
        "Judgmental samples are excluded from inferential analysis."
    )

if method_col is not None:
    default_method = "Random"

try:
    data, attribute_map, summary, exception_codes = build_analysis(
        results_raw, attributes_raw, "Sample #", method_col, default_method
    )
except Exception as exc:
    st.error(f"Could not process the TOE workbook: {exc}")
    st.stop()

# For finite populations, the inferential population for an attribute should include only units
# to which that attribute applies. Where N/A exists, let the auditor specify that eligible population.
st.subheader("3. Applicable population by attribute")
st.caption(
    "If an attribute can be N/A, its eligible population may be smaller than the overall population. "
    "Enter the number of population items to which each attribute actually applies. "
    "The default is the overall population; change it where the audit population definition requires it."
)
population_table = attribute_map[["Letter", "Details"]].copy()
population_table["Applicable population"] = int(population)
edited_population_table = st.data_editor(
    population_table,
    use_container_width=True,
    hide_index=True,
    disabled=["Letter", "Details"],
    column_config={
        "Applicable population": st.column_config.NumberColumn(
            "Applicable population",
            min_value=1,
            max_value=int(population),
            step=1,
            help="Eligible population count for this attribute. This can be lower than total population when some items are structurally not applicable."
        )
    },
    key="applicable_population_editor",
)
applicable_populations = {
    row["Letter"]: int(row["Applicable population"])
    for _, row in edited_population_table.iterrows()
}

# Descriptive dashboard
st.subheader("4. Overall testing results")
total_exceptions = int(summary["Exceptions"].sum())
total_applicable = int(summary["Applicable tested"].sum())
total_na = int(summary["N/A"].sum())
total_enhancement = int(summary["Enhancement opportunities"].sum())

m1, m2, m3, m4 = st.columns(4)
m1.metric("Samples in workbook", len(results_raw))
m2.metric("Exceptions across attributes", total_exceptions)
m3.metric("Enhancement opportunities", total_enhancement)
m4.metric("N/A outcomes", total_na)

st.subheader("5. Attribute-level results")
display_cols = [
    "Attribute", "Attribute details", "Pass", "Exceptions",
    "Enhancement opportunities", "N/A", "Applicable tested",
    "Exception rate", "Compliance rate",
]
st.dataframe(
    summary[display_cols].style.format(
        {"Exception rate": "{:.1%}", "Compliance rate": "{:.1%}"}
    ),
    use_container_width=True,
    hide_index=True,
)

left, right = st.columns(2)
with left:
    fig_count = px.bar(
        summary, x="Attribute", y="Exceptions", text="Exceptions",
        hover_data=["Attribute details"], title="Exception count by attribute",
    )
    st.plotly_chart(fig_count, use_container_width=True)
with right:
    fig_rate = px.bar(
        summary, x="Attribute", y="Exception rate",
        text=summary["Exception rate"].map(lambda v: f"{v:.1%}" if pd.notna(v) else "N/A"),
        hover_data=["Attribute details"], title="Normalized exception rate by attribute",
    )
    fig_rate.update_yaxes(tickformat=".0%")
    st.plotly_chart(fig_rate, use_container_width=True)

fig_compliance = px.bar(
    summary, x="Attribute", y="Compliance rate",
    text=summary["Compliance rate"].map(lambda v: f"{v:.1%}" if pd.notna(v) else "N/A"),
    hover_data=["Attribute details"], title="Compliance rate by attribute",
)
fig_compliance.update_yaxes(tickformat=".0%")
st.plotly_chart(fig_compliance, use_container_width=True)

st.subheader("6. Exception and enhancement breakdown")
if exception_codes.empty:
    st.info("No E-coded exceptions or R-coded enhancement opportunities were identified.")
else:
    st.dataframe(exception_codes, use_container_width=True, hide_index=True)
    code_chart = px.bar(
        exception_codes, x="Attribute", y="Count", color="Code",
        barmode="group", title="E-code and R-code breakdown by attribute",
    )
    st.plotly_chart(code_chart, use_container_width=True)

st.subheader("7. Inferential statistical analysis")
st.caption(
    "Only probability-selected samples are eligible for population inference. "
    "N/A outcomes are excluded from the applicable sample size. R-coded outcomes are included as non-exceptions."
)
inference, inference_note = run_inference(
    data,
    attribute_map,
    applicable_populations,
    float(confidence),
    float(tdr_pct) / 100,
    float(expected_pct) / 100,
    design,
)
st.info(inference_note)

if not inference.empty:
    st.dataframe(
        inference.style.format({
            "Observed exception rate": "{:.1%}",
            "Binomial CI lower": "{:.1%}",
            "Binomial CI upper": "{:.1%}",
            "Upper deviation bound": "{:.1%}",
            "P-value vs TDR": "{:.4f}",
            "P-value vs expected": "{:.4f}",
            "Adjusted p-value vs TDR": "{:.4f}",
        }),
        use_container_width=True,
        hide_index=True,
    )
    st.warning(
        "A non-significant test does not prove that a control is effective. "
        "For a positive statistical conclusion, assess whether the appropriate upper deviation bound "
        "is at or below the TDR, and evaluate exception severity, root cause, population completeness, "
        "sample representativeness, and compensating controls."
    )

st.subheader("8. Export results")
st.caption("Download a presentation-ready PDF summary for review and the Excel workbook for detailed analysis.")
selection_method_label = (
    ", ".join(sorted({m.title() for m in data["_method"].dropna().unique()}))
    if "_method" in data.columns else default_method
)
pdf_bytes = create_pdf_report(
    report_title=report_title,
    population=int(population),
    confidence=float(confidence),
    tdr=float(tdr_pct) / 100,
    expected=float(expected_pct) / 100,
    design_label=design_label,
    results_raw=results_raw,
    summary=summary,
    exception_codes=exception_codes,
    inference=inference,
    inference_note=inference_note,
    selection_method_label=selection_method_label,
)
st.download_button(
    "Download PDF report",
    data=pdf_bytes,
    file_name="TOE_Audit_Sampling_Report.pdf",
    mime="application/pdf",
    type="primary",
)

excel_buffer = io.BytesIO()
with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
    summary.to_excel(writer, index=False, sheet_name="Descriptive Results")
    exception_codes.to_excel(writer, index=False, sheet_name="Code Breakdown")
    if not inference.empty:
        inference.to_excel(writer, index=False, sheet_name="Statistical Analysis")
    results_raw.to_excel(writer, index=False, sheet_name="Uploaded Testing Results")
    attributes_raw.to_excel(writer, index=False, sheet_name="Uploaded Attributes")

st.download_button(
    "Download complete analysis workbook",
    data=excel_buffer.getvalue(),
    file_name="TOE_Audit_Sampling_Analysis.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)

with st.expander("Methodology and limitations"):
    st.markdown(
        """
        - `p` is Pass; any cell containing `E` is an Exception; any cell containing `R` is an Enhancement Opportunity.
        - `N/A` is a valid outcome and is counted separately, but excluded from the applicable denominator.
        - Exception rate = E-coded outcomes / (Pass + Exception + Enhancement Opportunity).
        - Random sampling inference assumes a probability sample. Finite SRS uses a hypergeometric model; the large-population option uses exact binomial procedures.
        - Systematic sampling requires a random start and no problematic periodicity.
        - Judgmental samples are descriptive only and are excluded from population-level inference.
        - This version does not automatically pool Random and Systematic samples or support complex stratified, cluster, PPS, or unequal-probability designs.
        - The Clopper–Pearson interval shown is binomial. For finite-population SRS, use the separately reported hypergeometric upper deviation bound for the TDR assessment.
        - Statistical outputs support, but do not replace, audit judgment.
        """
    )
