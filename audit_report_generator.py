"""Guided Word audit report generator based on IAD templates."""
from __future__ import annotations
import io, zipfile, re
from copy import deepcopy
from datetime import date, datetime
from pathlib import Path
from typing import Any
import openpyxl
from lxml import etree
import pandas as pd
import streamlit as st
from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph

RANK_OPTIONS = ["High", "Medium", "Low", "Non-Reportable", "Shareable Practice", "Enhancement Opportunity"]

def _clean(value: Any) -> str:
    if value is None: return ""
    if isinstance(value, (datetime, date)): return value.strftime("%B %d, %Y")
    text = str(value).strip()
    if text.lower() in {"none", "nan"} or text.lower().startswith("<<edit"): return ""
    if text in {"0", "-"}: return "" if text == "0" else text
    if text.startswith("#") and any(x in text.upper() for x in ("REF!", "VALUE!", "N/A")): return ""
    return text

def _cell(ws, address): return _clean(ws[address].value)

def extract_issue_ranking_workbook(file_bytes: bytes) -> dict:
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True, keep_vba=False)
    required = {"A1 | Audit Details", "A2 | Audit Report Summaries", "A3 | Detailed Observation", "B1 | Issue Ranking"}
    missing = required - set(wb.sheetnames)
    if missing: raise ValueError("Missing worksheet(s): " + ", ".join(sorted(missing)))
    audit, summary_ws, ranking = wb["A1 | Audit Details"], wb["A2 | Audit Report Summaries"], wb["B1 | Issue Ranking"]
    detail_ws = wb["A3 | Detailed Observation"]
    metadata = {
        "engagement_name": _cell(audit, "F4"), "auditee": _cell(audit, "E5"),
        "scope": _cell(audit, "E6"), "report_date": _cell(audit, "E7"),
        "audit_ranking": _cell(ranking, "J11") or _cell(audit, "D3"),
        "report_rating_rationale": _cell(ranking, "J12"), "conclusion": _cell(audit, "D8"),
    }
    if "the 's" in metadata["conclusion"] or "the  process" in metadata["conclusion"]:
        metadata["conclusion"] = ""
    issues = []
    for r in range(19, ranking.max_row + 1):
        item = {
            "issue_id": _cell(ranking, f"B{r}"), "sharing_title": _cell(ranking, f"C{r}"),
            "title": _cell(ranking, f"D{r}"), "impact": _cell(ranking, f"E{r}"),
            "description": _cell(ranking, f"F{r}"), "probability": _cell(ranking, f"G{r}"),
            "probability_rationale": _cell(ranking, f"H{r}"), "calculated_ranking": _cell(ranking, f"I{r}"),
            "approved_ranking": _cell(ranking, f"J{r}"), "ranking_rationale": _cell(ranking, f"K{r}"),
            "department": _cell(ranking, f"L{r}"), "process": _cell(ranking, f"M{r}"), "source_row": r,
        }
        if any(item[k] for k in ("title", "description", "ranking_rationale", "sharing_title")):
            chosen = item["approved_ranking"] or item["calculated_ranking"]
            detail_row = r - 17
            item_description = _cell(detail_ws, f"D{detail_row}") or item["description"]
            issues.append({**item, "description": item_description,
                "ranking": chosen,
                "include": chosen not in {"", "Non-Reportable", "Shareable Practice"},
                "summary": "", "why_matters": _cell(detail_ws, f"E{detail_row}"),
                "criteria": _cell(detail_ws, f"F{detail_row}"), "recommendation": "",
                "management_action_plan": "", "action_owner": "", "target_date": "",
                "target_certification_date": "", "needs_ranking_confirmation": not bool(item["approved_ranking"])})
    summaries = {}
    for r in range(4, summary_ws.max_row + 1):
        title, summary = _cell(summary_ws, f"J{r}"), _cell(summary_ws, f"K{r}")
        if title and summary: summaries[title] = summary
    for item in issues:
        summary_row = item["source_row"] - 15
        item["summary"] = _cell(summary_ws, f"K{summary_row}") or summaries.get(item["title"], "")
    process_rows = []
    for r in range(5, 10):
        row = {"Process": _cell(summary_ws, f"B{r}"), "Subprocess": _cell(summary_ws, f"C{r}"),
               "New Observations": _cell(summary_ws, f"D{r}"), "Repeat Observations": _cell(summary_ws, f"E{r}"),
               "Enhancement Opportunities": _cell(summary_ws, f"F{r}")}
        if any(row.values()): process_rows.append(row)
    totals = {"New Observations": _cell(summary_ws, "D10"), "Repeat Observations": _cell(summary_ws, "E10"),
              "Enhancement Opportunities": _cell(summary_ws, "F10")}
    return {"metadata": metadata, "issues": issues, "process_rows": process_rows, "totals": totals,
            "formula_note": "Workbook values are read from the last saved Excel calculation. If calculated or approved rankings are blank, open the workbook in desktop Excel, recalculate, save, and upload it again."}

def _docm_to_docx_bytes(template_bytes: bytes) -> bytes:
    """Convert the .docm package to editable .docx; VBA macros are intentionally excluded."""
    src, dst = io.BytesIO(template_bytes), io.BytesIO()
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                data = data.replace(b"application/vnd.ms-word.document.macroEnabled.main+xml",
                    b"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml")
            zout.writestr(item, data)
    return dst.getvalue()

def _set_paragraph_text(p: Paragraph, value: str):
    if p.runs:
        p.runs[0].text = str(value)
        for run in p.runs[1:]: run.text = ""
    else: p.add_run(str(value))

def _set_cell_text(cell, value: str):
    if not cell.paragraphs: cell.add_paragraph()
    _set_paragraph_text(cell.paragraphs[0], value)
    for p in cell.paragraphs[1:]: _set_paragraph_text(p, "")

def _clone_row(table, source_idx=2):
    table._tbl.append(deepcopy(table.rows[source_idx]._tr))

def _clone_table(doc, source_table):
    xml = deepcopy(source_table._tbl)
    doc._body._element.append(xml)
    return Table(xml, doc._body)

def _patch_template_placeholders(docx_bytes: bytes, metadata: dict, included: list[dict], process_rows: list[dict], totals: dict, conclusion_text: str) -> bytes:
    """Replace Word content-control placeholders that python-docx does not expose as normal cells/runs."""
    src, dst = io.BytesIO(docx_bytes), io.BytesIO()
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for zip_item in zin.infolist():
            data = zin.read(zip_item.filename)
            if zip_item.filename.endswith(".xml"):
                root = etree.fromstring(data)
                first = included[0] if included else {}
                report_date_value = metadata.get("report_date", "")
                try:
                    report_date_value = pd.to_datetime(report_date_value).strftime("%d%b") if report_date_value else ""
                except Exception:
                    report_date_value = str(report_date_value)[:12]
                replacements = {
                    "PH_ENGAGEMENT": metadata.get("engagement_name", ""),
                    "PH_ENGAGEMENT_TITLE": metadata.get("engagement_name", ""),
                    "PH_AUDIT_RATING": metadata.get("audit_ranking", ""),
                    "PH_REPORT_DATE": report_date_value,
                    "PH_DEPARTMENT_NAME": " | Auditee: " + metadata.get("auditee", "") if metadata.get("auditee") else "",
                    "PH_OBSERVATIONS#": " | Observations: " + str(len(included)),
                    "PH_PROCESSES": (" | Processes: " + metadata.get("scope", "") if metadata.get("scope") else "") + (" | Report Date: " + str(metadata.get("report_date", "")) if metadata.get("report_date") else ""),
                    "PH_AUDIT_CONCLUSION": conclusion_text,
                    "Insert MAP": "",
                    "Populate Audit Report": "Detailed Observations",
                    "PH_ISSUE_RANKING": first.get("ranking", ""),
                    "PH_ISSUE#": str(first.get("issue_number", 1)) if included else "",
                    "PH_ISSUE_HEADER": first.get("title", ""),
                }
                for i in range(1, 6):
                    row = process_rows[i - 1] if i <= len(process_rows) else {}
                    replacements.update({
                        f"PH_AS_PROCESS{i}": row.get("Process", ""),
                        f"PH_AS_SUBPROCESS{i}": row.get("Subprocess", ""),
                        f"PH_AS_NOBS{i}": row.get("New Observations", ""),
                        f"PH_AS_ROBS{i}": row.get("Repeat Observations", ""),
                        f"PH_AS_EO{i}": row.get("Enhancement Opportunities", ""),
                    })
                # Populate tagged content controls throughout document/header/glossary parts.
                for sdt in root.xpath('.//w:sdt', namespaces=ns):
                    tags = sdt.xpath('./w:sdtPr/w:tag/@w:val', namespaces=ns)
                    if not tags: continue
                    tag = tags[0]
                    if tag in replacements:
                        texts = sdt.xpath('.//w:sdtContent//w:t', namespaces=ns)
                        if texts:
                            texts[0].text = str(replacements[tag] or "")
                            for node in texts[1:]: node.text = ""
                # Replace direct text placeholders (including placeholders split over adjacent runs).
                for token, value in replacements.items():
                    for node in root.xpath('.//w:t', namespaces=ns):
                        if node.text == token: node.text = str(value or "")
                if zip_item.filename == "word/document.xml":
                    # The process summary total row uses three literal XXX placeholders.
                    all_tables = root.xpath('.//w:tbl', namespaces=ns)
                    if all_tables:
                        xxx_nodes = all_tables[0].xpath('.//w:t[text()="XXX"]', namespaces=ns)
                        total_values = [totals.get("New Observations", ""), totals.get("Repeat Observations", ""), totals.get("Enhancement Opportunities", "")]
                        for node, value in zip(xxx_nodes, total_values): node.text = str(value or "")
                    # Issue detail content controls repeat once for each selected issue.
                    issue_tables = []
                    for tbl in root.xpath('.//w:tbl', namespaces=ns):
                        tags = tbl.xpath('.//w:sdtPr/w:tag/@w:val', namespaces=ns)
                        if "PH_ISSUE_TITLE" in tags: issue_tables.append(tbl)
                    for idx, tbl in enumerate(issue_tables):
                        if idx >= len(included): break
                        issue = included[idx]
                        detail_map = {
                            "PH_ISSUE_TITLE": issue.get("title", ""),
                            "PH_ISSUE_DETAILS": issue.get("description", ""),
                            "PH_ISSUE_IMPACT": issue.get("impact", ""),
                            "PH_ISSUE_CRITERIA": issue.get("criteria", ""),
                        }
                        for token, value in detail_map.items():
                            for sdt in tbl.xpath('.//w:sdt[w:sdtPr/w:tag[@w:val=$tag]]', namespaces=ns, tag=token):
                                texts = sdt.xpath('.//w:sdtContent//w:t', namespaces=ns)
                                if texts:
                                    texts[0].text = str(value or "")
                                    for node in texts[1:]: node.text = ""
                        # Remove empty list paragraphs left by the template's MAP bullet placeholders.
                        rows = tbl.xpath('./w:tr', namespaces=ns)
                        if len(rows) >= 7:
                            for tc in rows[6].xpath('.//w:tc', namespaces=ns):
                                for paragraph in list(tc.xpath('.//w:p', namespaces=ns)):
                                    text_nodes = paragraph.xpath('.//w:t', namespaces=ns)
                                    if not any((node.text or '').strip() for node in text_nodes):
                                        parent = paragraph.getparent()
                                        if parent is not None: parent.remove(paragraph)
                # Never leave unresolved placeholder tokens in the generated file.
                for node in root.xpath('.//w:t', namespaces=ns):
                    if node.text and node.text.startswith("PH_"): node.text = ""
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(zip_item, data)
    return dst.getvalue()


def build_audit_report_docx(template_bytes: bytes, metadata: dict, issues: list[dict], process_rows: list[dict], totals: dict,
                            overview_text: str, out_of_scope_text: str, conclusion_text: str) -> bytes:
    doc = Document(io.BytesIO(_docm_to_docx_bytes(template_bytes)))
    if len(doc.tables) < 3: raise ValueError("Word template does not contain the expected three report tables.")
    process_table, summary_table, detail_template = doc.tables[0], doc.tables[1], doc.tables[2]
    for p in doc.paragraphs:
        if p.text.strip().startswith("Risk-based audits utilize"): _set_paragraph_text(p, overview_text)
        elif p.text.strip() == "All other processes not specifically listed above.": _set_paragraph_text(p, out_of_scope_text)
    for i, p in enumerate(doc.paragraphs):
        if p.text.strip() == "Audit Conclusion" and i + 1 < len(doc.paragraphs):
            _set_paragraph_text(doc.paragraphs[i + 1], ""); break

    included = [dict(x) for x in issues if x.get("include")]
    # The supplied workbook numbers issues within each ranking category; reproduce that numbering after review.
    rank_counts = {}
    for item in included:
        rank_key = item.get("ranking", "")
        rank_counts[rank_key] = rank_counts.get(rank_key, 0) + 1
        item["issue_number"] = rank_counts[rank_key]
    # The source template contains merged/placeholder body rows with no editable cells;
    # rebuild the body rows using the table's own grid while preserving its header and style.
    for old_row in list(summary_table.rows)[1:]:
        summary_table._tbl.remove(old_row._tr)
    for item in included:
        row = summary_table.add_row()
        for j, val in enumerate((item.get("ranking", ""), item.get("title", ""), item.get("summary", ""))):
            _set_cell_text(row.cells[j], val)

    heading = next((p for p in doc.paragraphs if p.text.strip().startswith("Risk– Issue") or p.text.strip().startswith("Risk – Issue")), None)
    if included:
        for i, item in enumerate(included):
            if i == 0:
                h = heading
                t = detail_template
            else:
                doc.add_page_break()
                h = doc.add_paragraph(style=heading.style if heading else "Normal")
                t = _clone_table(doc, detail_template)
            if h is not None and i > 0:
                _set_paragraph_text(h, f"Risk – Issue #{item.get('issue_number', i + 1)} – {item.get('title', '')} ({item.get('ranking', '')})")
            _set_cell_text(t.rows[0].cells[0], "Title and Condition")
            _set_cell_text(t.rows[0].cells[1], "Why it Matters?")
            _set_cell_text(t.rows[1].cells[0], item.get("description", ""))
            _set_cell_text(t.rows[1].cells[1], item.get("why_matters", ""))
            _set_cell_text(t.rows[2].cells[0], "")
            _set_cell_text(t.rows[2].cells[1], "Criteria")
            _set_cell_text(t.rows[3].cells[0], "")
            _set_cell_text(t.rows[4].cells[0], "IAD Recommendation:\n" + item.get("recommendation", ""))
            # The source template merges the two cells in these rows; set each merged cell only once.
            _set_cell_text(t.rows[5].cells[0], "Management Action Plan")
            admin = []
            for label, key in (("Action Plan Owner", "action_owner"), ("Action Plan Target Date", "target_date"),
                               ("Target Certification Date", "target_certification_date")):
                if item.get(key): admin.append(label + ": " + item[key])
            action_block = "Management will perform the following:\n" + item.get("management_action_plan", "")
            if admin: action_block += "\n\n" + "\n".join(admin)
            _set_cell_text(t.rows[6].cells[0], action_block)
    else:
        if heading is not None: _set_paragraph_text(heading, "")
        for row in detail_template.rows:
            for cell in row.cells: _set_cell_text(cell, "")

    out = io.BytesIO(); doc.save(out)
    return _patch_template_placeholders(out.getvalue(), metadata, included, process_rows, totals, conclusion_text)

def render_audit_report_generator(template_path: str | Path):
    st.header("Audit Report Generator")
    st.caption("Guided workflow: upload the Issue Ranking workbook, review the extracted information, complete missing narrative fields, then generate an editable Word report.")
    uploaded = st.file_uploader("Upload completed Issue Ranking workbook (.xlsm or .xlsx)", type=["xlsm", "xlsx"], key="audit_report_issue_upload")
    if uploaded is None:
        st.info("Upload the completed Issue Ranking workbook to begin."); return
    try: extracted = extract_issue_ranking_workbook(uploaded.getvalue())
    except Exception as exc: st.error(f"Unable to read the workbook: {exc}"); return
    meta, issues = extracted["metadata"], extracted["issues"]
    st.success(f"Workbook read successfully. Found {len(issues)} populated issue row(s).")
    st.caption(extracted["formula_note"])
    with st.expander("1. Review audit details", expanded=True):
        a, b = st.columns(2)
        with a:
            engagement = st.text_input("Engagement name", meta["engagement_name"], key="ar_engagement")
            auditee = st.text_input("Auditee", meta["auditee"], key="ar_auditee")
            report_date = st.text_input("Report date", meta["report_date"], key="ar_date")
            rating_options = ["", "Satisfactory", "Acceptable with Qualifications", "Requires Improvement", "Unacceptable"]
            current_rating = meta["audit_ranking"] if meta["audit_ranking"] in rating_options else ""
            rating = st.selectbox("Final approved audit rating", rating_options, index=rating_options.index(current_rating), key="ar_rating")
        with b:
            scope = st.text_area("Processes tested / audit scope", meta["scope"], height=100, key="ar_scope")
            rationale = st.text_area("Report rating rationale", meta["report_rating_rationale"], height=100, key="ar_rating_rationale")
    st.subheader("2. Review audit summary")
    process_df = pd.DataFrame(extracted["process_rows"], columns=["Process", "Subprocess", "New Observations", "Repeat Observations", "Enhancement Opportunities"])
    if process_df.empty: process_df = pd.DataFrame([{"Process":"", "Subprocess":"", "New Observations":"", "Repeat Observations":"", "Enhancement Opportunities":""}])
    edited_process_df = st.data_editor(process_df, num_rows="dynamic", use_container_width=True, hide_index=True, key="ar_process_editor")
    st.subheader("3. Review and complete observations")
    st.caption("The Final Approved Issue Ranking is used when present. If it is blank, the calculated ranking is shown only as a suggested starting point and requires confirmation.")
    reviewed = []
    for i, item in enumerate(issues):
        with st.expander(f"Issue {i+1}: {item.get('title') or 'Untitled'} — {item.get('ranking') or 'Ranking not set'}", expanded=(i == 0)):
            if item["needs_ranking_confirmation"]: st.warning("Final Approved Issue Ranking is blank. Confirm the ranking before generating the report.")
            if item["approved_ranking"]: st.caption("Source: Final Approved Issue Ranking")
            elif item["calculated_ranking"]: st.caption("Source: Calculated Issue Ranking — confirmation required")
            include = st.checkbox("Include this issue in the audit report", value=item["include"], key=f"ar_include_{i}")
            title = st.text_input("Observation title", item["title"], key=f"ar_title_{i}")
            ranks = [""] + RANK_OPTIONS; default_rank = item["ranking"] if item["ranking"] in RANK_OPTIONS else ""
            rank = st.selectbox("Observation ranking", ranks, index=ranks.index(default_rank), key=f"ar_rank_{i}")
            description = st.text_area("Title and condition / description", item["description"], height=110, key=f"ar_desc_{i}")
            why = st.text_area("Why it matters?", item["why_matters"], height=90, key=f"ar_why_{i}")
            criteria = st.text_area("Criteria", item["criteria"], height=80, key=f"ar_criteria_{i}")
            summary = st.text_area("Observation summary (for summary table)", item["summary"], height=75, key=f"ar_summary_{i}")
            recommendation = st.text_area("IAD recommendation", item["recommendation"], height=90, key=f"ar_recommendation_{i}")
            map_text = st.text_area("Management action plan / response", item["management_action_plan"], height=90, key=f"ar_map_{i}")
            c1,c2,c3 = st.columns(3)
            with c1: owner = st.text_input("Action plan owner", item["action_owner"], key=f"ar_owner_{i}")
            with c2: target = st.text_input("Action plan target date", item["target_date"], key=f"ar_target_{i}")
            with c3: cert = st.text_input("Target certification date", item["target_certification_date"], key=f"ar_cert_{i}")
            reviewed.append({**item, "include":include, "title":title, "ranking":rank, "description":description,
                "why_matters":why, "criteria":criteria, "summary":summary, "recommendation":recommendation,
                "management_action_plan":map_text, "action_owner":owner, "target_date":target,
                "target_certification_date":cert})
    st.subheader("4. Review report narrative")
    default_overview = ("Risk-based audits utilize risk assessment activities to identify, prioritize, and assess risks to determine how it affects the organization’s achievement of its objectives. "
        "The Internal Audit Department (IAD) conducts risk assessment procedures to identify and prioritize risks affecting the business, develop audit objectives, determine audit scope, and define audit procedures.")
    overview = st.text_area("Audit overview", default_overview, height=115, key="ar_overview")
    out_of_scope = st.text_area("Out-of-scope", "All other processes not specifically listed above.", height=65, key="ar_out_scope")
    conclusion = st.text_area("Audit conclusion", meta["conclusion"], height=130, key="ar_conclusion")
    if st.button("Generate Word audit report", type="primary", key="ar_generate"):
        if not engagement.strip(): st.error("Engagement name is required.")
        elif not auditee.strip(): st.error("Auditee is required.")
        elif not rating: st.error("Confirm the final approved audit rating.")
        elif any(x["include"] and (not x["title"].strip() or not x["ranking"]) for x in reviewed): st.error("Every included observation must have a title and confirmed ranking.")
        else:
            template_file = Path(template_path)
            if not template_file.exists(): st.error(f"Word template not found: {template_file}")
            else:
                try:
                    final_meta = {**meta, "engagement_name": engagement, "auditee": auditee, "scope": scope, "report_date": report_date, "audit_ranking": rating, "report_rating_rationale": rationale}
                    conclusion_parts = []
                    if rating: conclusion_parts.append("Overall Audit Rating: " + rating)
                    if rationale.strip(): conclusion_parts.append("Rating Rationale: " + rationale.strip())
                    if conclusion.strip(): conclusion_parts.append(conclusion.strip())
                    report_conclusion = "\n\n".join(conclusion_parts)
                    output = build_audit_report_docx(template_file.read_bytes(), final_meta, reviewed, edited_process_df.fillna("").to_dict("records"),
                        extracted["totals"], overview, out_of_scope, report_conclusion)
                    safe_name = re.sub(r"[^A-Za-z0-9_-]+", "_", engagement).strip("_") or "Audit"
                    st.session_state["audit_report_docx"] = output
                    st.session_state["audit_report_docx_name"] = f"IAD_Audit_Report_{safe_name}.docx"
                    st.success("Report generated. Review the Word document before issuance.")
                except Exception as exc: st.error(f"Could not generate the Word report: {exc}")
    if st.session_state.get("audit_report_docx"):
        st.download_button("Download editable Word audit report", data=st.session_state["audit_report_docx"],
            file_name=st.session_state.get("audit_report_docx_name", "IAD_Audit_Report.docx"),
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", type="primary", key="ar_download")
        st.caption("Output is .docx. The source .docm template's VBA macros are not carried into the generated report.")
