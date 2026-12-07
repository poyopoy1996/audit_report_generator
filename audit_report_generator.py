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

RANK_OPTIONS = ["High", "Medium", "Low", "Enhancement Opportunity", "Shareable Practice", "Non-Reportable"]

# Non-Reportable issues are excluded from the Observation Summary.
# Enhancement Opportunities remain eligible for inclusion when selected.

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
        # The source workbook may contain a subtotal row labelled "Total" in row 9.
        # Do not treat that subtotal as a process detail row: the Word template already
        # has a dedicated final shaded Total row for consolidated column totals.
        if any(row.values()) and str(row.get("Process", "")).strip().casefold() != "total":
            process_rows.append(row)
    # Read the consolidated totals from the Excel Audit Report Summaries sheet.
    # Locate the row labelled Total rather than assuming a fixed row number.
    total_row = None
    for r in range(1, summary_ws.max_row + 1):
        if str(summary_ws.cell(r, 2).value or "").strip().casefold() == "total":
            total_row = r
            break
    if total_row is None:
        total_row = 10  # fallback to the established workbook layout
    def _total_value(column):
        value = summary_ws.cell(total_row, column).value
        if value is None or str(value).strip() == "":
            return "0"
        if isinstance(value, float) and value.is_integer():
            return str(int(value))
        return str(value).strip()
    totals = {"New Observations": _total_value(4), "Repeat Observations": _total_value(5),
              "Enhancement Opportunities": _total_value(6)}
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


_WNS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

def _split_observation_paragraphs(value: str) -> list[str]:
    """Split authored newlines and sequential numbered points into real paragraphs."""
    text = str(value or "").replace("\r\n", "\n").replace("\r", "\n").strip()
    if not text:
        return [""]
    chunks = []
    for line in text.split("\n"):
        line = line.strip()
        if not line:
            chunks.append("")
            continue
        # Split inline numbered points only when at least two sequential markers exist.
        matches = list(re.finditer(r"(?<!\w)([1-9]\d?)\.\s+", line))
        sequential = any(int(matches[i + 1].group(1)) == int(matches[i].group(1)) + 1
                         for i in range(len(matches) - 1))
        if len(matches) >= 2 and sequential:
            prefix = line[:matches[0].start()].strip()
            if prefix:
                chunks.append(prefix)
            for i, match in enumerate(matches):
                end = matches[i + 1].start() if i + 1 < len(matches) else len(line)
                chunks.append(line[match.start():end].strip())
        else:
            chunks.append(line)
    return chunks


def _set_sdt_paragraphs(sdt, value: str, after_pt: float = 0.0, line_multiple: float = 1.15):
    """Replace a block-level content control's placeholder with properly spaced Word paragraphs."""
    content = sdt.find("w:sdtContent", _WNS)
    if content is None:
        return
    original = content.find("w:p", _WNS)
    if original is None:
        original = etree.Element(_W + "p")
    ppr_template = original.find("w:pPr", _WNS)
    first_run = original.find("w:r", _WNS)
    rpr_template = first_run.find("w:rPr", _WNS) if first_run is not None else None
    parts = _split_observation_paragraphs(value)
    for child in list(content):
        content.remove(child)
    for part in parts:
        para = etree.Element(_W + "p")
        if ppr_template is not None:
            ppr = deepcopy(ppr_template)
        else:
            ppr = etree.Element(_W + "pPr")
        spacing = ppr.find("w:spacing", _WNS)
        if spacing is None:
            spacing = etree.SubElement(ppr, _W + "spacing")
        spacing.set(_W + "before", "0")
        spacing.set(_W + "after", str(int(after_pt * 20)))
        spacing.set(_W + "line", str(int(240 * line_multiple)))
        spacing.set(_W + "lineRule", "auto")
        contextual = ppr.find("w:contextualSpacing", _WNS)
        if contextual is not None:
            ppr.remove(contextual)
        para.append(ppr)
        if part:
            run = etree.SubElement(para, _W + "r")
            if rpr_template is not None:
                run.append(deepcopy(rpr_template))
            text_node = etree.SubElement(run, _W + "t")
            if part != part.strip():
                text_node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            text_node.text = part
        content.append(para)


def _set_sdt_value(scope, tag: str, value: str):
    """Populate tagged controls; narrative fields become genuine, spaced Word paragraphs."""
    matches = scope.xpath('.//w:sdt[w:sdtPr/w:tag[@w:val=$tag]]', namespaces=_WNS, tag=tag)
    for sdt in matches:
        if tag in {"PH_ISSUE_DETAILS", "PH_ISSUE_IMPACT", "PH_ISSUE_CRITERIA"}:
            _set_sdt_paragraphs(sdt, str(value or ""))
            continue
        text_nodes = sdt.xpath('./w:sdtContent//w:t', namespaces=_WNS)
        if not text_nodes:
            content = sdt.find("w:sdtContent", _WNS)
            if content is not None:
                run = etree.SubElement(content, _W + "r")
                node = etree.SubElement(run, _W + "t")
                text_nodes = [node]
        if text_nodes:
            text_nodes[0].text = str(value or "")
            for node in text_nodes[1:]:
                node.text = ""

def _set_plain_text_in_cell(cell, value: str):
    """Replace cell text while retaining its paragraph/run formatting where possible."""
    nodes = cell.xpath('.//w:t', namespaces=_WNS)
    if nodes:
        nodes[0].text = str(value or "")
        for node in nodes[1:]:
            node.text = ""
    else:
        p = cell.find("w:p", _WNS)
        if p is None:
            p = etree.SubElement(cell, _W + "p")
        r = etree.SubElement(p, _W + "r")
        t = etree.SubElement(r, _W + "t")
        t.text = str(value or "")

def _set_cell_multiline(cell, lines):
    """Populate existing paragraphs in a cell, preserving their paragraph styles."""
    paragraphs = cell.findall("w:p", _WNS)
    if not paragraphs:
        paragraphs = [etree.SubElement(cell, _W + "p")]
    while len(paragraphs) < len(lines):
        paragraphs.append(deepcopy(paragraphs[-1]))
        cell.append(paragraphs[-1])
    for i, p in enumerate(paragraphs):
        value = lines[i] if i < len(lines) else ""
        nodes = p.xpath('.//w:t', namespaces=_WNS)
        if nodes:
            nodes[0].text = value
            for n in nodes[1:]:
                n.text = ""
        elif value:
            r = etree.SubElement(p, _W + "r")
            t = etree.SubElement(r, _W + "t")
            t.text = value

def _set_management_action_cell(cell, issue):
    """Keep the template's bullet styling for any number of MAP action lines."""
    original = cell.findall("w:p", _WNS)
    if len(original) < 8:
        _set_cell_multiline(cell, ["Management will perform the following:", "[To be completed by Management]"])
        return
    intro, bullet_template, blank_template = original[0], original[1], original[4]
    admin_templates = original[5:8]
    map_text = str(issue.get("management_action_plan", "") or "").strip()
    map_items = [x.strip(" •\\t") for x in map_text.splitlines() if x.strip()]
    if not map_items:
        map_items = ["[To be completed by Management]"]
    new_paragraphs = [intro]
    new_paragraphs.extend(deepcopy(bullet_template) for _ in map_items)
    new_paragraphs.append(blank_template)
    new_paragraphs.extend(admin_templates)
    for child in list(cell):
        if child.tag == _W + "p":
            cell.remove(child)
    for para in new_paragraphs:
        cell.append(para)
    values = ["Management will perform the following:"] + map_items + [""] + [
        f"Action Plan Owner: {issue.get('action_owner', '')}".rstrip(),
        f"Action Plan Target Date: {issue.get('target_date', '')}".rstrip(),
        f"Target Certification Date: {issue.get('target_certification_date', '')}".rstrip(),
    ]
    _set_cell_multiline(cell, values)

def _replace_issue_block_content(heading, table, issue):
    _set_sdt_value(heading, "PH_ISSUE_RANKING", issue.get("ranking", ""))
    _set_sdt_value(heading, "PH_ISSUE#", issue.get("issue_number", ""))
    _set_sdt_value(heading, "PH_ISSUE_HEADER", issue.get("title", ""))

    for tag, key in (
        ("PH_ISSUE_TITLE", "title"),
        ("PH_ISSUE_DETAILS", "description"),
        # The template's "Why it Matters?" box is populated from the Detailed Observation sheet.
        ("PH_ISSUE_IMPACT", "why_matters"),
        ("PH_ISSUE_CRITERIA", "criteria"),
    ):
        _set_sdt_value(table, tag, issue.get(key, ""))

    rows = table.findall("w:tr", _WNS)
    # Recommendation is an ordinary label in the template, not a tagged content control.
    if len(rows) >= 5:
        cells = rows[4].findall("w:tc", _WNS)
        if cells:
            _set_cell_multiline(cells[0], ["IAD Recommendation:", issue.get("recommendation", "")])

    # Management action plan and owner/date fields are also ordinary template text.
    if len(rows) >= 7:
        cells = rows[6].findall("w:tc", _WNS)
        if cells:
            _set_management_action_cell(cells[0], issue)

def _expand_and_populate_issue_blocks(docx_bytes: bytes, included: list[dict]) -> bytes:
    """Clone the actual heading + formatted issue table once per included observation."""
    src, dst = io.BytesIO(docx_bytes), io.BytesIO()
    with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/document.xml":
                root = etree.fromstring(data)
                body = root.find("w:body", _WNS)
                heading = next((x for x in body.findall("w:p", _WNS)
                                if x.xpath('.//w:sdtPr/w:tag[@w:val="PH_ISSUE_RANKING"]', namespaces=_WNS)), None)
                table = next((x for x in body.findall("w:tbl", _WNS)
                              if x.xpath('.//w:sdtPr/w:tag[@w:val="PH_ISSUE_TITLE"]', namespaces=_WNS)), None)
                if heading is None or table is None:
                    raise ValueError("Could not locate the issue heading or observation table. Check the Word content-control tags PH_ISSUE_RANKING and PH_ISSUE_TITLE.")
                insert_at = list(body).index(heading)
                body.remove(heading)
                body.remove(table)
                cursor = insert_at
                for idx, issue in enumerate(included):
                    h = deepcopy(heading)
                    t = deepcopy(table)
                    if idx:
                        p = etree.Element(_W + "p")
                        ppr = etree.SubElement(p, _W + "pPr")
                        etree.SubElement(ppr, _W + "pageBreakBefore")
                        body.insert(cursor, p)
                        cursor += 1
                    _replace_issue_block_content(h, t, issue)
                    body.insert(cursor, h); cursor += 1
                    body.insert(cursor, t); cursor += 1
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(item, data)
    return dst.getvalue()

def _populate_observation_summary(docx_bytes: bytes, included: list[dict]) -> bytes:
    """Populate and, if necessary, extend the template's preformatted observation-summary rows."""
    src, dst = io.BytesIO(docx_bytes), io.BytesIO()
    with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/document.xml":
                root = etree.fromstring(data)
                target = next((tbl for tbl in root.xpath('.//w:tbl', namespaces=_WNS)
                               if tbl.xpath('.//w:sdtPr/w:tag[@w:val="PH_OS_TITLE1"]', namespaces=_WNS)), None)
                if target is not None:
                    rows = target.findall("w:tr", _WNS)
                    if len(rows) < 2:
                        raise ValueError("Observation Summary table does not contain a formatted data row.")
                    header, template_row = rows[0], rows[1]
                    for row in rows[1:]:
                        target.remove(row)
                    for i, issue in enumerate(included, start=1):
                        row = deepcopy(template_row)
                        # Retag the cloned first-row controls to match this observation's index.
                        for tag_node in row.xpath('.//w:sdtPr/w:tag', namespaces=_WNS):
                            old = tag_node.get(_W + "val", "")
                            for prefix in ("PH_OS_RANKING", "PH_OS_TITLE", "PH_OS_SUMMARY"):
                                if old.startswith(prefix):
                                    tag_node.set(_W + "val", prefix + str(i))
                                    break
                        _set_sdt_value(row, f"PH_OS_RANKING{i}", issue.get("ranking", ""))
                        _set_sdt_value(row, f"PH_OS_TITLE{i}", issue.get("title", ""))
                        _set_sdt_value(row, f"PH_OS_SUMMARY{i}", issue.get("summary", ""))
                        target.append(row)
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(item, data)
    return dst.getvalue()

def _remove_content_controls(root):
    """Remove Word content-control wrappers while retaining their populated contents.

    Word stores content controls as w:sdt elements. After all values have been
    populated, unwrap each control and move its w:sdtContent children into the
    original parent. This removes the interactive control metadata without
    discarding the contained paragraphs/runs/tables or their formatting.
    Process innermost controls first so nested controls remain well-formed.
    """
    controls = root.xpath('.//w:sdt', namespaces=_WNS)
    for sdt in reversed(controls):
        parent = sdt.getparent()
        if parent is None:
            continue
        content = sdt.find('w:sdtContent', _WNS)
        index = parent.index(sdt)
        if content is not None:
            children = list(content)
            for offset, child in enumerate(children):
                content.remove(child)
                parent.insert(index + offset, child)
        parent.remove(sdt)


def _patch_template_placeholders(docx_bytes: bytes, metadata: dict, included: list[dict], process_rows: list[dict], totals: dict, conclusion_text: str) -> bytes:
    """Replace report-level tagged controls while leaving per-observation controls untouched."""
    src, dst = io.BytesIO(docx_bytes), io.BytesIO()
    with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for zip_item in zin.infolist():
            data = zin.read(zip_item.filename)
            if zip_item.filename.endswith(".xml"):
                root = etree.fromstring(data)
                report_date_value = metadata.get("report_date", "")
                try:
                    report_date_value = pd.to_datetime(report_date_value).strftime("%d / %b / %Y") if report_date_value else ""
                except Exception:
                    report_date_value = str(report_date_value)
                replacements = {
                    "PH_ENGAGEMENT": metadata.get("engagement_name", ""),
                    "PH_ENGAGEMENT_TITLE": metadata.get("engagement_name", ""),
                    "PH_AUDIT_RATING": metadata.get("audit_ranking", ""),
                    "PH_REPORT_DATE": report_date_value,
                    "H_REPORT_DATE": report_date_value,
                    # These legacy placeholders were appearing as unwanted metadata in the Audit Overview.
                    # Keep them empty; auditee, process scope and observation count are captured elsewhere.
                    "PH_DEPARTMENT_NAME": "",
                    "PH_OBSERVATIONS#": "",
                    "PH_PROCESSES": "",
                    "PH_AUDIT_CONCLUSION": conclusion_text,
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
                for sdt in root.xpath('.//w:sdt', namespaces=_WNS):
                    tags = sdt.xpath('./w:sdtPr/w:tag/@w:val', namespaces=_WNS)
                    if not tags or tags[0] not in replacements:
                        continue
                    text_nodes = sdt.xpath('./w:sdtContent//w:t', namespaces=_WNS)
                    if text_nodes:
                        text_nodes[0].text = str(replacements[tags[0]] or "")
                        for node in text_nodes[1:]:
                            node.text = ""
                for token, value in replacements.items():
                    for node in root.xpath('.//w:t[text()=$token]', namespaces=_WNS, token=token):
                        node.text = str(value or "")
                if zip_item.filename == "word/document.xml":
                    # Populate the dedicated bottom Total row in the Audit Summary.
                    # The first two columns are merged for the Total label; the final
                    # three cells hold New Observations, Repeat Observations and EOs.
                    total_values = [
                        totals.get("New Observations", "0"),
                        totals.get("Repeat Observations", "0"),
                        totals.get("Enhancement Opportunities", "0"),
                    ]
                    for table in root.xpath('.//w:tbl', namespaces=_WNS):
                        for row in table.xpath('./w:tr', namespaces=_WNS):
                            cells = row.xpath('./w:tc', namespaces=_WNS)
                            first_cell_text = ''.join(cells[0].xpath('.//w:t/text()', namespaces=_WNS)).strip() if cells else ""
                            if first_cell_text.casefold() == "total":
                                if len(cells) >= 4:
                                    for cell, value in zip(cells[-3:], total_values):
                                        text_nodes = cell.xpath('.//w:t', namespaces=_WNS)
                                        if text_nodes:
                                            text_nodes[0].text = str(value)
                                            for extra in text_nodes[1:]:
                                                extra.text = ""
                                        else:
                                            paragraph = cell.find('.//w:p', _WNS)
                                            if paragraph is None:
                                                paragraph = etree.SubElement(cell, _W + "p")
                                            run = etree.SubElement(paragraph, _W + "r")
                                            text_node = etree.SubElement(run, _W + "t")
                                            text_node.text = str(value)
                    # Also replace legacy XXX tokens if the template contains them.
                    for table in root.xpath('.//w:tbl', namespaces=_WNS):
                        xxx_nodes = table.xpath('.//w:t[text()="XXX"]', namespaces=_WNS)
                        if xxx_nodes:
                            for node, value in zip(xxx_nodes[-3:], total_values):
                                node.text = str(value)
                # All tagged fields have now been populated. Remove the content-control
                # wrappers but retain their contents, paragraph breaks, and formatting.
                _remove_content_controls(root)
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(zip_item, data)
    return dst.getvalue()

def build_audit_report_docx(template_bytes: bytes, metadata: dict, issues: list[dict], process_rows: list[dict], totals: dict,
                            overview_text: str, out_of_scope_text: str, conclusion_text: str) -> bytes:
    """Build the report using the uploaded Word template as the formatting master."""
    doc = Document(io.BytesIO(template_bytes))
    if len(doc.tables) < 3:
        raise ValueError("Word template does not contain the expected process, observation summary, and issue detail tables.")
    process_table, summary_table = doc.tables[0], doc.tables[1]

    for p in doc.paragraphs:
        if p.text.strip().startswith("Risk-based audits utilize"):
            _set_paragraph_text(p, overview_text)
        elif p.text.strip() == "All other processes not specifically listed above.":
            _set_paragraph_text(p, out_of_scope_text)

    included = [dict(x) for x in issues if x.get("include")]
    rank_counts = {}
    for item in included:
        rank = item.get("ranking", "")
        rank_counts[rank] = rank_counts.get(rank, 0) + 1
        item["issue_number"] = rank_counts[rank]

    out = io.BytesIO()
    doc.save(out)
    result = out.getvalue()
    # The Observation Summary includes all selected issues except Non-Reportable.
    # This explicitly includes Enhancement Opportunity items.
    summary_issues = [
        item for item in included
        if str(item.get("ranking", "")).strip().casefold() not in {"non-reportable"}
    ]
    result = _populate_observation_summary(result, summary_issues)
    # Clone the issue heading/table XML so all original content controls and cell formatting survive.
    result = _expand_and_populate_issue_blocks(result, included)
    # Populate report-level tags, header/footer fields and process summary.
    result = _patch_template_placeholders(result, metadata, included, process_rows, totals, conclusion_text)
    return result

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
    out_of_scope = st.text_area("Out-of-scope", "All other processes not specifically listed above.", height=80, key="ar_out_scope")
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
                    # Guard against a manually retained "Total" line in the editable
                    # process grid. Grand totals are written only to the template's
                    # dedicated bottom Total row.
                    final_process_rows = [
                        row for row in edited_process_df.fillna("").to_dict("records")
                        if str(row.get("Process", "")).strip().casefold() != "total"
                    ]
                    output = build_audit_report_docx(template_file.read_bytes(), final_meta, reviewed, final_process_rows,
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
