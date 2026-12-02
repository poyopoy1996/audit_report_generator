# IAD Audit Tools

This project contains the existing TOE sampling analytics app and a guided Word audit report generator.

## Files

- `app.py` — existing TOE Audit Sampling Analytics application.
- `audit_report_app.py` — separate Streamlit entrypoint for the guided Word audit report generator.
- `audit_report_generator.py` — Python module that reads the Issue Ranking workbook, presents review fields, and populates the Word report template.
- `templates/audit_report_template.docm` — supplied IAD Word report template used as the formatting master.
- `requirements.txt` — application dependencies.

## Deploy the guided audit report generator

1. Upload all files and the `templates` folder to your private GitHub repository.
2. In Streamlit Community Cloud, create a new app from the same repository.
3. Set the **Main file path** to `audit_report_app.py` (not `app.py`).
4. Deploy.
5. Upload a completed `C02. Issue Ranking Template` workbook (`.xlsm` or `.xlsx`).
6. Review audit details, process summary, issue rankings, issue narratives, recommendations, management action plans, and report conclusion.
7. Generate and download the editable Word report.

The original TOE app remains available with `app.py`. You can deploy both apps from the same repository as separate Streamlit apps by selecting their respective main file paths.

## Workbook mapping and review behaviour

The generator reads these worksheets and fields from the supplied workbook:

- `A1 | Audit Details`: engagement name, auditee, scope, report date, audit ranking, report rating rationale, and saved conclusion value.
- `A2 | Audit Report Summaries`: process/subprocess summary, new observations, repeat observations, enhancement opportunities, and observation summaries.
- `B1 | Issue Ranking`: issue title, impact, impact rationale, probability, calculated ranking, final approved issue ranking, ranking rationale, department, and process.

The final approved issue ranking is used when present. If it is blank, the calculated ranking is only a suggested starting point and the reviewer must confirm it. Non-reportable and shareable-practice items are initially unchecked for inclusion; the reviewer can change inclusion for any issue. Enhancement opportunities remain available for review.

The guided review screen asks the auditor to complete fields that are not fully populated in the Issue Ranking workbook, including Why it Matters, Criteria, IAD Recommendation, Management Action Plan, action owner, target date, and target certification date. The app does not invent missing audit content.

## Important technical notes

- The workbook is read using saved/cached Excel values. Python does not execute the workbook's VBA macros or recalculate Excel formulas. If a calculated or approved ranking is blank, open the workbook in desktop Excel, recalculate, save, and upload it again.
- The supplied Word master is `.docm`. The generated report is a standard editable `.docx`; VBA macros are not carried into the output. The existing Word document is used as the formatting base, but always review page breaks, table layout, and pagination before issuance.
- The report summary table and observation detail blocks expand based on the number of observations selected for inclusion.

## Dependencies and local run

Python 3.10 or newer is recommended.

```bash
pip install -r requirements.txt
streamlit run audit_report_app.py
```

## Confidentiality

Use cloud deployment only after company IT/security approval. Keep the GitHub repository private, do not commit completed engagement workbooks or audit evidence, and verify company policy before uploading confidential audit information to Streamlit Community Cloud. The uploaded workbook is processed by the hosted application infrastructure.
