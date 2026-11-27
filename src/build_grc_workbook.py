"""
Part 3: GRC workbook.

Builds an Excel workbook that turns the analysis into a bank-style control review:
Key Metrics -> Risk Register -> Control Mapping (NIST SP 800-53) -> Gap Assessment
-> Remediation Plan -> Evidence Tracker -> Heat Map -> Dashboard.

Every number comes from the files in /outputs (parts 1 and 2), so run those first.
Counts, rates, scores and summaries are Excel formulas, so the workbook stays consistent.

Run from the project folder:
    python3 src/build_grc_workbook.py
"""

from datetime import date
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule

PROJECT = Path(__file__).resolve().parent.parent
OUT_DIR = PROJECT / "outputs"
DELIVERABLES = PROJECT / "deliverables"
DELIVERABLES.mkdir(exist_ok=True)
WORKBOOK_FILE = DELIVERABLES / "Access_Review_GRC_Workbook.xlsx"

# ---------- read the analysis outputs ----------
raw = pd.read_csv(PROJECT / "data" / "raw" / "train.csv")
baseline_summary = pd.read_csv(OUT_DIR / "baseline_summary.csv").set_index("baseline_status")
departments = pd.read_csv(OUT_DIR / "department_summary.csv")
managers = pd.read_csv(OUT_DIR / "manager_summary.csv")
queue = pd.read_csv(OUT_DIR / "prioritised_review_queue.csv")
model = pd.read_csv(OUT_DIR / "model_metrics.csv").set_index("metric")["value"]

# ---------- styles ----------
FONT = "Arial"
NAVY = "1F3A5F"
title_font = Font(name=FONT, size=14, bold=True, color=NAVY)
subtitle_font = Font(name=FONT, size=9, italic=True, color="595959")
header_font = Font(name=FONT, size=10, bold=True, color="FFFFFF")
header_fill = PatternFill("solid", fgColor=NAVY)
body_font = Font(name=FONT, size=10)
bold_font = Font(name=FONT, size=10, bold=True)
input_font = Font(name=FONT, size=10, color="0000FF")      # blue = number taken from Python output
link_font = Font(name=FONT, size=10, color="008000")       # green = pulled from another sheet
thin = Side(style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
wrap = Alignment(wrap_text=True, vertical="top")
center = Alignment(horizontal="center", vertical="center", wrap_text=True)

LEVEL_FILLS = {
    "Critical": PatternFill("solid", fgColor="C00000"),
    "High": PatternFill("solid", fgColor="F4B183"),
    "Medium": PatternFill("solid", fgColor="FFE699"),
    "Low": PatternFill("solid", fgColor="C6E0B4"),
}


def add_title(ws, title, subtitle):
    ws["A1"] = title
    ws["A1"].font = title_font
    ws["A2"] = subtitle
    ws["A2"].font = subtitle_font


def add_table(ws, start_row, headers, rows, widths):
    """Write a header row and data rows. Values starting with '=' become formulas."""
    for col, header in enumerate(headers, start=1):
        cell = ws.cell(row=start_row, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center
        cell.border = border
    for r, row in enumerate(rows, start=start_row + 1):
        for c, value in enumerate(row, start=1):
            cell = ws.cell(row=r, column=c, value=value)
            cell.font = body_font
            cell.alignment = wrap
            cell.border = border
    for col, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + len(rows)


def add_level_colors(ws, cell_range):
    for level, fill in LEVEL_FILLS.items():
        font = Font(name=FONT, size=10, bold=True, color="FFFFFF" if level == "Critical" else "000000")
        ws.conditional_formatting.add(cell_range, CellIsRule(operator="equal", formula=[f'"{level}"'], fill=fill, font=font))


wb = Workbook()

# =====================================================================
# Sheet 1: Start Here
# =====================================================================
ws = wb.active
ws.title = "Start Here"
add_title(ws, "Access Review & Controls Analytics | GRC Workbook",
          "Real access-request data (Amazon Employee Access Challenge, 2010-2011) reviewed as if it were a bank's access evidence.")
rows = [
    ["Purpose", "Turn the access analysis into a control review: what is risky, which controls are weak, what to fix and what evidence is needed."],
    ["Flow", "Key Metrics -> Risk Register -> Control Mapping -> Gap Assessment -> Remediation Plan -> Evidence Tracker -> Heat Map -> Dashboard. IDs link every sheet (R-01 -> C-02 -> G-01 -> T-01 -> E-01)."],
    ["Data", "32,769 real access requests from Kaggle's 'Amazon.com - Employee Access Challenge'. IDs are anonymised numbers. The raw data is not included (competition rules); download it from Kaggle to rerun."],
    ["Framework", "Controls are mapped to NIST SP 800-53 Rev. 5, Access Control (AC), Audit (AU) and Assessment (CA) families."],
    ["Method", "Part 1 (SQL): department access baseline. A request is 'outside baseline' when no one else in the same department requested that resource. Part 2 (Python): logistic regression risk score used to rank grants for review."],
    ["Scope limits", "The data has no approver field, no employee start/leave dates and no system names. Those limits are recorded as gaps, not guessed."],
    ["Important note", "Owners, target dates and control statuses are illustrative for a portfolio project. Numbers come from the analysis and are not a real audit of Amazon or any bank."],
    ["Colour legend", "Blue text = number taken from the Python analysis (source given). Black = Excel formula. Green = value pulled from another sheet."],
    ["Fill in", "Status, Owner and Target Date columns use drop-downs or free text and can be updated during a real review. Likelihood (1-5) and Impact (1-5) drive the risk scores."],
    ["Built", f"{date.today():%d %b %Y} by src/build_grc_workbook.py"],
]
add_table(ws, 4, ["Topic", "Details"], rows, [20, 120])
ws.freeze_panes = None
for r in range(5, 5 + len(rows)):
    ws.row_dimensions[r].height = 32

# =====================================================================
# Sheet 2: Key Metrics
# =====================================================================
km = wb.create_sheet("Key Metrics")
add_title(km, "Key Metrics", "Inputs from the Python analysis (blue) and the rates calculated from them (black).")

total = len(raw)
approved = int(raw["ACTION"].sum())
metrics = [
    # (label, value or formula, number format, source)
    ("Total access requests", total, "#,##0", "data/raw/train.csv"),                                   # B5
    ("Approved requests", approved, "#,##0", "data/raw/train.csv"),                                    # B6
    ("Denied requests", "=B5-B6", "#,##0", "Formula"),                                                 # B7
    ("Overall denial rate", "=B7/B5", "0.0%", "Formula"),                                              # B8
    ("Requests outside department baseline", int(baseline_summary.loc["Outside baseline", "total_requests"]), "#,##0", "outputs/baseline_summary.csv"),  # B9
    ("  of which denied", int(baseline_summary.loc["Outside baseline", "denied"]), "#,##0", "outputs/baseline_summary.csv"),                           # B10
    ("Denial rate outside baseline", "=B10/B9", "0.0%", "Formula"),                                   # B11
    ("Requests within department baseline", int(baseline_summary.loc["Within baseline", "total_requests"]), "#,##0", "outputs/baseline_summary.csv"),   # B12
    ("  of which denied", int(baseline_summary.loc["Within baseline", "denied"]), "#,##0", "outputs/baseline_summary.csv"),                            # B13
    ("Denial rate within baseline", "=B13/B12", "0.0%", "Formula"),                                   # B14
    ("How many times riskier (outside vs within)", "=B11/B14", '0.0"x"', "Formula"),                  # B15
    ("Requests not assessed (departments under 50 requests)", int(baseline_summary.loc["Not assessed (small department)", "total_requests"]), "#,##0", "outputs/baseline_summary.csv"),  # B16
    ("Share of requests not assessed", "=B16/B5", "0.0%", "Formula"),                                  # B17
    ("Approved grants outside baseline (review queue)", len(queue), "#,##0", "outputs/prioritised_review_queue.csv"),  # B18
    ("Review queue as share of all requests", "=B18/B5", "0.0%", "Formula"),                           # B19
    ("P1 - Review first", int((queue["priority"] == "P1 - Review first").sum()), "#,##0", "outputs/prioritised_review_queue.csv"),  # B20
    ("P2 - Review this quarter", int((queue["priority"] == "P2 - Review this quarter").sum()), "#,##0", "outputs/prioritised_review_queue.csv"),  # B21
    ("P3 - Routine review", int((queue["priority"] == "P3 - Routine review").sum()), "#,##0", "outputs/prioritised_review_queue.csv"),  # B22
    ("Check: P1 + P2 + P3 = review queue", '=IF(B20+B21+B22=B18,"OK","CHECK")', "@", "Formula"),      # B23
    ("Model ROC AUC (held-out 20%)", float(model["heldout_roc_auc"]), "0.000", "outputs/model_metrics.csv"),          # B24
    ("ROC AUC with baseline flag only", float(model["flag_only_roc_auc"]), "0.000", "outputs/model_metrics.csv"),     # B25
    ("Denials caught in riskiest 10% of requests", float(model["top10_denial_capture"]), "0.0%", "outputs/model_metrics.csv"),  # B26
    ("Denials caught in riskiest 20% of requests", float(model["top20_denial_capture"]), "0.0%", "outputs/model_metrics.csv"),  # B27
    ("Departments assessed (50+ requests)", "=COUNTA('Department Summary'!A5:A1000)", "#,##0", "Formula"),           # B28
    ("Departments with at least 2x the overall denial rate", "=COUNTIF('Department Summary'!E5:E1000,\">=\"&2*B8)", "#,##0", "Formula"),  # B29
    ("Highest department denial rate", "=MAX('Department Summary'!E5:E1000)", "0.0%", "Formula"),    # B30
    ("Department with highest denial rate", "=INDEX('Department Summary'!A5:A1000,MATCH(B30,'Department Summary'!E5:E1000,0))", "0", "Formula"),  # B31
    ("Managers assessed (10+ team requests)", "=COUNTA('Manager Summary'!A5:A5000)", "#,##0", "Formula"),             # B32
    ("Most unusual approved access on one manager's team", "=MAX('Manager Summary'!C5:C5000)", "#,##0", "Formula"),  # B33
    ("Manager with most unusual approved access", "=INDEX('Manager Summary'!A5:A5000,MATCH(B33,'Manager Summary'!C5:C5000,0))", "0", "Formula"),  # B34
    ("  team requests for that manager", "=INDEX('Manager Summary'!B5:B5000,MATCH(B33,'Manager Summary'!C5:C5000,0))", "#,##0", "Formula"),  # B35
]
for col, header in enumerate(["Metric", "Value", "Source"], start=1):
    cell = km.cell(row=4, column=col, value=header)
    cell.font, cell.fill, cell.alignment, cell.border = header_font, header_fill, center, border
for i, (label, value, fmt, source) in enumerate(metrics, start=5):
    km.cell(row=i, column=1, value=label).font = body_font
    v = km.cell(row=i, column=2, value=value)
    v.number_format = fmt
    is_formula = isinstance(value, str) and value.startswith("=")
    v.font = body_font if is_formula else input_font
    km.cell(row=i, column=3, value=source).font = subtitle_font
    for c in range(1, 4):
        km.cell(row=i, column=c).border = border
km.column_dimensions["A"].width = 52
km.column_dimensions["B"].width = 14
km.column_dimensions["C"].width = 40
km.freeze_panes = "A5"

# =====================================================================
# Sheet 3: Risk Register
# =====================================================================
rr = wb.create_sheet("Risk Register")
add_title(rr, "Risk Register", "Score = Likelihood x Impact (1-25). Critical 15-25, High 10-14, Medium 5-9, Low 1-4. Evidence text pulls live numbers from Key Metrics.")
K = "'Key Metrics'!"
risks = [
    ["R-01", "Excess access outside role needs (least privilege)",
     "Employees hold access that no one else in their department uses.",
     f'=TEXT({K}B18,"#,##0")&" approved grants sit outside the department baseline ("&TEXT({K}B19,"0.0%")&" of all requests). Requests like these are denied "&TEXT({K}B15,"0.0")&"x more often."',
     5, 4, "C-02; C-03", "G-01", "T-01"],
    ["R-02", "Highest-risk grants not reviewed first",
     "Without a ranking, reviewers spend time on low-risk access while risky grants stay open.",
     f'=TEXT({K}B20,"#,##0")&" grants scored P1. Reviewing the riskiest 10% of requests catches "&TEXT({K}B26,"0.0%")&" of denials (model AUC "&TEXT({K}B24,"0.00")&")."',
     4, 5, "C-03; C-06", "G-02", "T-02"],
    ["R-03", "Inconsistent approval rules across departments",
     "Some departments deny far more often than others, so access rules are unclear or applied differently.",
     f'=TEXT({K}B29,"0")&" of "&TEXT({K}B28,"0")&" departments deny at least 2x the company rate of "&TEXT({K}B8,"0.0%")&". Highest: Dept "&{K}B31&" at "&TEXT({K}B30,"0.0%")&"."',
     4, 3, "C-01; C-02", "G-03", "T-03"],
    ["R-04", "Unusual access concentrated under a few managers",
     "A small number of teams hold a large share of unusual access, which points to weak manager oversight.",
     f'="Manager "&{K}B34&"\'s team: "&TEXT({K}B33,"0")&" of "&TEXT({K}B35,"0")&" requests are approved access outside the baseline."',
     3, 4, "C-03", "G-04", "T-04"],
    ["R-05", "No record of who approved each request",
     "Separation of duties (requester is not the approver) cannot be proven without an approver field.",
     '="The dataset has no approver ID or approval date, so separation of duties cannot be tested."',
     4, 4, "C-04; C-05", "G-05", "T-05"],
    ["R-06", "Access not removed when people move or leave",
     "Leavers and movers can keep old access (orphaned or stale accounts).",
     '="No start, move or leave dates are in the data, so leaver and mover checks cannot be run."',
     3, 5, "C-01", "G-06", "T-06"],
    ["R-07", "Small departments outside the baseline check",
     "Departments with few requests have no reliable baseline, so unusual access there goes unflagged.",
     f'=TEXT({K}B16,"#,##0")&" requests ("&TEXT({K}B17,"0.0%")&") come from departments with under 50 requests and are not assessed."',
     3, 3, "C-02; C-06", "G-07", "T-07"],
]
rows = []
for i, r in enumerate(risks, start=5):
    rows.append([r[0], r[1], r[2], r[3], r[4], r[5], f"=E{i}*F{i}",
                 f'=IF(G{i}>=15,"Critical",IF(G{i}>=10,"High",IF(G{i}>=5,"Medium","Low")))',
                 r[6], r[7], r[8], "Access Governance Lead", "Open"])
last = add_table(rr, 4, ["Risk ID", "Risk Title", "Description", "Evidence (from analysis)", "Likelihood (1-5)",
                         "Impact (1-5)", "Score", "Level", "Control ID(s)", "Gap ID", "Treatment ID", "Risk Owner", "Status"],
                 rows, [8, 30, 38, 52, 11, 9, 8, 10, 12, 8, 11, 20, 11])
for i in range(5, last + 1):
    rr.row_dimensions[i].height = 62
    rr.cell(row=i, column=5).font = input_font
    rr.cell(row=i, column=6).font = input_font
    for c in (5, 6, 7, 8):
        rr.cell(row=i, column=c).alignment = center
add_level_colors(rr, f"H5:H{last}")
dv = DataValidation(type="whole", operator="between", formula1="1", formula2="5", allow_blank=False)
rr.add_data_validation(dv)
dv.add(f"E5:F{last}")
dv_status = DataValidation(type="list", formula1='"Open,In Progress,Mitigated,Accepted,Closed"')
rr.add_data_validation(dv_status)
dv_status.add(f"M5:M{last}")
RISK_LAST = last

# =====================================================================
# Sheet 4: Control Mapping
# =====================================================================
cm = wb.create_sheet("Control Mapping")
add_title(cm, "Control Mapping | NIST SP 800-53 Rev. 5",
          "What each control expects, what the data shows, and the assessed status. Status is based only on evidence available in this dataset.")
controls = [
    ["C-01", "AC-2", "Account Management", "Accounts are approved, created, changed and removed through a defined process; access is removed when people move or leave.",
     "Approve/deny decisions are recorded for every request. No join, move or leave dates, so removal of access cannot be tested.", "Partially Effective", "R-03; R-06"],
    ["C-02", "AC-6", "Least Privilege", "Users only get the access needed for their role.",
     '=TEXT(\'Key Metrics\'!B18,"#,##0")&" approved grants fall outside the department baseline."', "Not Effective", "R-01; R-03; R-07"],
    ["C-03", "AC-6(7)", "Review of User Privileges", "Privileges are reviewed on a set schedule and unneeded access is removed.",
     "No evidence of periodic review. Unusual access is concentrated on a few teams. A ranked review queue now exists (this project).", "Not Effective", "R-01; R-02; R-04"],
    ["C-04", "AC-5", "Separation of Duties", "The person asking for access is not the person approving it.",
     "Approver is not recorded, so this cannot be tested.", "Not Verified", "R-05"],
    ["C-05", "AU-3", "Content of Audit Records", "Audit records show what happened, when, and who did it.",
     "Records show the decision but not the approver or the date.", "Partially Effective", "R-05"],
    ["C-06", "CA-7", "Continuous Monitoring", "Control performance is monitored with defined metrics and reported to management.",
     '="Risk model (AUC "&TEXT(\'Key Metrics\'!B24,"0.00")&") and dashboard built as a monitoring prototype. Not yet run on a schedule."', "Partially Effective", "R-02; R-07"],
]
last = add_table(cm, 4, ["Control ID", "NIST Ref", "Control Name", "What the control expects", "What the data shows", "Assessed Status", "Related Risk(s)"],
                 controls, [10, 10, 24, 46, 52, 18, 16])
for i in range(5, last + 1):
    cm.row_dimensions[i].height = 48
dv_ctrl = DataValidation(type="list", formula1='"Effective,Partially Effective,Not Effective,Not Verified"')
cm.add_data_validation(dv_ctrl)
dv_ctrl.add(f"F5:F{last}")
status_fills = {"Effective": "C6E0B4", "Partially Effective": "FFE699", "Not Effective": "F4B183", "Not Verified": "D9D9D9"}
for status, color in status_fills.items():
    cm.conditional_formatting.add(f"F5:F{last}", CellIsRule(operator="equal", formula=[f'"{status}"'], fill=PatternFill("solid", fgColor=color)))
CTRL_LAST = last

# =====================================================================
# Sheet 5: Gap Assessment
# =====================================================================
ga = wb.create_sheet("Gap Assessment")
add_title(ga, "Gap Assessment", "A gap is the difference between what a control expects and what the evidence shows.")
gaps = [
    ["G-01", "Access outside role needs is approved without a check against peers", "C-02", "R-01", "High", "T-01"],
    ["G-02", "No risk-based order for access reviews", "C-03; C-06", "R-02", "High", "T-02"],
    ["G-03", "No standard access rules (role-to-resource list) per department", "C-01; C-02", "R-03", "Medium", "T-03"],
    ["G-04", "Managers are not asked to certify their team's access", "C-03", "R-04", "Medium", "T-04"],
    ["G-05", "Approver and approval date are not captured", "C-04; C-05", "R-05", "High", "T-05"],
    ["G-06", "No HR feed of joiners, movers and leavers to compare against access", "C-01", "R-06", "High", "T-06"],
    ["G-07", "Small departments have no baseline to compare against", "C-02; C-06", "R-07", "Low", "T-07"],
]
rows = []
for i, g in enumerate(gaps, start=5):
    rows.append([g[0], g[1], g[2], g[3],
                 f"=INDEX('Risk Register'!$H$5:$H${RISK_LAST},MATCH(D{i},'Risk Register'!$A$5:$A${RISK_LAST},0))",
                 g[4], g[5]])
last = add_table(ga, 4, ["Gap ID", "Gap", "Control ID(s)", "Risk ID", "Risk Level (linked)", "Priority", "Treatment ID"],
                 rows, [8, 60, 14, 9, 16, 10, 12])
for i in range(5, last + 1):
    ga.cell(row=i, column=5).font = link_font
    ga.row_dimensions[i].height = 30
add_level_colors(ga, f"E5:E{last}")
dv_pri = DataValidation(type="list", formula1='"High,Medium,Low"')
ga.add_data_validation(dv_pri)
dv_pri.add(f"F5:F{last}")
GAP_LAST = last

# =====================================================================
# Sheet 6: Remediation Plan
# =====================================================================
rp = wb.create_sheet("Remediation Plan")
add_title(rp, "Remediation Plan", "Planned fixes. Owners and target dates are illustrative.")
plans = [
    ["T-01", "Review approved grants outside the baseline", "Work through the review queue: confirm business need or remove access. Start with P1.", "G-01", "R-01", "Access Governance Lead", date(2027, 1, 31), "In Progress"],
    ["T-02", "Rank reviews by risk score", "Use the model score to set P1/P2/P3. Review P1 within 30 days, P2 within 90 days.", "G-02", "R-02", "Risk Analytics", date(2027, 1, 15), "In Progress"],
    ["T-03", "Define role-based access rules", "Turn each department's common resources into an approved role-to-resource list (RBAC).", "G-03", "R-03", "IAM Team + Department Heads", date(2027, 3, 31), "Not Started"],
    ["T-04", "Quarterly manager access certification", "Managers confirm or remove each team member's access every quarter; start with the top 10 teams.", "G-04", "R-04", "Line Managers", date(2027, 3, 31), "Not Started"],
    ["T-05", "Capture approver and approval date", "Add approver ID and timestamp to the access request system; block self-approval.", "G-05", "R-05", "IAM Team", date(2027, 2, 28), "Not Started"],
    ["T-06", "Connect HR joiner/mover/leaver data", "Compare HR status to active access weekly; remove access within 1 business day of leaving.", "G-06", "R-06", "IAM Team + HR", date(2027, 4, 30), "Not Started"],
    ["T-07", "Cover small departments", "Use the wider role family as the baseline when a department has under 50 requests.", "G-07", "R-07", "Risk Analytics", date(2027, 2, 15), "Not Started"],
]
last = add_table(rp, 4, ["Treatment ID", "Action", "Planned Steps", "Gap ID", "Risk ID", "Owner", "Target Date", "Status"],
                 plans, [12, 36, 60, 8, 8, 26, 13, 13])
for i in range(5, last + 1):
    rp.cell(row=i, column=7).number_format = "dd-mmm-yyyy"
    rp.row_dimensions[i].height = 32
dv_plan = DataValidation(type="list", formula1='"Not Started,In Progress,Complete,Overdue"')
rp.add_data_validation(dv_plan)
dv_plan.add(f"H5:H{last}")
PLAN_LAST = last

# =====================================================================
# Sheet 7: Evidence Tracker
# =====================================================================
et = wb.create_sheet("Evidence Tracker")
add_title(et, "Evidence Tracker", "What proof each control needs, where it is, and whether it is available.")
evidence = [
    ["E-01", "Prioritised review queue", "C-02; C-03", "T-01", "outputs/prioritised_review_queue.csv", "Risk Analytics", "Available"],
    ["E-02", "Department access baseline (SQL)", "C-02", "T-01; T-03", "sql/02_access_baseline.sql", "Risk Analytics", "Available"],
    ["E-03", "Model validation results (AUC, capture rates)", "C-06", "T-02", "outputs/model_metrics.csv; images/4-5", "Risk Analytics", "Available"],
    ["E-04", "Department and manager summaries", "C-01; C-03", "T-03; T-04", "outputs/department_summary.csv; outputs/manager_summary.csv", "Risk Analytics", "Available"],
    ["E-05", "Signed quarterly manager certifications", "C-03", "T-04", "Access review system export", "Line Managers", "Pending"],
    ["E-06", "Approver ID and timestamp for each request", "C-04; C-05", "T-05", "Access request system log", "IAM Team", "Not Available"],
    ["E-07", "HR joiner/mover/leaver report", "C-01", "T-06", "HR system export", "HR", "Not Available"],
    ["E-08", "Access review procedure", "C-03", "T-01", "deliverables/Access_Review_Procedure.docx", "Access Governance Lead", "In Progress"],
]
last = add_table(et, 4, ["Evidence ID", "Evidence Item", "Control ID(s)", "Treatment ID(s)", "Location / Source", "Evidence Owner", "Status"],
                 evidence, [11, 40, 13, 14, 52, 22, 14])
dv_ev = DataValidation(type="list", formula1='"Available,In Progress,Pending,Not Available"')
et.add_data_validation(dv_ev)
dv_ev.add(f"G5:G{last}")
EV_LAST = last

# =====================================================================
# Sheet 8: Heat Map
# =====================================================================
hm = wb.create_sheet("Heat Map")
add_title(hm, "Risk Heat Map | Likelihood x Impact", "Each cell counts the risks in the Risk Register with that likelihood and impact. Colours show the risk level of the cell.")
hm["B4"] = "Impact →"
hm["B4"].font = bold_font
impact_labels = ["1 Negligible", "2 Minor", "3 Moderate", "4 Major", "5 Severe"]
likelihood_labels = {5: "5 Almost Certain", 4: "4 Likely", 3: "3 Possible", 2: "2 Unlikely", 1: "1 Rare"}
for j, label in enumerate(impact_labels, start=3):
    c = hm.cell(row=5, column=j, value=label)
    c.font, c.fill, c.alignment, c.border = header_font, header_fill, center, border
c = hm.cell(row=5, column=2, value="Likelihood ↓")
c.font, c.fill, c.alignment, c.border = header_font, header_fill, center, border
for i, lik in enumerate([5, 4, 3, 2, 1], start=6):
    c = hm.cell(row=i, column=2, value=likelihood_labels[lik])
    c.font, c.fill, c.alignment, c.border = header_font, header_fill, center, border
    for j, imp in enumerate([1, 2, 3, 4, 5], start=3):
        score = lik * imp
        level = "Critical" if score >= 15 else "High" if score >= 10 else "Medium" if score >= 5 else "Low"
        cell = hm.cell(row=i, column=j,
                       value=f"=COUNTIFS('Risk Register'!$E$5:$E${RISK_LAST},{lik},'Risk Register'!$F$5:$F${RISK_LAST},{imp})")
        cell.fill = LEVEL_FILLS[level]
        cell.font = Font(name=FONT, size=16, bold=True, color="FFFFFF" if level == "Critical" else "000000")
        cell.alignment = center
        cell.border = border
        cell.number_format = '0;-0;""'
    hm.row_dimensions[i].height = 48
hm.column_dimensions["A"].width = 3
hm.column_dimensions["B"].width = 20
for j in range(3, 8):
    hm.column_dimensions[get_column_letter(j)].width = 15
hm["B12"] = "Legend: Critical 15-25 | High 10-14 | Medium 5-9 | Low 1-4. Blank cell = no risks."
hm["B12"].font = subtitle_font

# =====================================================================
# Sheet 9: Department Summary and Sheet 10: Manager Summary (supporting data)
# =====================================================================
ds = wb.create_sheet("Department Summary")
add_title(ds, "Department Summary", "Departments with 50+ requests, highest denial rate first. Source: outputs/department_summary.csv (sql/01_department_summary.sql).")
rows = [[int(r.department), int(r.total_requests), int(r.approved), int(r.denied), float(r.denial_rate)] for r in departments.itertuples()]
last = add_table(ds, 4, ["Department ID", "Total Requests", "Approved", "Denied", "Denial Rate"], rows, [15, 15, 12, 10, 12])
for i in range(5, last + 1):
    for c in range(1, 5):
        ds.cell(row=i, column=c).font = input_font
    ds.cell(row=i, column=5).font = input_font
    ds.cell(row=i, column=5).number_format = "0.0%"
    for c in range(2, 5):
        ds.cell(row=i, column=c).number_format = "#,##0"

ms = wb.create_sheet("Manager Summary")
add_title(ms, "Manager Summary", "Managers with 10+ team requests, most approved unusual access first. MGR_ID is the employee's manager, not necessarily the approver. Source: outputs/manager_summary.csv.")
rows = [[int(r.manager_id), int(r.team_requests), int(r.unusual_approved), float(r.unusual_approved_share)] for r in managers.itertuples()]
last = add_table(ms, 4, ["Manager ID", "Team Requests", "Approved Outside Baseline", "Share of Team Requests"], rows, [13, 15, 24, 22])
for i in range(5, last + 1):
    for c in range(1, 5):
        ms.cell(row=i, column=c).font = input_font
    ms.cell(row=i, column=4).number_format = "0.0%"

# =====================================================================
# Sheet 11: Dashboard (placed second)
# =====================================================================
db = wb.create_sheet("Dashboard", 1)
add_title(db, "Executive Dashboard | Access Review & Controls", "Every value on this page is a formula linked to the other sheets.")


def kpi(cell_label, cell_value, label, formula, fmt):
    db[cell_label] = label
    db[cell_label].font = Font(name=FONT, size=9, color="595959")
    db[cell_label].alignment = center
    db[cell_value] = formula
    db[cell_value].font = Font(name=FONT, size=18, bold=True, color=NAVY)
    db[cell_value].number_format = fmt
    db[cell_value].alignment = center


kpi("A4", "A5", "Access requests", f"={K}B5", "#,##0")
kpi("B4", "B5", "Denial rate", f"={K}B8", "0.0%")
kpi("C4", "C5", "Grants to review", f"={K}B18", "#,##0")
kpi("D4", "D5", "P1 - review first", f"={K}B20", "#,##0")
kpi("E4", "E5", "Outside vs within baseline", f"={K}B15", '0.0"x riskier"')
kpi("F4", "F5", "Model ROC AUC", f"={K}B24", "0.00")
for col in "ABCDEF":
    db.column_dimensions[col].width = 22
db.row_dimensions[5].height = 34


def small_table(top_row, left_col, title, headers, rows, formats):
    t = db.cell(row=top_row, column=left_col, value=title)
    t.font = Font(name=FONT, size=11, bold=True, color=NAVY)
    for j, h in enumerate(headers):
        c = db.cell(row=top_row + 1, column=left_col + j, value=h)
        c.font, c.fill, c.alignment, c.border = header_font, header_fill, center, border
    for i, row in enumerate(rows):
        for j, value in enumerate(row):
            c = db.cell(row=top_row + 2 + i, column=left_col + j, value=value)
            c.font, c.border = body_font, border
            c.number_format = formats[j]
            c.alignment = Alignment(horizontal="center")


levels = ["Critical", "High", "Medium", "Low"]
small_table(7, 1, "Risks by level", ["Level", "Count"],
            [[lv, f"=COUNTIF('Risk Register'!$H$5:$H${RISK_LAST},A{9 + n})"] for n, lv in enumerate(levels)]
            + [["Total", "=SUM(B9:B12)"]], ["@", "0"])
add_level_colors(db, "A9:A12")

statuses = ["Effective", "Partially Effective", "Not Effective", "Not Verified"]
small_table(7, 3, "Controls by status (NIST)", ["Status", "Count"],
            [[s, f"=COUNTIF('Control Mapping'!$F$5:$F${CTRL_LAST},C{9 + n})"] for n, s in enumerate(statuses)]
            + [["Total", "=SUM(D9:D12)"]], ["@", "0"])

ev_status = ["Available", "In Progress", "Pending", "Not Available"]
small_table(7, 5, "Evidence by status", ["Status", "Count"],
            [[s, f"=COUNTIF('Evidence Tracker'!$G$5:$G${EV_LAST},E{9 + n})"] for n, s in enumerate(ev_status)]
            + [["Total", "=SUM(F9:F12)"]], ["@", "0"])

small_table(15, 1, "Review queue by priority", ["Priority", "Grants"],
            [["P1 - Review first", f"={K}B20"], ["P2 - Review this quarter", f"={K}B21"],
             ["P3 - Routine review", f"={K}B22"], ["Total", "=SUM(B17:B19)"]], ["@", "#,##0"])

plan_status = ["Not Started", "In Progress", "Complete", "Overdue"]
small_table(15, 3, "Remediation by status", ["Status", "Count"],
            [[s, f"=COUNTIF('Remediation Plan'!$H$5:$H${PLAN_LAST},C{17 + n})"] for n, s in enumerate(plan_status)]
            + [["Total", "=SUM(D17:D20)"]], ["@", "0"])

small_table(15, 5, "Gaps by priority", ["Priority", "Count"],
            [[p, f"=COUNTIF('Gap Assessment'!$F$5:$F${GAP_LAST},E{17 + n})"] for n, p in enumerate(["High", "Medium", "Low"])]
            + [["Total", "=SUM(F17:F19)"]], ["@", "0"])

small_table(23, 1, "Top 5 departments by denial rate", ["Department", "Denial Rate"],
            [[f"='Department Summary'!A{5 + n}", f"='Department Summary'!E{5 + n}"] for n in range(5)], ["0", "0.0%"])
small_table(23, 3, "Top 5 manager teams by unusual access", ["Manager", "Grants Outside Baseline"],
            [[f"='Manager Summary'!A{5 + n}", f"='Manager Summary'!C{5 + n}"] for n in range(5)], ["0", "#,##0"])
small_table(23, 5, "Risk model", ["Measure", "Value"],
            [["ROC AUC (held-out)", f"={K}B24"], ["Baseline flag only", f"={K}B25"],
             ["Denials in riskiest 10%", f"={K}B26"], ["Denials in riskiest 20%", f"={K}B27"]], ["@", "0.000"])
for r in (27, 28):
    db.cell(row=r, column=6).number_format = "0.0%"

# ---------- apply Arial to anything left on the default font ----------
for sheet in wb.worksheets:
    for row in sheet.iter_rows():
        for cell in row:
            if cell.value is not None and cell.font.name != FONT:
                cell.font = Font(name=FONT, size=cell.font.size or 10, bold=cell.font.bold,
                                 italic=cell.font.italic, color=cell.font.color)
    sheet.sheet_view.showGridLines = False

wb.save(WORKBOOK_FILE)
print("Saved", WORKBOOK_FILE)
