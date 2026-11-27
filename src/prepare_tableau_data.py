"""
Part 4a: Data for the Tableau dashboard.

Writes two small summary files to /tableau:
  - access_summary.csv : request COUNTS by department, manager, baseline status,
                         decision and review priority (no single request rows,
                         so no raw Kaggle data is published)
  - risk_heat_map.csv  : the 25 cells of the 5x5 risk heat map, filled from the
                         Risk Register in the GRC workbook

Needs parts 1-3 first. Run from the project folder:
    python3 src/prepare_tableau_data.py
"""

from pathlib import Path

import pandas as pd
import openpyxl

PROJECT = Path(__file__).resolve().parent.parent
OUT_DIR = PROJECT / "outputs"
TAB_DIR = PROJECT / "tableau"
TAB_DIR.mkdir(exist_ok=True)

# ---------- 1. Access summary ----------
baseline = pd.read_csv(OUT_DIR / "access_baseline.csv")
queue = pd.read_csv(OUT_DIR / "prioritised_review_queue.csv")

data = baseline.merge(queue[["request_id", "priority"]], on="request_id", how="left")
data["priority"] = data["priority"].fillna("Not in review queue")
data["Decision"] = data["ACTION"].map({1: "Approved", 0: "Denied"})
data["Department"] = "Dept " + data["ROLE_DEPTNAME"].astype(str)
data["Manager"] = "Mgr " + data["MGR_ID"].astype(str)

# Top 10 departments by denial rate (100+ requests) and top 10 manager teams
# by approved access outside the baseline. Same rules as the Python charts.
departments = pd.read_csv(OUT_DIR / "department_summary.csv")
top_departments = departments[departments["total_requests"] >= 100].head(10)["department"]
managers = pd.read_csv(OUT_DIR / "manager_summary.csv")
top_managers = managers.head(10)["manager_id"]

data["Top Department"] = data["ROLE_DEPTNAME"].isin(top_departments).map({True: "Top 10", False: "Other"})
data["Top Manager"] = data["MGR_ID"].isin(top_managers).map({True: "Top 10", False: "Other"})

summary = (
    data.groupby(["Department", "Manager", "baseline_status", "Decision", "priority",
                  "Top Department", "Top Manager"])
    .size()
    .reset_index(name="Requests")
    .rename(columns={"baseline_status": "Baseline Status", "priority": "Priority"})
)
summary["Denied"] = (summary["Decision"] == "Denied").astype(int) * summary["Requests"]
summary.to_csv(TAB_DIR / "access_summary.csv", index=False)

# checks: totals must match parts 1 and 2
assert summary["Requests"].sum() == len(baseline)
assert summary["Denied"].sum() == int((baseline["ACTION"] == 0).sum())
assert summary.loc[summary["Priority"] != "Not in review queue", "Requests"].sum() == len(queue)
print(f"access_summary.csv: {len(summary):,} rows, {summary['Requests'].sum():,} requests")

# ---------- 2. Risk heat map ----------
wb = openpyxl.load_workbook(PROJECT / "deliverables" / "Access_Review_GRC_Workbook.xlsx", data_only=True)
ws = wb["Risk Register"]
risks = []
row = 5
while ws.cell(row=row, column=1).value:
    risks.append({"id": ws.cell(row=row, column=1).value,
                  "likelihood": ws.cell(row=row, column=5).value,
                  "impact": ws.cell(row=row, column=6).value})
    row += 1

likelihood_names = {5: "5 Almost certain", 4: "4 Likely", 3: "3 Possible", 2: "2 Unlikely", 1: "1 Rare"}
impact_names = {1: "1 Negligible", 2: "2 Minor", 3: "3 Moderate", 4: "4 Major", 5: "5 Severe"}
cells = []
for lik in range(1, 6):
    for imp in range(1, 6):
        score = lik * imp
        level = "Critical" if score >= 15 else "High" if score >= 10 else "Medium" if score >= 5 else "Low"
        ids = [r["id"] for r in risks if r["likelihood"] == lik and r["impact"] == imp]
        cells.append({
            "Likelihood": lik, "Likelihood Label": likelihood_names[lik],
            "Impact": imp, "Impact Label": impact_names[imp],
            "Score": score, "Level": level,
            "Risk Count": len(ids), "Risk IDs": ", ".join(ids) if ids else " ",
        })
heat = pd.DataFrame(cells)
heat.to_csv(TAB_DIR / "risk_heat_map.csv", index=False)
assert heat["Risk Count"].sum() == len(risks)
print(f"risk_heat_map.csv: {len(heat)} cells, {len(risks)} risks placed")
