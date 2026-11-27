# Access Review & Controls Analytics

**Who has access they probably should not have, and which access should be checked first?**

This project uses 32,769 real employee access requests to find unusual access, rank it by risk,
and turn the findings into a bank-style control review (risk register, controls, gaps, fixes)
with an Excel workbook and a Tableau dashboard.

![Access outside the department baseline is denied almost 3x more often](images/1_denial_rate_by_baseline.png)

## Key findings

| Finding | Number |
| --- | --- |
| Access requests analyzed | 32,769 |
| Overall denial rate | 5.8% (1,897 denied) |
| Denial rate when the access is unusual for the department | 9.9%, vs 3.5% when it is normal (2.8x) |
| Approved grants outside the department baseline (to re-check) | 8,199 (25.0% of all requests) |
| Departments denying at least 2x the company rate | 24 of 179 |
| Risk model, held-out ROC AUC | 0.88 |
| Share of denials in the riskiest 10% of requests | 67% |
| Grants to review first (P1) | 819 |

1. **Unusual access is riskier.** A request is "outside the baseline" when no one else in the same
   department has asked for that resource. These requests are denied almost 3x as often, which
   supports the least privilege idea: access that does not fit the role deserves a second look.
2. **There is too much to review at once.** 8,199 approved grants sit outside the baseline. A simple
   yes/no rule treats them all the same (ROC AUC 0.60 on its own).
3. **A risk score shows where to start.** A logistic regression ranks every request by how much it
   looks like requests that usually get denied. The riskiest 10% of held-out requests hold 67% of
   all denials, so reviewers can start with 819 P1 grants instead of 8,199.
4. **Rules are applied unevenly.** 24 departments deny at least twice the company rate. The highest
   (Dept 118992) denies 37.4% of requests, a sign the access rules there are unclear.

The model ranks access for a person to review. It does not approve or remove access on its own.

## What is in this repo

| Part | What it does | Files |
| --- | --- | --- |
| 1. Access analysis | SQL builds the department baseline, review queue and department/manager summaries | `sql/`, `src/access_analysis.py` |
| 2. Risk model | Logistic regression risk score, P1/P2/P3 review priority | `src/risk_model.py` |
| 3. GRC workbook | Risk register (7 risks), control mapping, gap assessment, remediation plan, evidence tracker, 5x5 heat map, dashboard. All counts are Excel formulas | `src/build_grc_workbook.py`, `deliverables/Access_Review_GRC_Workbook.xlsx` |
| 4. Tableau dashboard | KPIs, baseline comparison, review queue, heat map, top departments and manager teams | `src/prepare_tableau_data.py`, `tableau/` |

## Charts

| | |
| --- | --- |
| ![Top departments](images/2_top_departments_denial_rate.png) | ![Top manager teams](images/3_top_managers_unusual_access.png) |
| ![ROC curve](images/4_model_roc_curve.png) | ![Capture curve](images/5_review_capture_curve.png) |

## Data

[Amazon.com - Employee Access Challenge](https://www.kaggle.com/c/amazon-employee-access-challenge/data) on Kaggle:
real access requests from 2010-2011. Each row has the resource, the employee's manager and role
details (all anonymized IDs), and whether access was approved or denied.

The raw files are **not included** in this repo because of the competition rules. To run the project,
download `train.csv` from Kaggle and put it in `data/raw/`. The Tableau files only contain summary
counts, not individual requests.

## How to run

```bash
pip install -r requirements.txt
python3 src/access_analysis.py       # part 1: SQL analysis and charts 1-3
python3 src/risk_model.py            # part 2: risk model and charts 4-5
python3 src/build_grc_workbook.py    # part 3: Excel workbook
python3 src/prepare_tableau_data.py  # part 4: Tableau data
python3 tableau/build_tableau.py     # part 4: Tableau workbook
```

The Excel workbook is written with formulas. Open it in Excel once so the values calculate.

## Limits

- The data has **no approver**, so separation of duties (requester is not the approver) cannot be tested.
- It has **no start or leave dates**, so it cannot check whether access is removed when people move or leave.
- It is **one snapshot**, so the risk indicators cannot be tracked over time.
- 4,375 requests (13.4%) come from departments with fewer than 50 requests and are not assessed.
- "Manager" is the employee's manager, not the person who approved the request.
- Owners, target dates and control statuses in the GRC workbook are illustrative.

These limits are listed as gaps in the workbook instead of being guessed.

## Tools

Python (pandas, scikit-learn, matplotlib), SQL (SQLite), Excel (openpyxl), Tableau
