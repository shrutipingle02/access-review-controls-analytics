"""
Part 1: Access analysis.

Loads the Amazon access requests into SQLite, runs the SQL files in /sql,
saves the results to /outputs and draws the charts in /images.

Run from the project folder:
    python3 src/access_analysis.py
"""

import sqlite3
from pathlib import Path

import pandas as pd
import matplotlib.pyplot as plt

PROJECT = Path(__file__).resolve().parent.parent
RAW_FILE = PROJECT / "data" / "raw" / "train.csv"
DB_FILE = PROJECT / "data" / "access.db"
SQL_DIR = PROJECT / "sql"
OUT_DIR = PROJECT / "outputs"
IMG_DIR = PROJECT / "images"

OUT_DIR.mkdir(exist_ok=True)
IMG_DIR.mkdir(exist_ok=True)


def read_sql_file(name):
    return (SQL_DIR / name).read_text()


# 1. Load the raw data into SQLite
requests = pd.read_csv(RAW_FILE)
requests.insert(0, "request_id", range(1, len(requests) + 1))

conn = sqlite3.connect(DB_FILE)
requests.to_sql("access_requests", conn, if_exists="replace", index=False)
print(f"Loaded {len(requests):,} access requests")

# 2. Build the access baseline table
conn.executescript(read_sql_file("02_access_baseline.sql"))

# 3. Run each summary query and save it
departments = pd.read_sql(read_sql_file("01_department_summary.sql"), conn)
tiers = pd.read_sql(read_sql_file("03_baseline_summary.sql"), conn)
review_queue = pd.read_sql(read_sql_file("04_review_queue.sql"), conn)
managers = pd.read_sql(read_sql_file("05_manager_summary.sql"), conn)
baseline = pd.read_sql("SELECT * FROM access_baseline", conn)
conn.close()

departments.to_csv(OUT_DIR / "department_summary.csv", index=False)
tiers.to_csv(OUT_DIR / "baseline_summary.csv", index=False)
review_queue.to_csv(OUT_DIR / "review_queue.csv", index=False)
managers.to_csv(OUT_DIR / "manager_summary.csv", index=False)
baseline.to_csv(OUT_DIR / "access_baseline.csv", index=False)

# 4. Print the key numbers
total = len(requests)
denied = int((requests["ACTION"] == 0).sum())
print(f"Denied: {denied:,} of {total:,} ({denied / total:.1%})")
print("\nDenial rate inside vs outside the department baseline:")
print(tiers.to_string(index=False))
print(f"\nApproved access to review: {len(review_queue):,}")
overall_rate = denied / total
flagged_departments = departments[departments["denial_rate"] >= 2 * overall_rate]
print(f"\nDepartments (50+ requests) with at least double the overall denial rate: {len(flagged_departments)}")
print(flagged_departments.head(10).to_string(index=False))
print("\nTop 10 managers by approved unusual access on their team:")
print(managers.head(10).to_string(index=False))

# 5. Charts

# Chart 1: denial rate inside vs outside the department baseline
tier_order = ["Outside baseline", "Within baseline", "Not assessed (small department)"]
tier_chart = tiers.set_index("baseline_status").loc[tier_order].reset_index()
labels = ["Outside baseline", "Within baseline", "Small dept\n(not assessed)"]
fig, ax = plt.subplots(figsize=(7, 4.5))
bars = ax.bar(labels, tier_chart["denial_rate"] * 100, color=["#b3261e", "#6b8f71", "#b0b0b0"])
for bar, rate, n in zip(bars, tier_chart["denial_rate"], tier_chart["total_requests"]):
    ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 0.2,
            f"{rate:.1%}\n({n:,} requests)", ha="center", va="bottom", fontsize=9)
ax.axhline(overall_rate * 100, color="grey", linestyle="--", linewidth=1)
ax.text(2.45, overall_rate * 100 + 0.2, f"Overall {overall_rate:.1%}", ha="right", fontsize=8, color="grey")
ax.set_title("Access outside the department baseline is denied almost 3x more often")
ax.set_xlabel("Is the resource normal for the employee's department?")
ax.set_ylabel("Denial rate (%)")
ax.set_ylim(0, tier_chart["denial_rate"].max() * 100 + 3)
plt.tight_layout()
plt.savefig(IMG_DIR / "1_denial_rate_by_baseline.png", dpi=150)
plt.close()

# Chart 2: top 10 departments by denial rate (100+ requests)
top_departments = departments[departments["total_requests"] >= 100].head(10).iloc[::-1]
fig, ax = plt.subplots(figsize=(8, 5))
ax.barh("Dept " + top_departments["department"].astype(str), top_departments["denial_rate"] * 100, color="#4a6fa5")
ax.axvline(overall_rate * 100, color="grey", linestyle="--", linewidth=1, label=f"Company average {overall_rate:.1%}")
ax.set_title("Departments with the highest denial rates (100+ requests)")
ax.set_xlabel("Denial rate (%)")
ax.set_ylabel("Department ID")
ax.legend(loc="lower right")
plt.tight_layout()
plt.savefig(IMG_DIR / "2_top_departments_denial_rate.png", dpi=150)
plt.close()

# Chart 3: top 10 managers by approved unusual access
top_managers = managers.head(10).iloc[::-1]
fig, ax = plt.subplots(figsize=(8, 5))
ax.barh("Mgr " + top_managers["manager_id"].astype(str), top_managers["unusual_approved"], color="#7a5c99")
ax.set_title("Managers whose teams hold the most unusual approved access")
ax.set_xlabel("Approved requests outside the department baseline")
ax.set_ylabel("Manager ID")
plt.tight_layout()
plt.savefig(IMG_DIR / "3_top_managers_unusual_access.png", dpi=150)
plt.close()

print("\nSaved outputs to", OUT_DIR)
print("Saved charts to", IMG_DIR)
