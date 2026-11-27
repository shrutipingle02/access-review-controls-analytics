"""
Part 2: Access risk model.

Trains a logistic regression that predicts whether an access request would be DENIED.
Each approved grant outside the department baseline then gets a risk score, so reviewers
can check the riskiest grants first.

Needs part 1 first (outputs/access_baseline.csv).

Run from the project folder:
    python3 src/risk_model.py
"""

from pathlib import Path

import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
from scipy.sparse import hstack, csr_matrix
from sklearn.preprocessing import OneHotEncoder
from sklearn.linear_model import LogisticRegression
from sklearn.model_selection import train_test_split, cross_val_predict, StratifiedKFold
from sklearn.metrics import roc_auc_score, roc_curve

PROJECT = Path(__file__).resolve().parent.parent
OUT_DIR = PROJECT / "outputs"
IMG_DIR = PROJECT / "images"

ID_COLUMNS = ["RESOURCE", "MGR_ID", "ROLE_ROLLUP_1", "ROLE_ROLLUP_2", "ROLE_DEPTNAME",
              "ROLE_TITLE", "ROLE_FAMILY_DESC", "ROLE_FAMILY", "ROLE_CODE"]

# 1. Load the raw requests and the baseline flags from part 1
raw = pd.read_csv(PROJECT / "data" / "raw" / "train.csv")
raw.insert(0, "request_id", range(1, len(raw) + 1))
baseline = pd.read_csv(OUT_DIR / "access_baseline.csv")
data = raw.merge(
    baseline[["request_id", "baseline_status", "dept_resource_requests", "company_resource_requests"]],
    on="request_id",
)

# Target: 1 = denied, 0 = approved (the model looks for risky requests)
data["denied"] = 1 - data["ACTION"]


# 2. Build the features
#    - every ID column as yes/no columns (one-hot), rare values grouped together
#    - whether the request is outside the department baseline
#    - how common the resource is in the department and in the company (log scale)
def build_features(frame, encoder, fit=False):
    ids = frame[ID_COLUMNS].astype(str)
    one_hot = encoder.fit_transform(ids) if fit else encoder.transform(ids)
    numbers = pd.DataFrame({
        "outside_baseline": (frame["baseline_status"] == "Outside baseline").astype(int),
        "log_dept_resource": np.log1p(frame["dept_resource_requests"]),
        "log_company_resource": np.log1p(frame["company_resource_requests"]),
    })
    return hstack([one_hot, csr_matrix(numbers.values)]).tocsr()


def new_encoder():
    return OneHotEncoder(handle_unknown="infrequent_if_exist", min_frequency=2)


def new_model():
    return LogisticRegression(C=0.5, class_weight="balanced", max_iter=2000)


# 3. Hold out 20% of requests to test the model honestly
train, test = train_test_split(data, test_size=0.2, stratify=data["denied"], random_state=42)

encoder = new_encoder()
X_train = build_features(train, encoder, fit=True)
X_test = build_features(test, encoder)

model = new_model()
model.fit(X_train, train["denied"])
test_scores = model.predict_proba(X_test)[:, 1]

auc = roc_auc_score(test["denied"], test_scores)
print(f"Held-out ROC AUC: {auc:.3f}")

# Simple baseline to beat: only the "outside baseline" flag
flag_auc = roc_auc_score(test["denied"], (test["baseline_status"] == "Outside baseline").astype(int))
print(f"ROC AUC using only the outside-baseline flag: {flag_auc:.3f}")

# How many denials are caught if reviewers check only the riskiest 10% / 20%?
test = test.assign(risk_score=test_scores).sort_values("risk_score", ascending=False)
total_denied = test["denied"].sum()
capture = {}
for share in [0.10, 0.20]:
    top = test.head(int(len(test) * share))
    capture[share] = top["denied"].sum() / total_denied
    print(f"Riskiest {share:.0%} of held-out requests contain {capture[share]:.1%} of denials")

# 4. Score every request without letting the model see its own answer
#    (5-fold: each request is scored by a model trained on the other 80%)
folds = StratifiedKFold(n_splits=5, shuffle=True, random_state=42)
all_scores = np.zeros(len(data))
for train_idx, score_idx in folds.split(data, data["denied"]):
    fold_encoder = new_encoder()
    X_fold = build_features(data.iloc[train_idx], fold_encoder, fit=True)
    fold_model = new_model().fit(X_fold, data["denied"].iloc[train_idx])
    X_score = build_features(data.iloc[score_idx], fold_encoder)
    all_scores[score_idx] = fold_model.predict_proba(X_score)[:, 1]
data["risk_score"] = all_scores.round(4)

# 5. Prioritised review queue: approved grants outside the department baseline
queue = data[(data["ACTION"] == 1) & (data["baseline_status"] == "Outside baseline")].copy()
queue = queue.sort_values("risk_score", ascending=False)
queue["priority"] = "P3 - Routine review"
queue.iloc[: int(len(queue) * 0.30), queue.columns.get_loc("priority")] = "P2 - Review this quarter"
queue.iloc[: int(len(queue) * 0.10), queue.columns.get_loc("priority")] = "P1 - Review first"
queue = queue[["request_id", "RESOURCE", "MGR_ID", "ROLE_DEPTNAME", "ROLE_CODE",
               "dept_resource_requests", "company_resource_requests", "risk_score", "priority"]]
queue.to_csv(OUT_DIR / "prioritised_review_queue.csv", index=False)
data[["request_id", "ACTION", "baseline_status", "risk_score"]].to_csv(OUT_DIR / "risk_scores.csv", index=False)

model_metrics = pd.DataFrame([
    {"metric": "heldout_roc_auc", "value": round(auc, 3)},
    {"metric": "flag_only_roc_auc", "value": round(flag_auc, 3)},
    {"metric": "top10_denial_capture", "value": round(capture[0.10], 3)},
    {"metric": "top20_denial_capture", "value": round(capture[0.20], 3)},
])
model_metrics.to_csv(OUT_DIR / "model_metrics.csv", index=False)

print(f"\nPrioritised review queue: {len(queue):,} approved grants outside the baseline")
print(queue["priority"].value_counts().sort_index().to_string())

# 6. Charts

# Chart 4: ROC curve
fpr, tpr, _ = roc_curve(test["denied"], test["risk_score"])
fig, ax = plt.subplots(figsize=(6, 5))
ax.plot(fpr, tpr, color="#4a6fa5", label=f"Logistic regression (AUC {auc:.2f})")
ax.plot([0, 1], [0, 1], color="grey", linestyle="--", label="Random guess (AUC 0.50)")
ax.set_title("How well the model separates denied from approved requests")
ax.set_xlabel("False positive rate (approved requests flagged)")
ax.set_ylabel("True positive rate (denied requests caught)")
ax.legend(loc="lower right")
plt.tight_layout()
plt.savefig(IMG_DIR / "4_model_roc_curve.png", dpi=150)
plt.close()

# Chart 5: share of denials caught when reviewing the riskiest X% of requests
shares = np.arange(0.05, 1.01, 0.05)
caught = [test.head(int(len(test) * s))["denied"].sum() / total_denied * 100 for s in shares]
fig, ax = plt.subplots(figsize=(7, 4.5))
ax.plot(shares * 100, caught, marker="o", color="#b3261e", label="Review by model risk score")
ax.plot([0, 100], [0, 100], color="grey", linestyle="--", label="Review in random order")
ax.set_title("Reviewing by risk score catches denials much sooner")
ax.set_xlabel("Share of requests reviewed, riskiest first (%)")
ax.set_ylabel("Share of all denials caught (%)")
ax.legend(loc="lower right")
plt.tight_layout()
plt.savefig(IMG_DIR / "5_review_capture_curve.png", dpi=150)
plt.close()

print("\nSaved outputs to", OUT_DIR)
print("Saved charts to", IMG_DIR)
