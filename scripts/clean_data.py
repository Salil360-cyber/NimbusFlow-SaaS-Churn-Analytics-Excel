"""
Cleans the raw NimbusFlow subscription data (Raw_Data sheet) and writes
data/cleaned_data.csv plus data/cleaning_log.json.

Every rule is applied in code so the counts in the Data_Quality_Log sheet can be reproduced.
Run:  python scripts/clean_data.py
"""
import json
import re
from pathlib import Path

import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
SNAPSHOT = pd.Timestamp("2025-12-31")  # data is treated as collected up to this date
STANDARD_PRICE = {"Basic": 15, "Pro": 45, "Enterprise": 120, "Free Trial": 0}

raw = pd.read_excel(ROOT / "data" / "nimbusflow_subscription_data.xlsx", sheet_name="Raw_Data")
log = {"raw_rows": int(len(raw))}
df = raw.copy()

# counts of problems in the RAW file (before duplicates are removed)
log["raw_price_negative"] = int((raw["MonthlyPrice"] < 0).sum())
log["raw_price_missing"] = int(raw["MonthlyPrice"].isna().sum())
log["raw_logins_outliers_9999"] = int((raw["LoginsLast30Days"] > 100).sum())
for _c in ["AcquisitionChannel", "PaymentMethod", "Industry", "CompanySize", "LastActiveDate"]:
    log[f"raw_missing_{_c}"] = int(raw[_c].isna().sum())
log["raw_active_with_churn_date"] = int(((raw["Status"] == "Active") & raw["ChurnDate"].notna()).sum())

# ---- 1. text standardisation --------------------------------------------------------------
text_cols = ["CustomerName", "Plan", "Country", "AcquisitionChannel", "PaymentMethod", "Industry"]
changed = pd.Series(False, index=df.index)
for c in text_cols:
    before = df[c].astype("string")
    after = before.str.strip().str.replace(r"\s+", " ", regex=True).str.title()
    changed |= (before.notna() & (before != after))
    df[c] = after
df["Country"] = df["Country"].replace({"Uae": "UAE"})
df["PaymentMethod"] = df["PaymentMethod"].replace({"Upi": "UPI", "Paypal": "PayPal"})
log["rows_with_text_fixes"] = int(changed.sum())

# ---- 2. dates ------------------------------------------------------------------------------
def parse_date(x):
    """returns (date, ambiguous). dashes are always dd-mm-yyyy in this file; for slashes,
    a part > 12 decides the order; if both parts are <= 12 the date is ambiguous and we assume dd/mm."""
    if not isinstance(x, str):
        return pd.Timestamp(x), False
    x = x.strip()
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", x):
        return pd.Timestamp(x), False
    a, b, y = map(int, re.split(r"[/-]", x))
    if "-" in x or a > 12:
        return pd.Timestamp(y, b, a), False
    if b > 12:
        return pd.Timestamp(y, a, b), False
    return pd.Timestamp(y, b, a), a != b   # a == b means both readings give the same date

def alt_reading(x):
    """the mm/dd reading of an ambiguous slash date"""
    a, b, y = map(int, x.strip().split("/"))
    return pd.Timestamp(y, a, b)

parsed = df["SignupDate"].map(parse_date)
df["_raw_signup"] = df["SignupDate"]
df["SignupDate"] = parsed.map(lambda t: t[0])
df["_ambiguous"] = parsed.map(lambda t: t[1])

# Ambiguous dates: use dd/mm unless that reading is impossible (signup after the customer's churn date or
# last-active date) and the mm/dd reading fits. Everything else stays dd/mm.
last_seen = df[["ChurnDate", "LastActiveDate"]].min(axis=1)
swap = pd.Series(False, index=df.index)
for i in df.index[df["_ambiguous"]]:
    d1, d2, ls = df.at[i, "SignupDate"], alt_reading(df.at[i, "_raw_signup"]), last_seen.at[i]
    if pd.notna(ls) and d1 > ls and d2 <= ls:
        df.at[i, "SignupDate"] = d2
        swap[i] = True
log["signup_ambiguous_rows_raw"] = int(df["_ambiguous"].sum())
log["signup_ambiguous_resolved_by_other_dates"] = int(swap.sum())
log["signup_stored_as_text"] = int(raw["SignupDate"].map(lambda x: isinstance(x, str)).sum())

# ---- 3. duplicates (same CustomerID) ---------------------------------------------------------
log["duplicate_rows_exact_all_columns"] = int(raw.duplicated().sum())
log["rows_with_repeated_customer_id"] = int(df["CustomerID"].duplicated().sum())
df["_filled"] = df.notna().sum(axis=1)
df = df.sort_values(["CustomerID", "_ambiguous", "_filled"], ascending=[True, True, False])
df = df.groupby("CustomerID", as_index=False, sort=True).first()   # first non-null value per column
log["unique_customers"] = int(len(df))

# ---- 4. price --------------------------------------------------------------------------------
std = df["Plan"].map(STANDARD_PRICE)
log["price_off_standard_kept"] = int(((df["MonthlyPrice"].abs() != std) & df["MonthlyPrice"].notna()).sum())
df["MonthlyPrice"] = df["MonthlyPrice"].abs()
df["MonthlyPrice"] = df["MonthlyPrice"].fillna(std)

# ---- 5. status / churn date conflicts --------------------------------------------------------
future = df["ChurnDate"] > SNAPSHOT          # churn date after the data snapshot: customer was still active
log["churn_date_after_snapshot"] = int(future.sum())
df.loc[future, ["Status", "ChurnDate"]] = ["Active", pd.NaT]

active_with_churn = (df["Status"] == "Active") & df["ChurnDate"].notna()
still_active = active_with_churn & (df["LastActiveDate"] > df["ChurnDate"])
log["active_with_churn_date_but_active_later"] = int(still_active.sum())
df.loc[still_active, "ChurnDate"] = pd.NaT                      # keep Active, drop the wrong date
rest = active_with_churn & ~still_active
df.loc[rest, "Status"] = "Churned"                              # no activity after churn date
log["active_with_churn_date_set_to_churned"] = int(rest.sum())

bad = (df["Status"] == "Churned") & (df["ChurnDate"] < df["SignupDate"])
log["churn_before_signup"] = int(bad.sum())
log["churn_before_signup_ids"] = df.loc[bad, "CustomerID"].tolist()

# ---- 6. logins outliers ----------------------------------------------------------------------
ok = df["LoginsLast30Days"] <= 100
median_logins = int(df.loc[ok, "LoginsLast30Days"].median())
log["logins_outliers_9999_final"] = int((~ok).sum())
log["logins_replacement_median"] = median_logins
df["LoginsOutlierFixed"] = np.where(~ok, "Y", "N")
df.loc[~ok, "LoginsLast30Days"] = median_logins

# ---- 7. missing categories -------------------------------------------------------------------
for c in ["AcquisitionChannel", "PaymentMethod", "Industry", "CompanySize"]:
    df[c] = df[c].fillna("Unknown")

df["SignupDateAmbiguous"] = np.where(df["_ambiguous"], "Y", "N")
out = df[["CustomerID", "CustomerName", "SignupDate", "Plan", "MonthlyPrice", "Country", "AcquisitionChannel",
          "PaymentMethod", "Status", "ChurnDate", "LastActiveDate", "LoginsLast30Days", "SupportTicketsRaised",
          "Industry", "CompanySize", "SignupDateAmbiguous", "LoginsOutlierFixed"]]
out.to_csv(ROOT / "data" / "cleaned_data.csv", index=False)
(ROOT / "data" / "cleaning_log.json").write_text(json.dumps(log, indent=2, default=str))
print(json.dumps(log, indent=2, default=str))
print(out.Status.value_counts().to_dict())
