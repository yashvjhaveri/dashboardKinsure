"""Loads and cleans the Sales Register export. Shared by every dashboard level.

The source file is never modified; all cleaning happens here, in memory.
"""
import numpy as np
import pandas as pd

# Management-only: must never reach the user dashboard.
COMMISSION_COLS = [
    "Com %", "Tot Com in Tsh", "Tot Com in $", "Comm excl VAT", "VAT on Comm.",
    "Comm excl VAT in TZS", "VAT on Comm in TZS",
]
# Hidden until confirmed safe for users (AdminFees looks like broker income;
# C/S sits beside the commission columns and its meaning is unconfirmed).
PENDING_HIDE_COLS = ["AdminFees", "C/S"]

# Excluded from headline totals; will be shown in the Exceptions view later.
EXCLUDE_STATUSES = {"Cancelled", "Reversed"}


PAY_SHORT = {
    "Premium paid by TISS/SWIFT": "TISS / SWIFT",
    "Premium paid through cash deposit in Insurer's bank account": "Cash deposit",
    "Premium paid through Instalment Plan (as agreed between Client and Insurer)": "Instalment plan",
    "Premium paid method Not Available": "Not available",
    "Premium adjusted from the deposit premium to the Insurer.": "Adjusted from deposit",
    "Premium paid through Cheque": "Cheque",
    "Premium being paid through IPF": "Premium finance (IPF)",
    "Premium paid through deduction from a claim": "Claim deduction",
    "Insurer's Complimentary.": "Insurer complimentary",
}


def _reader(path):
    return pd.read_csv if str(path).lower().endswith(".csv") else pd.read_excel


def _find_header_row(path):
    """The export has report-title rows on top; find the row that holds 'Branch'."""
    raw = _reader(path)(path, header=None, nrows=15)
    for i, row in raw.iterrows():
        if "Branch" in [str(v).strip() for v in row.values]:
            return i
    raise ValueError("Header row not found (expected a row containing 'Branch').")


def load_sales_register(path):
    df = _reader(path)(path, header=_find_header_row(path))
    df.columns = [str(c).strip() for c in df.columns]

    # 1. Junk rows (blank / page-break carry-over rows have no Branch).
    df = df.dropna(subset=["Branch"]).copy()

    # 2. Privacy: drop commission and pending-confirmation columns.
    df = df.drop(columns=[c for c in COMMISSION_COLS + PENDING_HIDE_COLS if c in df.columns])

    # 3. Types and small fixes.
    for c in ("DnDate", "Date Posted", "Period_From", "Period_To"):
        df[c] = pd.to_datetime(df[c], errors="coerce")
    df["Dnno"] = df["Dnno"].astype("int64")
    df["Client TIN"] = df["Client TIN"].astype("string").str.strip()
    df["Client VRN"] = df["Client VRN"].astype("string").str.strip().replace({"0": pd.NA})
    df["Login"] = df["Login"].str.strip().str.title()
    df["CNote Type"] = (df["CNote Type"].fillna("Unspecified")
                        .replace({"ENDORSEMNT": "Endorsement"}))

    # 4. Friendly derived fields (TZS columns only; USD rows are already converted).
    df["posted"] = df["Date Posted"]
    df["prem"] = df["Prem in Tshs"]
    # Amtpaid is in the policy currency; convert USD rows so it compares with TZS premium.
    df["paid"] = df["Amtpaid"] * df["Exchange Rate"].where(df["Currency"].eq("USD"), 1)
    df["biz_unit"] = df["Booked on"]
    df["new_renew"] = df["New Policy"].str.startswith("New").map({True: "New cover", False: "Renewal"})
    df["is_coinsurance"] = df["New Policy"].str.contains("Coinsurance")
    df["is_new_client"] = df["New Client"].eq("New Client")
    # Drill-down fields.
    df["group"] = df["Careof"].replace({"General Unit 1": "No group", "General Unit 2": "No group"})
    df["seg"] = df["Client Type"] + ", " + df["is_new_client"].map({True: "new client", False: "existing client"})
    df["expiry_month"] = df["Period_To"].dt.strftime("%Y-%m")
    inv = df["Insurer Invoice"].astype("string").str.strip()
    df["invoice_status"] = np.select(
        [inv.isna().to_numpy(), (inv == "Not Received").fillna(False).to_numpy(dtype=bool)],
        ["Not recorded", "Not received"], "Received")
    df["pay_method"] = df["Payment Method"].astype("string").str.strip().replace(PAY_SHORT)
    df["in_scope"] = ~df["Approval Status"].isin(EXCLUDE_STATUSES)
    return df.reset_index(drop=True)
