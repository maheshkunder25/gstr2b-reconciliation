"""Reconcile a purchase register (books) with GSTR-2B, invoice by invoice.

Usage:
    python gstr2b_reco.py books.csv gstr2b.csv -o reconciliation.xlsx [--tolerance 1]

Both inputs need these columns (CSV or Excel):
    gstin, invoice_no, invoice_date, taxable_value, igst, cgst, sgst

Output: one Excel workbook with a Summary sheet and one sheet per bucket:
    Matched, Value difference, Rate mismatch, In books only, In 2B only
"""
import argparse
import re
import sys

import pandas as pd

TAX = ["igst", "cgst", "sgst"]
AMOUNTS = ["taxable_value"] + TAX
REQUIRED = ["gstin", "invoice_no", "invoice_date"] + AMOUNTS


def load(path):
    df = pd.read_excel(path) if str(path).lower().endswith((".xlsx", ".xls")) else pd.read_csv(path)
    df.columns = [c.strip().lower().replace(" ", "_") for c in df.columns]
    missing = [c for c in REQUIRED if c not in df.columns]
    if missing:
        sys.exit(f"{path}: missing columns {missing}")
    df = df[REQUIRED].copy()
    for c in AMOUNTS:
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0).round(2)
    return df


def clean_invoice(x):
    # "INV/0012", "inv-12" and "INV 12" all become "INV12"; "KA/2026/045" = "KA/2026/45"
    # split on separators first, then drop leading zeros in each part
    parts = re.findall(r"[A-Z0-9]+", str(x).upper())
    return "".join(re.sub(r"\d+", lambda d: str(int(d.group())), t) for t in parts)


def prepare(df):
    df = df.copy()
    df["gstin"] = df["gstin"].astype(str).str.strip().str.upper()
    df["key"] = df["gstin"] + "|" + df["invoice_no"].map(clean_invoice)
    df["tax_total"] = df[TAX].sum(axis=1).round(2)
    df["rate_pct"] = (df["tax_total"] / df["taxable_value"].where(df["taxable_value"] != 0) * 100).round(1)
    # several lines of one invoice are added up before matching
    agg = {c: "sum" for c in AMOUNTS + ["tax_total"]}
    agg.update({"gstin": "first", "invoice_no": "first", "invoice_date": "first", "rate_pct": "first"})
    return df.groupby("key", as_index=False).agg(agg)


def reconcile(books, portal, tolerance=1.0):
    b, p = prepare(books), prepare(portal)
    m = b.merge(p, on="key", how="outer", suffixes=("_books", "_2b"), indicator=True)

    def bucket(r):
        if r["_merge"] == "left_only":
            return "In books only"
        if r["_merge"] == "right_only":
            return "In 2B only"
        if abs(r["rate_pct_books"] - r["rate_pct_2b"]) >= 0.5:
            return "Rate mismatch"
        diffs = [abs(r[f"{c}_books"] - r[f"{c}_2b"]) for c in AMOUNTS]
        return "Matched" if max(diffs) <= tolerance else "Value difference"

    m["bucket"] = m.apply(bucket, axis=1)
    for c in AMOUNTS:
        m[f"{c}_diff"] = (m[f"{c}_books"].fillna(0) - m[f"{c}_2b"].fillna(0)).round(2)
    return m.drop(columns="_merge")


def summary(m, books, portal):
    order = ["Matched", "Value difference", "Rate mismatch", "In books only", "In 2B only"]
    rows = []
    for name in order:
        g = m[m["bucket"] == name]
        rows.append({
            "Bucket": name,
            "Invoices": len(g),
            "Tax as per books": round(g["tax_total_books"].fillna(0).sum(), 2),
            "Tax as per 2B": round(g["tax_total_2b"].fillna(0).sum(), 2),
        })
    s = pd.DataFrame(rows)
    # control checks: the buckets must add back to both source files
    tb = round(books[TAX].sum().sum(), 2)
    tp = round(portal[TAX].sum().sum(), 2)
    checks = pd.DataFrame([
        {"Check": "Books tax = sum of buckets", "Source": tb, "Reco": round(s["Tax as per books"].sum(), 2)},
        {"Check": "2B tax = sum of buckets", "Source": tp, "Reco": round(s["Tax as per 2B"].sum(), 2)},
    ])
    checks["OK"] = (checks["Source"] - checks["Reco"]).abs() < 0.01
    return s, checks


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("books")
    ap.add_argument("gstr2b")
    ap.add_argument("-o", "--output", default="reconciliation.xlsx")
    ap.add_argument("--tolerance", type=float, default=1.0, help="rupee difference treated as a match (default 1)")
    a = ap.parse_args()

    books, portal = load(a.books), load(a.gstr2b)
    m = reconcile(books, portal, a.tolerance)
    s, checks = summary(m, books, portal)

    cols = ["gstin_books", "gstin_2b", "invoice_no_books", "invoice_no_2b", "invoice_date_books",
            "invoice_date_2b", "rate_pct_books", "rate_pct_2b"]
    cols += [f"{c}_{side}" for c in AMOUNTS for side in ("books", "2b")] + [f"{c}_diff" for c in AMOUNTS]
    with pd.ExcelWriter(a.output) as xw:
        s.to_excel(xw, sheet_name="Summary", index=False)
        checks.to_excel(xw, sheet_name="Summary", index=False, startrow=len(s) + 3)
        for name in s["Bucket"]:
            m.loc[m["bucket"] == name, cols].to_excel(xw, sheet_name=name, index=False)

    print(s.to_string(index=False))
    print()
    print(checks.to_string(index=False))
    if not checks["OK"].all():
        sys.exit("Control check failed: buckets do not add back to the source files.")
    print(f"\nSaved {a.output}")


if __name__ == "__main__":
    main()
