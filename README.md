# GSTR-2B reconciliation in Python

Match your purchase register to GSTR-2B invoice by invoice, and get an Excel file that tells you what needs a follow-up.

Every month someone in a finance team spends hours matching books to the GST portal by hand. This script does the matching in seconds, so that the time goes to the review instead.

## What it does

1. Loads the purchase register (books) and the GSTR-2B download (CSV or Excel).
2. Cleans the keys: GSTIN in upper case; invoice numbers without separators or leading zeros, so `INV/0012`, `INV-12` and `inv 12` are treated as the same invoice.
3. Adds up multi-line invoices, then matches on GSTIN + invoice number.
4. Puts every invoice into one of five buckets:

| Bucket | Meaning | Usual action |
|---|---|---|
| Matched | Same invoice, amounts within the tolerance (₹1 by default) | None |
| Value difference | Same invoice, different taxable value or tax | Check the invoice; ask the vendor to amend if needed |
| Rate mismatch | Same invoice, different tax rate | Check HSN/SAC and the rate charged |
| In books only | Booked, not in GSTR-2B | Vendor not filed yet, wrong GSTIN, or ITC at risk: follow up |
| In 2B only | In GSTR-2B, not booked | Missing bill or booked under another number |

5. Writes `reconciliation.xlsx` with a Summary sheet and one sheet per bucket.
6. Runs two control checks: total tax in each source file must equal the total across the buckets. If they don't, the script stops with an error.

## Usage

```bash
pip install -r requirements.txt
python gstr2b_reco.py books.csv gstr2b.csv -o reconciliation.xlsx --tolerance 1
```

Both files need these columns (header names are not case-sensitive):

`gstin, invoice_no, invoice_date, taxable_value, igst, cgst, sgst`

Try it on the sample files:

```bash
python gstr2b_reco.py sample_data/purchase_register_oct2026.csv sample_data/gstr2b_oct2026.csv -o sample_data/reconciliation_oct2026.xlsx
```

```
          Bucket  Invoices  Tax as per books  Tax as per 2B
         Matched         5           41030.0        41030.0
Value difference         1            9600.0         9660.0
   Rate mismatch         1            7200.0         4800.0
   In books only         2            8640.0            0.0
      In 2B only         1               0.0         1260.0
```

## What still needs a person

The script sorts. Someone still has to judge each item in "In books only", "Value difference" and "Rate mismatch": vendor hasn't filed yet, wrong GSTIN, a credit note, or a real ITC risk. Automation removes the matching; the review is still yours.

## Notes

- The sample data is entirely fictional (dummy GSTINs, made-up vendors).
- Invoice-number matching is deliberately simple. If your vendors use very different formats, add a mapping step before matching.
- This is a working aid, not tax advice. Check the current GST rules before acting on any difference.

## Licence

MIT. See `LICENSE`.

Built by [Mahesh Kunder](https://www.linkedin.com/in/mahesh-kunder-4b947b219/).
