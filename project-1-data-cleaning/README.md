# Data Cleaning & Preparation - DecodeLabs Industrial Training Kit (Project 1)

**Track:** Data Analytics | **Batch:** 2026 | **Author:** Dhiraj Surushe

Cleaning a raw e-commerce orders dataset (1,200 rows x 14 columns) into a reliable source of truth, following the DecodeLabs Project 1 brief: handle missing values, remove duplicates, correct data formats and prove integrity.

## Results

| Check | Result |
|---|---|
| Duplicate OrderIDs | 0 |
| Duplicate TrackingNumbers | 0 |
| Incorrectly formatted dates | 0 |
| Blank cells remaining | 0 |
| Rows where TotalPrice != Quantity x UnitPrice | 0 |

## Approach

1. **Missing values:** only `CouponCode` had blanks (309 rows, 25.75%). A blank means no coupon was used, so it was labelled `NO COUPON` instead of imputing the mode, which would invent coupon usage. No rows were dropped.
2. **Duplicates:** checked full-row, `OrderID` and `TrackingNumber` duplicates. None found, so all records were kept. Repeat `CustomerID`s (11 customers with 2 orders) are valid repeat purchases.
3. **Formats:** dates stored as true dates in ISO 8601 (`YYYY-MM-DD`); `UnitPrice`/`TotalPrice` rounded to 2 decimals; text trimmed, Proper Case for categories, upper case for IDs and codes.
4. **Verification:** the `Verification` sheet in the cleaned workbook uses live Excel formulas to prove the zero-error gate.
5. **Documentation:** every change is recorded in `docs/Change_Log.pdf` ("If it isn't documented, it didn't happen").

## Repository structure

```
data/raw/Dataset_for_Data_Analytics.xlsx   original data
data/cleaned/Cleaned_Dataset.xlsx          cleaned data + Verification, Missing_Values_Report, Change_Log sheets
data/cleaned/Cleaned_Dataset.csv           cleaned data as CSV
src/clean_data.py                          reproducible cleaning script (Python / pandas)
docs/Change_Log.pdf                        change log
```

## Run it

```bash
pip install -r requirements.txt
python src/clean_data.py
```

Note: the script writes formulas in the Verification sheet; Excel calculates them when you open the file.

## Tools
Python (pandas, openpyxl), Excel formulas.

## Key learning
Not every blank is an error: understanding what a missing value *means* (here, "no coupon") matters more than applying a default fill.
