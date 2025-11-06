# Excel Lookup Functions Practice

This project contains an Excel workbook that demonstrates different ways to perform data lookups in Excel — using both **VLOOKUP** and **INDEX + MATCH** formulas.

It’s designed as a learning and practice tool for users who want to understand:
- How lookup functions work,
- When to use each one,
- How to troubleshoot common formula errors.

---

## 📂 Workbook Overview

**File:** `excel-lookup-functions-practice.xlsx`

| Sheet Name | Description |
|-------------|--------------|
| **V-Lookup** | Demonstrates the basic use of `VLOOKUP` to search for a value in the first column and return data from another column. Covers the `TRUE` (approximate match) and `FALSE` (exact match) modes. |
| **V-Lookup (2)** | Expands on the first sheet with examples of common `VLOOKUP` errors — such as `#N/A`, incorrect column indexes, and missing absolute references. Also includes corrected examples. |
| **V-Lookup With Match** | Combines `VLOOKUP` with the `MATCH` function to create **dynamic column references** — making formulas flexible and adaptable even when the table structure changes. |
| **Match and Index** | Demonstrates the use of `INDEX` and `MATCH` together for two-way lookups. This method is more powerful and efficient than `VLOOKUP`, especially when looking up both row and column values. |

---

## 🧠 Key Concepts Covered

- Understanding the difference between `VLOOKUP` and `INDEX/MATCH`
- Using `MATCH` to find dynamic positions in rows or columns
- Building flexible formulas that don’t break when columns move
- Avoiding common lookup errors
- Transitioning from static lookups to dynamic, scalable ones

---

## 🧩 Example Formulas

### VLOOKUP Example
=INDEX(B2:J10, MATCH($B$21, $A$2:$A$10, 0), MATCH($C$20, $B$1:$J$1, 0))


## Author
Varrun Vashisht

```excel
=VLOOKUP(A2, B2:D10, 3, FALSE)
