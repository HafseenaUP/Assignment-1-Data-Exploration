# Assignment-1-Data-Exploration
This worksheet is a practice set for common Excel formulas. Use it with a product dataset that includes at least these columns:

- **Product ID**
- **Category**
- **Price**

The examples below use an Excel table named `Products` with columns named exactly as shown. If your data is not formatted as a table, replace the structured references with the matching cell ranges.

## 1. Sum, count, and average

Calculate summary values for the product prices:

| Task | Formula |
| --- | --- |
| Total price of all products | `=SUM(Products[Price])` |
| Number of products | `=COUNTA(Products[Product ID])` |
| Average product price | `=AVERAGE(Products[Price])` |

## 2. Minimum and maximum

| Task | Formula |
| --- | --- |
| Lowest price | `=MIN(Products[Price])` |
| Highest price | `=MAX(Products[Price])` |

## 3. Price range with IF

Add a **Price Range** column. In the first data row, enter:

```excel
=IF([@Price]>=500,"High Price","Standard Price")
```

This labels prices of $500 or more as **High Price**; lower prices are **Standard Price**.

## 4. SUMIF and COUNTIF

| Task | Formula |
| --- | --- |
| Total price for Electronics products | `=SUMIF(Products[Category],"Electronics",Products[Price])` |
| Number of products priced below $100 | `=COUNTIF(Products[Price],"<100")` |

## 5. Extract text from Product ID

Add these columns and enter each formula in the first data row. Excel tables automatically fill the formulas down.

| New column | Formula | What it returns |
| --- | --- | --- |
| Day | `=LEFT([@[Product ID]],2)` | First 2 characters |
| Country Code | `=RIGHT([@[Product ID]],2)` | Last 2 characters |
| Month | `=MID([@[Product ID]],4,3)` | 3 characters starting at character 4 (positions 4–6) |

The text formulas assume each Product ID uses a consistent format. They extract characters as written and do not convert them to dates or validate their meaning.
