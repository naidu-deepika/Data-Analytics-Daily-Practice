# Excel for Data Analytics: Day 2

My second Excel practice project. I worked on **20 sales orders** to learn cell references, named ranges, data cleaning and data validation.
The data is made up for practice.

**File:** `Excel_Day2_Practice.xlsx`

| Sheet | What is inside |
|---|---|
| `Guide` | 14 practice steps |
| `Refs` | Cell references and a multiplication table |
| `Sales` | Messy sales data and my cleaning work |
| `Summary` | Summary formulas, answer checks and data validation |

## Columns (Sales sheet)

| Column | Meaning |
|---|---|
| A: Order ID | Unique number for each order |
| B: Customer Name | Who bought (messy) |
| C: Region | North, South, East or West (messy) |
| D: Product | Item bought |
| E: Order Date (text) | Date stored as text |
| F: Qty | How many units (some are blank) |
| G: Price | Price of one unit (₹) |
| H: Amount | Qty × Price (formula) |
| I: Clean Name | Name without extra spaces (formula) |
| J: Clean Region | Region with correct capitals (formula) |
| K: First Name | Filled using Flash Fill |
| L: Real Date | Text turned into a date (formula) |
| N, O: First, Last | Name split using Text to Columns |

## Formulas I used

### 1. Amount (H2)

```excel
=F2*G2
```

Quantity × Price. Example: 7 × 8,000 = **₹56,000**

### 2. Tax, with an absolute reference (Refs E2)

```excel
=D2*$H$2
```

Amount × tax rate. Example: 150 × 18% = **₹27**

| Reference | When copied |
|---|---|
| `D2` (relative) | Changes to D3, D4, ... |
| `$H$2` (absolute) | Stays on H2 |
| `$A10` (mixed) | Column A stays, row changes |
| `B$9` (mixed) | Row 9 stays, column changes |

> Press **F4** to add the `$` signs.

### 3. Clean names and regions (I2, J2)

```excel
=PROPER(TRIM(B2))
=PROPER(TRIM(C2))
```

`TRIM` removes extra spaces. `PROPER` fixes capitals. Example: `  ravi KUMAR` becomes **Ravi Kumar**

### 4. Text to date (L2)

```excel
=DATEVALUE(E2)
```

Turns `1 Dec 2026` (text) into a real date.

### 5. Summary with named ranges

```excel
=SUM(Amount)
=AVERAGE(Qty)
=COUNT(Qty)
=COUNTA(Sales!A2:A21)
=COUNTBLANK(Qty)
```

| Question | Result |
|---|---|
| Total sales | ₹1,49,600 |
| Average quantity | 3.82 |
| Orders with a quantity | 17 |
| Total orders | 20 |
| Missing quantities | 3 |

> `COUNT` counts numbers. `COUNTA` counts anything filled in.

### 6. Check my answer

```excel
=IF(B2=149600,"Correct","Try again")
```

## Methods

| Task | How to do it |
|---|---|
| Name a range | Select cells → Name Box → type name → Enter |
| Name a range (other way) | Right-click → Define Name |
| Remove duplicates | Data → Remove Duplicates |
| Copy a formula down | Double-click the fill handle |
| Flash Fill | Type one example → `Ctrl + E` |
| Paste only values | Right-click → Paste Special → Values |
| Split a column | Data → Text to Columns → Delimited → Space |
| Format dates | `Ctrl + 1` → Date |
| Drop-down list | Data → Data Validation → List |
| Allow only 1 to 100 | Data → Data Validation → Whole number |

## What I learned from the data

- The biggest order is **ORD103**, worth ₹56,000.
- That one order is about **37%** of all sales.
- **3** orders have no quantity, so their amount shows as 0.
- Each region has **5** orders.

## Still to practise

- Multiplication table with one mixed formula: `=$A10*B$9`
- Name H2 as `TaxRate`
- `=CLEAN(A1)` to remove hidden characters

## Quick revision

Cover the answers and try these.

1. What is a named range?
2. What does `TRIM` do?
3. What is the difference between `COUNT` and `COUNTA`?
4. What does `$A10` lock?

<details>
<summary>Answers</summary>

1. A name that stands for a group of cells.
2. It removes extra spaces.
3. `COUNT` counts numbers; `COUNTA` counts all filled cells.
4. Column A only.

</details>
