# Excel for Data Analytics: Day 1

My first Excel practice project. I worked on **50 sales orders** to learn formulas, tables, sorting and filtering.
The data is made up for practice.

**File:** `Excel_Day1_Practice.xlsx`

| Sheet | What is inside |
|---|---|
| `Tasks` | 12 exercises and my answers |
| `Data` | Sales data, formulas and the Excel table |

## Columns

| Column | Meaning |
|---|---|
| A: Order ID | Unique number for each order |
| B: Order Date | When the order was placed |
| C: Customer | Who bought |
| D: Region | North, South, East or West |
| E: Category | Furniture, Stationery or Technology |
| F: Product | Item bought |
| G: Quantity | How many units |
| H: Unit Price | Price of one unit (₹) |
| I: Discount | Price reduction (%) |
| J: Sales | Amount after discount (formula) |
| K: GST | Tax on Sales (formula) |
| M2 | GST rate, 18% (practice value) |

## Formulas I used

### 1. Sales (J2)

```excel
=G2*H2*(1-I2)
```

Quantity × Price × the part I still pay.

Example: 2 × 5,500 × (1 − 10%) = **₹9,900**

> Remember: "10% off" means I pay 90%.

### 2. GST (K2), with an absolute reference

```excel
=J2*$M$2
```

Sales × GST rate. Example: 9,900 × 18% = **₹1,782**

| Reference | When copied down |
|---|---|
| `J2` (relative) | Changes to J3, J4, ... |
| `$M$2` (absolute) | Stays on M2 |

> `$` is like a pin on a map. Press **F4** to add it.

### 3. Count South orders

```excel
=COUNTIF(D2:D51,"South")
```

Counts rows where Region is South. Result: **11**

### 4. Count Technology orders above ₹10,000

```excel
=COUNTIFS(E2:E51,"Technology",J2:J51,">10000")
```

`COUNTIF` checks one condition. `COUNTIFS` checks many, and a row must pass **all** of them. Result: **10**

### 5. Total Row

```excel
=SUBTOTAL(109,Table1[Sales])
=SUBTOTAL(109,Table1[GST])
```

`109` means "add only the visible rows", so the total changes when I filter.

| Total | Value |
|---|---|
| Sales | ₹17,64,775 |
| GST | ₹3,17,659.50 |

## Methods

| Task | How to do it |
|---|---|
| Jump to the last row | `Ctrl + ↓` |
| Go back to A1 | `Ctrl + Home` |
| Freeze headers | View → Freeze Panes → Freeze Top Row |
| Format dates | `Ctrl + 1` → Custom → `dd-mmm-yyyy` |
| Format money and discount | `Ctrl + 1` → Currency ₹; Home → % |
| Fix `#####` | Double-click the column border |
| Copy a formula down | Double-click the fill handle |
| Make a table | `Ctrl + T` |
| Sort | Click ▼ on the header → Largest to Smallest |
| Sort by two columns | Data → Sort → Add Level |
| Filter | Click ▼ → tick the values |
| Number filter | Click ▼ → Number Filters → Greater Than |
| Clear filters | Data → Clear |
| Total Row | Table Design → Total Row |

## What I learned from the data

- The biggest order is **ORD1047**, worth ₹3,60,000.
- That one order is about **20%** of all sales.
- There are **11** orders from the South region.

## Quick revision

Cover the answers and try these.

1. What does `$M$2` mean?
2. Why do we write `(1-I2)`?
3. What is the difference between `COUNTIF` and `COUNTIFS`?
4. Why use `SUBTOTAL` instead of `SUM` in a table?

<details>
<summary>Answers</summary>

1. The cell stays fixed when the formula is copied.
2. It gives the part of the price paid after the discount.
3. One condition versus many conditions.
4. It ignores rows hidden by a filter.

</details>
