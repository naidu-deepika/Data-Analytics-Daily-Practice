# Day 3: Sales Order Analysis (Excel)

## Goal
Clean messy sales order data (practice data) and check profit and shipping.

## Formulas used
| Task | Formula |
|---|---|
| Clean name | =PROPER(TRIM(CLEAN(B2))) |
| Split Order ID | LEFT, MID, RIGHT |
| Full address | =C2&", "&D2&", "&E2 |
| Sales level | =IF(H2>1000,"High",IF(H2>500,"Mid","Low")) |
| Profit margin | =IFERROR(I2/H2,0) |
| Flag and review | IF with AND, OR |
| Shipping time | NETWORKDAYS, DATEDIF |
| Payment due | =EOMONTH(F2,1) |
| Split tags | Data > Text to Columns |

## Problem I faced
I got #NAME? errors because some newer functions did not work in my Excel. I used & and nested IF instead.
