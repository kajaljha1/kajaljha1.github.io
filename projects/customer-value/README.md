# Customer value analysis (SQL + Python)

> **Demonstration project on real, public data.** The shop is not a client. Its customers appear only as numbers in the published file.

A year of invoices from a UK online gift shop, turned into one page that shows which customers matter, which good ones have gone quiet, and who to contact first.

![The interactive page](screenshots/1_report.png)

To use the page, download [output/customer_report.html](output/customer_report.html) and open it in any browser. Nothing needs installing.

## What it found

- **116 good customers had gone quiet.** They had spent £219,275. The 20 biggest account for almost half of that.
- **Fewer than a third of customers bring in most of the sales.** 1,352 regular customers, 31% of the total, account for 76.5% of the sales that have a customer number.
- **Many buy once.** 1,054 of 4,334 customers ordered once, more than 60 days before the end of the data, and had not come back.

## How customers are grouped

| Group | Rule |
|---|---|
| New | First order in the last 60 days |
| One order | One order, longer ago than that |
| Occasional | Two or three orders |
| Slipping away | Four or more orders, and quiet for more than 60 days and more than twice their own usual gap |
| Regular | Four or more orders, and not slipping away |

These rules are my choice. The page has a slider for the "twice" part, and the list changes with it.

## What was cleaned

| Step | Lines |
|---|---|
| Lines in the file | 541,909 |
| Exact repeats removed | 5,268 |
| Not a product (postage, fees, adjustments) | 2,989 |
| Product lines without a price | 2,480 |
| **Lines used** | **531,172** |

Returns are taken off the sales of the customer who returned them. That leaves net product sales of £9.77 million. Of this, £1.51 million has no customer number, so it is in the totals but in no customer group.

## How it was tested

`scripts/03_test.py` works out every figure again in pandas, without using the SQL. **26,131 of 26,131 figures matched.**

## Limits

- The data shows who went quiet, not why. Some may have closed, or changed to a new customer number.
- It covers December 2010 to 9 December 2011, so anyone who ordered before that looks new in the first month.
- Sales are product sales in pounds. The file has no costs, so nothing here is profit.

## Run it

You need Python with pandas and openpyxl, and the Excel file from the link below. It is not copied here.

1. `python scripts/01_analyse.py "Online Retail.xlsx" work`
2. `python scripts/02_build_page.py`
3. `python scripts/03_test.py work`

## Data source

Chen, D. (2015). *Online Retail* [Dataset]. UCI Machine Learning Repository. https://doi.org/10.24432/C5BW33. Used under the [CC BY 4.0 licence](https://creativecommons.org/licenses/by/4.0/). I cleaned, grouped and summarised it.
