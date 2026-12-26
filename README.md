# NexLevr Data Analyst internship - Beginner track, Task 1

An analysis of a real public sales dataset that answers five questions:

1. Which products sell best?
2. Which months are best?
3. Which regions bring in the most?
4. What is the average order value?
5. How many buyers come back?

The answers are in `answers.xlsx` (sheet **Answers**), with the working behind each one on its own sheet. `analysis.py` is the code that produced them.

## The dataset

**Online Retail** - UCI Machine Learning Repository, dataset 352.

- Source: https://archive.ics.uci.edu/dataset/352/online+retail
- Licence: **CC BY 4.0** (https://creativecommons.org/licenses/by/4.0/)
- What it is: every transaction line from a UK online retailer of giftware, one row per product per invoice, from 01 Dec 2010 to 09 Dec 2011. 541,909 rows, 38 countries, 4,338 customers with an ID.
- Citation: Daqing Chen, Sai Liang Sain, and Kun Guo, "Data mining for the online retail industry: A case study of RFM model-based customer segmentation using data mining", Journal of Database Marketing and Customer Strategy Management, Vol. 19, No. 3, pp. 197-208, 2012.

The dataset is not stored in this repository. `analysis.py` downloads it from UCI into `data/` the first time it runs.

## The five answers

| # | Question | Answer |
|---|----------|--------|
| 1 | Best products | **REGENCY CAKESTAND 3 TIER** (code 22423) - GBP 174,484.74 from 13,879 units across 1,988 orders |
| 2 | Best months | **November 2011** - GBP 1,457,745.53 (December 2011 is not counted: the data stops on 9 December) |
| 3 | Top regions | **United Kingdom** - GBP 8,747,561.66, 85.2% of all revenue. Next: Netherlands 2.8%, EIRE 2.6%, Germany 2.0%, France 1.8% |
| 4 | Average order value | **GBP 519.47** per order (median GBP 302.59) |
| 5 | Repeat buyers | **2,829 of 4,334 customers (65.3%)** ordered more than once, and they are 92.8% of identified-customer revenue |

Totals behind those numbers: GBP 10,271,433.06 of revenue over 19,773 orders.

## How the numbers were made

**Revenue** = `Quantity x UnitPrice`, in GBP (the dataset has no currency column; the retailer is UK-based).

**Orders** = distinct invoice numbers. A line is one product on one invoice.

**Rows removed before analysis** (541,909 raw rows -> 527,758 used):

| Rule | Rows |
|------|------|
| Cancellations (invoice number starts with "C") | 9,288 |
| Quantity of zero or less (returns, stock adjustments) | 10,624 |
| Unit price of zero or less (free lines, missing prices) | 2,517 |
| No product description | 1,454 |
| Not a product: postage, carriage, manual adjustments, bank charges, bad debt, samples, gift vouchers (codes DOT, POST, M, C2, B, S, PADS, AMAZONFEE, BANK CHARGES, gift_*) | 2,346 |

Some rows are counted by more than one rule, so the table adds up to more than the 14,151 rows removed.

**Repeat buyers** only count rows that carry a customer ID: 25% of the raw rows have none (guest and wholesale sales without an account), and they cannot be tied to a buyer.

**Best month** ignores December 2011, which only covers 9 days and would otherwise be compared against full months.

## Files

| File | What it is |
|------|------------|
| `analysis.py` | Downloads the data if needed, cleans it, computes the five answers, writes `answers.xlsx` and `summary.json` |
| `answers.xlsx` | The deliverable spreadsheet: `Answers`, `About_the_data`, then one sheet per question with the working, plus a monthly revenue chart |
| `summary.json` | The same results as machine-readable JSON |
| `requirements.txt` | Python packages needed |

## Rerun it

```bash
pip install -r requirements.txt
python analysis.py
```

Python 3.9 or newer. It takes about 30 seconds, most of it reading the 23 MB Excel file, or downloading it the first time. It rewrites `answers.xlsx` and `summary.json` in the same folder.

## Things worth knowing about this dataset

- **It is one UK retailer**, so the UK is 85% of revenue and the "top regions" answer is really "the home market plus a handful of European wholesale accounts". The Netherlands total comes from 9 customer accounts.
- **Wholesale orders skew the average.** The average order is GBP 519 but the median is GBP 303, and the single largest order is GBP 168,470. The median is the better description of a typical order.
- **Two unusual rows sit near the top of the product list**: "PAPER CRAFT, LITTLE BIRDIE" is 80,995 units on one invoice, and customer 16446 placed 2 orders worth GBP 168,472. Both are real rows in the data, not errors in the code.
- **The data is from 2010-2011**, so nothing here describes current trading.
