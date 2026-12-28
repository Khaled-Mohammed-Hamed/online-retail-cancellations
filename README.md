# Two orders make up a third of everything this shop cancelled

A UK online gift shop sold products for **£19.64M** in two years, and **£716K** of it was cancelled again (3.65%). Two orders alone are 34% of that. Both were taken back within 16 minutes. Without them the rate is **2.43%**.

![Excel dashboard: sold and cancelled value, cancelled value by month, time to cancellation, products and customers](images/dashboard.png)

Made in Excel with Power Query, the Data Model and DAX, without macros. One Excel sheet holds 1,048,576 rows and this file has 1,067,371 lines, so the data never touches a sheet. The workbook is 7 MB.

- [Workbook](Online%20Retail%20Cancellations.xlsx) with the dashboard. Download it to use the slicers.
- [`queries.m`](queries.m): the Power Query steps as text
- [`measures.dax`](measures.dax): the 14 measures
- [`check.py`](check.py): the same numbers a second time with pandas

## Data

- **Source:** Chen, D. (2012). Online Retail II [Dataset]. UCI Machine Learning Repository. https://doi.org/10.24432/C5CG6D
- **Licence:** CC BY 4.0. The workbook holds a cleaned copy, the steps are below. The raw file is not in this repository.
- **Size:** 1,067,371 invoice lines from 1 December 2009 to 9 December 2011. An invoice number that starts with C is a cancellation.

## Questions and answers

**1. How much is cancelled?**

| | Sold | Cancelled | Rate |
|---|---|---|---|
| All orders | £19,643,862 | £716,463 | 3.65% |
| Without the two biggest | £19,398,208 | £470,809 | 2.43% |

One of the two was 80,995 pieces of a paper craft for £168,470, cancelled after 12 minutes. The other was 74,215 storage jars for £77,184, cancelled after 16 minutes.

**2. How long after the order?**

| Time to cancellation | Share of the value | Without the two biggest |
|---|---|---|
| Within 24 hours | 51% | 25% |
| 2 to 7 days | 11% | 17% |
| 8 to 30 days | 14% | 22% |
| 31 to 90 days | 10% | 15% |
| Over 90 days | 7% | 11% |
| No order found | 7% | 11% |

**3. Which products and customers?**

All of this is without the two biggest orders.

- The cherry lights come first once their seven colours are added up: £17,885 was cancelled by 148 customers, against £49,185 sold (36%). The highest single colour is only fifth on the dashboard. For half of this value I found no order, so part of it was probably sold before the file begins. In 2011 the shop hardly sold them any more (£81).
- The Regency cakestand is the single product with the most cancelled value (£16,545). It is also the one that sells most, and this is 5% of its sales.
- Ten customers make up 28% of the cancelled value. The first one, 15749, was no lost sale: £22,998 of its January orders was cancelled on 18 April 2011, and 12 minutes later the same quantities were booked again at lower prices, for £21,536.

## What I would tell the sales manager

1. Let somebody look at every order line over £10,000 before it is booked. There were four in two years, and three of them were taken back within 16 minutes.
2. Look at products with all their colours together. The cherry lights were the worst case, and a list by product code hides them.
3. Report the rate with and without such orders. In the nine days of December 2011 it is 28%, and nearly all of that is one order.

## How it is built

| Step in Power Query | Lines | Why |
|---|---|---|
| Lines in the file | 1,067,371 | |
| In both sheets | -22,523 | 1 to 9 December 2010 is in both sheets of the file, line by line the same |
| Not a product | -5,813 | Postage, manual entries, discounts, fees, vouchers and tests |
| Price zero or below | -5,973 | They carry no value. Many are corrections of the stock |
| Repeated line | -11,790 | Every column is the same as in another line |
| In the model | 1,021,272 | 17,915 of them are cancellations |

```mermaid
erDiagram
    DimDate ||--o{ Lines : "Date"
    DimProduct ||--o{ Lines : "StockCode"
    DimCustomer ||--o{ Lines : "Customer Key"
```

- One row of `Lines` is one product on one invoice or cancellation.
- The file does not say which order a cancellation belongs to. I take the last order before it by the same customer for the same product with the same quantity. If there is none, I take the last one with a larger quantity.
- `DimCustomer` has one row for each customer and country, because 12 customers bought from two countries.
- The cards and the headline are `CUBEVALUE` formulas that follow the slicers, so the headline is still right when somebody picks one country.
- pandas gives the same totals as the model for all 25 months, 4,739 product codes, 5,875 customers and 46,922 invoices.

## Limits

- Cancelled does not always mean lost, as customer 15749 shows. I did not measure how much was ordered again.
- Manual entries (code M) name no product, so they are left out: £423K booked back and £340K booked. With them the rate is 5.7%. One of the three quick corrections over £10,000 was taken back with such an entry, so its £38,970 is still in my sales.
- 22% of the lines have no customer id. Almost none of them are cancellations, so among the customers with an id the rate is 4.16%.
- That the two biggest orders were typing mistakes is my guess. It fits the quantities and the minutes, but the file does not say so.
- The file has no line numbers, so a repeated line can be a mistake or the same product entered twice. The rate is 3.65% either way.

## How to run it

1. Download the file from [UCI](https://archive.ics.uci.edu/dataset/502/online+retail+ii) and unzip `online_retail_II.xlsx`.
2. Open the workbook in Excel for Windows (I used Excel 2024). Under Data > Queries & Connections, change the query `FolderPath` to your folder.
3. Data > Refresh All. It takes two to three minutes.
4. `python check.py online_retail_II.xlsx "Online Retail Cancellations.xlsx"` compares the workbook with pandas.

---

**Author:** Khaled Hamed ([LinkedIn](https://www.linkedin.com/in/khaled--hamed/))
