# Inventory & Sales Analysis with Excel and Python

![tests](https://github.com/Nati-null/Analysis-on-inventory-sales---Excel-and-Python/actions/workflows/tests.yml/badge.svg)

A hardware distributor with three branches (Lima, Arequipa and Trujillo) gets a sales file in Excel
from each branch every month. The files don't match: different column names, different date formats,
some in Spanish, with duplicates and typos. Putting them together by hand takes time, and it still
doesn't show the important things, like which products are piling up in the warehouse and which
ones are about to run out.

This project does that work with Python. It cleans and combines the files, analyzes sales and stock,
and creates an Excel report that managers can use directly.

> The company (Andes Supply Co.) is fictional and the data is simulated, so the project can be public.
> The data was built to look and behave like real branch exports, including the messy parts.

![Pipeline](images/pipeline.png)

## What I wanted to find out

1. How is each branch doing in sales?
2. Which products bring in most of the money?
3. How much money is stuck in products that aren't selling?
4. Which products are about to run out?

## What I found

- **Sales went up 8.9% in 2025, to $4.03 million.** But only about half of that growth came from selling
  more; the other half came from a 5% price increase in January.
- **Trujillo is selling less than before.** Its revenue went up, but it sold 3% fewer units. The price increase
  is hiding the drop. Arequipa is the branch growing fastest.
- **About 40% of the money in stock ($317K) is in products that are overstocked or not selling.** Keeping
  that stock costs around $70K a year in storage and tied-up cash.
- **At the same time, 67 products are about to run out in at least one branch**, and 24 of them are
  top sellers. Ordering them now costs $113K and avoids losing about $29K in sales.
- **34 products (about a third of the catalog) bring in 80% of sales.**
- All three branches have the same problem: too much of some products and too little of others. That
  suggests orders are placed by habit rather than by the numbers.

## What I recommend

1. Order the products on the reorder list this week, starting with the top sellers.
2. Stop buying the overstocked products until their stock goes down.
3. Sell off the products that haven't sold in 90 days (with promotions, or by returning them to the supplier).
4. Use the reorder points from the report to decide when to buy, instead of buying by habit.
5. Look into why Trujillo is selling fewer units.

## The Excel report

[`reports/Inventory_Sales_Report.xlsx`](reports/Inventory_Sales_Report.xlsx) has:

- **Summary:** main numbers, findings and charts.
- **Assumptions:** settings you can change, like the service level. If you change one, the whole report recalculates.
- **Monthly** and **Branches:** sales by month, branch and category.
- **SKU Classes** and **ABC-XYZ:** which products matter most, and how steady their sales are.
- **Inventory:** every product in every branch, with its status (reorder, overstock, not selling, or OK).
- **Reorder List:** what to buy and how much.
- **Data Quality:** what was cleaned in the data.

All calculations in the report are Excel formulas, not fixed numbers.

## Cleaning the data

| Problem found | Rows | What I did |
|---|---:|---|
| Product codes with extra spaces or lowercase letters | 3,443 | Fixed them |
| Missing prices | 1,108 | Filled in with the usual price for that product |
| Duplicate rows | 888 | Removed them |
| Returns (negative quantities) | 662 | Kept them, marked as returns |
| Quantities that look like typos (e.g. 500 instead of 5) | 160 | Set aside for review |
| Product codes that don't exist in the catalog | 122 | Set aside for review |
| "TOTAL" rows at the bottom of sheets | 24 | Removed them |

Rows that were set aside are saved in `data/processed/exceptions.csv`, so nothing gets lost.

## How the stock analysis works

- **Reorder point:** the stock level at which you should place an order. It's the expected sales during
  the supplier's delivery time, plus a safety margin for slower or busier weeks.
- **Overstock:** more than 120 days' worth of stock.
- **Not selling (dead stock):** no sales in the last 90 days.
- **ABC:** A products bring in 80% of sales, B the next 15%, and C the last 5%.
- **XYZ:** X products sell steadily, Y products vary, and Z products are unpredictable.

## Power BI

The cleaned data is exported to [`powerbi/`](powerbi) as tables ready to load into Power BI, along with
DAX measures and a color theme. The Power BI dashboard is in progress.

## How to run it

```bash
pip install -r requirements.txt
python run_pipeline.py
```

## Tools

Python (pandas, openpyxl), Excel, Power BI (data model and DAX), pytest
