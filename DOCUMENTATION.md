# Mini #11 — Excel Pivot Tables & Charts Pack: Full Documentation

I am Muhammad Hashir. I built this project to show the pivot-table skills
that entry-level data analyst work asks for every week. This document
explains what I built, how each technique works, what the numbers are, and
where the limits are.

All data in this project is SAMPLE / DEMO data. The shop is fictional. The
people are fictional. The orders are fictional. I do not claim any of it as
real client data or real business data.

## 1. Overview

This is a small, self-contained Excel project. It has one sample dataset,
one workbook, one written guide, and three Python scripts. The workbook
teaches ten pivot-table techniques. Each technique answers one business
question about the same small shop.

The ten techniques are:

- Sales by category.
- Sales by month.
- Sales by category and month together, as a matrix.
- The top 5 products by sales.
- Average order value by customer.
- Order count by payment method.
- Sales share percent by category.
- A running total by month.
- Sales by weekday.
- Best month against worst month.

One point needs to be clear from the start. The workbook does not contain
native Excel pivot tables. The Python library I used, openpyxl, cannot
create them. So each technique is built as a pivot-equivalent summary table.
Every value cell holds a live Excel formula, mostly `SUMIFS` and `COUNTIFS`.
The table gives the same answer a pivot table would give. It also updates
when the data changes, just like a refreshed pivot.

Next to the workbook sits `outputs/pivot_guide.md`. That guide shows how to
build the real pivot table for each technique in Excel. Each build takes
under five steps. So a reader gets both things: a working formula table to
study, and the real pivot steps to practise.

The workbook also holds three native Excel charts. They are a column chart
of category sales, a line chart of the monthly trend, and a pie chart of
category share. The charts read the summary tables. They are real chart
objects, not pictures.

The project is for three kinds of reader. First, a hiring manager who wants
to see clean, working Excel. Second, a small shop owner who wants to know
what questions a pivot table can answer. Third, a learner who wants one
clear example of each technique, with the expected result written next to
it.

## 2. Business problem

A shop owner has order lines in a spreadsheet. Each line is one product on
one order. The owner asks questions that the raw lines do not answer at a
glance. For example:

- Which category earns the most money?
- How did sales move from month to month?
- Which category drove each month?
- Which five products earn the most?
- Who places the biggest orders on average?
- How do customers pay, counted by orders?
- What slice of revenue is each category?
- How much had we earned by the end of each month?
- Which weekday sells best?
- How far apart are the best and worst months?

Every question has the same shape. Group the lines by one field, or by two
fields. Then sum, count, or average a value inside each group. That is
exactly what a pivot table does. It is the fastest honest way to answer
these questions in Excel, with no code.

Two of the questions hide a trap. Average order value must be averaged per
order, not per line. One order can have several lines, so averaging lines
gives a smaller, meaningless number. Order count by payment method has the
same trap. Counting lines would count a two-line order twice. Both traps are
taught on purpose in this pack. They are the most common pivot mistakes I
see in small-shop work.

## 3. What it delivers

The project delivers one workbook with five sheets, one guide, one summary
file, and three scripts. The headline numbers, all verified from the code
and the data, are:

- 32 orders and 52 order lines, January to June 2026.
- 10 customers placed orders, out of 12 customers in the shop.
- 8 products sold, out of 9 products in the shop.
- 81 units sold in total.
- Total revenue of PKR 346,800.
- Average order value of PKR 10,837.50.
- The smallest order is PKR 2,400 (order 21). The largest order is
  PKR 20,400 (order 11).
- Top category: Kitchen, PKR 106,000, which is 30.57% of revenue.
- Top product: Office Chair, PKR 72,000.
- Best month: June 2026, PKR 94,200. Worst month: March 2026,
  PKR 30,500. The gap between them is PKR 63,700.
- Best weekday: Thursday, PKR 87,700.
- Top customer by average order value: Ayesha Khan, PKR 14,175.00
  over 4 orders.
- 71 checks pass. A separate spreadsheet recalculation confirms the
  formulas evaluate to the same numbers.

The shop is the same fictional shop I used in Mini #1, Mini #3, and Mini
#10. The orders, the lines, and the PKR 346,800 total match those packs
exactly. That is deliberate. A reader can compare the SQL answers and the
Excel answers side by side. They reconcile to the rupee.

One attribute is new in this pack only: `payment_method`. It does not exist
in the earlier packs. I assigned it in a fixed cycle by order number, so
technique 6 has a field to pivot on. It is sample data. It changes no money
total. Section 4 explains it in full.

## 4. Data

The source data is one CSV file: `data/raw/orders_SAMPLE.csv`. It has 52
rows plus a header. Each row is one order line. The grain matters: one row
is not one order. Fourteen orders have one line, sixteen orders have two
lines, and two orders have three lines. That adds up to 32 orders and 52
lines.

The columns are:

| Column | Meaning |
|---|---|
| `order_id` | Order key, 1 to 32. It repeats across an order's lines. |
| `order_date` | Order date, `yyyy-mm-dd`, from 2026-01-08 to 2026-06-28. |
| `customer` | Fictional customer name. 10 of the 12 shop customers ordered. |
| `city` | Customer city. Five cities appear: Faisalabad, Islamabad, Karachi, Lahore, and Multan. |
| `product` | Product name. 8 of the 9 shop products sold. |
| `category` | Electronics, Furniture, Stationery, or Kitchen. |
| `qty` | Units on this line. |
| `unit_price` | PKR charged on this line. |
| `line_total` | `qty * unit_price` for this line. |
| `payment_method` | Sample attribute added for this pack only. See below. |

Two shop customers never ordered: Hira Shah and Danish Iqbal. They exist in
the shop's customer list in `src/generate_data.py`, but no order line names
them. One product never sold: Bluetooth Speaker. It is in the product list,
but no order line names it. I kept both facts in the pack on purpose. Real
shop data always has customers who did not buy and products that did not
sell. A pivot table only shows groups that appear in the data, and the
reader should know that.

The payment method needs an honest note. The earlier packs have no payment
field. Technique 6, order count by payment method, needs one. So I added
`payment_method` for this pack only. The assignment is deterministic. It
cycles Cash, JazzCash, Easypaisa, Bank Transfer, Card by order number. Order
1 is Cash, order 2 is JazzCash, and so on. Every line of the same order
carries the same method. The result is 7 Cash orders, 7 JazzCash orders, and
6 each for Easypaisa, Bank Transfer, and Card. Those counts say nothing
about real customer behaviour. They only prove the counting technique works.
No money total depends on this field.

The CSV is generated, not typed by hand. `src/generate_data.py` holds the
shop tables: 12 customers, 9 products, 32 orders, and 52 order items. It
flattens them into the 52 CSV rows. The script asserts three things before
it writes: 52 rows, a PKR 346,800 total, and 32 distinct orders. Running it
again produces the identical file, byte for byte. I verified that in a clean
copy.

`data/README.md` is the data dictionary. It lists each column, the workbook
sheets built from the CSV, and the verified totals.

## 5. Architecture / pipeline

The pipeline has three steps. Each step is one Python script. The only
dependency is openpyxl, pinned in `requirements.txt` as `openpyxl==3.1.2`.

Step one is data generation. `src/generate_data.py` writes
`data/raw/orders_SAMPLE.csv` from the shop tables held in the script. This
step is optional for a reader. The CSV is already in the repo. It matters
when someone wants to prove the sample data is reproducible, or to see
exactly where every row came from.

Step two is the workbook build. `src/build_workbook.py` reads the CSV. It
validates the rows first. Quantity and unit price must be positive. Each
line total must equal quantity times unit price. Each date must parse. The
date, customer, and payment method must agree across all lines of the same
order. If any row fails, the script stops with a plain error and writes
nothing.

The builder then derives every group list from the data itself. The category
list, product list, customer list, and payment list all come from the CSV,
sorted by the measure their table shows. Months form a spine from the first
order month to the last, January to June 2026. A month with no sales would
still get a row and show 0. Table positions are sized from these lists. So a
new category or customer in the data gets its own row. Nothing silently
drops out of a table.

The builder writes five sheets. Guide explains the pack. Data holds the 52
lines. OrderTotals holds one row per order. Pivots holds the ten technique
tables and a KPI block. Charts holds the three native charts. Section 6
describes each sheet. Section 7 describes each formula pattern.

The builder also rewrites `outputs/summary.json`. That file holds every
verified number in machine-readable form. It is computed from the CSV in
Python, not copied from the workbook. So the summary and the workbook are
two independent calculations of the same numbers. The checks compare both
against fixed expected values.

Step three is verification. `src/checks.py` runs 71 checks. It recomputes
every expected value from the CSV in Python. It also opens the workbook and
confirms the exact formula string sits in every derived cell. Section 9
explains why both halves are needed.

## 6. Database design

There is no database in this project. The store is one flat CSV file and one
workbook. This section describes that design honestly, because the shape of
the data is what makes the pivot techniques work.

The CSV is one flat table at order-line grain. It is denormalised on
purpose. Customer name, city, product, and category repeat on every line. A
pivot table wants exactly this shape: one row per event, with every grouping
field on the same row. Normalised tables would need a join first. In Excel,
that join is the part beginners get wrong. The flat table removes it.

The keys are simple. `order_id` identifies an order, but it is not unique in
the CSV. It repeats once per line. There is no line key column in the CSV.
The pair of order and product is unique in this sample, but I do not rely on
that anywhere. The only key the workbook logic uses is `order_id`, to roll
lines up into orders.

The workbook turns the flat table into two working tables.

The Data sheet holds the 52 lines in 12 columns: OrderID, Order Date, Month,
Weekday, Customer, City, Product, Category, Qty, Unit Price, Line Total, and
Payment Method. Nine columns are values copied from the CSV. Three columns
are live formulas on every row. Month is `=TEXT(B2,"yyyy-mm")`. Weekday is
`=TEXT(B2,"dddd")`. Line Total is `=I2*J2`, quantity times unit price. So
the derived fields a pivot needs are calculated, never typed. Change a date
or a quantity and the month, weekday, and line total move with it.

The OrderTotals sheet holds one row per order: 32 rows. Its columns are
OrderID, Order Date, Customer, Payment Method, and Order Total. The order
total is a live formula. It sums the Data lines for that order with `SUMIFS`
on the OrderID. This sheet is the answer to both traps in section 2.
Techniques 5 and 6 read OrderTotals, not Data. So they average and count
orders, never lines.

The Pivots sheet holds the ten summary tables and a KPI block. It is 51 rows
tall and 12 columns wide in this sample. Every value cell is a formula over
Data or OrderTotals. The label cells, such as category names and month
names, are values written at build time. Their order is fixed when the
workbook is built. Section 12 notes what that means if the data changes a
lot.

The Guide sheet is plain text. It states what each sheet does, and it states
the native-pivot limit in the open. The Charts sheet holds the three chart
objects and one title line. The charts point at ranges on the Pivots sheet.

Referential integrity is enforced in Python, not in Excel. The builder stops
if an order's lines disagree on date, customer, or payment method. The
checks confirm the payment method is constant within each order. Excel
itself would not catch either problem. That is a real limit of a spreadsheet
pack, and section 12 says so.

## 7. Transformation & analysis logic

Every technique follows one pattern. A label column names the group. A value
column holds a formula that aggregates the matching rows. The formulas use
bounded ranges, for example `Data!$K$2:$K$53` for the 52 line totals. They
do not use whole-column references. Bounded ranges keep the file fast and
make the checks exact.

No formula uses a post-2007 Excel function. There is no `AGGREGATE`, no
`MINIFS`, no `MAXIFS`, and no `XLOOKUP` anywhere in the file. Those
functions need a special prefix when openpyxl writes them, or some
spreadsheet programs show errors. Avoiding them means Excel, Google Sheets,
and LibreOffice all calculate every cell the same way. One check scans all
formulas and fails if any of those names appear.

The workbook holds 342 formula cells in total. The checks require at least
200, so a build that typed values instead of formulas would fail loudly.

Technique 1, sales by category, is one `SUMIFS` per category over the Data
line totals, matched on the category column. A total row sums the four
categories. Kitchen leads at PKR 106,000, then Furniture at 105,600,
Electronics at 104,000, and Stationery at 31,200. The top three categories
are close. Kitchen beats Furniture by only PKR 400.

Technique 2, sales by month, is the same shape matched on the Month column.
The month labels come from the month spine, January to June
2026. Sales are 37,100, 50,000, 30,500, 62,100, 72,900, and 94,200.
The total row sums to PKR 346,800.

Technique 3, sales by category and month, is a matrix. Each of the 24 cells
is a two-criteria `SUMIFS`, matched on category and month together. The
bottom row sums each month column. Every row sums to its technique 1 total.
Every column sums to its technique 2 total. Two cells are worth naming.
Kitchen in June is PKR 43,500, the largest single cell. Furniture in January
and Stationery in February are both 0. A zero cell is correct here. No order
in those months bought those categories. The formula returns 0 instead of
hiding the gap.

Technique 4, top 5 products, reads a helper table first. The helper lists
all 8 sold products with a `SUMIFS` total each. The top 5 table then uses
`LARGE` to pick the value at each rank, and `INDEX` with `MATCH` to pick the
product name. The name lookup matches on a rank score, not on the sales
value. The rank score is the sales value minus the row number divided by one
billion. That tiny subtraction breaks ties. If two products ever tied on
sales, each rank would still return a different product. Without it, a tie
could list the same product twice. The top 5 are Office Chair at 72,000,
Dinner Set 24pc at 58,000, Mechanical Keyboard at 51,000, Ceramic Mug Set at
48,000, and Wireless Mouse at 35,000. The three products below the cut are
Desk Lamp at 33,600, Notebook Set at 31,200, and Laptop Stand at 18,000.

Technique 5, average order value by customer, reads OrderTotals. For each of
the 10 customers, `COUNTIFS` counts their orders and `SUMIFS` sums their
order totals. The average is the sum divided by the count, guarded so a zero
count shows 0 instead of an error. I did not use `AVERAGEIFS`. The division
makes the two inputs visible, which is the teaching point. Ayesha Khan leads
at PKR 14,175.00 over 4 orders and PKR 56,700 total spend. Sana Malik is
lowest at PKR 7,866.67 over 3 orders. The all-customers row shows 32 orders,
PKR 346,800, and the overall average of PKR 10,837.50. Averaging the 52 Data
lines instead would give PKR 6,669.23. That number is wrong for this
question, and the guide says why.

Technique 6, order count by payment method, also reads OrderTotals. One
`COUNTIFS` per method counts orders. A share column divides each count by
the total. Cash and JazzCash hold 7 orders each, 21.88% each. Easypaisa,
Bank Transfer, and Card hold 6 each, 18.75% each. The counts sum to 32
orders. Counting Data lines instead would sum to 52 and double-count
multi-line orders.

Technique 7, sales share percent by category, repeats the category `SUMIFS`
and divides each category by the grand total. The shares are Kitchen 30.57%,
Furniture 30.45%, Electronics 29.99%, and Stationery 9.00%. Rounded to two
decimals they add to 100.01%. That extra 0.01 is rounding, not an error. The
unrounded shares add to exactly 100%, and the sheet's own total cell shows
100.00%.

Technique 8, running total by month, sums each month again with `SUMIFS`,
then accumulates. The first month equals its own sales. Each later month
adds its sales to the previous running total. The series is 37,100, 87,100,
117,600, 179,700, 252,600, and 346,800. The last value equals the grand
total. That equality is the built-in proof that the running total is right.

Technique 9, sales by weekday, matches `SUMIFS` on the Weekday column, which
is itself a `TEXT` formula on the order date. The table lists Monday to
Sunday in weekday order. Thursday leads at PKR 87,700, then Saturday at
81,300 and Friday at 77,100. Tuesday is lowest at PKR 11,800. The seven
values sum to PKR 346,800. The guide warns that a real pivot sorts weekday
names alphabetically unless the reader sorts by value.

Technique 10, best against worst month, reads the technique 2 table. `MAX`
and `MIN` find the values. `INDEX` with `MATCH` finds the month names. June
2026 is best at PKR 94,200. March 2026 is worst at PKR 30,500. The
difference cell subtracts them: PKR 63,700. June earned about 3.09 times
March.

The KPI block at the bottom of the Pivots sheet repeats five headline
figures as live formulas: grand total, order count, average order value,
best month, and top category. The order count uses `COUNTA` over the
OrderTotals order IDs. The best month and top category use the same `INDEX`
and `MATCH` pattern as technique 10.

The three charts read the finished tables. The column chart reads technique
1. The line chart reads technique 2. The pie chart reads technique 7, with
percent and category labels switched on. Because the charts point at formula
cells, they redraw when the data changes.

## 8. Outputs

The project has three output files, all in `outputs/`.

The main output is `outputs/pivot_tables_charts_SAMPLE.xlsx`, the workbook.
It is 18,376 bytes. It has five sheets in order: Guide, Data, OrderTotals,
Pivots, and Charts. A reader opens it, reads the Guide sheet, then studies
the Pivots sheet. Every number on the Pivots sheet is a formula. Clicking
any value cell shows the exact `SUMIFS`, `COUNTIFS`, or `LARGE` formula
behind it. That is the teaching value of the file. Nothing is a pasted
value.

The second output is `outputs/pivot_guide.md`, the written guide. For each
of the ten techniques it gives the business question, the real pivot setup,
the workbook formula, the build steps in Excel, and the expected result.
Each build is under five steps. It also names the two traps, in techniques 5
and 6, and explains the three charts. A reader who builds all ten real
pivots from the Data sheet will land on the same numbers the workbook shows.

The third output is `outputs/summary.json`. It holds every verified number
in machine-readable form: totals, monthly sales, category sales and shares,
the top 5 products, weekday sales, payment counts, the running total series,
and the headline KPIs. The builder regenerates it from the CSV on every
build. It also records two honest notes in the file itself: the payment
method is a sample attribute added for this pack, and openpyxl cannot create
native pivot tables.

One output detail needs care. openpyxl writes formulas without cached
results. So the workbook file itself stores no calculated values. Excel,
Google Sheets, and LibreOffice calculate on open and show the numbers. A
viewer that does not calculate may show 0 in the formula cells until a real
spreadsheet program opens the file. The expected values are listed in the
README, in the guide, and in `summary.json`, so a reader can always check
what a cell should say.

## 9. Data-quality checks

`src/checks.py` runs 71 checks. All 71 pass. The script stops at the first
failure and names it. It prints the pass count at the end.

The checks exist because of one fact: openpyxl does not evaluate formulas.
Reading the workbook back only shows formula text, never results. So the
checks do two different jobs. First, they recompute every expected value in
Python from the CSV and compare it against fixed verified numbers. Second,
they open the workbook and confirm the exact formula string sits in every
derived cell. Together those prove the formulas are the right formulas,
aimed at the right ranges, and that the numbers they must produce are the
verified ones.

The data checks confirm the CSV shape and totals. There are 52 order lines
and exactly the 10 expected columns, in order. The grand total is PKR
346,800. There are 32 distinct orders, 10 ordering customers, and 8 products
sold. Every line total equals quantity times unit price. The payment methods
are exactly the five sample values, and the method is constant within each
order.

The value checks pin every technique's answer. Category totals, monthly
totals, the running total series, all 8 product totals, the top 5 order, all
10 customer averages, payment counts, and weekday totals each match fixed
expected values. All 24 category-by-month cells match the CSV. Category
shares match the README. Best month, worst month, their difference, and the
overall average order value are pinned. Category, month, and weekday totals
each sum to PKR 346,800, so the three groupings reconcile with each other.

The workbook checks pin the formulas. The five sheets exist in the right
order. The Data sheet has 52 rows plus a header, and all 52 Month, Weekday,
and Line Total cells hold the exact expected formulas. OrderTotals has 32
rows, order IDs 1 to 32, and a `SUMIFS` formula in every total cell. Each
technique table is checked cell by cell: the 4 category formulas, the 6
month formulas, all 24 matrix cells with both criteria, the 5 `LARGE` and
`INDEX` formulas, the 8 all-product formulas, the customer and payment
tables, the share formulas, the running total chain, the 7 weekday formulas,
the best-worst formulas, and the 5 KPI formulas. One check confirms no table
overwrote another table's cells. That risk is real on a sheet this crowded,
and it is checked by name.

The safety checks scan every formula in the file. No post-2007 function
appears anywhere. No `AVERAGEIFS` appears, because technique 5 must show its
division. At least 200 formula cells exist, so typed values cannot sneak in.
The rank-score tie-break formulas are present in all 8 helper rows.

The chart checks confirm exactly three charts on the Charts sheet, in order:
a column bar chart, a line chart, and a pie chart with percent and category
labels on.

The label checks confirm the sample warnings. The Guide sheet title says
SAMPLE. The README says SAMPLE. The guide names all ten techniques. The
summary file exists and its grand total is 346,800. The `.gitignore`
excludes `*.db` files with no exception line.

The last check confirms at least 70 checks ran. So the suite cannot silently
shrink and still report success.

Beyond the script, the workbook was recalculated in a real spreadsheet
program. LibreOffice opened the file headlessly and evaluated every formula.
The calculated values match the Python numbers: grand total 346,800, all ten
tables, the KPI block, and the three charts present. I repeated that
recalculation on a clean-copy rebuild while writing this document. The
category table, month table, top 5, matrix totals, customer averages,
payment counts, shares, running total, weekday table, best-worst block, and
KPIs all evaluated to the verified values.

One check does not exist, and I will say so plainly. No check counts the
files in the repo against the README file list. So adding this documentation
file does not break any check. I confirmed that by running the full suite
after adding it.

## 10. How to run / reproduce

From a fresh clone, five steps reproduce everything:

1. Install the one dependency: `pip install -r requirements.txt`.
2. Open `outputs/pivot_tables_charts_SAMPLE.xlsx` in Excel, Google
   Sheets, or LibreOffice. That is the deliverable. Read the Guide
   sheet first, then the Pivots sheet.
3. To prove the sample data: run `python3 src/generate_data.py`. It
   rewrites `data/raw/orders_SAMPLE.csv` with the identical 52 rows
   and prints the PKR 346,800 total.
4. To rebuild the workbook and summary: run
   `python3 src/build_workbook.py`. It rewrites the workbook and
   `outputs/summary.json` from the CSV and prints the grand total
   and sheet names.
5. To check everything: run `python3 src/checks.py`. It must print
   `71 checks passed, 0 failed.`

To practise on your own data, replace the CSV with your own file using the
same columns, then run steps 4 and 5 only. Do not run step 3 in that case.
It regenerates the sample data and would overwrite your file. The builder
derives its group lists from whatever CSV it reads, so new categories,
months, and customers get their own rows. The checks, however, pin the
sample numbers. They will fail on different data, by design. They are this
pack's proof, not a general test suite for your shop.

## 11. Results

All results below are sample results. They describe the fictional shop, not
any real business. Their value is that every one is reproducible from the
CSV and the formulas.

Revenue by category is a near three-way tie at the top. Kitchen earned PKR
106,000 (30.57%). Furniture earned 105,600 (30.45%). Electronics earned
104,000 (29.99%). Stationery earned 31,200 (9.00%). A reader who only looked
at order counts would miss this. The money is split almost evenly across
three categories.

Revenue by month rose across the half year, with one dip. January 37,100,
February 50,000, March 30,500, April 62,100, May 72,900, June 94,200. March
is the clear low point. June is the clear peak, about 3.09 times March. The
running total ends at PKR 346,800, which matches the grand total from every
other grouping.

The category-by-month matrix shows what drove the peak. Kitchen in June
alone was PKR 43,500. That is the largest cell in the matrix. Furniture in
April was 36,000, its best month. Electronics peaked in May at 36,500.
Stationery never passed 14,400 in a month, and sold nothing in February.

The top 5 products earned PKR 264,000 of the 346,800 total. Office Chair
leads at 72,000. It sold 4 units at PKR 18,000. Dinner Set 24pc is second at
58,000. Mechanical Keyboard is third at 51,000. Ceramic Mug Set is fourth at
48,000. Wireless Mouse is fifth at 35,000. One high-price furniture item
carries the product table.

Average order value by customer ranges from PKR 14,175.00 down to PKR
7,866.67. Ayesha Khan leads, with 4 orders and PKR 56,700 total spend.
Maryam Iqbal is second at 12,466.67. Bilal Ahmed, Usman Tariq, and Omar
Sheikh sit between 11,366.67 and 11,650.00. The overall average is PKR
10,837.50. The spread is wide enough that a shop owner would want to know
who the high-value customers are. The pivot answers that in one table.

Payment counts are nearly even, because the sample assignment cycles evenly.
Cash 7 orders, JazzCash 7, Easypaisa 6, Bank Transfer 6, Card 6. I draw no
business conclusion from this table. It proves the counting technique and
the orders-not-lines trap. Nothing more.

Weekday sales favour the end of the week in this sample. Thursday 87,700,
Saturday 81,300, Friday 77,100, Monday 35,900, Sunday 31,700, Wednesday
21,300, Tuesday 11,800. With only 32 orders, I would not staff a real shop
from this table. It shows the technique and the `TEXT` weekday formula. A
real decision needs far more data.

The reconciliation is the result I care about most. Category, month,
weekday, product, customer, and running-total views all sum to PKR 346,800.
The same total appears in Mini #1, Mini #3, and Mini #10. Ten different
groupings, one number. That is what correct pivot work looks like.

## 12. Limitations & honest notes

The data is sample data. The shop, people, orders, and payment methods are
fictional. No result in section 11 describes a real business. The techniques
and formulas are real and reusable. The numbers are only a proof that the
techniques work.

The workbook has no native pivot tables. openpyxl cannot create them. Each
technique is a live-formula summary table instead. The Guide sheet and
README state this openly. `outputs/pivot_guide.md` gives the real pivot
build for each technique. A reader who needs a drag-and-drop pivot must
build it from the Data sheet. The guide makes that a five-step job per
technique.

The workbook stores no cached formula results. A viewer that does not
calculate formulas may show 0 in value cells. Excel, Google Sheets, and
LibreOffice calculate on open. The expected values are in the README, the
guide, and `summary.json` for comparison.

The payment method is invented for this pack. It cycles by order number. It
does not exist in Mini #1, Mini #3, or Mini #10. Any payment conclusion
would be fiction on top of fiction. The pack uses it only to teach order
counting.

Table labels and their order are fixed at build time. The builder sorts
categories, products, customers, and payment methods by their sample values,
then writes the labels as values. The value cells stay live. But if a reader
edits the Data sheet heavily, a table will not re-sort itself, and a
brand-new category typed into Data will not get its own row. A real pivot
refresh would handle both. The fix is to put the new data in the CSV and
rebuild, or to build the real pivot from the guide.

Chart ranges are also fixed at build time. The charts point at the table
ranges the builder created. Rebuilding after a data change resets them
correctly. Editing Data by hand does not move them.

The weekday formula uses `TEXT(date,"dddd")`. That returns the weekday name
in the spreadsheet program's language. The technique 9 labels are English
names. In a non-English Excel, the Weekday column may show names in another
language, and the `SUMIFS` matches would return 0. The month formula,
`TEXT(date,"yyyy-mm")`, does not have this problem. I note it because it is
a real portability limit.

The checks pin exact cell addresses for this sample's shape. For example,
they expect the category total in cell B9 and the KPI block in rows 47 to
51. That makes the checks strong for this pack. It also means they fail on a
different dataset, even a correct one. They are a proof for this sample, not
a general validator.

The summary file carries two hardcoded fields. The builder writes
`checks_passed` as the fixed number 71, and the LibreOffice note as fixed
text. If the check suite grows, that number must be updated by hand, or the
summary will understate it. The checks do confirm the summary's headline
numbers against the CSV, so the money figures cannot drift silently. The
count field can.

Excel does not enforce the data rules. Nothing in the workbook stops a
reader typing a negative quantity, a wrong line total formula, or two
payment methods on one order. The builder validates the CSV before building.
After that, the file trusts its reader. That is normal for a teaching pack.
It would not be acceptable for a live shop system.

The sample is small. Thirty-two orders cannot support real claims about
weekdays, months, or customers. One large order moves a monthly total by a
visible amount. I kept the sample small so every number can be checked by
hand. That is the right trade for teaching. It is the wrong size for
decisions.

## 13. File structure

The repository holds 13 files, including this document.

```text
mini11-excel-pivot-tables-charts/
├── README.md
├── DOCUMENTATION.md
├── LICENSE
├── .gitignore
├── requirements.txt
├── data/
│   ├── README.md
│   └── raw/
│       └── orders_SAMPLE.csv
├── outputs/
│   ├── pivot_tables_charts_SAMPLE.xlsx
│   ├── pivot_guide.md
│   └── summary.json
└── src/
    ├── generate_data.py
    ├── build_workbook.py
    └── checks.py
```

What each file does:

- `README.md` — the short project page: techniques table, verified
  numbers, run steps, traps, and limits.
- `DOCUMENTATION.md` — this full document.
- `LICENSE` — proprietary licence. The repo is public for viewing
  only.
- `.gitignore` — ignores local build artefacts such as `*.db`,
  `__pycache__/`, and `.venv/`.
- `requirements.txt` — the one pinned dependency, `openpyxl==3.1.2`.
- `data/README.md` — the data dictionary and verified totals.
- `data/raw/orders_SAMPLE.csv` — the 52 sample order lines. This is
  the input the workbook builder reads.
- `outputs/pivot_tables_charts_SAMPLE.xlsx` — the deliverable
  workbook: Guide, Data, OrderTotals, Pivots, and Charts sheets.
- `outputs/pivot_guide.md` — how to build each real pivot in Excel,
  under five steps each, with expected results.
- `outputs/summary.json` — every verified number in
  machine-readable form. The builder regenerates it.
- `src/generate_data.py` — regenerates the sample CSV from the shop
  tables. Deterministic. Asserts 52 rows, 32 orders, PKR 346,800.
- `src/build_workbook.py` — validates the CSV, builds the workbook
  with live formulas and three native charts, and rewrites
  `outputs/summary.json`.
- `src/checks.py` — the 71 checks. Recomputes every value from the
  CSV and pins every formula in the workbook.

I am Muhammad Hashir. This pack is one of my data analyst portfolio
projects. The data is sample data. The work is mine, and every number in it
can be reproduced from the files above.
