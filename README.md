# E-commerce Sales and Customer Experience Analysis

**What drives revenue, and why do some customers leave bad reviews?**

An end-to-end data analyst project on about 100,000 real orders from Olist, a Brazilian marketplace (September 2016 to October 2018).

**Tools:** PostgreSQL, Python (pandas), Excel, Power BI (PBIP, DAX)

## Short answer

- **Revenue grew because of more orders, not bigger orders.** January-August revenue rose 141% from 2017 to 2018. Orders rose 140%, while average order value stayed near R$ 137.
- **Late delivery goes hand in hand with bad reviews.** 62.4% of late orders got 1 or 2 stars, compared with 9.3% of on-time orders.

| Revenue | Delivered orders | Average order value | Late deliveries | Average review | Bad reviews |
|---|---|---|---|---|---|
| R$ 13,221,498 | 96,478 | R$ 137.04 | 6.8% | 4.16 / 5 | 12.8% |

## Dashboard (Power BI)

**Sales: what drives revenue?**

![Sales page: revenue, orders and order value by month, top categories and states](docs/images/dashboard-sales.png)

**Delivery: why do customers leave bad reviews?**

![Delivery page: bad reviews by delivery timing, sellers and state](docs/images/dashboard-delivery.png)

**Customers: who buys, and who comes back?**

![Customers page: revenue and customers by RFM segment](docs/images/dashboard-customers.png)

Open `powerbi/Olist_Dashboard.pbit` (one file with the data inside; not stored in Git) or the project version `powerbi/Olist.pbip`. Steps are in [powerbi/HOW_TO_OPEN.md](powerbi/HOW_TO_OPEN.md).

| Page | Question | Slicers |
|---|---|---|
| Overview | What are the main results and recommendations? | Year, quarter, region, state |
| Sales | What drives revenue? | The same, plus category |
| Delivery | Why do customers leave bad reviews? | The same, plus delivery status |
| Customers | Who buys, and who comes back? | The same, plus segment |

Orange marks late deliveries and bad reviews. The model is a star schema: two fact tables (Orders, Order Items) and four dimensions (Calendar, State, Category, Customer), with 45 DAX measures. 18 of them write the text on the cards and the chart headlines, so the insights change with the slicers.

## Findings

1. **Revenue is concentrated.** Sao Paulo, Rio de Janeiro and Minas Gerais bring 63% of revenue. The top 10 of 74 categories bring 62%, led by Health Beauty, Watches Gifts and Bed Bath Table.
2. **The longer the delay, the worse the review.** 9% of orders that arrive 8+ days early get a bad review. That rises to 32% at 1-3 days late, 68% at 4-7 days late and 79% at 8+ days late.
3. **A small group causes a large share of the problem.** Late orders are 6.7% of rated orders but 32.5% of bad reviews. Late delivery peaked for orders placed in November 2017 (12%), February 2018 (14%) and March 2018 (19%).
4. **It is not only a "remote state" effect.** In all 14 states with at least 100 late reviews, late orders got far more bad reviews than on-time orders (a gap of 43 to 62 percentage points).
5. **Delay is not the whole story.** Two thirds of bad reviews are on orders that arrived on time. Among on-time orders, 47% of those with two or more sellers got a bad review, against 9% with one seller. Slow (but on-time) deliveries and Office Furniture also score worse.
6. **Customers rarely come back.** Only 3.0% of customers have a second delivered order.

## Recommendations

1. **Cut late deliveries where most of them happen.** Rio de Janeiro and Sao Paulo have 51% of all late orders. Then work on states with the highest late rates, such as Alagoas (21%) and Maranhao (17%). *Measure: late delivery %.*
2. **Tell customers about delays, and ask for the review after the parcel arrives.** For 74.5% of late orders with a review, the survey was sent before the parcel arrived. Do the same for orders split between sellers. *Measure: bad review % on late and multi-seller orders.*
3. **Test a second-order offer for "Recent - high value" customers.** These 14,483 people spent R$ 267 on average and bought recently. Compare them with a control group that gets no offer. *Measure: repeat customer rate.*

## How it works

```text
Kaggle CSV files -> PostgreSQL (sql/)            -> headline totals -+
                 -> Python (python/02_...)       -> clean tables ----+-> 05_validate.py compares all totals
                                                     |-> Excel ------+
                                                     +-> Power BI ---+
```

Python reads the raw files separately from SQL, so matching totals are a real check. Results are in `outputs/reconciliation.csv`: revenue is **R$ 13,221,498.11** in all of them. For Power BI, the check repeats the measure logic on the files it loads; it does not run DAX.

### Key rules

- **Revenue** = item prices on delivered orders, without freight.
- **One row per order before joining.** Joining items, payments and reviews directly would overstate revenue by R$ 654,974 (5%).
- **Real customers** are counted with `customer_unique_id`, because `customer_id` changes with every order.
- **Late** = delivered after the promised calendar day. An order that arrives on the promised day is on time.
- **Several reviews on one order:** the latest one is used.
- **Trend charts** use January 2017 to August 2018, because the first and last months are incomplete.

## Run it yourself

You need Python 3.10+, PostgreSQL and Bash.

1. Install the packages: `pip install -r requirements.txt`
2. Create an empty PostgreSQL database, copy `.env.example` to `.env` and fill in your login.
3. Run in this order:

```bash
python python/01_download_data.py
bash sql/run_all.sh
python python/02_clean_and_analyze.py
python python/03_build_excel.py
python python/05_validate.py
```

`python/06_build_single_file.py` builds the single Power BI file with [pbi-tools](https://pbi.tools), and `python/07_validate_single_file.py` checks it. `python/04_build_powerbi.py` creates the Power BI project files. Running it again overwrites changes made in Power BI Desktop.

## Limits

- The data shows what happens together. It does not prove that late delivery alone causes a bad review.
- The data ends in 2018 and covers one marketplace.
- Customers from the last months had less time to buy again, so the repeat rate is slightly understated.
- The data has no costs, so this is revenue, not profit.

## Data

[Brazilian E-Commerce Public Dataset by Olist](https://www.kaggle.com/datasets/olistbr/brazilian-ecommerce) on Kaggle, licensed CC BY-NC-SA 4.0. Raw data, row-level tables and credentials are kept out of Git.
