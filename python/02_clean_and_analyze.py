"""Step 3 - Clean the data, study bad reviews and build RFM segments.

Reads the raw CSV files directly (not PostgreSQL), so its totals are an
independent check on the SQL results. Writes tidy tables for Power BI and
Excel to data/processed, and small result tables to outputs.
"""
import json
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
RAW, PROCESSED, OUT = ROOT / "data/raw", ROOT / "data/processed", ROOT / "outputs"
PROCESSED.mkdir(parents=True, exist_ok=True)
OUT.mkdir(exist_ok=True)

BUCKETS = ["8+ days early", "1-7 days early", "On the promised day",
           "1-3 days late", "4-7 days late", "8+ days late"]
STATES = {"AC": "Acre", "AL": "Alagoas", "AP": "Amapa", "AM": "Amazonas", "BA": "Bahia", "CE": "Ceara",
          "DF": "Distrito Federal", "ES": "Espirito Santo", "GO": "Goias", "MA": "Maranhao",
          "MT": "Mato Grosso", "MS": "Mato Grosso do Sul", "MG": "Minas Gerais", "PA": "Para",
          "PB": "Paraiba", "PR": "Parana", "PE": "Pernambuco", "PI": "Piaui", "RJ": "Rio de Janeiro",
          "RN": "Rio Grande do Norte", "RS": "Rio Grande do Sul", "RO": "Rondonia", "RR": "Roraima",
          "SC": "Santa Catarina", "SP": "Sao Paulo", "SE": "Sergipe", "TO": "Tocantins"}

REGIONS = {"North": "AC AP AM PA RO RR TO", "Northeast": "AL BA CE MA PB PE PI RN SE", "Central-West": "DF GO MT MS",
           "Southeast": "ES MG RJ SP", "South": "PR RS SC"}


def read(name, dates=()):
    return pd.read_csv(RAW / name, parse_dates=list(dates), encoding="utf-8-sig")


# ---------- 1. Load ----------
orders = read("olist_orders_dataset.csv",
              ["order_purchase_timestamp", "order_delivered_customer_date", "order_estimated_delivery_date"])
customers = read("olist_customers_dataset.csv")
items = read("olist_order_items_dataset.csv")
payments = read("olist_order_payments_dataset.csv")
reviews = read("olist_order_reviews_dataset.csv", ["review_creation_date", "review_answer_timestamp"])
products = read("olist_products_dataset.csv")
translation = read("product_category_name_translation.csv")

# ---------- 2. Clean categories ----------
products = products.merge(translation, on="product_category_name", how="left", validate="m:1")
products["category"] = (products["product_category_name_english"]
                        .fillna(products["product_category_name"]).fillna("unknown")
                        .str.replace("_", " ").str.title())
items = items.merge(products[["product_id", "category"]], on="product_id", how="left", validate="m:1")

# ---------- 3. Summarise to ONE ROW PER ORDER before joining ----------
items_1 = items.groupby("order_id").agg(items=("order_item_id", "size"), sellers=("seller_id", "nunique"),
                                        item_revenue=("price", "sum"), freight=("freight_value", "sum"))
payments_1 = payments.groupby("order_id").agg(paid=("payment_value", "sum"))
reviews_1 = (reviews.sort_values(["order_id", "review_answer_timestamp", "review_creation_date", "review_id"],
                                 ascending=[True, False, False, True])
             .drop_duplicates("order_id").set_index("order_id")[["review_score", "review_creation_date"]])

o = orders.merge(customers[["customer_id", "customer_unique_id", "customer_state"]],
                 on="customer_id", validate="1:1")
for part in (items_1, payments_1, reviews_1):
    o = o.merge(part, left_on="order_id", right_index=True, how="left", validate="1:1")
for c in ("items", "sellers", "item_revenue", "freight", "paid"):
    o[c] = o[c].fillna(0)
for c in ("item_revenue", "freight", "paid"):
    o[c] = o[c].round(2)
assert len(o) == len(orders), "The joins changed the number of orders"

# ---------- 4. Delivery delay in calendar days ----------
o["is_delivered"] = o["order_status"].eq("delivered")
o["order_date"] = o["order_purchase_timestamp"].dt.normalize()
arrived = o["order_delivered_customer_date"].dt.normalize()
o["delivery_days"] = (arrived - o["order_date"]).dt.days.where(o["is_delivered"])
o["delay_days"] = (arrived - o["order_estimated_delivery_date"].dt.normalize()).dt.days.where(o["is_delivered"])
o["is_late"] = o["delay_days"] > 0
o["is_bad"] = o["review_score"] <= 2
o["delay_bucket"] = pd.cut(o["delay_days"], [-1000, -8, -1, 0, 3, 7, 1000], labels=BUCKETS)

d = o[o["is_delivered"]].copy()
rated = d[d["delay_days"].notna() & d["review_score"].notna()].copy()


def score_table(df, by):
    t = df.groupby(by, observed=True).agg(reviews=("review_score", "size"), avg_score=("review_score", "mean"),
                                          bad_pct=("is_bad", "mean"))
    t["bad_pct"] *= 100
    return t.round(2)


# ---------- 5. What goes with a bad review? ----------
by_delay = score_table(rated, "delay_bucket")
rated["delivery"] = rated["is_late"].map({True: "Late", False: "On time"})
rated["seller_count"] = rated["sellers"].map(lambda n: "1 seller" if n == 1 else "2+ sellers")
rated["item_count"] = rated["items"].map(lambda n: "1 item" if n == 1 else "2 items" if n == 2 else "3+ items")
by_seller = score_table(rated, ["delivery", "seller_count"])
one_seller = rated[rated["sellers"].eq(1)]
by_items = score_table(one_seller, ["delivery", "item_count"])
speed = pd.cut(rated["delivery_days"], [-1, 7, 14, 21, 1000], labels=["0-7 days", "8-14 days", "15-21 days", "22+ days"])
by_speed = score_table(rated.assign(speed=speed)[~rated["is_late"]], "speed")

# Same comparison INSIDE each state: is the gap just a "remote state" effect?
state_gap = rated.pivot_table(index="customer_state", columns="delivery", values="is_bad", aggfunc=["mean", "size"])
state_gap = pd.DataFrame({"late_reviews": state_gap[("size", "Late")], "on_time_bad_pct": state_gap[("mean", "On time")] * 100,
                          "late_bad_pct": state_gap[("mean", "Late")] * 100})
state_gap["gap_points"] = state_gap["late_bad_pct"] - state_gap["on_time_bad_pct"]
state_gap = state_gap.sort_values("late_reviews", ascending=False).round(1)

# Categories: on-time, one-category orders only, so delay cannot explain the result
one_cat = items.groupby("order_id")["category"].agg(["nunique", "first"])
one_cat = one_cat[one_cat["nunique"].eq(1)]["first"].rename("category")
cat_scores = score_table(rated[~rated["is_late"]].merge(one_cat, left_on="order_id", right_index=True), "category")
cat_scores = cat_scores[cat_scores["reviews"] >= 500].sort_values("bad_pct", ascending=False)

not_delivered = o[~o["is_delivered"] & o["review_score"].notna()]
# The review survey can be sent before a late parcel arrives
survey_first = (rated["review_creation_date"] < rated["order_delivered_customer_date"].dt.normalize())

# ---------- 6. RFM on real customers (customer_unique_id) ----------
snapshot = d["order_date"].max() + pd.Timedelta(days=1)
rfm = d.groupby("customer_unique_id").agg(last_order=("order_date", "max"), first_order=("order_date", "min"),
                                          frequency=("order_id", "size"), monetary=("item_revenue", "sum"))
rfm["monetary"] = rfm["monetary"].round(2)
rfm["recency"] = (snapshot - rfm["last_order"]).dt.days
# R and M: five equal groups, 5 is best. F: fixed rules, because 97% bought once.
rfm["r_score"] = pd.qcut(rfm["recency"].rank(method="first"), 5, labels=[5, 4, 3, 2, 1]).astype(int)
rfm["m_score"] = pd.qcut(rfm["monetary"].rank(method="first"), 5, labels=[1, 2, 3, 4, 5]).astype(int)
rfm["f_score"] = rfm["frequency"].map(lambda n: 1 if n == 1 else 3 if n == 2 else 5)


def segment(r, f, m):
    if f > 1:
        return "Repeat - active" if r >= 4 else "Repeat - inactive"
    if r >= 4:
        return "Recent - high value" if m >= 4 else "Recent - low value"
    return "Lapsed - high value" if m >= 4 else "Lapsed - low value"


rfm["segment"] = [segment(*x) for x in zip(rfm["r_score"], rfm["f_score"], rfm["m_score"])]
seg = rfm.groupby("segment").agg(customers=("monetary", "size"), revenue=("monetary", "sum"),
                                 avg_spend=("monetary", "mean"), avg_recency=("recency", "mean")).round(2)
seg["customer_pct"] = (100 * seg["customers"] / seg["customers"].sum()).round(1)
seg["revenue_pct"] = (100 * seg["revenue"] / seg["revenue"].sum()).round(1)
seg = seg.sort_values("revenue", ascending=False)

# ---------- 7. Tidy tables for Power BI (star schema, short integer keys) ----------
o = o.sort_values(["order_purchase_timestamp", "order_id"]).reset_index(drop=True)
o["order_key"] = o.index + 1
people = pd.DataFrame({"customer_unique_id": sorted(o["customer_unique_id"].unique())})
people["customer_key"] = people.index + 1
people = people.merge(rfm.reset_index(), on="customer_unique_id", how="left")
people["segment"] = people["segment"].fillna("No delivered order")
people["frequency"] = people["frequency"].fillna(0).astype(int)
people["orders_group"] = people["frequency"].map(lambda n: "None" if n == 0 else "1 order" if n == 1
                                                 else "2 orders" if n == 2 else "3+ orders")
o = o.merge(people[["customer_unique_id", "customer_key"]], on="customer_unique_id", validate="m:1")
cats = pd.DataFrame({"category": sorted(items["category"].unique())})
cats["category_key"] = cats.index + 1

fact_orders = o[["order_key", "customer_key", "customer_state", "order_date", "order_status", "is_delivered",
                 "items", "sellers", "item_revenue", "freight", "paid", "review_score", "delivery_days",
                 "delay_days", "delay_bucket"]].copy()
fact_orders["bucket_order"] = fact_orders["delay_bucket"].map({b: i + 1 for i, b in enumerate(BUCKETS)}).astype(float).fillna(7)
fact_orders["delay_bucket"] = fact_orders["delay_bucket"].astype(object).fillna("No delivery date")
fact_orders["delivery_status"] = "Not delivered"
fact_orders.loc[fact_orders["delay_days"].notna(), "delivery_status"] = "On time"
fact_orders.loc[fact_orders["delay_days"] > 0, "delivery_status"] = "Late"
fact_orders["seller_group"] = fact_orders["sellers"].map(lambda n: "No items" if n == 0 else "1 seller" if n == 1 else "2+ sellers")
for c in ("is_delivered", "items", "sellers"):
    fact_orders[c] = fact_orders[c].astype(int)
for c in ("review_score", "delivery_days", "delay_days", "bucket_order"):
    fact_orders[c] = fact_orders[c].astype("Int64")
lines = items.merge(o[["order_id", "order_key", "customer_key", "customer_state", "order_date", "is_delivered"]],
                    on="order_id", validate="m:1").merge(cats, on="category", validate="m:1")
lines["is_delivered"] = lines["is_delivered"].astype(int)
fact_items = lines[["order_key", "order_item_id", "customer_key", "customer_state", "order_date",
                    "category_key", "is_delivered", "price", "freight_value"]].sort_values(["order_key", "order_item_id"])
days = pd.date_range("2016-09-01", "2018-10-31")
dim_date = pd.DataFrame({"date": days, "year": days.year, "month_no": days.month, "month": days.strftime("%b"), "quarter": "Q" + days.quarter.astype(str),
                         "month_start": days.to_period("M").to_timestamp(), "year_month": days.strftime("%Y-%m")})
dim_date["complete_month"] = dim_date["year_month"].between("2017-01", "2018-08").astype(int)
dim_state = pd.DataFrame({"state": list(STATES), "state_name": list(STATES.values())})
dim_state["region"] = dim_state["state"].map({s: r for r, group in REGIONS.items() for s in group.split()})
assert dim_state["region"].notna().all()
dim_customer = people[["customer_key", "segment", "orders_group", "frequency", "recency", "monetary",
                       "r_score", "f_score", "m_score"]].copy()
for c in ("recency", "r_score", "f_score", "m_score"):
    dim_customer[c] = dim_customer[c].astype("Int64")
for name, t in {"fact_orders": fact_orders, "fact_items": fact_items, "dim_date": dim_date, "dim_state": dim_state,
                "dim_category": cats[["category_key", "category"]], "dim_customer": dim_customer}.items():
    t.to_csv(PROCESSED / f"{name}.csv", index=False, date_format="%Y-%m-%d")

# ---------- 8. Small result tables ----------
for name, t in {"reviews_by_delay": by_delay, "reviews_by_sellers": by_seller, "reviews_by_items": by_items,
                "reviews_by_delivery_speed_on_time": by_speed, "late_gap_by_state": state_gap,
                "reviews_by_category_on_time": cat_scores, "rfm_segments": seg}.items():
    t.to_csv(OUT / f"{name}.csv")
    print(f"\n--- {name}\n{t.head(14).to_string()}")

late = rated["is_late"]
m = {"delivered_orders": len(d), "revenue": round(d["item_revenue"].sum(), 2), "freight": round(d["freight"].sum(), 2),
     "paid": round(d["paid"].sum(), 2), "customers": len(rfm), "repeat_customers": int((rfm["frequency"] > 1).sum()),
     "deliveries_with_date": int(d["delay_days"].notna().sum()), "late_orders": int(d["is_late"].sum()),
     "reviews_delivered": int(d["review_score"].notna().sum()), "bad_reviews_delivered": int(d["is_bad"].sum()),
     "avg_review_delivered": round(d["review_score"].mean(), 4),
     "late_share_of_rated_orders_pct": round(100 * late.mean(), 1),
     "late_share_of_bad_reviews_pct": round(100 * rated.loc[rated["is_bad"], "is_late"].mean(), 1),
     "on_time_bad_pct": round(100 * rated.loc[~late, "is_bad"].mean(), 1),
     "late_bad_pct": round(100 * rated.loc[late, "is_bad"].mean(), 1),
     "late_surveys_sent_before_arrival_pct": round(100 * survey_first[late].mean(), 1),
     "not_delivered_reviews": len(not_delivered), "not_delivered_bad_pct": round(100 * not_delivered["is_bad"].mean(), 1)}
(OUT / "python_metrics.json").write_text(json.dumps(m, indent=2))
print("\n" + json.dumps(m, indent=2))
