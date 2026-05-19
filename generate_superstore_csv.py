import os
import numpy as np
import pandas as pd
from datetime import datetime, timedelta


def generate_superstore_like(n_rows: int = 8000, seed: int = 42) -> pd.DataFrame:
    rng = np.random.default_rng(seed)

    regions = ["East", "West", "Central", "South"]
    categories = ["Furniture", "Office Supplies", "Technology"]
    segments = ["Consumer", "Corporate", "Home Office"]

    subcategories = {
        "Furniture": ["Chairs", "Tables", "Bookcases", "Furnishings"],
        "Office Supplies": ["Binders", "Paper", "Storage", "Supplies"],
        "Technology": ["Accessories", "Copiers", "Phones", "Machines"],
    }

    product_templates = {
        "Furniture": [
            ("Ergo Chair", 220, 0.18),
            ("Oak Table", 480, 0.14),
            ("Classic Bookcase", 650, 0.12),
            ("Modern Furnishing Pack", 90, 0.20),
        ],
        "Office Supplies": [
            ("Premium Binder", 18, 0.22),
            ("A4 Paper Pack", 28, 0.16),
            ("Steel Storage", 120, 0.11),
            ("Office Supplies Kit", 55, 0.17),
        ],
        "Technology": [
            ("Wireless Accessory", 65, 0.10),
            ("Desktop Copier", 2200, 0.07),
            ("Smart Phone", 820, 0.09),
            ("Office Machine", 1450, 0.06),
        ],
    }

    region = rng.choice(regions, size=n_rows)
    category = rng.choice(categories, size=n_rows)
    segment = rng.choice(segments, size=n_rows)

    start = datetime(2019, 1, 1)
    end = datetime(2021, 12, 31)
    days = (end - start).days
    order_date = [start + timedelta(days=int(x)) for x in rng.integers(0, days + 1, size=n_rows)]

    quantity = rng.choice(
        [1, 2, 3, 4, 5, 10, 12, 15],
        p=[0.28, 0.22, 0.18, 0.14, 0.10, 0.04, 0.02, 0.02],
        size=n_rows,
    )

    sub_category = []
    product_name = []
    base_price = []
    profit_margin = []

    for c in category:
        tpl = product_templates[c]
        name, price, margin = tpl[rng.integers(0, len(tpl))]
        sub = rng.choice(subcategories[c])
        margin2 = float(np.clip(margin + rng.normal(0, 0.05), -0.1, 0.35))

        product_name.append(name)
        sub_category.append(sub)
        base_price.append(price * float(np.clip(rng.normal(1.0, 0.22), 0.55, 1.6)))
        profit_margin.append(margin2)

    base_price = np.array(base_price)
    profit_margin = np.array(profit_margin)

    sales = base_price * quantity * rng.normal(1.0, 0.08, size=n_rows)
    sales = np.round(sales, 2)

    profit = sales * profit_margin
    profit = profit + rng.normal(0, 0.05 * np.maximum(1, sales))
    profit = np.round(profit, 2)

    # Force some negative-profit rows
    loss_mask = rng.random(n_rows) < 0.08
    profit[loss_mask] = np.round(
        profit[loss_mask] - rng.random(np.sum(loss_mask)) * (0.15 * sales[loss_mask]), 2
    )

    order_ids = [f"ORD-{i:06d}" for i in rng.integers(1, 999999, size=n_rows)]

    df = pd.DataFrame(
        {
            "Order Date": pd.to_datetime(order_date),
            "Region": region,
            "Category": category,
            "Sub-Category": sub_category,
            "Product Name": product_name,
            "Sales": sales,
            "Profit": profit,
            "Quantity": quantity,
            "Segment": segment,
            "Order ID": order_ids,
        }
    )

    df["Order Date"] = pd.to_datetime(df["Order Date"]).dt.date
    df["Sales"] = pd.to_numeric(df["Sales"], errors="coerce")
    df["Profit"] = pd.to_numeric(df["Profit"], errors="coerce")
    df["Quantity"] = pd.to_numeric(df["Quantity"], errors="coerce")

    return df


def main():
    os.makedirs("data", exist_ok=True)
    out_path = os.path.join("data", "superstore_like_sales.csv")
    df = generate_superstore_like(n_rows=8000, seed=42)
    df.to_csv(out_path, index=False)
    print(f"Generated: {out_path} (rows={len(df)})")


if __name__ == "__main__":
    main()

