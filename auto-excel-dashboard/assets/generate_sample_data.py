"""Deterministic sample sales dataset generator for local testing and CI."""

from __future__ import annotations

from pathlib import Path
import random
import pandas as pd


def build_sample_sales_dataframe(seed: int = 202601) -> pd.DataFrame:
    """Create a realistic 180-row retail sales dataset with 16 products and missing values."""
    rng = random.Random(seed)

    regions = ["North America", "Europe", "Asia Pacific", "Latin America", "Middle East"]
    region_weights = [1.38, 1.12, 1.24, 0.72, 0.58]
    categories = ["Enterprise Software", "Cloud Analytics", "Hardware Systems", "Advisory Services"]
    channels = ["Direct Sales", "Partner Network", "Self-Serve Web"]
    products = [
        "Atlas Core Suite",
        "Meridian BI Server",
        "Pulse Telemetry Edge",
        "Vertex Data Mesh",
        "Nimbus Cold Vault",
        "Cobalt API Gateway",
        "Horizon Ledger Pro",
        "Vector Query Engine",
        "Prism Audit Module",
        "Summit Compute Node",
        "Kestrel Sync Bridge",
        "Strata Backup Kit",
        "Forge CLI License",
        "Beacon Alerting",
        "Orbit Connector Pack",
        "Delta Legacy Support",
    ]

    records: list[dict[str, object]] = []
    order_id = 10001

    for month in range(1, 13):
        seasonal = 1.0 + (month - 1) * 0.045 + (0.14 if month >= 10 else 0.0)
        for _ in range(15):
            day = rng.randint(1, 28)
            region_idx = rng.randrange(len(regions))
            cat_idx = rng.randrange(len(categories))
            channel_idx = rng.randrange(len(channels))
            product_idx = min(len(products) - 1, int((rng.random() ** 1.65) * len(products)))

            units = max(1, round((4 + rng.random() * 32) * region_weights[region_idx]))
            unit_price = 180 + (len(products) - product_idx) * 42 + rng.random() * 95
            discount = None if rng.random() < 0.12 else round(0.02 + rng.random() * 0.14, 3)
            eff_discount = discount or 0.0
            revenue = round(units * unit_price * seasonal * (1.0 - eff_discount), 2)
            profit = round(revenue * (0.28 + rng.random() * 0.26), 2)

            records.append(
                {
                    "order_id": f"ORD-{order_id}",
                    "order_date": f"2025-{month:02d}-{day:02d}",
                    "region": None if rng.random() < 0.015 else regions[region_idx],
                    "category": categories[cat_idx],
                    "sales_channel": channels[channel_idx],
                    "product_name": products[product_idx],
                    "units_sold": units,
                    "revenue_usd": revenue,
                    "profit_usd": profit,
                    "discount_pct": discount,
                }
            )
            order_id += 1

    return pd.DataFrame(records)


def main() -> None:
    output_path = Path(__file__).resolve().parent / "sample_sales_data.xlsx"
    df = build_sample_sales_dataframe()
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Sales_Transactions", index=False)
    print(f"Generated {output_path} ({len(df)} rows, {len(df.columns)} columns)")


if __name__ == "__main__":
    main()
