"""
================================================================================
Project 1: Procurement Spend Analysis & Vendor Scorecard Engine
Author: Vitthal Sutar
Description:
    A self-contained procurement analytics script that:
    1. Generates a realistic 500-transaction Purchase Order (PO) dataset.
    2. Computes core procurement KPIs:
       - Total Spend & Category Spend Breakdown
       - 80/20 Pareto Spend Concentration
       - On-Time Delivery (OTD %)
       - Price Variance / Invoice Leakage (Contract vs. Invoiced Price)
       - Maverick Spend % (Off-Contract Purchases)
       - Quality Defect Rate %
       - Weighted Vendor Performance Scorecard (0-100 scale)
    3. Exports 3 clean CSV files ready for Excel Pivot Tables or Power BI.

Dependencies:
    Uses only the Python Standard Library (no pip installs required).
================================================================================
"""

import csv
import random
from collections import defaultdict
from datetime import date, timedelta
from pathlib import Path


# ------------------------------------------------------------------------------
# 1. Configuration & Master Data
# ------------------------------------------------------------------------------
RANDOM_SEED = 42          # Ensures reproducible numbers for your resume & portfolio
NUM_RECORDS = 500         # Number of Purchase Orders to simulate
START_DATE = date(2025, 1, 1)
END_DATE = date(2025, 12, 31)

# Category master data: (category_name, min_unit_price, max_unit_price, min_qty, max_qty)
CATEGORIES = [
    ("Raw Materials", 120.0, 450.0, 20, 150),
    ("IT Hardware & Software", 300.0, 1800.0, 2, 25),
    ("Logistics & Freight", 150.0, 600.0, 5, 40),
    ("MRO Supplies", 25.0, 180.0, 15, 120),
    ("Facilities & Maintenance", 80.0, 350.0, 5, 50),
    ("Professional Services", 500.0, 2000.0, 1, 10),
]

# Vendor master data with realistic performance profiles:
# (vendor_name, primary_category, otd_prob, defect_prob, overcharge_prob, maverick_prob, weight)
VENDORS = [
    ("GlobalRaw Corp", "Raw Materials", 0.94, 0.02, 0.05, 0.04, 18),
    ("Precision Parts Inc", "Raw Materials", 0.78, 0.08, 0.18, 0.12, 11),
    ("TechCore Systems", "IT Hardware & Software", 0.92, 0.02, 0.06, 0.05, 14),
    ("Vanguard IT Services", "IT Hardware & Software", 0.84, 0.04, 0.14, 0.15, 8),
    ("SwiftMove Logistics", "Logistics & Freight", 0.89, 0.03, 0.08, 0.06, 12),
    ("Reliance Freight Co", "Logistics & Freight", 0.72, 0.09, 0.22, 0.20, 7),
    ("Apex Industrial Supplies", "MRO Supplies", 0.95, 0.01, 0.04, 0.05, 10),
    ("PrimeMRO Solutions", "MRO Supplies", 0.81, 0.06, 0.15, 0.18, 6),
    ("Metro Facilities Ltd", "Facilities & Maintenance", 0.90, 0.03, 0.07, 0.08, 6),
    ("Horizon Packaging", "MRO Supplies", 0.86, 0.05, 0.10, 0.10, 4),
    ("Vertex Consulting", "Professional Services", 0.93, 0.01, 0.05, 0.09, 2),
    ("Nova Office Solutions", "Facilities & Maintenance", 0.76, 0.07, 0.19, 0.25, 2),
]


# ------------------------------------------------------------------------------
# 2. Dataset Generation
# ------------------------------------------------------------------------------
def generate_po_dataset(num_records: int = NUM_RECORDS) -> list[dict]:
    """
    Generates a realistic list of Purchase Order (PO) transaction dictionaries.

    Each PO captures pricing, delivery timelines, contract compliance, and
    quality outcomes so that downstream analytics mirror real corporate P2P data.
    """
    random.seed(RANDOM_SEED)
    category_lookup = {cat[0]: cat for cat in CATEGORIES}
    vendor_weights = [v[6] for v in VENDORS]
    total_days = (END_DATE - START_DATE).days

    records = []

    for idx in range(1, num_records + 1):
        # Select vendor using realistic Pareto-like spend distribution weights
        vendor = random.choices(VENDORS, weights=vendor_weights, k=1)[0]
        v_name, category, otd_prob, defect_prob, overcharge_prob, maverick_prob, _ = vendor
        _, min_price, max_price, min_qty, max_qty = category_lookup[category]

        # Generate PO date and promised delivery window (5 to 21 days lead time)
        po_date = START_DATE + timedelta(days=random.randint(0, total_days))
        lead_time = random.randint(5, 21)
        promised_date = po_date + timedelta(days=lead_time)

        # Determine on-time vs. delayed delivery
        if random.random() <= otd_prob:
            delay_days = random.randint(-2, 0)  # Early or exactly on time
            otd_status = "Yes"
        else:
            delay_days = random.randint(1, 14)  # Late delivery
            otd_status = "No"
        actual_date = promised_date + timedelta(days=delay_days)

        # Determine quantity and contract vs. invoiced pricing
        quantity = random.randint(min_qty, max_qty)
        unit_contract_price = round(random.uniform(min_price, max_price), 2)

        # Simulate invoice price variance (overcharge / price leakage vs. minor savings)
        if random.random() <= overcharge_prob:
            variance_pct = random.uniform(0.02, 0.12)  # 2% to 12% price leakage
            unit_invoiced_price = round(unit_contract_price * (1 + variance_pct), 2)
        elif random.random() <= 0.08:
            variance_pct = random.uniform(-0.04, -0.01)  # 1% to 4% negotiated discount
            unit_invoiced_price = round(unit_contract_price * (1 + variance_pct), 2)
        else:
            unit_invoiced_price = unit_contract_price

        total_contract_val = round(unit_contract_price * quantity, 2)
        total_invoiced_val = round(unit_invoiced_price * quantity, 2)
        price_variance = round(total_invoiced_val - total_contract_val, 2)

        # Contract compliance (On-Contract vs. Maverick / Off-Contract spend)
        contract_status = "Maverick" if random.random() <= maverick_prob else "On-Contract"

        # Quality inspection outcome
        defect_flag = "Yes" if random.random() <= defect_prob else "No"

        records.append({
            "PO_Number": f"PO-2025-{idx:04d}",
            "PO_Date": po_date.isoformat(),
            "Vendor_Name": v_name,
            "Category": category,
            "Contract_Status": contract_status,
            "Quantity": quantity,
            "Unit_Contract_Price": unit_contract_price,
            "Unit_Invoiced_Price": unit_invoiced_price,
            "Total_Contract_Value": total_contract_val,
            "Total_Invoiced_Value": total_invoiced_val,
            "Price_Variance": price_variance,
            "Promised_Delivery_Date": promised_date.isoformat(),
            "Actual_Delivery_Date": actual_date.isoformat(),
            "Delivery_Delay_Days": max(0, delay_days),
            "On_Time_Delivery": otd_status,
            "Defect_Flag": defect_flag,
        })

    return records


# ------------------------------------------------------------------------------
# 3. KPI Calculation & Vendor Scorecard Engine
# ------------------------------------------------------------------------------
def analyze_procurement_data(records: list[dict]) -> tuple[dict, list[dict], list[dict]]:
    """
    Computes executive KPIs, category spend summaries, and a weighted
    vendor performance scorecard from the raw PO records.

    Vendor Scorecard Weighting Formula (Total = 100 points):
        - 40% On-Time Delivery Rate (OTD %)
        - 30% Quality Pass Rate (100% - Defect Rate %)
        - 30% Price Compliance Rate (% of POs without invoice overcharges)
    """
    if not records:
        raise ValueError("Cannot analyze an empty PO dataset.")

    total_pos = len(records)
    total_spend = sum(r["Total_Invoiced_Value"] for r in records)
    total_contract_val = sum(r["Total_Contract_Value"] for r in records)
    total_variance = round(total_spend - total_contract_val, 2)

    # Sum only positive variances to measure pure invoice overcharge leakage
    price_leakage = round(sum(r["Price_Variance"] for r in records if r["Price_Variance"] > 0), 2)
    maverick_spend = round(
        sum(r["Total_Invoiced_Value"] for r in records if r["Contract_Status"] == "Maverick"), 2
    )
    otd_count = sum(1 for r in records if r["On_Time_Delivery"] == "Yes")
    defect_count = sum(1 for r in records if r["Defect_Flag"] == "Yes")

    executive_kpis = {
        "total_pos": total_pos,
        "total_spend": round(total_spend, 2),
        "total_contract_value": round(total_contract_val, 2),
        "net_price_variance": total_variance,
        "price_leakage": price_leakage,
        "maverick_spend": maverick_spend,
        "maverick_spend_pct": round((maverick_spend / total_spend) * 100, 2) if total_spend else 0.0,
        "overall_otd_pct": round((otd_count / total_pos) * 100, 2),
        "overall_defect_pct": round((defect_count / total_pos) * 100, 2),
    }

    # --- Category Spend Breakdown ---
    cat_agg = defaultdict(lambda: {"pos": 0, "spend": 0.0, "maverick": 0.0, "leakage": 0.0})
    for r in records:
        c = cat_agg[r["Category"]]
        c["pos"] += 1
        c["spend"] += r["Total_Invoiced_Value"]
        if r["Contract_Status"] == "Maverick":
            c["maverick"] += r["Total_Invoiced_Value"]
        if r["Price_Variance"] > 0:
            c["leakage"] += r["Price_Variance"]

    category_summary = []
    for cat_name, stats in sorted(cat_agg.items(), key=lambda x: x[1]["spend"], reverse=True):
        spend = round(stats["spend"], 2)
        category_summary.append({
            "Category": cat_name,
            "PO_Count": stats["pos"],
            "Total_Spend": spend,
            "Spend_Share_Pct": round((spend / total_spend) * 100, 2) if total_spend else 0.0,
            "Maverick_Spend": round(stats["maverick"], 2),
            "Maverick_Pct": round((stats["maverick"] / spend) * 100, 2) if spend else 0.0,
            "Price_Leakage": round(stats["leakage"], 2),
        })

    # --- Vendor Scorecard & 80/20 Pareto Analysis ---
    ven_agg = defaultdict(lambda: {
        "category": "",
        "pos": 0,
        "spend": 0.0,
        "otd": 0,
        "defects": 0,
        "price_compliant": 0,
        "leakage": 0.0,
        "maverick": 0.0,
    })

    for r in records:
        v = ven_agg[r["Vendor_Name"]]
        v["category"] = r["Category"]
        v["pos"] += 1
        v["spend"] += r["Total_Invoiced_Value"]
        if r["On_Time_Delivery"] == "Yes":
            v["otd"] += 1
        if r["Defect_Flag"] == "Yes":
            v["defects"] += 1
        if r["Price_Variance"] <= 0:
            v["price_compliant"] += 1
        else:
            v["leakage"] += r["Price_Variance"]
        if r["Contract_Status"] == "Maverick":
            v["maverick"] += r["Total_Invoiced_Value"]

    vendor_scorecard = []
    cumulative_spend = 0.0

    # Sort vendors by descending spend to compute 80/20 Pareto cumulative share
    for v_name, stats in sorted(ven_agg.items(), key=lambda x: x[1]["spend"], reverse=True):
        pos = stats["pos"]
        spend = round(stats["spend"], 2)
        cumulative_spend += spend

        otd_pct = round((stats["otd"] / pos) * 100, 2)
        quality_pass_pct = round(((pos - stats["defects"]) / pos) * 100, 2)
        price_compliance_pct = round((stats["price_compliant"] / pos) * 100, 2)

        # Weighted Composite Score (0-100)
        composite_score = round(
            (0.40 * otd_pct) + (0.30 * quality_pass_pct) + (0.30 * price_compliance_pct), 2
        )

        # Assign Vendor Performance Tier
        if composite_score >= 92.0:
            tier = "Tier 1 - Strategic"
        elif composite_score >= 85.0:
            tier = "Tier 2 - Approved"
        else:
            tier = "Tier 3 - Needs Review"

        vendor_scorecard.append({
            "Vendor_Name": v_name,
            "Primary_Category": stats["category"],
            "PO_Count": pos,
            "Total_Spend": spend,
            "Spend_Share_Pct": round((spend / total_spend) * 100, 2) if total_spend else 0.0,
            "Cumulative_Spend_Pct": round((cumulative_spend / total_spend) * 100, 2) if total_spend else 0.0,
            "OTD_Pct": otd_pct,
            "Quality_Pass_Pct": quality_pass_pct,
            "Price_Compliance_Pct": price_compliance_pct,
            "Price_Leakage": round(stats["leakage"], 2),
            "Maverick_Spend": round(stats["maverick"], 2),
            "Composite_Score": composite_score,
            "Performance_Tier": tier,
        })

    return executive_kpis, category_summary, vendor_scorecard


# ------------------------------------------------------------------------------
# 4. CSV Export & Console Report
# ------------------------------------------------------------------------------
def export_to_csv(filepath: Path, rows: list[dict]) -> None:
    """Writes a list of uniform dictionaries to a UTF-8 CSV file."""
    if not rows:
        raise ValueError(f"No data available to write to {filepath}.")
    with filepath.open(mode="w", newline="", encoding="utf-8") as csv_file:
        writer = csv.DictWriter(csv_file, fieldnames=list(rows[0].keys()))
        writer.writeheader()
        writer.writerows(rows)


def print_executive_report(kpis: dict, categories: list[dict], vendors: list[dict]) -> None:
    """Prints a formatted executive procurement summary to the terminal."""
    print("=" * 80)
    print("PROCUREMENT SPEND ANALYSIS & VENDOR SCORECARD REPORT (FY 2025)")
    print("=" * 80)
    print(f"Total Purchase Orders Analyzed : {kpis['total_pos']:,}")
    print(f"Total Invoiced Spend           : ${kpis['total_spend']:,.2f}")
    print(f"Total Contract Value           : ${kpis['total_contract_value']:,.2f}")
    print(f"Identified Price Leakage       : ${kpis['price_leakage']:,.2f}")
    print(f"Maverick (Off-Contract) Spend  : ${kpis['maverick_spend']:,.2f} ({kpis['maverick_spend_pct']}%)")
    print(f"Overall On-Time Delivery (OTD) : {kpis['overall_otd_pct']}%")
    print(f"Overall Quality Defect Rate    : {kpis['overall_defect_pct']}%")
    print()

    print("-" * 80)
    print("SPEND BY CATEGORY")
    print("-" * 80)
    print(f"{'Category':<26} {'POs':>5} {'Total Spend':>14} {'Share':>8} {'Maverick %':>11} {'Leakage':>11}")
    for c in categories:
        print(
            f"{c['Category']:<26} {c['PO_Count']:>5} "
            f"${c['Total_Spend']:>13,.2f} {c['Spend_Share_Pct']:>7.1f}% "
            f"{c['Maverick_Pct']:>10.1f}% ${c['Price_Leakage']:>10,.2f}"
        )
    print()

    print("-" * 80)
    print("VENDOR SCORECARD & 80/20 PARETO RANKING (Sorted by Spend)")
    print("-" * 80)
    print(f"{'Vendor':<25} {'Spend':>13} {'Cum%':>6} {'OTD%':>6} {'Qual%':>6} {'Score':>6}  {'Tier'}")
    for v in vendors:
        print(
            f"{v['Vendor_Name']:<25} ${v['Total_Spend']:>12,.2f} "
            f"{v['Cumulative_Spend_Pct']:>5.1f}% {v['OTD_Pct']:>5.1f}% "
            f"{v['Quality_Pass_Pct']:>5.1f}% {v['Composite_Score']:>6.1f}  {v['Performance_Tier']}"
        )
    print("=" * 80)


# ------------------------------------------------------------------------------
# 5. Main Execution Entry Point
# ------------------------------------------------------------------------------
def main() -> None:
    """Orchestrates dataset generation, KPI computation, and CSV exports."""
    try:
        output_dir = Path.cwd()

        # Step 1: Generate 500 PO transactions
        po_records = generate_po_dataset(NUM_RECORDS)

        # Step 2: Run analytics and vendor scorecard calculations
        kpis, category_summary, vendor_scorecard = analyze_procurement_data(po_records)

        # Step 3: Export datasets for Excel / Power BI dashboarding
        po_csv = output_dir / "procurement_po_dataset.csv"
        cat_csv = output_dir / "category_spend_summary.csv"
        ven_csv = output_dir / "vendor_scorecard_summary.csv"

        export_to_csv(po_csv, po_records)
        export_to_csv(cat_csv, category_summary)
        export_to_csv(ven_csv, vendor_scorecard)

        # Step 4: Print formatted executive summary
        print_executive_report(kpis, category_summary, vendor_scorecard)
        print("\nExported CSV files successfully:")
        print(f"  1. {po_csv.name} (Raw 500-PO dataset for Pivot Tables / Power BI)")
        print(f"  2. {cat_csv.name} (Category spend & maverick analysis)")
        print(f"  3. {ven_csv.name} (Weighted vendor scorecard & Pareto ranking)")

    except (OSError, ValueError) as err:
        print(f"[ERROR] Failed to complete procurement analysis: {err}")


if __name__ == "__main__":
    main()