# 📊 Procurement Spend Analysis & Vendor Scorecard

![Excel](https://img.shields.io/badge/Microsoft_Excel-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)
![Python](https://img.shields.io/badge/Python-3776AB?style=for-the-badge&logo=python&logoColor=white)
![Domain](https://img.shields.io/badge/Domain-Procurement_%26_SCM-0A66C2?style=for-the-badge)

## 📌 Project Overview
An end-to-end **Procurement Spend Analytics & Supplier Performance** project simulating a corporate purchasing dataset of **500+ Purchase Orders (POs)**. Built to identify cost-saving opportunities, track **Maverick Spend**, flag **Price Variance (Leakage)**, and evaluate suppliers using a weighted **Vendor Scorecard** and **80/20 Pareto Analysis**.

---

## 🖼️ Executive Dashboard Preview
> *Interactive Excel Dashboard built with Pivot Tables, Slicers, Conditional Formatting, and Pareto Combo Charts.*

![Procurement Dashboard](images/dashboard_preview.png)

---

## 🎯 Key Procurement KPIs Analyzed
| Metric | Description | Result |
| :--- | :--- | :--- |
| **Total Spend** | Cumulative value across all processed POs | `$[Your Total Spend]` |
| **Maverick Spend %** | Off-contract / non-compliant purchasing spend | `[X]%` |
| **Price Leakage** | Excess spend paid above contracted unit prices | `$[Your Price Variance]` |
| **On-Time Delivery (OTD)** | Percentage of POs delivered on or before promised date | `[X]%` |
| **Top Spend Category** | Highest-impact category identified via Pareto analysis | `[Category Name] ([X]%)` |

---

## 🛠️ Methodology & Workflow
1. **Data Generation & Structuring (`Python`)**: Generated a realistic multi-category PO dataset (`procurement_po_dataset.csv`) covering IT Hardware, Raw Materials, Logistics, Facilities, and Office Supplies.
2. **Data Cleaning & Feature Engineering (`Excel`)**: Created calculated columns for `Total Spend`, `Price Variance`, `Delivery Delay (Days)`, `On-Time Status`, and `Maverick Spend Flag`.
3. **Category Spend & 80/20 Pareto Analysis**: Built Pivot Tables and a Pareto Combo Chart to isolate the vital few categories and vendors driving ~80% of total spend.
4. **Weighted Vendor Scorecard**: Evaluated suppliers across **On-Time Delivery**, **Price Compliance**, and **Contract Adherence**, classifying them into **Tier 1 (Preferred)**, **Tier 2 (Monitor)**, and **Tier 3 (Action Required)**.

---

## 💡 Strategic Recommendations
* **Vendor Consolidation:** Consolidate tail-spend suppliers in `[Top/Tail Category]` to negotiate volume discounts of 5–8%.
* **Maverick Spend Control:** Enforce PO approval workflows and catalog buying to reduce off-contract spend.
* **Price Variance Recovery:** Audit Tier 3 vendors showing recurring positive price variance against contracted rates.

---

## 📂 Repository Structure
* `procurement_spend_analysis.py` – Python script for dataset generation and automated KPI calculation.
* `data/` – Raw PO dataset and summarized category/vendor CSV outputs.
* `dashboard/` – Interactive Excel workbook containing Pivot Tables, Pareto charts, and the Executive Dashboard.
* `images/` – Dashboard preview visuals.

---

## 👤 Author
**Vitthal Sutar**  
Aspiring Procurement & Supply Chain Analyst | B.Tech CSE | SAP S/4HANA Learner  

[![LinkedIn](https://img.shields.io/badge/LinkedIn-0A66C2?style=for-the-badge&logo=linkedin&logoColor=white)](https://www.linkedin.com/in/vitthal-sutar-332066248)
[![GitHub](https://img.shields.io/badge/GitHub-181717?style=for-the-badge&logo=github&logoColor=white)](https://github.com/VitthalSutar)