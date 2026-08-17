# Vehicle Listing Verification MIS 🚗📊

An automated **Management Information System (MIS)** built entirely in MS Excel to track, verify, and report on vehicle listing data — modeled on a real-world vehicle-classifieds workflow where listings are submitted, verified for accuracy, and audited for data-quality issues.

The workbook turns a **10,000-row raw dataset** into fully dynamic **Weekly** and **Monthly** MIS reports — no pivot table refreshes needed. Change one input cell (a date range or a month), and the entire report recalculates instantly.

---


## 🧱 Workbook Structure

### 1. Raw Data
10,000 vehicle listing records with the following fields:
- Vehicle ID, Make, Model, Variant, Year
- City (`Delhi`, `Gurugram`, `Noida`, `Faridabad`, `Ghaziabad`, `Manesar`)
- Listed Price (INR Lakh)
- Data Source (`Field Agent`, `Dealer Upload`, `Customer Submission`)
- Assigned Agent (12 field agents)
- Date Listed / Date Verified
- Verification Status (`Verified`, `Pending`, `Rejected`, `Needs Correction`)
- Images Uploaded, Image Compliant (Y/N)
- Discrepancy Flag (Y/N) & Discrepancy Type (`Missing Spec`, `Wrong Price`, `Image Mismatch`, `Wrong Registration No.`, `Incomplete Address`)
- Priority (`High`, `Medium`, `Low`)
- TAT (Turnaround Time, in days — auto-calculated from Date Listed → Date Verified)

### 2. Weekly MIS Report
Driven by two input cells: **Start Date** and **End Date**.

- **Section A — Volume & Completion KPIs:** Total listings, Verified, Pending, Rejected, Needs Correction, Verification Completion %, Overall Discrepancy Rate, Average TAT — each compared against the prior week with a `Change` column
- **Section B — Agent-wise Performance:** Assigned, Verified, Pending, Discrepancy Rate, and Avg TAT per agent
- **Section C — Top Discrepancy Types:** Count and % of listings for each discrepancy type

### 3. Monthly MIS Report
Driven by a **Month + Year** input.

- **Section A — Volume & Completion KPIs:** Same core KPIs as the weekly report, plus an **Image Compliance Rate**, each benchmarked against a **Target** (e.g. Verification Completion ≥ 90%, Discrepancy Rate ≤ 15%, TAT ≤ 3 days, Image Compliance ≥ 95%)
- **Section B — City-wise Summary:** Total listings, Pending %, and Discrepancy Rate per city
- **Section C — Data Source Quality Comparison:** Discrepancy Rate and Image Non-Compliance Rate by source (Field Agent / Dealer Upload / Customer Submission)
- **Section D — Agent-wise Performance:** Full monthly performance breakdown per agent
- **Section E — Agent Ranking:** Auto-generated **Best 3 / Worst 3** agents by discrepancy rate

---

## ⚙️ How It Works

The whole system runs on **native Excel formulas** — no VBA, no macros, no manual pivot refresh:

- `COUNTIFS` / `AVERAGEIFS` — dynamic filtering by date range, agent, city, or data source
- `IFERROR` — clean handling of divide-by-zero and blank-data edge cases (e.g. an agent with zero assigned listings that week)
- `INDEX` / `MATCH` + `LARGE` / `SMALL` — auto-ranks agents by discrepancy rate to surface top and bottom performers without manual sorting
- **Helper cells** (`Month #`, `Last Month #`, `Last Month Year`) — handle month-over-month comparison logic correctly, including the January → December year rollover
- Single **input-driven design** — the Weekly report recalculates off a Start/End Date pair; the Monthly report recalculates off a Month/Year pair

---

## 📌 Sample KPIs Tracked

- Total Listings Received (with week-over-week / month-over-month change)
- Verification Completion %
- Overall Discrepancy Rate
- Average Turnaround Time (TAT)
- Image Compliance Rate
- Agent-wise discrepancy rate & TAT
- City-wise pending % and discrepancy rate
- Data source quality (Field Agent vs Dealer Upload vs Customer Submission)

---

## 🛠️ Skills Demonstrated

`MS Excel (Advanced)` · `MIS Reporting` · `COUNTIFS/AVERAGEIFS` · `INDEX/MATCH` · `IFERROR` · `Dynamic Dashboards` · `Data Verification` · `KPI Design` · `Data Cleaning`

---

## 🚀 How to Use

1. Download `Vehicle_Listing_MIS_Project.xlsx` and open in Excel (or upload to Google Sheets — formulas are compatible with minor adjustments).
2. Go to the **Weekly MIS Report** sheet → enter a **Start Date** and **End Date** in the yellow input cells.
3. Go to the **Monthly MIS Report** sheet → select a **Month** and **Year** in the yellow input cells.
4. All KPIs, agent scorecards, and rankings recalculate automatically.

---
