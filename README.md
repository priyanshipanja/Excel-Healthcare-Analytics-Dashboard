# Healthcare Patient & Blood Group Analysis Dashboard | Microsoft Excel

<p align="left">
  <img src="https://img.shields.io/badge/Microsoft%20Excel-Interactive%20Dashboard-1FD2A9?style=for-the-badge&logo=microsoftexcel&logoColor=050709" alt="Microsoft Excel" />
  <img src="https://img.shields.io/badge/PivotTables-7%20Linked%20Pivots-0F6B5A?style=for-the-badge" alt="PivotTables" />
  <img src="https://img.shields.io/badge/Slicers-Gender%20%7C%20Blood%20Group%20%7C%20Dept-1FD2A9?style=for-the-badge" alt="Excel Slicers" />
  <img src="https://img.shields.io/badge/Dataset-54%2C966%20Patient%20Records-050709?style=for-the-badge" alt="54,966 Records" />
</p>

An interactive **Healthcare Analytics Dashboard** built in **Microsoft Excel** (`Healthcare_Patient_Blood_Group_Dashboard.xlsx`) on a dark obsidian & mint-teal executive theme (`#050709` canvas, `#1FD2A9` mint-teal, `#0F6B5A` deep emerald) to transform `55,500` raw Kaggle healthcare records (`54,966` cleaned unique admissions) into dynamic KPIs, PivotCharts, and Slicer-driven visual insights.

---

## Dashboard Preview (Microsoft Excel)

![Healthcare Patient and Blood Group Analysis Dashboard in Microsoft Excel](./assets/excel_dashboard_preview.png)

---

## Project Objective

Provide hospital administrators and healthcare analysts with a consolidated, single-screen view of patient demographics, blood-group demand, clinical department billing, length-of-stay patterns, and admission trends—fully interactive via native Excel Slicers.

---

## Key Areas of Analysis

- **Patient Demographics & Gender Distribution:** Dynamic KPI tracking of **Total Patients (`54,966`)**, **Average Age (`51.54` yrs)**, and balanced gender splits across clinical cohorts.
- **Blood Group-wise Patient Analysis:** Clustered column comparison across all 8 blood types (`A+`, `A-`, `AB+`, `AB-`, `B+`, `B-`, `O+`, `O-`) split by `Male` and `Female`.
- **Department-wise Treatment Cost Analysis:** Horizontal billing comparison across 6 clinical departments mapped from medical conditions (`Endocrinology`, `General Medicine`, `Orthopedics`, `Cardiology`, `Pulmonology`, `Oncology`) averaging **`$25,546.24`** per patient (`$1,404.17M` total).
- **Patient Stay Duration Analysis:** Doughnut breakdown across **Short Stay (`1–10d`)**, **Medium Stay (`11–20d`)**, and **Long Stay (`21+d`)**, averaging **`15.50` days**.
- **Monthly Patient Admission Trends:** Longitudinal line chart tracking monthly admission volume across `2019–2024`.
- **Patient Status & Admission Type Analysis:** Pie distribution of **Discharged (`Normal`)**, **Under Treatment (`Inconclusive`)**, and **Follow-Up Required (`Abnormal`)**, paired with clustered `Blood Group × Admission Type` (`Elective`, `Emergency`, `Urgent`) volume.

---

## Excel Architecture & Technical Implementation

| Workbook Sheet | Purpose |
| :--- | :--- |
| **`Dashboard`** | Pure black (`#050709`) executive canvas with zero gridlines, 4 rounded KPI cards formula-linked to Pivot outputs, 6 PivotCharts, and 3 styled native Slicers (`Gender`, `Blood Group`, `Department`). |
| **`Pivot_Engine`** | Houses 7 synchronized PivotTables sharing a single PivotCache (`pt_KPI`, `pt_BloodGender`, `pt_DeptCost`, `pt_StayDur`, `pt_Status`, `pt_Monthly`, `pt_BloodAdmit`). |
| **`Patient_Data`** | Deduplicated `54,966`-row Excel Table (`tbl_Patients`) cleaned via Python (`scripts/prepare_healthcare_data.py`), with derived `Stay_Days`, `Stay_Category`, `Department`, `Patient_Status`, `Age_Group`, and `Admission_Month` columns. |

### Technical Skills & Tools
- **Microsoft Excel** (PivotTables, PivotCharts, Slicers, Custom Slicer Style, Formula-Linked KPI Cards)
- **Data Cleaning & Transformation** (`534` duplicate rows removed, negative billing anomalies normalized, date-diff stay calculation)
- **Python Automation** (`pandas`, `pywin32` Excel COM automation in `scripts/build_excel_dashboard.py`)

---

## Quickstart & Verification

```powershell
pip install -r requirements.txt

# 1. Clean raw Kaggle healthcare dataset
python scripts/prepare_healthcare_data.py

# 2. Build native Microsoft Excel workbook (.xlsx) + export preview PNG
python scripts/build_excel_dashboard.py

# 3. Verify data integrity, PivotTables, PivotCharts, and Slicers
python -m unittest discover -s tests -v
```

Open **`Healthcare_Patient_Blood_Group_Dashboard.xlsx`** directly in **Microsoft Excel** and click any **Gender**, **Blood Group**, or **Department** Slicer button to cross-filter all KPIs and charts live.
