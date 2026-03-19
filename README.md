# ⚙️ Energy Operations Data Audit & Reporting Automation

**Tech Stack:** Python (pandas, NumPy, openpyxl) · Excel · Data Governance Framework  
**Dataset:** 500 synthetic energy equipment inspection records across 5 field sites  
**Business Context:** Automates multi-site data consolidation and QA auditing — replacing 4-6 hours of weekly manual work

---

## 📊 Business Problem

Field operations teams at 5 sites submit separate Excel reports weekly. A central analyst must manually copy-paste, validate, and reconcile these into a master workbook before any reporting can happen. This pipeline automates the entire process: ingest → audit → clean → consolidate → report.

---

## 🔍 Key Outcomes

| Metric | Result |
|--------|--------|
| Records processed | 500 across 5 sites |
| Data quality issues detected | 76 flags (vs 35 injected — auditor found additional inconsistencies) |
| Accuracy before cleaning | 97.0% |
| Accuracy after cleaning | ~98.0% |
| Records removed (duplicates) | 10 |
| Manual time replaced | ~4–6 hours/week |
| Automated runtime | < 5 seconds |

---

## 🗂️ Project Structure

```
ops-audit/
├── data/
│   ├── ops_audit_pipeline.py     # Full pipeline: generate → audit → clean → export
│   ├── site_report_apa.csv       # Apapa Terminal raw report
│   ├── site_report_lek.csv       # Lekki Depot raw report
│   ├── site_report_por.csv       # Port Harcourt Hub raw report
│   ├── site_report_war.csv       # Warri Station raw report
│   └── site_report_kad.csv       # Kaduna North raw report
├── outputs/
│   └── Operations_Audit_Report.xlsx   # 4-sheet consolidated workbook
└── visuals/                           # Dashboard screenshots (Power BI export placeholder)
```

---

## 🧹 Audit Framework (DAMA DMBOK Aligned)

The pipeline runs **5 data quality check categories** on every record:

| Category | What It Checks | Example Flag |
|----------|---------------|--------------|
| **Completeness** | Required fields populated | Missing `technician_id` |
| **Validity** | Values within expected domain | `pressure_psi = -999` |
| **Uniqueness** | No duplicate record IDs | `APA-0012` appears twice |
| **Consistency** | Related fields are logically coherent | Decommissioned equipment with high operating hours |
| **Timeliness** | Dates within expected range | Inspection date in 2025 |

Each flag is logged with: site, row index, field name, check type, severity (HIGH/MEDIUM/LOW), and message.

---

## 📊 Excel Output Structure

The consolidated `Operations_Audit_Report.xlsx` contains 4 sheets:

1. **Executive Summary** — KPI scorecard with before/after accuracy, color-coded cells
2. **Consolidated Data** — All 490 clean records with alternating row formatting
3. **Site Summary** — Per-site aggregations: record count, operational status, avg pressure/temp
4. **QA Flags** — Full audit log with color-coded severity (RED=HIGH, YELLOW=MEDIUM, GREEN=LOW)

---

## 🔧 Cleaning Decisions

| Issue | Action | Rationale |
|-------|--------|-----------|
| Negative pressure values | Set to NaN | Cannot impute physical measurements; flagged for re-measurement |
| Temperature > 300°C | Set to NaN | Exceeds safe operating range; requires field verification |
| Duplicate record IDs | Keep first occurrence | Re-submissions are typically corrected versions |
| Missing technician ID | Fill "UNASSIGNED" | Preserves record; enables downstream assignment workflow |

---

## 🚀 How to Run

```bash
python data/ops_audit_pipeline.py
```

Output: `outputs/Operations_Audit_Report.xlsx`

**Requirements:** `pandas`, `numpy`, `openpyxl`

---

## 💡 Extension Opportunities

- Schedule via cron/Task Scheduler for fully automated weekly runs
- Connect to SharePoint/OneDrive for direct site report ingestion
- Add email notification when HIGH severity flags exceed threshold
- Export QA flags to Power BI for live monitoring dashboard — screenshots can be saved to `/visuals`
