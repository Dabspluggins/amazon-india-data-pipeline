# Amazon India Data Pipeline & Analytics Dashboard

> **Tech Stack:** Python · Pandas · NumPy · SQLite · openpyxl · lxml · re

A two-part data project on the Amazon India product dataset (~1,500 rows scraped from the live platform):

1. **ETL Pipeline (DE)** — 5-stage Python pipeline that extracts, cleans, transforms, and loads data into SQLite with full validation
2. **Analytics Dashboard (DA)** — Programmatically generated dark-theme Excel dashboard built entirely with Python (openpyxl + lxml)

---

## Files

| File | Description |
|------|-------------|
| `amazon_etl.py` | 5-stage ETL pipeline: Extract → Transform → Build Tables → Load → Validate |
| `amazon_dashboard_v4.py` | Full dashboard build script: dark theme, KPI cards, 4 charts, 3D bevel borders |
| `Amazon_Dashboard_v4.xlsx` | Final Excel output (open in Excel/LibreOffice to view) |

---

## Part 1 — ETL Pipeline

### The Problem: 8 Data Quality Issues

The raw dataset arrived with serious quality issues that had to be resolved systematically before any analysis was possible:

| # | Issue | Fix |
|---|-------|-----|
| 1 | ₹ symbol corrupted as `â‚¹` (UTF-8/Windows-1252 mismatch) | `re.sub(r'^[^\d]+', '', str(v))` strips all non-digit prefix |
| 2 | Indian number format: `1,79,691` won't parse as int | Strip all commas before casting |
| 3 | Categories pipe-delimited: `Electronics\|Cables` | Split into `main_category` + `sub_category` |
| 4 | Discount stored as decimal (0.65 not 65%) | Multiply × 100, round to 1dp |
| 5 | Missing `rating_count` values (NaN) | Impute with column median before int cast |
| 6 | Duplicate product IDs | Deduplicate keeping highest review count row |
| 7 | Mixed `rating` data types (string/float) | `pd.to_numeric(..., errors='coerce')` |
| 8 | No `savings` column | Derive: `actual_price − discounted_price` |

### Pipeline Architecture (5 Stages)

```
Stage 1 — EXTRACT    → Load raw Excel, log row count
Stage 2 — TRANSFORM  → Apply all 8 cleaning steps, derive new columns
Stage 3 — BUILD      → Aggregate to category, discount-band, top-50 tables
Stage 4 — LOAD       → Write 5 tables to SQLite via pandas to_sql()
Stage 5 — VALIDATE   → Assert row counts, KPI totals, referential integrity
```

### Validated Output

| KPI | Value |
|-----|-------|
| Unique products loaded | 1,351 |
| Total reviews across dataset | 23,812,821 |
| Average discounted price | ₹3,305 |
| Average discount | 46.7% |
| Average rating | 4.09 / 5.0 |
| Discount vs Rating correlation | **−0.162** |

> **Key insight:** Heavier discounts do NOT produce better ratings. Discount strategy has no positive effect on customer satisfaction.

---

## Part 2 — Analytics Dashboard

### What Was Built

- **5 KPI cards** — Products, Reviews, Rating, Discount, Price — each with unique accent colour and 3D bevel border
- **4 charts** — Products by Category (cyan) · Avg Rating by Category (green) · Discount Band vs Avg Rating (coral) · Review Volume by Category (purple)
- **5 sheets** — Amazon Dashboard · Cleaned Data · Category Summary · Top 50 Products · Discount vs Rating

### Technical Challenges Solved

**Dark chart backgrounds in Excel:**
openpyxl has no native API for chart fill colour. Solved by post-processing the XLSX archive with `zipfile` + `lxml` to inject `solidFill` XML elements directly into each `xl/charts/chartN.xml` file:

```python
# Chart space background
spPr_space = etree.Element(f"{{{ns_c}}}spPr")
spPr_space.append(solid_fill_el(ns_a_main, BG_MID))
tree.append(spPr_space)
```

**3D bevel border effect:**
Top/Left edges use `thick` accent-coloured borders (simulating a light source from top-left).
Bottom/Right edges use `thick` near-black borders (`#040B18`) for the shadow/depth side.
Drop-shadow cells (filled near-black) are placed outside bottom and right edges.

---

## Colour Palette

| Name | Hex | Usage |
|------|-----|-------|
| BG_DARK | `#0A1628` | Canvas background |
| BG_MID | `#0F2044` | Title bar, chart space |
| BG_PANEL | `#162B52` | KPI cards, chart panels |
| CYAN | `#00D4FF` | Chart 1 / KPI 1 accent |
| GREEN | `#00E676` | Chart 2 / KPI 2 accent |
| GOLD | `#FFD600` | KPI 3 accent |
| CORAL | `#FF6B6B` | Chart 3 / KPI 4 accent |
| PURPLE | `#BB86FC` | Chart 4 / KPI 5 accent |
| SHADOW_DARK | `#040B18` | 3D border shadow side |

---

## How to Run

```bash
pip install pandas numpy openpyxl lxml

# Run ETL pipeline
python amazon_etl.py

# Build dashboard (requires cleaned data from ETL run)
python amazon_dashboard_v4.py
```

---

*Project by [Enyinnaya Daberechi](https://dabspluggins.github.io) · Data Analyst → Data Engineer*
