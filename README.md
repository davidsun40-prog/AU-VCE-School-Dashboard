# VCE School Dashboard

An automated, self-contained Windows tool to systematically collect, merge, and analyse Melbourne high schools for VCE — covering school ratings, VCE multi-year results, early 2026 ATAR releases, 2027 Government catchment zones, tuition fees, suburb house prices, reviews/research links, and other key decision criteria.

## Quick Start

1. Double-click **`run.bat`** (or run `.\collect_schools.ps1` in PowerShell, then open `dashboard.html`).
2. Your browser will open **`dashboard.html`** directly from disk (no local web server or Python/Node installation required).
3. An Excel-ready spreadsheet is also exported to **`data/schools.csv`** and structured JSON to **`data/schools.json`**.

## Automatic Daily Refresh and Git Sync

1. Ensure Git Credential Manager is signed into GitHub on the Windows account that will run the task.
2. Double-click **`install-refresh-task.bat`**. It creates a daily Windows Task Scheduler task at 2:00 AM.
3. Test the task with:

```powershell
schtasks /Run /TN "AU VCE Dashboard Data Refresh"
```

4. Check progress and errors in `refresh.log` in the repository root.

The scheduled task runs `refresh-and-sync.bat`, collects fresh data without opening a browser, and commits/pushes only these generated dashboard files when they change:

- `data/schools.csv`
- `data/schools.json`
- `data/schools_bundle.js`
- `data/zones_melbourne.geojson`

No commit or push occurs when the refresh produces no data changes. The task is safe to run manually by double-clicking `refresh-and-sync.bat`.

## What Data Is Automatically Collected

| Category | Source | Fields Collected |
| :--- | :--- | :--- |
| **VCE Results & Pathways** | [VCAA SSCAI](https://www.vcaa.vic.edu.au/administration/school-administration/performance-senior-secondary/senior-secondary-completion-and-achievement-information) (2022–2025 + auto-discovers newer years) | Median VCE study score, % of 40+ scores, 4-year median trend, Units 3–4 cohort size, small-school flag, % satisfactory VCE completions, % VTAC tertiary applications, subject breadth, VET certificates, Higher Education Studies (HES), IB Diploma, VCE VM, VCE Baccalaureate |
| **2026 Early VCE / ATAR** | [Schools360](https://www.schools-360.com.au/vce-results-2026) | Median ATAR, 2026 Median Study Score, ATAR 90+ / 95+ / 99+ %, 40+ %, release source |
| **Holistic School Ratings** | [Schools360](https://www.schools-360.com.au/best-schools-melbourne-victoria-2025-ranking) | S360 Composite Rating % plus 5-pillar breakdown (Academic Excellence, Student Wellbeing, Learning Opportunities, Learning Environment, Institutional Excellence) & qualitative summary |
| **Location & Catchment Zones** | [DataVic](https://discover.data.vic.gov.au/) (School Locations 2026 & Gov School Zones 2027) | Street address, suburb, postcode, LGA, Metro area, phone, exact lat/lon, and 2027 Secondary Year 7 catchment polygons (`data/zones_melbourne.geojson`) |
| **Housing Affordability** | [Valuer General Victoria](https://discover.data.vic.gov.au/dataset/victorian-property-sales-report-median-house-by-suburb) (CC BY 4.0) | Quarterly median house-sale price and reported sales count for each school suburb; if a zoned Government school suburb is missing, the nearest different priced school suburb within 5 km is used and labelled as a proxy |
| **Tuition Fees** | [ComparePrivateSchools](https://www.compareprivateschools.com.au/private-school-fees/melbourne/) & [GoodSchoolsGuide](https://www.goodschools.com.au/) | 2026 Year 12 & Year 7 tuition fees, boarding fees, denomination, fee-check date, and starting secondary fees |
| **Curriculum & Reviews** | GoodSchoolsGuide + Pre-built Review Links | Gender, affiliation, LOTE languages, extension/accelerated programs, CRICOS international status, official school website URLs, plus direct links to Google Reviews, Reddit `r/melbourne`, Homely suburb reviews, ACARA MySchool, and FindMySchool |

## Collector CLI Options (`collect_schools.ps1`)

```powershell
# Default: Greater Melbourne Metro schools, deep-enriches top 80 schools (cached for 24-168h)
.\collect_schools.ps1

# Deep-enrich more schools (e.g., top 180) with 5-pillar ratings, LOTE languages & GoodSchools fees
.\collect_schools.ps1 -DeepEnrichTop 180

# Include regional Victorian schools alongside Melbourne
.\collect_schools.ps1 -IncludeRegional

# Force fresh downloads ignoring local cache in data/cache/
.\collect_schools.ps1 -ForceRefresh

# Set a custom default home reference coordinate
.\collect_schools.ps1 -HomeLat -37.8190 -HomeLon 145.1230 -HomeName "Box Hill"
```

## Dashboard Features (`dashboard.html`)

- **Responsive device versions**: Open `index.html` for automatic device routing:
  - Phones use `dashboard-mobile.html`
  - Tablets use `dashboard-tablet.html`
  - Desktops use `dashboard.html`
  - Add `?view=mobile`, `?view=tablet`, or `?view=desktop` to force a specific layout.

- **Home Location & Live 2027 Zone Finder**: Requests browser GPS on launch to set the home reference, calculate distances to all 384 schools, and identify the 2027 zoned Government secondary school. GPS requires browser permission; if unavailable, select a Melbourne suburb or enter coordinates.
- **Interactive Filtering & Presets**: Filter by Sector, Entry Type (`Zoned Government`, `Selective Entry`, `Open / Application`), Gender, Minimum Median Score, 40+ %, Maximum Tuition Fee, Distance, IB Diploma, VCE VM, and Cohort Reliability (excluding small/emerging cohorts by default).
- **Value-for-Money Analysis**: Keeps the fee-based index for private and non-zoned schools. For zoned Government schools, `adjusted index = fee-only index × (median across school suburbs ÷ this school's reported suburb median or nearby-suburb proxy)`, so higher-cost locations reduce the index. The latest Valuer General Victoria quarterly report is used; neither a school-suburb price nor its labelled nearby-suburb fallback is a catchment-wide median. If no suburb median or nearby priced school suburb within 5 km is available, the adjusted index is unavailable and the fee-only baseline is shown in the dossier.
- **Smart Recommendation**: Enter gross annual household income to compare a selected Year 7 or Year 12 annual tuition fee for Catholic and Independent schools (Government schools are excluded), or an estimated 30-year principal-and-interest mortgage for zoned Government schools. Mortgage estimates use reported school-suburb prices where available and a labelled nearest-priced school-suburb proxy within 5 km otherwise; deposit, interest rate, and income-share budget limit are adjustable. Affordable schools are ranked by VCE performance, affordability (lower annual cost as a share of income is better), and value-index percentiles; the default weights are 60% / 20% / 20%, with performance and affordability weights adjustable. All Rankings & Explorer filters, including distance, also apply to recommendations. Defaults are planning assumptions, not financial advice; mortgage estimates exclude taxes, insurance, maintenance, fees, and other debts. Income is used in the page only and is not saved.
- **Side-by-Side Comparison Matrix**: Compare up to 5 shortlisted schools across 20+ academic, financial, curriculum, and location attributes.
- **Personal Review & Open-Day Tracker**: Star schools, record personal 1–5 ratings and open-day notes (persisted locally in browser `localStorage`, with JSON backup/restore).
- **School Website Links**: Open the official school website from a school's row or dossier.
- **Shared Explorer Filters**: Use the same filters and presets on both the Rankings & Explorer and Fee vs VCE & Trends tabs.
- The collector bundles the MIT-licensed `ExcelDataReader` assembly in `tools/` to read the Valuer General's legacy Excel report; its license is included alongside it.
