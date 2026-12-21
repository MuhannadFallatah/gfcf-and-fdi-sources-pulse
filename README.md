# GFCF and FDI Sources - Pulse â€” GitHub Pages

This repository template provides a static dashboard for 25 Saudi KPI groups
and 27 data series, including the separate quarterly MOF series KPI 16.1 and the GDP-publication series KPI 2.1,
plus a scheduled GitHub Actions job that extracts available official GASTAT
workbooks and rebuilds the Excel and JSON downloads.

## Hosting and privacy

The repository is intended to be private. The dashboard and files in `docs/`
are published to GitHub Pages and are publicly accessible, as authorized for
this deployment. The Excel and JSON downloads contain the KPI observations.
Do not put credentials, private API keys, or non-public source data in this
repository.

## Deployment

1. Create a **private** GitHub repository named `gfcf-and-fdi-sources-pulse`.
2. Upload the contents of this folder to the repository's `main` branch.
3. In repository **Settings â†’ Pages**, set the build/deployment source to
   **GitHub Actions**.
4. Run **Actions â†’ Refresh and publish Saudi KPI dashboard â†’ Run workflow**.
5. The workflow refreshes daily at 12:30 UTC (15:30 Riyadh time), after the TASI market close. It can also be run manually from the Actions tab.

The scheduled workflow publishes the report files and dashboard as a static
site. File-based sources are refreshed from their listing pages so each run
can select the newest release: SAMA's latest POS PDFs, GASTAT's latest monthly
ITR workbook for KPIs 08 and 11, and GASTAT's latest monthly STS workbook for
KPI 13. A Pages deployment is not a continuously running Python service:
JSON endpoints are static files, and there is no POST refresh API.
Before refreshing, each successful workflow run archives the latest
pre-refresh full dataset once per Riyadh calendar date under `docs/archive/`.
The compressed snapshot contains the prior KPI status and all facts, is
retained permanently in the repository, and is available from the dashboard's
Archive page. A manual rerun on the same Riyadh date does not replace that
day's first snapshot.
Each workflow refresh also appends its per-KPI outcomes to
`docs/refresh-history/`, including manual and push-triggered runs. These
timestamped records are retained permanently and are separate from the
once-daily fact archive. `docs/data/refresh-logs.json` remains the latest-run
view.
The dashboard's previous value is the latest value from the preceding published
snapshot. Change status compares the latest value with the previous value: Updated
if it changed, No Update if it is unchanged. It is unavailable when the preceding
published snapshot cannot be retrieved or has no value for the KPI.

## Included extractors and status meaning

Automated sources currently cover KPI 17 (DataSaudi's public monthly PMI data
endpoint, attributed by DataSaudi to Riyad Bank and linked to the S&P Global
PMI release archive), KPI 18 (SAMA weekly POS report PDFs; transaction count
and transaction value are stored as separate fact rows), KPI 03 (Yamama
Cement's monthly company sales table, summed across companies; Argaam's Saudi
market report is used as a cross-check), KPI 04 (DataSaudi's monthly Grand
Total of banks' claims on the private sector, sourced to SAMA), KPI 09
(DataSaudi's monthly Saudi interbank offered rate, sourced to SAMA;
tenor is not specified by the source), and KPI 14 (Investing.com daily Saudi
5-year USD CDS close; its initial historical baseline was loaded once from a
user-provided CSV covering 2025-01-01 through 2026-11-04. Live KPI 14 refresh
is paused by request; the existing 468 observations, including the latest
67.61 bps close dated 2026-11-16, remain available and are not replaced or
deleted), and KPI 15 (daily TASI closes, initially loaded from the Saudi Exchange Historical Reports page, covering 2007-01-06 through 2026-11-15). Live KPI 15 refresh is paused by request; the retained daily history remains available and is not replaced or deleted.
KPIs 05, 07 and 12 use GASTAT monthly trade database reports. KPIs 08 and 11
use the newest monthly ITR workbook linked on GASTAT's [monthly goods-trade
statistics page](https://www.stats.gov.sa/ar/statistics-tabs?tab=436312&category=123481).
KPI 08 uses table 1.2's national non-oil exports plus re-exports, and KPI 11
uses the same table's oil exports value in SAR million; both series start in
January 2017. ITR observations marked with an asterisk are labeled preliminary.
KPI 13 uses the newest monthly GASTAT STS workbook linked on its
[statistics page](https://www.stats.gov.sa/ar/statistics-tabs?tab=436312&category=123342);
KPI 16 uses DataSaudi's
[Public Finances](https://datasaudi.sa/ar/#public-finances) quarterly
"Capital Expenditures" series, sourced to the Ministry of Finance. The
DataSaudi API reports SAR billions; values are converted to SAR million.
KPI 16.1 is a separate quarterly actual series extracted from the MOF
[Budget Performance Reports](https://www.mof.gov.sa/ar/budget-performance-reports).
The reports identify capital spending as "Non-financial Assets (CAPEX)" and
provide quarterly values in SAR million. Available quarterly reports begin in
Q1 2022; each annual report supplies that year's quarterly observations, up to
the latest quarter published. It is exported separately from KPI 16 as
`KPI_16_1.json` and in its own `KPI_16_1_MOF_Capex` worksheet/table.
KPI 21 uses GASTAT's newest monthly
[Business Confidence Index workbook](https://www.stats.gov.sa/en/statistics-tabs?tab=436312&category=1340144).
It includes index values from Table 2 and rates of change from Table 3 as
separate facts with distinct `SourceTable` labels; rate ratios are converted
to percent. The combined observations are in the workbook's `21_KPI` sheet.
KPI 27, Bank Lending to Private Sector, uses the same DataSaudi
[banks' claims on the private sector](https://datasaudi.sa/ar/#lending-to-the-private-sector) monthly series as KPI 4
(sourced to SAMA), downloaded once per refresh for both. It stores each month's loans, advances and overdrafts,
bills discounted, investments in private securities and grand total (SAR million) as four fact rows (`SourceTable`
identifies the measure) from January 1993; the Grand Total duplicates KPI 4, and the refresh rejects a month whose
components do not sum to it.
KPI 35, Total Number of Commercial Registrations, reads the quarterly
[Business Sector Bulletin](https://mc.gov.sa/nl) PDFs published by the Ministry of Commerce. The newest bulletin is
discovered on the Ministry's newsletter page at each refresh and merged into the retained history; the workbook is
seeded with 2024 Q1 to 2026 Q3. It stores the quarter-end total of existing commercial registrations (companies plus
establishments) from the registrations infographic, and a quarter is accepted only when the two printed counts add up
to the printed total. Bulletins before 2024 Q1 use a different layout and are not loaded.
KPI 36, Capital Expenditure Budget Announcement, reads the Ministry of Finance budget dashboard's
"Operational and Capital Expenditures" data (JSON, English version:
`https://ncgrintegration-ncgr-prod.lfr.cloud/dashboard-data/en_US/expenditures/operational-capital`). It keeps only the
rows of the category "Non-Financial Assets (CAPEX)", one value per year, converted from SAR billions to SAR million.
`SourceTable` holds the row type: Actual (2018-2025), Estimated (2026) and Budget (2027, SAR 178,200 million). The whole
series is replaced at each refresh, so a year changes type as the source reclassifies it; the refresh is rejected if a
row has an unknown type, an unexpected unit or classification level, or a repeated year.
KPI 28, Gross Domestic Savings Rate, is calculated from the same GASTAT national-accounts report as KPI 2
(one download per refresh) as (GDP - gross final consumption expenditure) / GDP in percent, quarterly from 2010 Q1;
GASTAT does not publish the rate itself, and the refresh rejects a quarter whose government and private
consumption do not add up to gross final consumption. The source page is the GASTAT
[GDP statistics page](https://www.stats.gov.sa/en/statistics-tabs?tab=436312&category=120038).
KPI 2, Gross Fixed Capital Formation (GFCF) [Actual], uses the GASTAT database report
[GDP at current price by expenditure approach](https://database.stats.gov.sa/Build_Reports/main/home/build-report?reportData=262&fetchSavedSlice=true)
(same Build Reports API as KPIs 5, 7 and 12). It stores the quarterly total Gross Fixed Capital Formation item in
SAR million from 2010 Q1; the government, non-government, oil and non-oil splits are not loaded. The report does not
declare a unit; the values are consistent with GDP in SAR million.
KPI 2.1, Gross Fixed Capital Formation (GDP publication), is a separate quarterly series read from sheet 1.7 (GDP by
expenditure components at current prices, item 2.1) of the newest quarterly GASTAT Gross Domestic Product workbook
(for example "Gross Domestic Product Q3 of 2026") linked on the
[GDP statistics page](https://www.stats.gov.sa/en/statistics-tabs?tab=436312&category=120038); the English workbook of
the latest quarter is discovered at each refresh. It stores the total in SAR million from 2010 Q1 (67 quarters through
2026 Q3), flags starred years (2025 and 2026) as preliminary, and the refresh rejects a quarter whose total does not
equal government plus non-government (the splits are checked but not loaded). It is exported as `KPI_02_1.json` and in
its own `KPI_02_1_GFCF_GDP_Publication` worksheet/table. KPI 2 and KPI 2.1 come from different GASTAT sources and are
not identical: they differ for the quarters from 2024 Q1 to 2026 Q2 when compared on 14 December 2026.
KPI 1, Foreign Direct Investment (FDI) [Actual], uses the newest quarterly GASTAT
[Foreign Direct Investment](https://www.stats.gov.sa/en/statistics-tabs?tab=436312&category=123583) workbook,
discovered at each refresh. It stores actual quarterly inflows, outflows and net flows (SAR million) as three
fact rows per quarter (`SourceTable` identifies the measure); the newest workbook starts in 2023, a single-starred
quarter is flagged preliminary, and the refresh rejects a quarter whose net flows do not equal inflows less outflows.
KPI 25 holds the annual national total operating surplus in thousand Saudi riyals, read entirely from the newest
yearly "Structural Business Statistics" workbook, which is discovered by file name on the GASTAT
[statistics page](https://www.stats.gov.sa/en/statistics-tabs?tab=436312&category=123038&delta=10&start=1) at each
refresh (a newer year's workbook is picked up automatically). The latest year (2025) is the Total row of the sheet
"Operating Surplus by Economic Activity and Size" (sheet 6), and the earlier years (2019-2024) are the Total columns
of the same workbook's time-series sheet (sheet 11). The sheets are found by their titles because their numbers
change between years. Each year's total must equal its 17 activity sections, their divisions and the small/medium
plus large size classes, and the time series must agree with sheet 6 for the latest year; otherwise the refresh is
rejected and the last good values are kept. The earlier GASTAT API series (2010-2017) is no longer used, so there
are no values before 2019; the seven facts are in the workbook's `25_KPI` sheet, with no activity or size breakdown.
KPI 26, Credit Facilities to SMEs (% Share) / Ø­Ø¬Ù… Ø§Ù„ØªØ³Ù‡ÙŠÙ„Ø§Øª Ø§Ù„Ù…Ù‚Ø¯Ù…Ø© Ù„Ù„Ù…Ù†Ø´Ø¢Øª Ø§Ù„ØµØºÙŠØ±Ø© ÙˆØ§Ù„Ù…ØªÙˆØ³Ø·Ø© ÙˆÙ…ØªÙ†Ø§Ù‡ÙŠØ© Ø§Ù„ØµØºØ±,
uses Table 14 (sheet `14`) of the newest SAMA
[Monthly Bulletin Statistics](https://www.sama.gov.sa/en-US/Statistics/Pages/MonthlyStatistics.aspx)
workbook, discovered at each refresh and shared with KPI 6's download. The quarterly history starts in Q1 2018.
The `Value` of each KPI 26 fact (`facts.json`, `KPI_26.json`, the `26_KPI` sheet) is the share of credit
facilities to micro, small and medium enterprises in total credit facilities, stored as percent (SAMA's
published ratio Ã— 100); there is one fact per quarter. SAMA's Table 14 amounts (micro, small, medium and total, SAR million) are not stored. SAMA's note defines micro as 1-5 employees / 0-3 million revenue,
small as 6-49 / 3-40 million, and medium as 50-249 / 40-200 million; revenue is the primary classification,
with employee count used if new-enterprise revenue data are unavailable. The table includes on- and
off-balance-sheet facilities. The refresh reads only the "Total Credit Facilities" block; it rejects a quarter whose
components do not sum to the published total. SAMA's generated Statistical Report API link is not used because it
is blocked for unattended requests.
KPI 6 uses the newest SAMA
[Monthly Statistical Bulletin](https://www.sama.gov.sa/ar-sa/statistics/pages/monthlystatistics.aspx)
workbook discovered at each refresh: the monthly Grand Total of Table 20
(letters of credit settled and bills received) and Table 21 (new letters of
credit opened), in SAR million, one `SourceTable` label each. Table 22 has no
monthly data and is not loaded.
Other KPIs appear in the status table as unavailable until their source routes
and access are verified. KPI 10 (MISA) remains excluded by instruction.
Green indicates a configured extraction succeeded; amber indicates an
intentional pause; red indicates a failed or unavailable connector, no data,
or intentional exclusion. The pauses of KPI 14 and KPI 15 do not remove their retained facts.
Check observation
dates; success does not imply that the source has published a newer period.
DataSaudi's PMI feed provides monthly values from August 2009. Confirm
redistribution terms with the source owners before sharing the series with
external systems. DataSaudi's private-sector bank-claims series is monthly,
reported in SAR million, and includes the Grand Total and component rows; the
extractor uses only the Grand Total. Yamama's report currently provides monthly sales history
from January 2010; the September 2026 total of 4,439 thousand tonnes matches
the Argaam Saudi-wide report. SAMA's POS page currently lists the latest 10 weekly PDFs;
each report covers four weeks, so the POS extraction provides a rolling,
overlap-deduplicated recent history rather than a complete historical series.
SAMA reports both count (thousand transactions) and value (SAR thousand).

The GASTAT database-report routes for KPIs 05, 07 and 12 are fixed. Periodic
workbook and PDF sources are discovered from their listing pages during each
refresh. The exporter produces:

- `docs/data/status.json`
- `docs/data/refresh-logs.json` (latest result per KPI; see `docs/logs.html`)
- `docs/refresh-history/index.json` and one JSON log snapshot per workflow run
- `docs/data/facts.json`
- `docs/data/kpi/KPI_01.json`, `KPI_02.json`, `KPI_03.json` through `KPI_18.json`, plus `KPI_02_1.json`, `KPI_16_1.json`,
  `KPI_21.json`, `KPI_25.json`, `KPI_26.json`, `KPI_27.json`, `KPI_28.json`, `KPI_35.json`, and `KPI_36.json`,
  and `docs/data/kpi/index.json`
- `docs/data/Saudi_KPI_Extract.xlsx`
- `docs/archive/index.json` and one `docs/archive/YYYY-MM-DD.json.gz` full snapshot per day

Fact rows in `facts.json`, the per-KPI JSON files, and the Excel KPI and detail
sheets include `KPI_Name` alongside `KPI_ID`.

## Rebuild locally

```powershell
python -m pip install -r .\requirements.txt
python .\publish_static.py
```

## Access notice

This is static public hosting authorized by the repository owner. The source
repository itself remains private. GitHub account/organization policy may
require enabling Pages for a private repository.
