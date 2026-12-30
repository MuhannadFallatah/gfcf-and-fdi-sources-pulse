# -*- coding: utf-8 -*-
from __future__ import annotations

import json
import math
import os
import threading
import time
import calendar
import re
import ssl
import unicodedata
from concurrent.futures import ThreadPoolExecutor, as_completed
from copy import copy
from html import unescape
from io import BytesIO
from datetime import date, datetime, timedelta, timezone
from urllib.parse import quote, urlencode, urljoin
from zipfile import BadZipFile

from pypdf import PdfReader
from pypdf.errors import PdfReadError

RIYADH_TZ = timezone(timedelta(hours=3), "Asia/Riyadh")
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any
from urllib.parse import parse_qs, unquote, urlparse
from http.cookiejar import CookieJar
from urllib.request import HTTPCookieProcessor, HTTPSHandler, Request, build_opener, urlopen

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.worksheet.table import Table, TableStyleInfo


APP_DIR = Path(__file__).resolve().parent
DEFAULT_WORKBOOK = APP_DIR / "Saudi_16_KPI_Data_Mart.xlsx"
WORKBOOK_PATH = Path(os.environ.get("KPI_DATA_WORKBOOK", DEFAULT_WORKBOOK))
REFRESH_MINUTES = max(1, int(os.environ.get("KPI_REFRESH_MINUTES", "1440")))
HOST = "127.0.0.1"
PORT = int(os.environ.get("KPI_PORT", "8765"))
ALLOWED_HOSTS = {
    "www.stats.gov.sa",
    "api.stats.gov.sa",
    "api.datasaudi.sa",
    "www.sama.gov.sa",
    "www.yamamacement.com",
    "www.investing.com",
    "muhannadfallatah.github.io",
    "database.stats.gov.sa",
    "www.mof.gov.sa",
    "www.saudiexchange.sa",
    "mc.gov.sa",
    "ncgrintegration-ncgr-prod.lfr.cloud",
}
GASTAT_DB_SELECT_URL = "https://database.stats.gov.sa/Build_Reports/flexmonster/select"
GASTAT_IMPORTS_REPORT_URL = (
    "https://database.stats.gov.sa/Build_Reports/main/home/build-report?reportData=9516309&fetchSavedSlice=true"
)
GASTAT_IMPORTS_INDEX = "DPV_IMP_CP21_EFFT020101"
GASTAT_END_USE_REPORT_URL = (
    "https://database.stats.gov.sa/Build_Reports/main/home/build-report?reportData=9516308&fetchSavedSlice=true"
)
GASTAT_END_USE_INDEX = "DPV_IMP_ENDU_EFFT020101"
GFCF_END_USE = "Gross Fixed Capital Formation"
GASTAT_GFCF_REPORT_URL = (
    "https://database.stats.gov.sa/Build_Reports/main/home/build-report?reportData=262&fetchSavedSlice=true"
)
GASTAT_GFCF_INDEX = "DPV_NA_EXP_Q_EFNA0101"
GASTAT_GFCF_ITEM = "Gross Fixed Capital Formation"
GASTAT_KPI02_NOTE = (
    "GASTAT database report 'Gross domestic product (GDP) at current price by expenditure approach': quarterly "
    "Gross Fixed Capital Formation (actual national accounts expenditure item), SAR million, from 2010 Q1."
)
GASTAT_KPI39_SOURCE_PAGE = "https://www.stats.gov.sa/en/statistics-tabs?tab=436312&category=120038"
GASTAT_KPI39_GDP_ITEM = "Gross Domestic Product"
GASTAT_KPI39_CONSUMPTION_ITEM = "Gross Final Consumption Expenditure"
GASTAT_KPI39_CONSUMPTION_PARTS = (
    "Govt. Final Consumption Expenditure",
    "Private Final Consumption Expenditure",
)
GASTAT_KPI39_NOTE = (
    "Quarterly gross domestic savings rate in percent, calculated as (GDP - gross final consumption expenditure) / "
    "GDP from the GASTAT database report 'Gross domestic product (GDP) at current price by expenditure approach'; "
    "GASTAT does not publish the rate itself. Government plus private consumption must equal the gross final "
    "consumption item."
)
GASTAT_KPI02_1_SOURCE_PAGE = GASTAT_KPI39_SOURCE_PAGE
GASTAT_KPI02_1_SHEET = "1.7"
GASTAT_KPI02_1_ITEM = "Gross Fixed Capital Formation"
GASTAT_GDP_QUARTER_FILE = re.compile(r"GDP(?:[_+\- ]|%20)+Q([1-4])(?:[_+\- ]|%20)+(20\d{2})", re.IGNORECASE)
GASTAT_KPI02_1_NOTE = (
    "Quarterly Gross Fixed Capital Formation (item 2.1 of sheet 1.7, GDP by expenditure components at current "
    "prices), SAR million, from the newest GASTAT quarterly Gross Domestic Product workbook linked on the GASTAT "
    "GDP statistics page. Starred years are preliminary. KPI 2 reads GASTAT's database report instead, and the "
    "two sources differ for some quarters."
)
GASTAT_KPI08_SOURCE_PAGE = (
    "https://www.stats.gov.sa/ar/statistics-tabs?tab=436312&category=123481"
)
GASTAT_KPI13_SOURCE_PAGE = (
    "https://www.stats.gov.sa/ar/statistics-tabs?tab=436312&category=123342"
)
GASTAT_BCI_SOURCE_PAGE = (
    "https://www.stats.gov.sa/en/statistics-tabs?tab=436312&category=1340144"
)
GASTAT_KPI01_SOURCE_PAGE = (
    "https://www.stats.gov.sa/en/statistics-tabs?tab=436312&category=123583"
)
FDI_QUARTER_TITLE = re.compile(
    r"Foreign\s+Direct\s+Investment\s*,?\s*(?:Quarter\s*(\d)\s*(?:of\s*)?(20\d{2})|Q(\d)\s*(?:of\s*)?(20\d{2}))",
    re.IGNORECASE,
)
FDI_MEASURES = ("Inflows", "Outflows", "Net flows")
GASTAT_KPI01_NOTE = (
    "Quarterly actual foreign direct investment flows (inflows, outflows and net flows, SAR million) from the "
    "newest GASTAT quarterly Foreign Direct Investment workbook, which covers 2023 onward. A starred quarter "
    "is preliminary and a double-starred quarter is updated data; later workbooks replace earlier values."
)
GASTAT_KPI25_SOURCE_PAGE = (
    "https://www.stats.gov.sa/en/statistics-tabs?tab=436312&category=123038&delta=10&start=1"
)
# Yearly workbooks are named "Structural Business Statistics <year>"; the sector-specific files
# ("... for Industrial Activities 2024") do not match because the year must follow "Statistics".
GASTAT_SBS_FILE = re.compile(r"Structural[_+ ]Business[_+ ]Statistics[_+ ]((?:19|20)\d{2})(?!\d)", re.IGNORECASE)
GASTAT_KPI25_SHEET_TITLE = re.compile(
    r"Operating Surplus by Economic Activity and Size\s+((?:19|20)\d{2})\s*\*?", re.IGNORECASE
)
GASTAT_KPI25_SERIES_TITLE = re.compile(
    r"Time Series of Operating Surplus by Economic Activity and (?:Establishment )?Size\s*\*?", re.IGNORECASE
)
GASTAT_TOTAL_EXPORTS_REPORT_URL = (
    "https://database.stats.gov.sa/Build_Reports/main/home/build-report?reportData=9516298&fetchSavedSlice=true"
)
GASTAT_TOTAL_EXPORTS_INDEX = "DPV_EXP_ENDU_EFFT010101"
ITR_WORKBOOK_URL = (
    "https://www.stats.gov.sa/documents/20117/2435267/ITR+Jul+2026.xlsx/"
    "4cd729e2-a62f-9b94-b06a-23f5f66c54ec?t=1790669050760"
)
# Fallback only; the live refresh uses the newest monthly ITR file linked on GASTAT_KPI08_SOURCE_PAGE.
ITR_FILE_LINK = re.compile(r"/documents/20117/2435267/(ITR[^/\"'\s<>]*)/([^\"'\s<>]+)")
MONTHLY_FILE_PERIOD = re.compile(r"(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*[\s_+\-]*(20\d{2})", re.IGNORECASE)
STS_FILE_LINK = re.compile(r"/documents/20117/2435267/(STS[^/\"'\s<>]*)/([^\"'\s<>]+)", re.IGNORECASE)
BCI_FILE_LINK = re.compile(r'href=["\']([^"\']+\.xlsx/[^"\']+)["\']', re.IGNORECASE)
ITR_MONTH_NAMES = ("jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec")
GASTAT_BCI_NOTE = (
    "Monthly Business Confidence Index values from Table 2 and monthly rates of change from Table 3 "
    "of the newest GASTAT publication workbook. Rates are converted from ratios to percent."
)
GASTAT_KPI25_NOTE = (
    "Annual national total operating surplus in thousand Saudi riyals, read entirely from the newest yearly "
    "Structural Business Statistics workbook on the GASTAT page: the latest year (2025) is the Total row of the sheet "
    "'Operating Surplus by Economic Activity and Size' (sheet 6) and earlier years (2019 onward) are the Total "
    "columns of the workbook's time-series sheet (sheet 11). Every total is checked against its activity sections, "
    "their divisions and the small/medium plus large size classes."
)
KPI08_ITR_NOTE = (
    "Extracted from the newest monthly GASTAT ITR workbook linked on the GASTAT goods-trade statistics page "
    "(table 1.2: national non-oil exports and re-exports as separate source-table facts), SAR million."
)
KPI11_ITR_NOTE = (
    "Extracted from the newest monthly GASTAT ITR workbook linked on the GASTAT goods-trade statistics page "
    "(table 1.2: oil exports value), SAR million; starred observations are preliminary."
)
DATABASE_REPORT_URLS = {
    "KPI_02": GASTAT_GFCF_REPORT_URL,
    "KPI_05": GASTAT_IMPORTS_REPORT_URL,
    "KPI_07": GASTAT_END_USE_REPORT_URL,
    "KPI_12": GASTAT_TOTAL_EXPORTS_REPORT_URL,
}
DATABASE_REPORT_NOTES = {
    "KPI_02": GASTAT_KPI02_NOTE,
    "KPI_12": "GASTAT database report 'Exports Value by End Use': monthly sum of all end-use categories "
              "(total goods exports), SAR million.",
    "KPI_05": "GASTAT database report 'Imports Value by Central Product Classification (CPC2.1)': "
              "monthly sum of all sections, SAR million.",
    "KPI_07": "GASTAT database report 'Imports Value by End Use': Gross Fixed Capital Formation, SAR million.",
}

DATASAUDI_TASI_URL = (
    "https://api.datasaudi.sa/tesseract/data.jsonrecords"
    "?cube=tadawul_indicators&drilldowns=Indicator%2CMonth&measures=Value&locale=en"
)
DATASAUDI_TASI_PAGE = "https://datasaudi.sa/en/#tadawul-indicators"
SAUDI_EXCHANGE_TASI_URL = (
    "https://www.saudiexchange.sa/wps/portal/saudiexchange/newsandreports/"
    "reports-publications/historical-reports?locale=en"
)
SAUDI_EXCHANGE_TASI_API_URL = (
    "https://www.saudiexchange.sa/tadawul.eportal.theme.helper/"
    "RefreshTradeDetailsServlet"
)
TASI_BASELINE_NOTE = (
    "Daily TASI closes were initially loaded from the Saudi Exchange Historical Reports page "
    "for 2007-01-06 through 2026-11-15 (4,958 observations). Scheduled refreshes now merge "
    "the page's recent final closes with the source workbook and previously published history."
)
TASI_REFRESH_NOTE = (
    "Daily final TASI close from the Saudi Exchange Historical Reports page "
    "(`previousClosePrice`). Recent report rows are merged by trading date with the source "
    "workbook and previously published history; the latest value is a final close, not an intraday quote."
)
TASI_API_REFRESH_NOTE = (
    "The Saudi Exchange RefreshTradeDetailsServlet API provides a live TASI snapshot. The daily "
    "indexPrice is recorded only after the session closes and only when its previous close matches "
    "retained history; the Historical Reports page remains the fallback for final daily closes."
)
DATASAUDI_CAPEX_URL = (
    "https://api.datasaudi.sa/tesseract/data.jsonrecords"
    "?cube=mof_government_revenues_expenditures_quarter"
    "&drilldowns=Type%2CQuarter&measures=SAR+Billions&locale=en"
)
DATASAUDI_CAPEX_PAGE = "https://datasaudi.sa/ar/#public-finances"
DATASAUDI_CAPEX_NOTE = (
    "Quarterly capital expenditures from DataSaudi's Public Finances series, sourced to the Ministry of Finance. "
    "Values are converted from SAR billions to SAR million."
)
MOF_BUDGET_PERFORMANCE_PAGE = "https://www.mof.gov.sa/ar/budget-performance-reports"
MOF_CAPEX_REPORT_PAGES = {
    2022: "https://www.mof.gov.sa/ar/w/budget-performance-report-2022-1",
    2023: "https://www.mof.gov.sa/ar/w/budget-performance-report-2023-1",
    2024: "https://www.mof.gov.sa/ar/w/budget-performance-report-2024-1",
    2025: "https://www.mof.gov.sa/ar/w/budget-performance-report-2025-1",
    2026: "https://www.mof.gov.sa/ar/w/budget-performance-report-2026",
}
MOF_CAPEX_NOTE = (
    "Quarterly actual capital expenditures from MOF budget-performance reports, in SAR million. "
    "Quarterly reports are available from Q1 2022; the latest published quarter is selected for each year."
)
MOF_ANNUAL_CAPEX_URL = (
    "https://ncgrintegration-ncgr-prod.lfr.cloud/dashboard-data/en_US/expenditures/operational-capital"
)
MOF_ANNUAL_CAPEX_CATEGORY = "Non-Financial Assets (CAPEX)"
MOF_ANNUAL_CAPEX_LEVEL = "Non-Financial Assets"
MOF_ANNUAL_CAPEX_UNIT = "Billion Riyals"
# source "Type" (stripped) -> (SourceTable label, ObservationStatus)
MOF_ANNUAL_CAPEX_TYPES = {
    "Actual": ("Actual", "Reported"),
    "Estimated": ("Estimated", "Estimated"),
    "Budget": ("Budget", "Budget"),
}
MOF_ANNUAL_CAPEX_NOTE = (
    "Annual capital expenditure (Non-Financial Assets, CAPEX) from the Ministry of Finance budget dashboard's "
    "'Operational and Capital Expenditures' data, converted from SAR billions to SAR million. Each year is typed "
    "Actual, Estimated (current-year outlook) or Budget (announced budget); the type is the SourceTable value."
)
INVESTING_CDS_URL = "https://www.investing.com/rates-bonds/saudi-arabia-cds-5-year-usd-historical-data"
INVESTING_CDS_PAGE = "https://www.investing.com/rates-bonds/saudi-arabia-cds-5-year-usd"
# KPIs whose live refresh is paused by request; their retained observations stay published.
PAUSED_KPI_IDS = {"KPI_14", "KPI_15"}
PAUSED_KPI_NOTES = {
    "KPI_14": (
        "Live Investing.com refresh is paused by request; "
        "previously collected daily observations are retained."
    ),
    "KPI_15": (
        "Live Saudi Exchange refresh is paused by request; "
        "previously collected daily observations are retained."
    ),
}
PUBLISHED_KPI_URL = "https://muhannadfallatah.github.io/gfcf-and-fdi-sources-pulse/data/kpi/{kpi_id}.json"
DATASAUDI_PMI_URL = (
    "https://api.datasaudi.sa/tesseract/data.jsonrecords"
    "?cube=pmi&drilldowns=Month&measures=Purchasing+Manager+Index"
)
DATASAUDI_PMI_PAGE = "https://datasaudi.sa/en/#purchasing-manager-index"
DATASAUDI_PRIVATE_LENDING_URL = (
    "https://api.datasaudi.sa/tesseract/data.jsonrecords"
    "?cube=lending_private_sector&drilldowns=Lending+Type%2CMonth&measures=Million+SAR&locale=en"
)
DATASAUDI_PRIVATE_LENDING_PAGE = "https://datasaudi.sa/ar/#lending-to-the-private-sector"
LENDING_COMPONENTS = ("Loans, Advances & Overdrafts", "Bills Discounted", "Investments in Private Securities")
LENDING_TOTAL = "Grand Total"
DATASAUDI_KPI27_NOTE = (
    "Monthly bank lending to the private sector from DataSaudi's series sourced to Saudi Central Bank (SAMA): "
    "loans, advances and overdrafts, bills discounted, investments in private securities, and their grand total, "
    "in SAR million. The Grand Total is the same series KPI 4 reports; each month's components sum to it."
)
DATASAUDI_SAIBOR_URL = (
    "https://api.datasaudi.sa/tesseract/data.jsonrecords"
    "?cube=sama_interest_rates_month&drilldowns=Month"
    "&measures=Saudi+Interbank+Offered+Rates&locale=en"
)
DATASAUDI_SAIBOR_PAGE = "https://datasaudi.sa/ar/#lending-rates"
SAMA_MONTHLY_STATS_PAGE = "https://www.sama.gov.sa/en-US/Statistics/Pages/MonthlyStatistics.aspx"
SAMA_KPI06_SOURCE_PAGE = "https://www.sama.gov.sa/ar-sa/statistics/pages/monthlystatistics.aspx"
KPI06_SHEETS = {
    "20": "Private Sector Imports Financed Through Commercial Banks  (Letters of Credit Settled and Bills Received)",
    "21": "Private Sector Imports Financed Through Commercial Banks  (New Letters of Credit Opened)",
}
KPI06_NOTE = (
    "Monthly Grand Total from SAMA Monthly Statistical Bulletin Tables 20 and 21 (newest bulletin workbook "
    "discovered on the SAMA page at refresh). Table 22 (by exporting countries) has no monthly data and is not loaded."
)
SAMA_KPI26_SHEET = "14"
SAMA_KPI26_BLOCK = "Total Credit Facilities"
# Header labels of the five columns in the block; only the last one (the share) is published.
SAMA_KPI26_COLUMNS = ("Micro", "Small", "Medium", "Total", "Percentage of Total")
SAMA_KPI26_NOTE = (
    "Quarterly share of credit facilities provided to micro, small and medium enterprises in total credit "
    "facilities (percent), from SAMA Monthly Statistical Bulletin Table 14 (newest bulletin workbook discovered on "
    "the SAMA page at refresh); the published ratio is converted to percent. Size classes follow the SME General "
    "Authority: micro 1-5 employees or 0-3 million SAR revenue, small 6-49 or 3-40 million, medium 50-249 or "
    "40-200 million; revenue is the primary classifier. Facilities include on- and off-balance-sheet amounts."
)
MC_KPI35_SOURCE_URL = "https://mc.gov.sa/nl"
MC_NEWSLETTER_PAGE = "https://mc.gov.sa/ar/mediacenter/Pages/newslettes.aspx"
MC_QUARTER_NAMES = {"الأول": 1, "الثاني": 2, "الثالث": 3, "الرابع": 4}
MC_BULLETIN_LINK = re.compile(r'href="([^"]+\.pdf)"', re.IGNORECASE)
MC_BULLETIN_QUARTER = re.compile(r"الربع\s+([\u0600-\u06FF]+)\s+(\d{4})")
# The PDF cover prints the year before the quarter label.
MC_COVER_QUARTER = re.compile(r"(\d{4})\s+الربع\s+([\u0600-\u06FF]+)")
MC_KPI35_NOTE = (
    "Total existing commercial registrations (companies plus establishments) at the end of each quarter, read "
    "from the registrations infographic of the Ministry of Commerce Quarterly Business Sector Bulletin (PDF). "
    "The newest bulletin is discovered on the Ministry's newsletter page at refresh and merged into the retained "
    "history; each figure is accepted only when the printed total equals the companies plus establishments "
    "split. Bulletins before Q1 2024 use a different layout and are not loaded."
)
SAMA_POS_PAGE = "https://www.sama.gov.sa/en-US/Statistics/Indices/Pages/POS.aspx"
YAMAMA_CEMENT_URL = "https://www.yamamacement.com/ar/Reports/FullReport"
ARGAAM_CEMENT_REFERENCE_URL = "https://www.argaam.com/ar/financial-reports/cement-monthly-report/2026/66"

FACT_HEADERS = (
    "CountryCode",
    "KPI_ID",
    "PeriodStart",
    "PeriodEnd",
    "Year",
    "Month",
    "MonthName",
    "Value",
    "Unit",
    "SourceTable",
    "ObservationStatus",
    "SourceURL",
    "SourceNote",
    "Open",
    "High",
    "Low",
    "Close",
    "VolumeTraded",
    "TurnoverSAR",
    "TradeCount",
)
FACT_EXPORT_HEADERS = (*FACT_HEADERS[:2], "KPI_Name", *FACT_HEADERS[2:])
BEC_CODES = {"112", "212", "312", "412", "512", "612", "712", "812"}
KPI_NAMES_EN = {
    "KPI_01": "Foreign Direct Investment (FDI) [Actual]",
    "KPI_02": "Gross Fixed Capital Formation (GFCF) [Actual]",
    "KPI_02_1": "Gross Fixed Capital Formation (GDP publication, KPI 2.1)",
    "KPI_03": "Cement sales",
    "KPI_04": "Private-sector bank credit (12a)",
    "KPI_05": "Total goods imports",
    "KPI_06": "Private-sector imports",
    "KPI_07": "Capital imports",
    "KPI_08": "Non-oil exports including re-exports",
    "KPI_09": "Monthly average SAIBOR",
    "KPI_10": "Investment licences",
    "KPI_11": "Oil exports",
    "KPI_12": "Goods exports",
    "KPI_13": "Issued building permits",
    "KPI_14": "Credit default swap (CDS) spreads",
    "KPI_15": "Tadawul All Share Index (TASI)",
    "KPI_16": "Government capital expenditure",
    "KPI_16_1": "Government capital expenditure (MOF quarterly, KPI 16.1)",
    "KPI_17": "Purchasing Managers' Index (PMI)",
    "KPI_18": "Point-of-sale transactions (POS)",
    "KPI_21": "Business Confidence Index",
    "KPI_25": "Operating Surplus Value",
    "KPI_26": "Credit Facilities to SMEs (% share)",
    "KPI_27": "Bank lending to the private sector",
    "KPI_35": "Commercial registrations (total)",
    "KPI_36": "Capital Expenditure Budget Announcement",
    "KPI_39": "Gross Domestic Savings Rate",
}
KPI_SHEET_SLUGS = {
    "KPI_01": "FDI_Actual",
    "KPI_02": "GFCF_Actual",
    "KPI_02_1": "GFCF_GDP_Publication",
    "KPI_03": "Cement_Sales",
    "KPI_04": "Private_Bank_Credit",
    "KPI_05": "Total_Goods_Imports",
    "KPI_06": "Private_Sector_Imports",
    "KPI_07": "Capital_Imports",
    "KPI_08": "NonOil_Exports",
    "KPI_09": "SAIBOR",
    "KPI_10": "Investment_Licences",
    "KPI_11": "Oil_Exports",
    "KPI_12": "Goods_Exports",
    "KPI_13": "Building_Permits",
    "KPI_14": "CDS_Spreads",
    "KPI_15": "TASI",
    "KPI_16": "Govt_Capex",
    "KPI_16_1": "MOF_Capex",
    "KPI_17": "PMI",
    "KPI_18": "POS_Transactions",
    "KPI_21": "Business_Confidence",
    "KPI_25": "Operating_Surplus",
    "KPI_26": "SME_Credit_Facilities",
    "KPI_27": "Private_Bank_Lending",
    "KPI_35": "Commercial_Registrations",
    "KPI_36": "Capex_Budget",
    "KPI_39": "Domestic_Savings_Rate",
}
MONTHS = {
    name.lower(): number
    for number, name in enumerate(
        ("", "January", "February", "March", "April", "May", "June", "July",
         "August", "September", "October", "November", "December")
    )
    if name
}


def serialize(value: Any) -> Any:
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    if isinstance(value, (str, int, float, bool)) or value is None:
        return value
    return str(value)


def workbook_data(path: Path) -> dict[str, Any]:
    if not path.is_file():
        raise FileNotFoundError(f"Data workbook does not exist: {path}")

    workbook = load_workbook(path, read_only=True, data_only=True)
    required = {"KPI_Catalog", "Source_Register", "Fact_All"}
    missing = required.difference(workbook.sheetnames)
    if missing:
        workbook.close()
        raise ValueError(f"Workbook is missing required sheets: {', '.join(sorted(missing))}")

    catalog_sheet = workbook["KPI_Catalog"]
    catalog_headers = [cell.value for cell in catalog_sheet[1]]
    catalog = [
        dict(zip(catalog_headers, row))
        for row in catalog_sheet.iter_rows(min_row=2, values_only=True)
        if row and row[0]
    ]
    source_sheet = workbook["Source_Register"]
    source_headers = [cell.value for cell in source_sheet[1]]
    sources = {
        row[0]: dict(zip(source_headers, row))
        for row in source_sheet.iter_rows(min_row=2, values_only=True)
        if row and row[0]
    }

    facts = []
    for row in workbook["Fact_All"].iter_rows(min_row=2, values_only=True):
        if not row or not row[1]:
            continue
        facts.append(dict(zip(FACT_HEADERS, (serialize(value) for value in row[: len(FACT_HEADERS)]))))
    components = []
    if "Fact_KPI07_BEC" in workbook.sheetnames:
        component_sheet = workbook["Fact_KPI07_BEC"]
        component_headers = [cell.value for cell in component_sheet[1]]
        components = [
            dict(zip(component_headers, (serialize(value) for value in row)))
            for row in component_sheet.iter_rows(min_row=2, values_only=True)
            if row and row[1] == "KPI_07"
        ]
    export_components = []
    if "08_KPI_Components" in workbook.sheetnames:
        component_sheet = workbook["08_KPI_Components"]
        component_headers = [cell.value for cell in component_sheet[1]]
        export_components = [
            dict(zip(component_headers, (serialize(value) for value in row)))
            for row in component_sheet.iter_rows(min_row=2, values_only=True)
            if row and row[1] == "KPI_08"
        ]
    workbook.close()
    apply_configured_source_metadata(catalog, sources)
    return {
        "catalog": catalog,
        "sources": sources,
        "facts": facts,
        "components": components,
        "kpi08_components": export_components,
    }


def tls_context() -> ssl.SSLContext:
    context = ssl.create_default_context()
    # www.mof.gov.sa omits its DigiCert intermediate certificate from the TLS handshake.
    for pem in sorted((APP_DIR / "certs").glob("*.pem")):
        context.load_verify_locations(cafile=str(pem))
    return context


def download_bytes(url: str) -> bytes:
    parsed = urlparse(url)
    if parsed.scheme != "https" or parsed.hostname not in ALLOWED_HOSTS:
        raise ValueError("Live extractors only allow HTTPS URLs on approved source hosts.")
    request = Request(
        url,
        headers={
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
            "(KHTML, like Gecko) Chrome/130.0.0.0 Safari/537.36",
            "Accept": "text/html,application/pdf,application/json,*/*",
        },
    )
    with urlopen(request, timeout=45, context=tls_context()) as response:
        if response.status != 200:
            raise OSError(f"Source returned HTTP {response.status}: {url}")
        content = response.read()
                if parsed.hostname in {"stats.gov.sa", "www.stats.gov.sa"}:
                                challenge_markers = (
                                                    b"<title>request rejected</title>",
                                                    b'id="captcha_audio"',
                                )
                                sample = content[:16384].lower()
                                if any(marker in sample for marker in challenge_markers):
                                                    support_id = re.search(rb"support ID is: *<([0-9]+)>", sample, re.IGNORECASE)
                                                    detail = (
                                                                            f"; support ID {support_id.group(1).decode('ascii')}"
                                                                            if support_id
                                                                            else ""
                                                    )
                                                    raise OSError(
                                                                            "GASTAT blocked the automated request with a WAF/CAPTCHA challenge"
                                                                            f" (HTTP {response.status}, {response.headers.get('Content-Type', 'unknown content type')}"
                                                                            f"{detail})."
                                                    )
                                            return content


def saudi_exchange_opener():
    return build_opener(
        HTTPSHandler(context=tls_context()),
        HTTPCookieProcessor(CookieJar()),
    )


def download_saudi_exchange_tasi_page() -> bytes:
    parsed = urlparse(SAUDI_EXCHANGE_TASI_URL)
    if parsed.scheme != "https" or parsed.hostname not in ALLOWED_HOSTS:
        raise ValueError("TASI refresh only allows the approved Saudi Exchange HTTPS page.")
    request = Request(
        SAUDI_EXCHANGE_TASI_URL,
        headers={
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
            "Accept-Language": "en-US,en;q=0.9",
        },
    )
    with saudi_exchange_opener().open(request, timeout=45) as response:
        if response.status != 200:
            raise OSError(f"Saudi Exchange returned HTTP {response.status}.")
        return response.read()


def download_saudi_exchange_tasi_api() -> bytes:
    parsed = urlparse(SAUDI_EXCHANGE_TASI_API_URL)
    if parsed.scheme != "https" or parsed.hostname not in ALLOWED_HOSTS:
        raise ValueError("TASI API refresh only allows the approved Saudi Exchange HTTPS endpoint.")
    opener = saudi_exchange_opener()
    page_request = Request(
        SAUDI_EXCHANGE_TASI_URL,
        headers={
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
            "Accept-Language": "en-US,en;q=0.9",
        },
    )
    with opener.open(page_request, timeout=45) as response:
        if response.status != 200:
            raise OSError(f"Saudi Exchange source page returned HTTP {response.status} before API refresh.")
        response.read()

    request = Request(
        SAUDI_EXCHANGE_TASI_API_URL,
        headers={
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
            "Accept": "application/json, text/javascript, */*; q=0.01",
            "Accept-Language": "en-US,en;q=0.9",
            "Referer": SAUDI_EXCHANGE_TASI_URL,
            "Origin": "https://www.saudiexchange.sa",
            "X-Requested-With": "XMLHttpRequest",
            "Sec-Fetch-Site": "same-origin",
            "Sec-Fetch-Mode": "cors",
            "Sec-Fetch-Dest": "empty",
        },
    )
    with opener.open(request, timeout=45) as response:
        if response.status != 200:
            raise OSError(f"Saudi Exchange TASI API returned HTTP {response.status}.")
        return response.read()


def apply_configured_source_metadata(catalog: list[dict[str, Any]], sources: dict[str, dict[str, Any]]) -> None:
    # KPI 16 uses DataSaudi; KPI 16.1 uses MOF's quarterly budget-performance reports.
    for item in catalog:
        kpi_id = item.get("KPI_ID")
        if kpi_id in {"KPI_08", "KPI_11"}:
            url = ITR_WORKBOOK_URL
            source_page_url = GASTAT_KPI08_SOURCE_PAGE
            route = f"GASTAT monthly ITR workbook: {url}"
            note = KPI08_ITR_NOTE if kpi_id == "KPI_08" else KPI11_ITR_NOTE
        elif kpi_id == "KPI_06":
            url = (sources.get(kpi_id, {}).get("ExtractedDataURL") or SAMA_KPI06_SOURCE_PAGE)
            source_page_url = SAMA_KPI06_SOURCE_PAGE
            route = f"Newest SAMA monthly statistical bulletin workbook discovered from: {source_page_url}"
            note = KPI06_NOTE
        elif kpi_id == "KPI_01":
            url = sources.get(kpi_id, {}).get("ExtractedDataURL") or GASTAT_KPI01_SOURCE_PAGE
            source_page_url = GASTAT_KPI01_SOURCE_PAGE
            route = f"Newest quarterly GASTAT Foreign Direct Investment workbook discovered from: {source_page_url}"
            note = GASTAT_KPI01_NOTE
        elif kpi_id == "KPI_26":
            url = (sources.get(kpi_id, {}).get("ExtractedDataURL") or SAMA_MONTHLY_STATS_PAGE)
            source_page_url = SAMA_MONTHLY_STATS_PAGE
            route = (
                f"Newest SAMA monthly statistical bulletin workbook (sheet {SAMA_KPI26_SHEET}) "
                f"discovered from: {source_page_url}"
            )
            note = SAMA_KPI26_NOTE
        elif kpi_id == "KPI_02_1":
            url = sources.get(kpi_id, {}).get("ExtractedDataURL") or GASTAT_KPI02_1_SOURCE_PAGE
            source_page_url = GASTAT_KPI02_1_SOURCE_PAGE
            route = (
                f"Newest quarterly GASTAT Gross Domestic Product workbook (sheet {GASTAT_KPI02_1_SHEET}) "
                f"discovered from: {source_page_url}"
            )
            note = GASTAT_KPI02_1_NOTE
        elif kpi_id == "KPI_36":
            url = MOF_ANNUAL_CAPEX_URL
            source_page_url = MOF_ANNUAL_CAPEX_URL
            route = f"Ministry of Finance budget dashboard data (JSON): {url}"
            note = MOF_ANNUAL_CAPEX_NOTE
        elif kpi_id == "KPI_39":
            url = GASTAT_GFCF_REPORT_URL
            source_page_url = GASTAT_KPI39_SOURCE_PAGE
            route = f"GASTAT database report (Build Reports API): {url}"
            note = GASTAT_KPI39_NOTE
        elif kpi_id == "KPI_35":
            url = sources.get(kpi_id, {}).get("ExtractedDataURL") or MC_NEWSLETTER_PAGE
            source_page_url = MC_KPI35_SOURCE_URL
            route = (
                "Newest Ministry of Commerce quarterly business-sector bulletin (PDF) "
                f"discovered from: {MC_NEWSLETTER_PAGE}"
            )
            note = MC_KPI35_NOTE
        elif kpi_id == "KPI_16":
            url = DATASAUDI_CAPEX_URL
            source_page_url = DATASAUDI_CAPEX_PAGE
            route =  f"DataSaudi Public Finances API: {url}"
            note = DATASAUDI_CAPEX_NOTE
        elif kpi_id == "KPI_16_1":
            url = MOF_BUDGET_PERFORMANCE_PAGE
            source_page_url = MOF_BUDGET_PERFORMANCE_PAGE
            route = f"MOF quarterly budget-performance reports: {url}"
            note = MOF_CAPEX_NOTE
        elif kpi_id == "KPI_21":
            source = sources.get(kpi_id, {})
            url = source.get("ExtractedDataURL") or GASTAT_BCI_SOURCE_PAGE
            source_page_url = GASTAT_BCI_SOURCE_PAGE
            route = f"Newest monthly GASTAT Business Confidence Index workbook from: {source_page_url}"
            note = GASTAT_BCI_NOTE
        elif kpi_id == "KPI_25":
            url = sources.get(kpi_id, {}).get("ExtractedDataURL") or GASTAT_KPI25_SOURCE_PAGE
            source_page_url = GASTAT_KPI25_SOURCE_PAGE
            route = (
                "Newest yearly Structural Business Statistics workbook (sheet 'Operating Surplus by Economic "
                f"Activity and Size' and the time-series sheet) discovered from: {source_page_url}"
            )
            note = GASTAT_KPI25_NOTE
        elif kpi_id == "KPI_13":
            source = sources.get(kpi_id, {})
            url = source.get("ExtractedDataURL") or item.get("VerifiedData_or_API_ReferenceURL")
            source_page_url = GASTAT_KPI13_SOURCE_PAGE
            route = f"Newest monthly GASTAT STS workbook discovered from: {source_page_url}"
            note = (
                "The newest monthly workbook linked on the GASTAT STS statistics page is selected at refresh; "
                "Table 7 contains issued building permits, and starred 2026 values are preliminary."
            )
        elif kpi_id == "KPI_15":
            url = SAUDI_EXCHANGE_TASI_API_URL
            source_page_url = SAUDI_EXCHANGE_TASI_API_URL
            route = "Saudi Exchange daily TASI close; refresh paused by request"
            note = PAUSED_KPI_NOTES["KPI_15"]
        elif kpi_id == "KPI_14":
            url = INVESTING_CDS_PAGE
            source_page_url = INVESTING_CDS_PAGE
            route = "Investing.com daily Saudi 5-year USD CDS close; refresh paused by request"
            note = "Live refresh is paused by request; previously collected daily observations are retained."
        elif kpi_id in DATABASE_REPORT_URLS:
            url = DATABASE_REPORT_URLS[kpi_id]
            source_page_url = url
            route = f"GASTAT database report (Build Reports API): {url}"
            note = DATABASE_REPORT_NOTES[kpi_id]
        else:
            continue
        item.update({
            "SourceURL": source_page_url,
            "API_or_DataRoute": route,
            "VerifiedData_or_API_ReferenceURL": source_page_url,
            "Access_Caveat": (
                "Quarterly MOF budget-performance reports are available from Q1 2022; earlier quarters are not included."
                if kpi_id == "KPI_16_1" else
                "The Structural Business Statistics workbooks start in 2019, so no earlier years are loaded; the "
                "figures are in thousand SR as stated in the workbook."
                if kpi_id == "KPI_25" else
                "Bulletins before Q1 2024 use a different layout and are not loaded."
                if kpi_id == "KPI_35" else
                "Values can differ from KPI 2, which reads GASTAT's database report; starred years are preliminary."
                if kpi_id == "KPI_02_1" else
                "Annual figures: Actual for past years, Estimated for the current year and Budget for the announced year; "
                "values are converted from SAR billions to SAR million."
                if kpi_id == "KPI_36" else None
            ),
            "ExtractionNote": note,
        })
        if kpi_id == "KPI_16":
            item.update({
                "Source": "DataSaudi (Ministry of Finance)",
                "Frequency_or_TimeFrame": "Quarterly",
                "APIMatchStatus": "Verified API",
                "ExtractionStatus": "Live API extraction configured",
            })
        if kpi_id == "KPI_36":
            item.update({
                "Source": "Ministry of Finance (MOF)",
                "Frequency_or_TimeFrame": "Yearly",
                "APIMatchStatus": "Verified official budget dashboard data",
                "ExtractionStatus": "Live API extraction configured",
            })
        if kpi_id == "KPI_16_1":
            item.update({
                "Source": "Saudi Ministry of Finance (MOF)",
                "Frequency_or_TimeFrame": "Quarterly",
                "APIMatchStatus": "Verified official quarterly reports",
                "ExtractionStatus": "Live quarterly report extraction configured",
            })
        if kpi_id == "KPI_21":
            item.update({
                "Source": "General Authority for Statistics (GASTAT)",
                "Frequency_or_TimeFrame": "Monthly",
                "APIMatchStatus": "Live workbook extraction configured",
                "ExtractionStatus": "Live workbook extraction configured",
            })
        if kpi_id == "KPI_25":
            item.update({
                "Source": "General Authority for Statistics (GASTAT)",
                "Frequency_or_TimeFrame": "Yearly",
                "APIMatchStatus": "Verified official yearly Structural Business Statistics workbook",
                "ExtractionStatus": "Live workbook extraction configured",
            })
        if kpi_id == "KPI_02":
            item.update({
                "Source": "General Authority for Statistics (GASTAT)",
                "Frequency_or_TimeFrame": "Quarterly",
                "APIMatchStatus": "Verified GASTAT database report API",
                "ExtractionStatus": "Live API extraction configured",
            })
        if kpi_id == "KPI_02_1":
            item.update({
                "Source": "General Authority for Statistics (GASTAT)",
                "Frequency_or_TimeFrame": "Quarterly",
                "APIMatchStatus": "Verified official quarterly GDP workbook (sheet 1.7)",
                "ExtractionStatus": "Live workbook extraction configured",
            })
        if kpi_id == "KPI_01":
            item.update({
                "Source": "General Authority for Statistics (GASTAT)",
                "Frequency_or_TimeFrame": "Quarterly",
                "APIMatchStatus": "Live workbook extraction configured",
                "ExtractionStatus": "Live workbook extraction configured",
            })
        if kpi_id == "KPI_26":
            item.update({
                "Source": "Saudi Central Bank (SAMA)",
                "Frequency_or_TimeFrame": "Quarterly",
                "APIMatchStatus": "Verified official monthly bulletin workbook (sheet 14)",
                "ExtractionStatus": "Live workbook extraction configured",
            })
        if kpi_id == "KPI_39":
            item.update({
                "Source": "General Authority for Statistics (GASTAT)",
                "Frequency_or_TimeFrame": "Quarterly",
                "APIMatchStatus": "Verified GASTAT database report API (rate calculated)",
                "ExtractionStatus": "Live API extraction configured",
            })
        if kpi_id == "KPI_35":
            item.update({
                "Source": "Ministry of Commerce (MC)",
                "Frequency_or_TimeFrame": "Quarterly",
                "APIMatchStatus": "Verified official quarterly bulletin (PDF)",
                "ExtractionStatus": "Live PDF extraction configured",
            })
        if kpi_id == "KPI_15":
            item.update({
                "Source": "Saudi Exchange",
                "Frequency_or_TimeFrame": "Daily",
                "APIMatchStatus": "Source identified; automated refresh paused",
                "ExtractionStatus": "Refresh paused by request",
            })
        if kpi_id == "KPI_14":
            item.update({
                "Source": "Investing.com",
                "Frequency_or_TimeFrame": "Daily",
                "APIMatchStatus": "Source identified; automated refresh paused",
                "ExtractionStatus": "Refresh paused by request",
            })
        source = sources.setdefault(kpi_id, {"KPI_ID": kpi_id})
        source.update({
            "PrimarySourceURL": source_page_url,
            "ExtractedDataURL": url,
            "ExtractionStatus": (
                "Live API extraction configured" if kpi_id in {"KPI_16", "KPI_36"}
                else "Live quarterly report extraction configured" if kpi_id == "KPI_16_1"
                else "Live workbook extraction configured" if kpi_id == "KPI_21"
                else "Live workbook extraction configured" if kpi_id in {"KPI_01", "KPI_02_1", "KPI_25", "KPI_26"}
                else "Live PDF extraction configured" if kpi_id == "KPI_35"
                else "Refresh paused by request" if kpi_id in PAUSED_KPI_IDS
                else "Extracted"
            ),
            "ExtractionNote": note,
        })


def post_json(url: str, body: dict[str, Any]) -> dict[str, Any]:
    parsed = urlparse(url)
    if parsed.scheme != "https" or parsed.hostname not in ALLOWED_HOSTS:
        raise ValueError("Live extractors only allow HTTPS URLs on approved GASTAT and MOF hosts.")
    request = Request(
        url,
        data=json.dumps(body).encode("utf-8"),
        headers={"User-Agent": "Saudi-KPI-Monitor/1.0", "Content-Type": "application/json"},
        method="POST",
    )
    with urlopen(request, timeout=60, context=tls_context()) as response:
        if response.status != 200:
            raise OSError(f"Source returned HTTP {response.status}: {url}")
        return json.loads(response.read().decode("utf-8"))


def fetch_gastat_imports() -> dict[str, Any]:
    # Same aggregate the GASTAT "Imports Value by CPC2.1" report requests, without the product rows.
    return post_json(GASTAT_DB_SELECT_URL, {
        "type": "select",
        "index": GASTAT_IMPORTS_INDEX,
        "query": {"aggs": {
            "by": {"cols": [{"uniqueName": "YEAR_MONTH"}]},
            "values": [{"func": "sum", "field": {"uniqueName": "OBS_VALUE"}}],
        }},
        "page": 0,
    })


def fetch_gastat_total_exports() -> dict[str, Any]:
    return post_json(GASTAT_DB_SELECT_URL, {
        "type": "select",
        "index": GASTAT_TOTAL_EXPORTS_INDEX,
        "query": {"aggs": {
            "by": {"rows": [{"uniqueName": "ENDU_EN"}], "cols": [{"uniqueName": "YEAR_MONTH"}]},
            "values": [{"func": "sum", "field": {"uniqueName": "OBS_VALUE"}}],
        }},
        "page": 0,
    })


def extract_total_exports(payload: dict[str, Any], source_url: str) -> list[dict[str, Any]]:
    if payload.get("pageTotal", 1) != 1:
        raise ValueError("GASTAT exports response is paged; expected a single page.")
    totals: dict[tuple[int, int], float] = {}
    for item in payload.get("aggs", []):
        keys = item.get("keys") or {}
        if not keys.get("ENDU_EN") or not keys.get("YEAR_MONTH"):
            continue  # subtotal and grand-total rows
        match = re.fullmatch(r"\s*(\d{4})\s*/\s*(\d{1,2})\s*", str(keys["YEAR_MONTH"]))
        value = ((item.get("values") or {}).get("OBS_VALUE") or {}).get("sum")
        if not match or value is None:
            raise ValueError(f"Unexpected GASTAT exports observation: {item}")
        key = (int(match.group(1)), int(match.group(2)))
        totals[key] = totals.get(key, 0.0) + value
    if not totals:
        raise ValueError("GASTAT exports response contained no monthly observations.")
    return [
        make_fact(
            "KPI_12", year, month, total / 1_000_000, "SAR million",
            "GASTAT Exports Value by End Use", source_url,
            "Monthly total goods exports (sum of end-use categories), converted from SAR to SAR million.",
        )
        for (year, month), total in sorted(totals.items())
    ]


def fetch_gastat_gfcf() -> dict[str, Any]:
    return post_json(GASTAT_DB_SELECT_URL, {
        "type": "select",
        "index": GASTAT_GFCF_INDEX,
        "query": {"aggs": {
            "by": {"rows": [{"uniqueName": "EXPENDITURE_ITEMS_ENGL"}], "cols": [{"uniqueName": "YEAR_QUARTER_TIME"}]},
            "values": [{"func": "sum", "field": {"uniqueName": "OBSVALUE_OBSV"}}],
        }},
        "page": 0,
    })


def extract_gastat_gfcf(payload: dict[str, Any], source_url: str) -> list[dict[str, Any]]:
    if payload.get("pageTotal", 1) != 1:
        raise ValueError("GASTAT national-accounts response is paged; expected a single page.")
    quarters: dict[tuple[int, int], float] = {}
    for item in payload.get("aggs", []):
        keys = item.get("keys") or {}
        if keys.get("EXPENDITURE_ITEMS_ENGL") != GASTAT_GFCF_ITEM or not keys.get("YEAR_QUARTER_TIME"):
            continue  # other expenditure items, item subtotals and the grand total
        match = re.fullmatch(r"\s*(\d{4})\s*-\s*Q([1-4])\s*", str(keys["YEAR_QUARTER_TIME"]))
        value = ((item.get("values") or {}).get("OBSVALUE_OBSV") or {}).get("sum")
        if not match or not isinstance(value, (int, float)) or isinstance(value, bool):
            raise ValueError(f"Unexpected GASTAT Gross Fixed Capital Formation observation: {item}")
        period = (int(match.group(1)), int(match.group(2)))
        if period in quarters:
            raise ValueError(f"GASTAT repeats Gross Fixed Capital Formation for {period[0]} Q{period[1]}.")
        quarters[period] = float(value)
    if not quarters:
        raise ValueError(f"GASTAT national-accounts response has no '{GASTAT_GFCF_ITEM}' observations.")
    return [
        make_quarter_fact(
            "KPI_02", year, quarter, value, "SAR million",
            "GASTAT National Accounts - GDP at Current Prices by Expenditure Approach - Gross Fixed Capital Formation",
            source_url, GASTAT_KPI02_NOTE,
        )
        for (year, quarter), value in sorted(quarters.items())
    ]


def extract_gastat_savings_rate(payload: dict[str, Any], source_url: str) -> list[dict[str, Any]]:
    if payload.get("pageTotal", 1) != 1:
        raise ValueError("GASTAT national-accounts response is paged; expected a single page.")
    wanted = (GASTAT_KPI39_GDP_ITEM, GASTAT_KPI39_CONSUMPTION_ITEM, *GASTAT_KPI39_CONSUMPTION_PARTS)
    items: dict[str, dict[tuple[int, int], float]] = {name: {} for name in wanted}
    for item in payload.get("aggs", []):
        keys = item.get("keys") or {}
        name = keys.get("EXPENDITURE_ITEMS_ENGL")
        if name not in items or not keys.get("YEAR_QUARTER_TIME"):
            continue  # other items, item subtotals and the grand total
        match = re.fullmatch(r"\s*(\d{4})\s*-\s*Q([1-4])\s*", str(keys["YEAR_QUARTER_TIME"]))
        value = ((item.get("values") or {}).get("OBSVALUE_OBSV") or {}).get("sum")
        if not match or not isinstance(value, (int, float)) or isinstance(value, bool) or not math.isfinite(value):
            raise ValueError(f"Unexpected GASTAT national-accounts observation: {item}")
        period = (int(match.group(1)), int(match.group(2)))
        if period in items[name]:
            raise ValueError(f"GASTAT repeats {name} for {period[0]} Q{period[1]}.")
        items[name][period] = float(value)
    gdp, consumption = items[GASTAT_KPI39_GDP_ITEM], items[GASTAT_KPI39_CONSUMPTION_ITEM]
    if not gdp:
        raise ValueError(f"GASTAT national-accounts response has no '{GASTAT_KPI39_GDP_ITEM}' observations.")
    facts = []
    for year, quarter in sorted(gdp):
        period = (year, quarter)
        if period not in consumption or any(period not in items[part] for part in GASTAT_KPI39_CONSUMPTION_PARTS):
            raise ValueError(f"GASTAT final consumption is missing for {year} Q{quarter}.")
        parts = sum(items[part][period] for part in GASTAT_KPI39_CONSUMPTION_PARTS)
        if abs(parts - consumption[period]) > max(1.0, abs(parts) * 1e-6):
            raise ValueError(f"GASTAT final consumption components for {year} Q{quarter} do not sum to the total.")
        if gdp[period] <= 0:
            raise ValueError(f"GASTAT GDP for {year} Q{quarter} is not positive.")
        facts.append(make_quarter_fact(
            "KPI_39", year, quarter, (gdp[period] - consumption[period]) / gdp[period] * 100, "percent",
            "GASTAT National Accounts - GDP at Current Prices by Expenditure Approach - "
            "(GDP - Gross Final Consumption) / GDP",
            source_url, GASTAT_KPI39_NOTE,
        ))
    return facts


def latest_gdp_workbook_url(page: bytes) -> str:
    html = unescape(page.decode("utf-8", "replace"))
    candidates: list[tuple[tuple[int, int, int], str]] = []
    for href in BCI_FILE_LINK.findall(html):
        match = GASTAT_GDP_QUARTER_FILE.search(href)
        if match:
            english = bool(re.search(r"(?:[_+\-]|%20)EN(?:[_+\-.(]|%2[0-9A-F]|$)", href.split("?")[0], re.IGNORECASE))
            candidates.append(((int(match.group(2)), int(match.group(1)), int(english)), urljoin("https://www.stats.gov.sa/", href)))
    if not candidates:
        raise ValueError("No quarterly Gross Domestic Product workbook was found on the GASTAT page.")
    return max(candidates)[1]


def extract_gastat_gdp_gfcf(content: bytes, source_url: str) -> list[dict[str, Any]]:
    try:
        workbook = load_workbook(BytesIO(content), data_only=True, read_only=True)
    except Exception as error:
        raise ValueError(f"Unable to read GASTAT Gross Domestic Product workbook: {error}") from error
    try:
        if GASTAT_KPI02_1_SHEET not in workbook.sheetnames:
            raise ValueError(f"GASTAT Gross Domestic Product workbook has no sheet {GASTAT_KPI02_1_SHEET}.")
        rows = list(workbook[GASTAT_KPI02_1_SHEET].iter_rows(values_only=True))
    finally:
        workbook.close()

    def text(cell: Any) -> str:
        return re.sub(r"\s+", " ", str(cell)).strip() if cell is not None else ""

    heading = " ".join(text(cell) for row in rows[:4] for cell in row).lower()
    if "expenditure" not in heading or "current prices" not in heading:
        raise ValueError(
            f"GASTAT sheet {GASTAT_KPI02_1_SHEET} is not GDP by expenditure components at current prices."
        )
    quarter_row = next(
        (index for index, row in enumerate(rows) if sum(bool(re.fullmatch(r"Q[1-4]", text(cell))) for cell in row) >= 4),
        None,
    )
    if quarter_row is None:
        raise ValueError(f"GASTAT sheet {GASTAT_KPI02_1_SHEET} has no quarter header row.")
    year_row = next(
        (
            index for index in range(quarter_row - 1, max(quarter_row - 4, -1), -1)
            if sum(bool(re.fullmatch(r"20\d{2}\*?", text(cell))) for cell in rows[index]) >= 4
        ),
        None,
    )
    if year_row is None:
        raise ValueError(f"GASTAT sheet {GASTAT_KPI02_1_SHEET} has quarters but no year header row.")

    periods: dict[int, tuple[int, int, bool]] = {}
    current_year: tuple[int, bool] | None = None
    for column, cell in enumerate(rows[quarter_row]):
        year_cell = text(rows[year_row][column]) if column < len(rows[year_row]) else ""
        if re.fullmatch(r"20\d{2}\*?", year_cell):
            current_year = (int(year_cell.rstrip("*")), year_cell.endswith("*"))
        quarter = re.fullmatch(r"Q([1-4])", text(cell))
        if quarter and current_year:
            periods[column] = (current_year[0], int(quarter.group(1)), current_year[1])
    if not periods:
        raise ValueError(f"GASTAT sheet {GASTAT_KPI02_1_SHEET} has no quarterly columns.")

    def find_row(label: str, start: int) -> int:
        for index in range(start, len(rows)):
            if any(text(cell).lower() == label.lower() for cell in rows[index][:3]):
                return index
        raise ValueError(f"GASTAT sheet {GASTAT_KPI02_1_SHEET} has no '{label}' row.")

    gfcf_row = find_row(GASTAT_KPI02_1_ITEM, quarter_row + 1)
    government_row = find_row("Government", gfcf_row + 1)
    non_government_row = find_row("Non-Government", government_row + 1)

    def number(row: int, column: int) -> float | None:
        value = rows[row][column] if column < len(rows[row]) else None
        if value is None or text(value) == "":
            return None
        if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value):
            raise ValueError(f"GASTAT sheet {GASTAT_KPI02_1_SHEET} has an invalid value: {value!r}")
        return float(value)

    facts = []
    seen: set[tuple[int, int]] = set()
    for column, (year, quarter, preliminary) in periods.items():
        total = number(gfcf_row, column)
        if total is None:
            continue
        if (year, quarter) in seen:
            raise ValueError(f"GASTAT repeats Gross Fixed Capital Formation for {year} Q{quarter}.")
        seen.add((year, quarter))
        government, non_government = number(government_row, column), number(non_government_row, column)
        if government is None or non_government is None or abs(government + non_government - total) > 1.0:
            raise ValueError(
                f"GASTAT Gross Fixed Capital Formation for {year} Q{quarter} does not equal "
                "government plus non-government."
            )
        fact = make_quarter_fact(
            "KPI_02_1", year, quarter, total, "SAR million",
            f"GASTAT quarterly GDP publication - sheet {GASTAT_KPI02_1_SHEET} - GDP by Expenditure Components "
            "at Current Prices - Gross Fixed Capital Formation",
            source_url, GASTAT_KPI02_1_NOTE,
        )
        fact["ObservationStatus"] = "Preliminary" if preliminary else "Reported"
        facts.append(fact)
    if not facts:
        raise ValueError("GASTAT Gross Domestic Product workbook has no Gross Fixed Capital Formation values.")
    return sorted(facts, key=lambda fact: fact["PeriodStart"])


def fetch_gastat_end_use_imports() -> dict[str, Any]:
    return post_json(GASTAT_DB_SELECT_URL, {
        "type": "select",
        "index": GASTAT_END_USE_INDEX,
        "query": {"aggs": {
            "by": {"rows": [{"uniqueName": "ENDU_EN"}], "cols": [{"uniqueName": "YEAR_MONTH"}]},
            "values": [{"func": "sum", "field": {"uniqueName": "OBS_VALUE"}}],
        }},
        "page": 0,
    })


def latest_itr_workbook_url(page: bytes) -> str:
    # The non-oil ITR files are a separate series and are skipped.
    html = unescape(page.decode("utf-8", "replace"))
    latest: tuple[tuple[int, int], str] | None = None
    for file_name, token in dict.fromkeys(ITR_FILE_LINK.findall(html)):
        name = unquote(file_name)
        if ".xlsx" not in name.lower() or "non" in name.lower():
            continue
        match = MONTHLY_FILE_PERIOD.search(name)
        if not match:
            continue
        period = (int(match.group(2)), ITR_MONTH_NAMES.index(match.group(1).lower()) + 1)
        if latest is None or period > latest[0]:
            latest = (period, f"https://www.stats.gov.sa/documents/20117/2435267/{file_name}/{token}")
    if latest is None:
        raise ValueError("No monthly ITR workbook was found on the GASTAT statistics page.")
    return latest[1]


def latest_sts_workbook_url(page: bytes) -> str:
    html = unescape(page.decode("utf-8", "replace"))
    latest: tuple[tuple[int, int], str] | None = None
    for file_name, token in dict.fromkeys(STS_FILE_LINK.findall(html)):
        name = unquote(file_name)
        if ".xlsx" not in name.lower():
            continue
        match = MONTHLY_FILE_PERIOD.search(name)
        if not match:
            continue
        period = (int(match.group(2)), ITR_MONTH_NAMES.index(match.group(1).lower()) + 1)
        if latest is None or period > latest[0]:
            latest = (period, f"https://www.stats.gov.sa/documents/20117/2435267/{file_name}/{token}")
    if latest is None:
        raise ValueError("No monthly STS workbook was found on the GASTAT statistics page.")
    return latest[1]


def latest_bci_workbook_url(page: bytes) -> str:
    html = unescape(page.decode("utf-8", "replace"))
    latest: tuple[tuple[int, int], str] | None = None
    for block in re.split(r"<!--\s*PUBLICATION ACCORDION ITEM\s*-->", html, flags=re.IGNORECASE):
        publication = re.sub(r"<[^>]+>", " ", block)
        if not re.search(r"Business\s+Confidence\s+Index", publication, re.IGNORECASE):
            continue
        match = MONTHLY_FILE_PERIOD.search(publication)
        if not match:
            continue
        period = (int(match.group(2)), ITR_MONTH_NAMES.index(match.group(1).lower()) + 1)
        for href in BCI_FILE_LINK.findall(block):
            url = urljoin("https://www.stats.gov.sa/", href)
            if latest is None or period > latest[0]:
                latest = (period, url)
    if latest is None:
        raise ValueError("No monthly Business Confidence Index workbook was found on the GASTAT page.")
    return latest[1]


def latest_sama_bulletin_url(page: bytes) -> str:
    html = unescape(page.decode("utf-8", "replace")).replace(r"\u002f", "/")
    latest: tuple[tuple[int, int], str] | None = None
    for path in dict.fromkeys(re.findall(r'"FileRef"\s*:\s*"([^"]+\.xlsx)"', html, flags=re.IGNORECASE)):
        if "monthly_statistical_bulletin" not in path.lower():
            continue
        match = MONTHLY_FILE_PERIOD.search(unquote(path).rsplit("/", 1)[-1])
        if not match:
            continue
        period = (int(match.group(2)), ITR_MONTH_NAMES.index(match.group(1).lower()) + 1)
        if latest is None or period > latest[0]:
            latest = (period, urljoin(SAMA_KPI06_SOURCE_PAGE, path))
    if latest is None:
        raise ValueError("No monthly statistical bulletin workbook was found on the SAMA page.")
    return latest[1]


def extract_sama_private_imports(content: bytes, source_url: str) -> list[dict[str, Any]]:
    try:
        workbook = load_workbook(BytesIO(content), data_only=True, read_only=True)
    except Exception as error:
        raise ValueError(f"Unable to read SAMA monthly bulletin workbook: {error}") from error

    facts: list[dict[str, Any]] = []
    for sheet_name, source_table in KPI06_SHEETS.items():
        if sheet_name not in workbook.sheetnames:
            raise ValueError(f"SAMA bulletin workbook has no sheet {sheet_name}.")
        rows = list(workbook[sheet_name].iter_rows(values_only=True))
        total_column = None
        for row in rows[:14]:
            for index, cell in enumerate(row):
                if isinstance(cell, str) and cell.strip().lower() == "grand":
                    total_column = index
        if total_column is None:
            raise ValueError(f"SAMA bulletin sheet {sheet_name} has no Grand Total column.")
        # Annual, quarterly and monthly blocks are stacked; monthly dates follow the quarterly rows.
        monthly = False
        for row in rows:
            label = row[0] if row else None
            if isinstance(label, str) and re.fullmatch(r"Q[1-4]", label.strip()):
                monthly = True
                continue
            if not monthly or not isinstance(label, datetime):
                continue
            value = row[total_column] if total_column < len(row) else None
            if isinstance(value, (int, float)) and not isinstance(value, bool):
                facts.append(make_fact(
                    "KPI_06", label.year, label.month, value, "SAR million", source_table,
                    source_url, KPI06_NOTE,
                ))
    if not facts:
        raise ValueError("SAMA bulletin sheets 20 and 21 contain no monthly observations.")
    return facts


def extract_sama_sme_credit_facilities(content: bytes, source_url: str) -> list[dict[str, Any]]:
    try:
        workbook = load_workbook(BytesIO(content), data_only=True, read_only=True)
    except Exception as error:
        raise ValueError(f"Unable to read SAMA monthly bulletin workbook: {error}") from error
    try:
        if SAMA_KPI26_SHEET not in workbook.sheetnames:
            raise ValueError(f"SAMA bulletin workbook has no sheet {SAMA_KPI26_SHEET}.")
        rows = list(workbook[SAMA_KPI26_SHEET].iter_rows(values_only=True))
    finally:
        workbook.close()

    def label(cell: Any) -> str:
        return re.sub(r"\s+", " ", cell).strip().lower() if isinstance(cell, str) else ""

    def number(cell: Any) -> float | None:
        return float(cell) if isinstance(cell, (int, float)) and not isinstance(cell, bool) else None

    names = list(SAMA_KPI26_COLUMNS)
    block = next(
        (
            index
            for row in rows[:20]
            for index, cell in enumerate(row)
            if label(cell) == SAMA_KPI26_BLOCK.lower()
        ),
        None,
    )
    if block is None:
        raise ValueError(f"SAMA bulletin sheet {SAMA_KPI26_SHEET} has no '{SAMA_KPI26_BLOCK}' block.")
    expected = [name.lower() for name in names]
    if not any(
        [label(row[block + offset]) if block + offset < len(row) else "" for offset in range(len(names))] == expected
        for row in rows[:20]
    ):
        raise ValueError(
            f"SAMA bulletin sheet {SAMA_KPI26_SHEET} '{SAMA_KPI26_BLOCK}' columns are not "
            f"{', '.join(names)}."
        )

    facts: list[dict[str, Any]] = []
    seen: set[tuple[int, int]] = set()
    for row in rows:
        period = label(row[0]) if row else ""
        if not re.fullmatch(r"q[1-4]", period):
            continue
        year = row[1] if len(row) > 1 else None
        if isinstance(year, str) and year.strip().isdigit():
            year = int(year)
        if not isinstance(year, int) or isinstance(year, bool):
            raise ValueError(f"SAMA SME credit-facility row {period.upper()} has no year.")
        quarter = int(period[1])
        cells = [row[block + offset] if block + offset < len(row) else None for offset in range(len(names))]
        if all(cell is None or (isinstance(cell, str) and label(cell) in {"", "-"}) for cell in cells):
            continue  # a quarter listed before SAMA publishes its values
        values = [number(cell) for cell in cells]
        if any(value is None for value in values):
            raise ValueError(f"SAMA SME credit facilities for {year} Q{quarter} are incomplete.")
        micro, small, medium, total, share = values
        if abs(micro + small + medium - total) > 0.5:
            raise ValueError(f"SAMA SME credit facilities for {year} Q{quarter} do not reconcile to the total.")
        if not 0 <= share <= 1:
            raise ValueError(f"SAMA SME credit-facility share for {year} Q{quarter} is not a ratio.")
        if (year, quarter) in seen:
            raise ValueError(f"SAMA SME credit facilities repeat {year} Q{quarter}.")
        seen.add((year, quarter))
        facts.append(make_quarter_fact(
            "KPI_26", year, quarter, share * 100, "percent",
            f"SAMA Monthly Bulletin Table 14 - {SAMA_KPI26_BLOCK} - {names[-1]}",
            source_url,
            SAMA_KPI26_NOTE,
        ))
    if not facts:
        raise ValueError(f"SAMA bulletin sheet {SAMA_KPI26_SHEET} contains no quarterly observations.")
    return sorted(facts, key=lambda fact: fact["PeriodStart"])


def latest_mc_bulletin(page: bytes) -> tuple[str, int, int]:
    html = unescape(page.decode("utf-8", "replace"))
    latest: tuple[tuple[int, int], str] | None = None
    for block in html.split("mc-card--box")[1:]:
        link = MC_BULLETIN_LINK.search(block)
        title = MC_BULLETIN_QUARTER.search(block)
        quarter = MC_QUARTER_NAMES.get(title.group(1)) if title else None
        if not link or quarter is None:
            continue
        period = (int(title.group(2)), quarter)
        if latest is None or period > latest[0]:
            latest = (period, urljoin(MC_NEWSLETTER_PAGE, link.group(1)))
    if latest is None:
        raise ValueError("No quarterly business-sector bulletin was found on the Ministry of Commerce page.")
    return latest[1], latest[0][0], latest[0][1]


def mc_registration_total(layout_text: str) -> int | None:
    # The infographic prints the total on its own line and, separately, the companies and establishments
    # counts side by side; the total is trusted only when the two counts add up to it.
    rows = [
        [int(number.replace(",", "")) for number in re.findall(r"(?<![\d,.])\d{1,3}(?:,\d{3})+(?![\d,])", line)]
        for line in layout_text.splitlines()
    ]
    totals = {row[0] for row in rows if len(row) == 1 and row[0] >= 100_000}
    splits = {row[0] + row[1] for row in rows if len(row) == 2}
    matched = totals & splits
    return matched.pop() if len(matched) == 1 else None


def extract_mc_commercial_registrations(
    content: bytes, source_url: str, year: int, quarter: int,
) -> list[dict[str, Any]]:
    try:
        reader = PdfReader(BytesIO(content))
        cover = unicodedata.normalize("NFKC", reader.pages[0].extract_text() or "").replace("\u0640", "")
        cover_match = MC_COVER_QUARTER.search(cover)
        if not cover_match or (int(cover_match.group(1)), MC_QUARTER_NAMES.get(cover_match.group(2))) != (year, quarter):
            raise ValueError(f"Ministry of Commerce bulletin cover does not show {year} Q{quarter}.")
        totals = set()
        for page in reader.pages:
            total = mc_registration_total(
                unicodedata.normalize("NFKC", page.extract_text(extraction_mode="layout") or "")
            )
            if total is not None:
                totals.add(total)
    except (PdfReadError, OSError, EOFError, IndexError) as error:
        raise ValueError(f"Unable to read Ministry of Commerce bulletin PDF: {error}") from error
    if len(totals) != 1:
        raise ValueError(
            f"Ministry of Commerce bulletin for {year} Q{quarter} has no unique reconciled registrations total."
        )
    return [make_quarter_fact(
        "KPI_35", year, quarter, totals.pop(), "registrations",
        "MC Quarterly Business Sector Bulletin - existing commercial registrations (companies + establishments)",
        source_url, MC_KPI35_NOTE,
    )]


def latest_fdi_workbook_url(page: bytes) -> str:
    html = unescape(page.decode("utf-8", "replace"))
    latest: tuple[tuple[int, int], str] | None = None
    for block in re.split(r"<!--\s*PUBLICATION ACCORDION ITEM\s*-->", html, flags=re.IGNORECASE):
        title = re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", block))
        match = FDI_QUARTER_TITLE.search(title)
        if not match or "quarterly" not in title.lower():
            continue
        quarter = int(match.group(1) or match.group(3))
        year = int(match.group(2) or match.group(4))
        for href in BCI_FILE_LINK.findall(block):
            if latest is None or (year, quarter) > latest[0]:
                latest = ((year, quarter), urljoin("https://www.stats.gov.sa/", href))
    if latest is None:
        raise ValueError("No quarterly Foreign Direct Investment workbook was found on the GASTAT page.")
    return latest[1]


def extract_gastat_fdi(content: bytes, source_url: str) -> list[dict[str, Any]]:
    try:
        workbook = load_workbook(BytesIO(content), data_only=True, read_only=True)
    except Exception as error:
        raise ValueError(f"Unable to read GASTAT Foreign Direct Investment workbook: {error}") from error
    try:
        sheets = [list(sheet.iter_rows(values_only=True)) for sheet in workbook.worksheets]
    finally:
        workbook.close()

    def text(cell: Any) -> str:
        return re.sub(r"\s+", " ", str(cell)).strip() if cell is not None else ""

    for rows in sheets:
        quarter_row = next(
            (
                index for index, row in enumerate(rows)
                if sum(bool(re.search(r"\bQ[1-4]\b", text(cell))) for cell in row) >= 4
            ),
            None,
        )
        if quarter_row is None:
            continue
        year_row = next(
            (
                index for index in range(quarter_row + 1, min(quarter_row + 4, len(rows)))
                if sum(bool(re.fullmatch(r"20\d{2}", text(cell))) for cell in rows[index]) >= 4
            ),
            None,
        )
        if year_row is None:
            raise ValueError("GASTAT Foreign Direct Investment workbook has quarters but no year row.")
        periods: dict[int, tuple[int, int, str]] = {}
        for column, cell in enumerate(rows[quarter_row]):
            match = re.search(r"\bQ([1-4])\b\s*(\*{0,2})", text(cell))
            year = text(rows[year_row][column]) if column < len(rows[year_row]) else ""
            if match and re.fullmatch(r"20\d{2}", year):
                periods[column] = (int(year), int(match.group(1)), match.group(2))
        if not periods:
            raise ValueError("GASTAT Foreign Direct Investment workbook has no quarterly columns.")

        values: dict[str, dict[int, float]] = {}
        for row in rows[year_row + 1:]:
            label = next((text(cell) for cell in row if text(cell).lower() in {m.lower() for m in FDI_MEASURES}), None)
            if label is None:
                continue
            measure = next(m for m in FDI_MEASURES if m.lower() == label.lower())
            values[measure] = {
                column: float(row[column])
                for column in periods
                if column < len(row) and isinstance(row[column], (int, float)) and not isinstance(row[column], bool)
            }
        missing = [measure for measure in FDI_MEASURES if not values.get(measure)]
        if missing:
            raise ValueError(f"GASTAT Foreign Direct Investment workbook is missing {', '.join(missing)}.")

        facts: list[dict[str, Any]] = []
        for column, (year, quarter, marker) in sorted(periods.items(), key=lambda item: item[1][:2]):
            quarter_values = [values[measure].get(column) for measure in FDI_MEASURES]
            if all(value is None for value in quarter_values):
                continue  # a quarter listed before GASTAT publishes its values
            if any(value is None for value in quarter_values):
                raise ValueError(f"GASTAT FDI for {year} Q{quarter} is incomplete.")
            inflows, outflows, net = quarter_values
            if abs(inflows - outflows - net) > 0.5:
                raise ValueError(f"GASTAT FDI for {year} Q{quarter} net flows do not equal inflows less outflows.")
            for measure, value in zip(FDI_MEASURES, quarter_values):
                fact = make_quarter_fact(
                    "KPI_01", year, quarter, value, "SAR million",
                    f"GASTAT Quarterly Foreign Direct Investment - {measure}",
                    source_url, GASTAT_KPI01_NOTE,
                )
                fact["ObservationStatus"] = "Preliminary" if marker == "*" else "Reported"
                facts.append(fact)
        if not facts:
            raise ValueError("GASTAT Foreign Direct Investment workbook contains no quarterly observations.")
        return facts
    raise ValueError("GASTAT Foreign Direct Investment workbook has no quarterly flows table.")


def extract_gfcf_imports(payload: dict[str, Any], source_url: str) -> list[dict[str, Any]]:
    if payload.get("pageTotal", 1) != 1:
        raise ValueError("GASTAT end-use response is paged; expected a single page.")
    facts = []
    for item in payload.get("aggs", []):
        keys = item.get("keys") or {}
        if keys.get("ENDU_EN") != GFCF_END_USE or not keys.get("YEAR_MONTH"):
            continue
        match = re.fullmatch(r"\s*(\d{4})\s*/\s*(\d{1,2})\s*", str(keys["YEAR_MONTH"]))
        total = ((item.get("values") or {}).get("OBS_VALUE") or {}).get("sum")
        if not match or total is None:
            raise ValueError(f"Unexpected GASTAT end-use observation: {item}")
        facts.append(make_fact(
            "KPI_07", int(match.group(1)), int(match.group(2)), total / 1_000_000, "SAR million",
            "GASTAT Imports Value by End Use - Gross Fixed Capital Formation", source_url,
            "Monthly imports classified as Gross Fixed Capital Formation, converted from SAR to SAR million.",
        ))
    if not facts:
        raise ValueError(f"GASTAT end-use response has no '{GFCF_END_USE}' observations.")
    return sorted(facts, key=lambda fact: fact["PeriodStart"])


def extract_imports_cpc(payload: dict[str, Any], source_url: str) -> list[dict[str, Any]]:
    if payload.get("pageTotal", 1) != 1:
        raise ValueError("GASTAT imports response is paged; expected a single page of monthly totals.")
    facts = []
    for item in payload.get("aggs", []):
        period = (item.get("keys") or {}).get("YEAR_MONTH")
        if not period:
            continue  # grand-total row
        match = re.fullmatch(r"\s*(\d{4})\s*/\s*(\d{1,2})\s*", str(period))
        total = ((item.get("values") or {}).get("OBS_VALUE") or {}).get("sum")
        if not match or total is None:
            raise ValueError(f"Unexpected GASTAT imports observation: {item}")
        year, month = int(match.group(1)), int(match.group(2))
        facts.append(make_fact(
            "KPI_05", year, month, total / 1_000_000, "SAR million",
            "GASTAT Imports Value by Central Product Classification (CPC2.1)", source_url,
            "Monthly sum of OBS_VALUE across all CPC2.1 sections, converted from SAR to SAR million.",
        ))
    if not facts:
        raise ValueError("GASTAT imports response contained no monthly observations.")
    return sorted(facts, key=lambda fact: fact["PeriodStart"])


def make_quarter_fact(
    kpi_id: str, year: int, quarter: int, value: float, unit: str,
    source_table: str, source_url: str, source_note: str,
) -> dict[str, Any]:
    first_month = 3 * quarter - 2
    fact = make_fact(kpi_id, year, first_month, value, unit, source_table, source_url, source_note)
    last_month = first_month + 2
    fact["PeriodEnd"] = date(year, last_month, calendar.monthrange(year, last_month)[1]).isoformat()
    fact["Month"] = None
    fact["MonthName"] = f"Q{quarter}"
    return fact


def make_fact(
    kpi_id: str,
    year: int,
    month: int,
    value: float,
    unit: str,
    source_table: str,
    source_url: str,
    source_note: str,
    status: str = "Reported",
) -> dict[str, Any]:
    start = date(year, month, 1)
    end = date(year, month, calendar.monthrange(year, month)[1])
    return {
        "CountryCode": "SAU",
        "KPI_ID": kpi_id,
        "PeriodStart": start.isoformat(),
        "PeriodEnd": end.isoformat(),
        "Year": year,
        "Month": month,
        "MonthName": start.strftime("%B"),
        "Value": float(value),
        "Unit": unit,
        "SourceTable": source_table,
        "ObservationStatus": status,
        "SourceURL": source_url,
        "SourceNote": source_note,
        "Open": None,
        "High": None,
        "Low": None,
        "Close": None,
        "VolumeTraded": None,
        "TurnoverSAR": None,
        "TradeCount": None,
    }


def make_annual_fact(
    kpi_id: str,
    year: int,
    value: float,
    unit: str,
    source_table: str,
    source_url: str,
    source_note: str,
) -> dict[str, Any]:
    fact = make_fact(kpi_id, year, 1, value, unit, source_table, source_url, source_note)
    fact["PeriodEnd"] = date(year, 12, 31).isoformat()
    fact["Month"] = None
    fact["MonthName"] = "Annual"
    return fact


def latest_sbs_workbook_url(page: bytes) -> str:
    html = unescape(page.decode("utf-8", "replace"))
    candidates: list[tuple[tuple[int, str], str]] = []
    for href in re.findall(r'href=["\'](?:https://www\.stats\.gov\.sa)?(/documents/[^"\']+)["\']', html):
        parts = href.split("?", 1)[0].split("/")
        name = unquote(parts[4]) if len(parts) > 4 else ""
        match = GASTAT_SBS_FILE.search(name)
        if match and ".xlsx" in name.lower():
            candidates.append(((int(match.group(1)), href.partition("?t=")[2]), urljoin("https://www.stats.gov.sa/", href)))
    if not candidates:
        raise ValueError("No yearly Structural Business Statistics workbook was found on the GASTAT page.")
    return max(candidates)[1]


def extract_gastat_operating_surplus_report(
    content: bytes,
    source_url: str = GASTAT_KPI25_SOURCE_PAGE,
) -> list[dict[str, Any]]:
    try:
        workbook = load_workbook(BytesIO(content), read_only=True, data_only=True)
    except (BadZipFile, OSError, ValueError) as error:
        raise ValueError("GASTAT operating-surplus publication is not a valid Excel workbook.") from error

    def text(cell: Any) -> str:
        return re.sub(r"\s+", " ", str(cell)).strip() if cell is not None else ""

    try:
        single: list[tuple[str, int]] = []
        series: list[str] = []
        for sheet in workbook.worksheets:
            for row in sheet.iter_rows(max_row=8, values_only=True):
                cells = [text(cell) for cell in row]
                found = next((m for cell in cells if (m := GASTAT_KPI25_SHEET_TITLE.fullmatch(cell))), None)
                if found:
                    single.append((sheet.title, int(found.group(1))))
                    break
                if any(GASTAT_KPI25_SERIES_TITLE.fullmatch(cell) for cell in cells):
                    series.append(sheet.title)
                    break
        if len(single) != 1 or len(series) != 1:
            raise ValueError(
                "GASTAT Structural Business Statistics workbook must contain exactly one 'Operating Surplus by "
                f"Economic Activity and Size' sheet and one time-series sheet (found {len(single)} and {len(series)})."
            )
        sheet_rows = {name: list(workbook[name].iter_rows(values_only=True)) for name in (single[0][0], series[0])}
    finally:
        workbook.close()

    def locate(rows: list[tuple[Any, ...]], sheet_name: str) -> tuple[int, list[int], int]:
        if not any("thousand sr" in text(cell).casefold() for row in rows[:8] for cell in row):
            raise ValueError(f"GASTAT sheet {sheet_name} does not identify its unit.")
        header = next((index for index, row in enumerate(rows[:12]) if any(text(cell) == "Total" for cell in row)), None)
        if header is None:
            raise ValueError(f"GASTAT sheet {sheet_name} has no Total column.")
        total_columns = [column for column, cell in enumerate(rows[header]) if text(cell) == "Total"]
        code_column = next(
            (column for row in rows[:header + 1] for column, cell in enumerate(row) if text(cell) == "Code"), None
        )
        if code_column is None or min(total_columns) < 2:
            raise ValueError(f"GASTAT sheet {sheet_name} has an unexpected column layout.")
        return header, total_columns, code_column

    def number(row: tuple[Any, ...], column: int, sheet_name: str, label: str) -> float:
        value = row[column] if column < len(row) else None
        if text(value) in {"", "-"}:
            return 0.0
        if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(float(value)):
            raise ValueError(f"GASTAT sheet {sheet_name} has an invalid value for {label}: {value!r}.")
        return float(value)

    def reconciled_total(
        rows: list[tuple[Any, ...]], sheet_name: str, header: int, code_column: int, total_column: int, year: int
    ) -> float:
        sections: dict[str, float] = {}
        division_sums: dict[str, float] = {}
        current: str | None = None
        total_row: tuple[Any, ...] | None = None
        for row in rows[header + 1:]:
            code = text(row[code_column]) if code_column < len(row) else ""
            if re.fullmatch(r"[A-Z]", code):
                if code in sections:
                    raise ValueError(f"GASTAT sheet {sheet_name} repeats section {code} for {year}.")
                current = code
                sections[code] = number(row, total_column, sheet_name, f"{year} section {code}")
                division_sums[code] = 0.0
            elif code.isdigit() and current:
                division_sums[current] += number(row, total_column, sheet_name, f"{year} division {code}")
            elif not code and any(text(cell) == "Total" for cell in row):
                total_row = row
                break
        if total_row is None or not sections:
            raise ValueError(f"GASTAT sheet {sheet_name} has no activity sections and Total row for {year}.")
        total = number(total_row, total_column, sheet_name, f"{year} Total")
        tolerance = max(1.0, abs(total) * 1e-9)
        for code, value in sections.items():
            if abs(division_sums[code] - value) > tolerance:
                raise ValueError(
                    f"GASTAT operating-surplus divisions of section {code} for {year} do not sum to the section value."
                )
        if abs(sum(sections.values()) - total) > tolerance:
            raise ValueError(f"GASTAT operating-surplus activity sections for {year} do not sum to the Total row.")
        size_parts = (
            number(total_row, total_column - 2, sheet_name, f"{year} small and medium")
            + number(total_row, total_column - 1, sheet_name, f"{year} large")
        )
        if abs(size_parts - total) > tolerance:
            raise ValueError(f"GASTAT operating-surplus size classes for {year} do not sum to the Total row.")
        if total <= 0:
            raise ValueError(f"GASTAT operating-surplus Total for {year} is not positive.")
        return total

    single_name, latest_year = single[0]
    file_year = GASTAT_SBS_FILE.search(unquote(source_url))
    if file_year and int(file_year.group(1)) != latest_year:
        raise ValueError(
            f"GASTAT operating-surplus sheet is for {latest_year} but its workbook is for {file_year.group(1)}."
        )
    rows = sheet_rows[single_name]
    header, total_columns, code_column = locate(rows, single_name)
    if len(total_columns) != 1:
        raise ValueError(f"GASTAT sheet {single_name} has an unexpected column layout.")
    latest_total = reconciled_total(rows, single_name, header, code_column, total_columns[0], latest_year)

    series_name = series[0]
    rows = sheet_rows[series_name]
    header, total_columns, code_column = locate(rows, series_name)
    totals: dict[int, float] = {}
    for column in total_columns:
        year = next(
            (
                int(text(row[position]))
                for row in rows[:header]
                for position in range(column - 2, column + 1)
                if position < len(row) and re.fullmatch(r"(?:19|20)\d{2}", text(row[position]))
            ),
            None,
        )
        if year is None:
            raise ValueError(f"GASTAT sheet {series_name} has a Total column without a year.")
        if year in totals:
            raise ValueError(f"GASTAT sheet {series_name} repeats {year}.")
        totals[year] = reconciled_total(rows, series_name, header, code_column, column, year)
    if latest_year not in totals or abs(totals[latest_year] - latest_total) > max(1.0, latest_total * 1e-9):
        raise ValueError(
            f"GASTAT time-series sheet {series_name} does not match sheet {single_name} for {latest_year}."
        )

    facts = []
    for year in sorted(totals):
        latest = year == latest_year
        facts.append(make_annual_fact(
            "KPI_25",
            year,
            latest_total if latest else totals[year],
            "thousand SR",
            f"GASTAT Structural Business Statistics {latest_year} - Operating Surplus by Economic Activity and Size "
            + (f"(sheet {single_name}) - Total" if latest else f"time series (sheet {series_name}) - Total"),
            source_url,
            GASTAT_KPI25_NOTE,
        ))
    return facts


def extract_datasaudi_pmi(content: bytes) -> list[dict[str, Any]]:
    try:
        payload = json.loads(content)
    except (UnicodeDecodeError, json.JSONDecodeError) as error:
        raise ValueError("DataSaudi PMI response is not valid JSON.") from error

    if not isinstance(payload, dict):
        raise ValueError("DataSaudi PMI response must be a JSON object.")

    expected_measure = "Purchasing Manager Index"
    columns = payload.get("columns")
    data = payload.get("data")
    page = payload.get("page")
    total = page.get("total") if isinstance(page, dict) else None
    if not isinstance(columns, list) or expected_measure not in columns:
        raise ValueError("DataSaudi PMI response is missing the expected measure column.")
    if not isinstance(data, list) or not data:
        raise ValueError("DataSaudi PMI response contains no monthly observations.")
    if not isinstance(total, int) or total != len(data):
        raise ValueError("DataSaudi PMI response is incomplete or has an invalid total.")

    note = (
        "Retrieved from DataSaudi's public PMI monthly data endpoint. DataSaudi attributes "
        "the series to Riyad Bank and links the S&P Global PMI release archive."
    )
    rows = []
    seen_periods: set[str] = set()
    for item in data:
        if not isinstance(item, dict):
            raise ValueError("DataSaudi PMI response contains an invalid observation.")
        period = item.get("Month")
        value = item.get(expected_measure)
        if not isinstance(period, str) or not re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", period):
            raise ValueError(f"DataSaudi PMI response has an invalid month: {period!r}.")
        if period in seen_periods:
            raise ValueError(f"DataSaudi PMI response repeats month {period}.")
        if isinstance(value, bool) or not isinstance(value, (int, float)) or not 0 <= value <= 100:
            raise ValueError(f"DataSaudi PMI response has an invalid value for {period}.")
        seen_periods.add(period)
        year, month = (int(part) for part in period.split("-"))
        rows.append(
            make_fact(
                "KPI_17",
                year,
                month,
                value,
                "index points",
                "Purchasing Managers' Index - Monthly (DataSaudi)",
                DATASAUDI_PMI_PAGE,
                note,
            )
        )
    return sorted(rows, key=lambda row: row["PeriodStart"])


def extract_datasaudi_private_lending(content: bytes) -> list[dict[str, Any]]:
    try:
        payload = json.loads(content)
    except (UnicodeDecodeError, json.JSONDecodeError) as error:
        raise ValueError("DataSaudi private lending response is not valid JSON.") from error
    if not isinstance(payload, dict):
        raise ValueError("DataSaudi private lending response must be a JSON object.")

    required_columns = {"Month", "Lending Type", "Million SAR"}
    columns = payload.get("columns")
    data = payload.get("data")
    page = payload.get("page")
    total = page.get("total") if isinstance(page, dict) else None
    if not isinstance(columns, list) or not required_columns.issubset(columns):
        raise ValueError("DataSaudi private lending response is missing expected data columns.")
    if not isinstance(data, list) or not data:
        raise ValueError("DataSaudi private lending response contains no monthly observations.")
    if not isinstance(total, int) or total != len(data):
        raise ValueError("DataSaudi private lending response is incomplete or has an invalid total.")

    rows_by_period: dict[str, dict[str, Any]] = {}
    for item in data:
        if not isinstance(item, dict):
            raise ValueError("DataSaudi private lending response contains an invalid observation.")
        if item.get("Lending Type") != "Grand Total":
            continue
        period = item.get("Month")
        value = item.get("Million SAR")
        if not isinstance(period, str) or not re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", period):
            raise ValueError(f"DataSaudi private lending response has an invalid month: {period!r}.")
        if period in rows_by_period:
            raise ValueError(f"DataSaudi private lending response repeats total for {period}.")
        if isinstance(value, bool) or not isinstance(value, (int, float)) or value <= 0:
            raise ValueError(f"DataSaudi private lending response has an invalid total for {period}.")
        year, month = (int(part) for part in period.split("-"))
        rows_by_period[period] = make_fact(
            "KPI_04",
            year,
            month,
            value,
            "SAR million",
            "Banks' Claims on Private Sector - Grand Total (DataSaudi/SAMA)",
            DATASAUDI_PRIVATE_LENDING_PAGE,
            "Monthly grand total of banks' claims on the private sector, from DataSaudi's series sourced "
            "to Saudi Central Bank (SAMA). Grand Total is used directly; lending components are not added again.",
        )
    if not rows_by_period:
        raise ValueError("DataSaudi private lending response contains no Grand Total observations.")
    return [rows_by_period[period] for period in sorted(rows_by_period)]


def extract_datasaudi_bank_lending(content: bytes) -> list[dict[str, Any]]:
    try:
        payload = json.loads(content)
    except (UnicodeDecodeError, json.JSONDecodeError) as error:
        raise ValueError("DataSaudi bank lending response is not valid JSON.") from error
    if not isinstance(payload, dict):
        raise ValueError("DataSaudi bank lending response must be a JSON object.")
    columns = payload.get("columns")
    data = payload.get("data")
    page = payload.get("page")
    total = page.get("total") if isinstance(page, dict) else None
    if not isinstance(columns, list) or not {"Month", "Lending Type", "Million SAR"}.issubset(columns):
        raise ValueError("DataSaudi bank lending response is missing expected data columns.")
    if not isinstance(data, list) or not data:
        raise ValueError("DataSaudi bank lending response contains no monthly observations.")
    if not isinstance(total, int) or total != len(data):
        raise ValueError("DataSaudi bank lending response is incomplete or has an invalid total.")

    order = (*LENDING_COMPONENTS, LENDING_TOTAL)
    by_month: dict[str, dict[str, float]] = {}
    for item in data:
        if not isinstance(item, dict):
            raise ValueError("DataSaudi bank lending response contains an invalid observation.")
        period, lending_type, value = item.get("Month"), item.get("Lending Type"), item.get("Million SAR")
        if not isinstance(period, str) or not re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", period):
            raise ValueError(f"DataSaudi bank lending response has an invalid month: {period!r}.")
        if lending_type not in order:
            raise ValueError(f"DataSaudi bank lending response has an unexpected lending type: {lending_type!r}.")
        if isinstance(value, bool) or not isinstance(value, (int, float)) or value < 0:
            raise ValueError(f"DataSaudi bank lending response has an invalid {lending_type} value for {period}.")
        if lending_type in by_month.setdefault(period, {}):
            raise ValueError(f"DataSaudi bank lending response repeats {lending_type} for {period}.")
        by_month[period][lending_type] = float(value)

    facts: list[dict[str, Any]] = []
    for period in sorted(by_month):
        values = by_month[period]
        missing = [name for name in order if name not in values]
        if missing:
            raise ValueError(f"DataSaudi bank lending for {period} is missing {', '.join(missing)}.")
        if abs(sum(values[name] for name in LENDING_COMPONENTS) - values[LENDING_TOTAL]) > 1:
            raise ValueError(f"DataSaudi bank lending components for {period} do not sum to the grand total.")
        year, month = (int(part) for part in period.split("-"))
        for name in order:
            facts.append(make_fact(
                "KPI_27", year, month, values[name], "SAR million",
                f"Banks' Claims on Private Sector - {name} (DataSaudi/SAMA)",
                DATASAUDI_PRIVATE_LENDING_PAGE, DATASAUDI_KPI27_NOTE,
            ))
    return facts


def extract_datasaudi_saibor(content: bytes) -> list[dict[str, Any]]:
    try:
        payload = json.loads(content)
    except (UnicodeDecodeError, json.JSONDecodeError) as error:
        raise ValueError("DataSaudi SAIBOR response is not valid JSON.") from error
    if not isinstance(payload, dict):
        raise ValueError("DataSaudi SAIBOR response must be a JSON object.")
    data = payload.get("data")
    page = payload.get("page")
    total = page.get("total") if isinstance(page, dict) else None
    if not isinstance(data, list) or not data:
        raise ValueError("DataSaudi SAIBOR response contains no monthly observations.")
    if not isinstance(total, int) or total != len(data):
        raise ValueError("DataSaudi SAIBOR response is incomplete or has an invalid total.")

    rows_by_period: dict[str, dict[str, Any]] = {}
    for item in data:
        if not isinstance(item, dict):
            raise ValueError("DataSaudi SAIBOR response contains an invalid observation.")
        period = item.get("Month")
        value = item.get("Saudi Interbank Offered Rates")
        if not isinstance(period, str) or not re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", period):
            raise ValueError(f"DataSaudi SAIBOR response has an invalid month: {period!r}.")
        if period in rows_by_period:
            raise ValueError(f"DataSaudi SAIBOR response repeats {period}.")
        if isinstance(value, bool) or not isinstance(value, (int, float)) or value < 0:
            raise ValueError(f"DataSaudi SAIBOR response has an invalid rate for {period}.")
        year, month = (int(part) for part in period.split("-"))
        rows_by_period[period] = make_fact(
            "KPI_09",
            year,
            month,
            value,
            "percent",
            "Saudi Interbank Offered Rates - monthly (DataSaudi/SAMA)",
            DATASAUDI_SAIBOR_PAGE,
            "Monthly Saudi interbank offered rate (SAIBOR) from DataSaudi's 'Interest Rate - Monthly' "
            f"table sourced to SAMA ({SAMA_MONTHLY_STATS_PAGE}). Tenor is not specified by the source.",
        )
    return [rows_by_period[period] for period in sorted(rows_by_period)]


def extract_investing_cds(content: bytes) -> list[dict[str, Any]]:
    html = content.decode("utf-8", "replace")
    match = re.search(r'<script id="__NEXT_DATA__"[^>]*>(.*?)</script>', html, re.S)
    if not match:
        raise ValueError("Investing.com page has no embedded historical data (possibly blocked).")
    try:
        state = json.loads(match.group(1))["props"]["pageProps"]["state"]
        records = state["historicalDataStore"]["historicalData"]["data"]
    except (json.JSONDecodeError, KeyError, TypeError) as error:
        raise ValueError("Investing.com historical data structure was not recognised.") from error
    if not isinstance(records, list) or not records:
        raise ValueError("Investing.com page contains no CDS observations.")

    rows: dict[str, dict[str, Any]] = {}
    for record in records:
        try:
            day = datetime.fromisoformat(record["rowDateTimestamp"].replace("Z", "+00:00")).date()
            close = float(record["last_closeRaw"])
            values = {
                key: float(record[f"last_{name}Raw"])
                for key, name in (("Open", "open"), ("High", "max"), ("Low", "min"))
            }
        except (KeyError, TypeError, ValueError) as error:
            raise ValueError("Investing.com CDS record is malformed.") from error
        if close <= 0:
            raise ValueError(f"Investing.com CDS close is invalid for {day}.")
        fact = make_fact(
            "KPI_14",
            day.year,
            day.month,
            close,
            "basis points",
            "Saudi Arabia CDS 5 Year USD - daily close (Investing.com)",
            INVESTING_CDS_PAGE,
            "Daily close of the Saudi Arabia 5-year USD CDS spread from Investing.com's historical data "
            "page. The page only exposes about one month, so older days come from earlier refreshes.",
        )
        fact["PeriodStart"] = fact["PeriodEnd"] = day.isoformat()
        fact["MonthName"] = day.strftime("%b %d")
        fact.update(values)
        fact["Close"] = close
        rows[fact["PeriodStart"]] = fact
    return [rows[key] for key in sorted(rows)]


def merge_cds_history(*groups: list[dict[str, Any]]) -> list[dict[str, Any]]:
    history: dict[str, dict[str, Any]] = {}
    for group in groups:
        for fact in group:
            if fact.get("KPI_ID") == "KPI_14" and fact.get("PeriodStart"):
                period = str(fact["PeriodStart"]).split("T", 1)[0]
                normalized = dict(fact)
                normalized["PeriodStart"] = period
                normalized["PeriodEnd"] = period
                history[period] = normalized
    return [history[key] for key in sorted(history)]


def numeric_value(record: dict[str, Any], field: str, *, integer: bool = False) -> float | int | None:
    raw_value = record.get(field)
    if raw_value is None or str(raw_value).strip() in {"", "-"}:
        return None
    try:
        value = float(str(raw_value).replace(",", "").strip())
    except ValueError as error:
        raise ValueError(f"Saudi Exchange TASI row has an invalid {field}: {raw_value!r}.") from error
    if not math.isfinite(value) or value < 0:
        raise ValueError(f"Saudi Exchange TASI row has an invalid {field}: {raw_value!r}.")
    if integer:
        if not value.is_integer():
            raise ValueError(f"Saudi Exchange TASI row has a non-integer {field}: {raw_value!r}.")
        return int(value)
    return value


def extract_saudi_exchange_tasi(content: bytes) -> list[dict[str, Any]]:
    html = content.decode("utf-8", errors="replace")
    selected_entity = re.search(
        r"<option\b(?=[^>]*\bvalue\s*=\s*['\"]M:TASI['\"])(?=[^>]*\bselected(?:\s|=|>))[^>]*>",
        html,
        flags=re.IGNORECASE,
    )
    if selected_entity is None:
        raise ValueError("Saudi Exchange page does not identify TASI as the selected entity.")

    match = re.search(
        r"populateDataTable\s*\(\s*JSON\.stringify\s*\(\s*(\[.*?\])\s*\)"
        r"\s*,\s*['\"]perfSummary['\"]",
        html,
        flags=re.IGNORECASE | re.DOTALL,
    )
    if match is None:
        raise ValueError("Saudi Exchange page does not include the TASI daily performance rows.")
    try:
        observations = json.loads(match.group(1))
    except json.JSONDecodeError as error:
        raise ValueError("Saudi Exchange TASI performance rows are not valid JSON.") from error
    if not isinstance(observations, list) or not observations:
        raise ValueError("Saudi Exchange TASI performance rows contain no observations.")

    rows: dict[str, dict[str, Any]] = {}
    for observation in observations:
        if not isinstance(observation, dict):
            raise ValueError("Saudi Exchange TASI data contains an invalid row.")
        raw_date = observation.get("transactionDate") or observation.get("transactionDateStr")
        if not isinstance(raw_date, str):
            raise ValueError(f"Saudi Exchange TASI row has an invalid date: {raw_date!r}.")
        try:
            trading_day = datetime.strptime(raw_date, "%Y/%m/%d").date()
        except ValueError as error:
            raise ValueError(f"Saudi Exchange TASI row has an invalid date: {raw_date!r}.") from error
        period = trading_day.isoformat()
        if period in rows:
            raise ValueError(f"Saudi Exchange TASI page repeats the close for {period}.")

        close = numeric_value(observation, "previousClosePrice")
        if close is None or close <= 0:
            raise ValueError(f"Saudi Exchange TASI row has no valid final close for {period}.")
        fact = make_fact(
            "KPI_15",
            trading_day.year,
            trading_day.month,
            close,
            "index points",
            "Saudi Exchange Historical Reports - TASI daily performance summary",
            SAUDI_EXCHANGE_TASI_URL,
            TASI_REFRESH_NOTE,
        )
        fact["PeriodStart"] = fact["PeriodEnd"] = period
        fact["MonthName"] = trading_day.strftime("%b %d")
        fact["Open"] = numeric_value(observation, "todaysOpen")
        fact["High"] = numeric_value(observation, "highPrice")
        fact["Low"] = numeric_value(observation, "lowPrice")
        fact["Close"] = close
        fact["VolumeTraded"] = numeric_value(observation, "volumeTraded", integer=True)
        fact["TurnoverSAR"] = numeric_value(observation, "turnOver")
        fact["TradeCount"] = numeric_value(observation, "noOfTrades", integer=True)
        rows[period] = fact
    return [rows[period] for period in sorted(rows)]


def extract_saudi_exchange_tasi_api(
    content: bytes, observed_at: datetime, prior_history: list[dict[str, Any]]
) -> tuple[list[dict[str, Any]], str]:
    try:
        payload = json.loads(content)
    except (UnicodeDecodeError, json.JSONDecodeError) as error:
        raise ValueError("Saudi Exchange TASI API response is not valid JSON.") from error
    if not isinstance(payload, dict):
        raise ValueError("Saudi Exchange TASI API response must be a JSON object.")
    tasi = payload.get("tasiBean")
    summary = tasi.get("tasiTodaysSummaryBean") if isinstance(tasi, dict) else None
    if not isinstance(summary, dict):
        raise ValueError("Saudi Exchange TASI API response contains no daily summary.")

    close = numeric_value(summary, "indexPrice")
    previous_close = numeric_value(summary, "previouseIndexPrice")
    if close is None or close <= 0 or previous_close is None or previous_close <= 0:
        raise ValueError("Saudi Exchange TASI API response contains an invalid close value.")

    status_values = [payload.get("marketStatusCode"), summary.get("status")]
    try:
        status_codes = {int(value) for value in status_values if value is not None}
    except (TypeError, ValueError) as error:
        raise ValueError("Saudi Exchange TASI API response has an invalid market status.") from error
    if not status_codes:
        raise ValueError("Saudi Exchange TASI API response has no market status.")

    observation_date = observed_at.date()
    if observation_date.weekday() in {4, 5}:
        return [], "No Saudi Exchange trading session is scheduled today; existing TASI history was retained."

    history = [
        fact for fact in prior_history
        if isinstance(fact, dict) and fact.get("KPI_ID") == "KPI_15" and fact.get("PeriodStart")
    ]
    earlier_history = [
        fact for fact in history
        if str(fact["PeriodStart"]).split("T", 1)[0] < observation_date.isoformat()
    ]
    if not earlier_history:
        raise ValueError("Saudi Exchange TASI API cannot verify the previous close against retained history.")
    previous_fact = max(earlier_history, key=lambda fact: str(fact["PeriodStart"]))
    retained_close = numeric_value(previous_fact, "Value")
    if retained_close is None or abs(previous_close - retained_close) > 0.01:
        raise ValueError("Saudi Exchange TASI API previous close does not match retained history; refusing to guess the trading date.")

    after_close = observed_at.hour * 60 + observed_at.minute >= 15 * 60 + 15
    if not after_close or 2 in status_codes:
        return [], "Saudi Exchange API responded and verified the previous close; no intraday value was recorded as a daily final close."

    volume = numeric_value(summary, "volumeTraded", integer=True)
    trade_count = numeric_value(summary, "noOfTrades", integer=True)
    if not volume or not trade_count:
        return [], "Saudi Exchange API reported no completed TASI session; existing daily history was retained."

    same_day = [
        fact for fact in history
        if str(fact["PeriodStart"]).split("T", 1)[0] == observation_date.isoformat()
    ]
    if not same_day:
        old_volume = numeric_value(previous_fact, "VolumeTraded", integer=True)
        old_trade_count = numeric_value(previous_fact, "TradeCount", integer=True)
        if old_volume == volume and old_trade_count == trade_count:
            return [], "Saudi Exchange API has no new TASI trading-session figures; existing daily history was retained."

    fact = make_fact(
        "KPI_15",
        observation_date.year,
        observation_date.month,
        close,
        "index points",
        "Saudi Exchange RefreshTradeDetailsServlet - TASI daily market summary",
        SAUDI_EXCHANGE_TASI_API_URL,
        TASI_API_REFRESH_NOTE,
    )
    period = observation_date.isoformat()
    fact["PeriodStart"] = fact["PeriodEnd"] = period
    fact["MonthName"] = observation_date.strftime("%b %d")
    fact["Open"] = numeric_value(summary, "openPrice")
    fact["High"] = numeric_value(summary, "highPrice")
    fact["Low"] = numeric_value(summary, "lowPrice")
    fact["Close"] = close
    fact["VolumeTraded"] = volume
    fact["TurnoverSAR"] = numeric_value(summary, "turnOver")
    fact["TradeCount"] = trade_count
    return [fact], "Saudi Exchange API returned a post-close TASI value verified against the retained previous close."


def merge_tasi_history(*groups: list[dict[str, Any]]) -> list[dict[str, Any]]:
    history: dict[str, dict[str, Any]] = {}
    for group in groups:
        for fact in group:
            if fact.get("KPI_ID") != "KPI_15" or not fact.get("PeriodStart"):
                continue
            period = str(fact["PeriodStart"]).split("T", 1)[0]
            normalized = dict(fact)
            normalized["PeriodStart"] = period
            normalized["PeriodEnd"] = period
            normalized["SourceNote"] = TASI_REFRESH_NOTE
            history[period] = normalized
    return [history[key] for key in sorted(history)]


def extract_datasaudi_tasi(content: bytes) -> list[dict[str, Any]]:
    try:
        payload = json.loads(content)
    except (UnicodeDecodeError, json.JSONDecodeError) as error:
        raise ValueError("DataSaudi Tadawul response is not valid JSON.") from error
    if not isinstance(payload, dict):
        raise ValueError("DataSaudi Tadawul response must be a JSON object.")
    data = payload.get("data")
    page = payload.get("page")
    total = page.get("total") if isinstance(page, dict) else None
    if not isinstance(data, list) or not data:
        raise ValueError("DataSaudi Tadawul response contains no observations.")
    if not isinstance(total, int) or total != len(data):
        raise ValueError("DataSaudi Tadawul response is incomplete or has an invalid total.")

    rows: dict[str, dict[str, Any]] = {}
    for item in data:
        if not isinstance(item, dict):
            raise ValueError("DataSaudi Tadawul response contains an invalid observation.")
        if item.get("Indicator") != "Index":
            continue
        period = item.get("Month")
        value = item.get("Value")
        if not isinstance(period, str) or not re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", period):
            raise ValueError(f"DataSaudi Tadawul response has an invalid month: {period!r}.")
        if period in rows:
            raise ValueError(f"DataSaudi Tadawul response repeats the index for {period}.")
        if isinstance(value, bool) or not isinstance(value, (int, float)) or value <= 0:
            raise ValueError(f"DataSaudi Tadawul response has an invalid index for {period}.")
        year, month = (int(part) for part in period.split("-"))
        rows[period] = make_fact(
            "KPI_15",
            year,
            month,
            value,
            "index points",
            "Tadawul All Share Index (TASI) - monthly (DataSaudi/Tadawul)",
            DATASAUDI_TASI_PAGE,
            "Monthly Tadawul All Share Index level from DataSaudi's 'Tadawul Indicators - Monthly' table "
            "('Index' indicator); the series is monthly, not daily.",
        )
    if not rows:
        raise ValueError("DataSaudi Tadawul response contains no 'Index' observations.")
    return [rows[period] for period in sorted(rows)]


def extract_datasaudi_capex(content: bytes) -> list[dict[str, Any]]:
    try:
        payload = json.loads(content)
    except (UnicodeDecodeError, json.JSONDecodeError) as error:
        raise ValueError("DataSaudi public-finances response is not valid JSON.") from error
    if not isinstance(payload, dict):
        raise ValueError("DataSaudi public-finances response must be a JSON object.")

    required_columns = {"Quarter", "Type ID", "Type", "SAR Billions"}
    columns = payload.get("columns")
    data = payload.get("data")
    page = payload.get("page")
    total = page.get("total") if isinstance(page, dict) else None
    if not isinstance(columns, list) or not required_columns.issubset(columns):
        raise ValueError("DataSaudi public-finances response is missing expected data columns.")
    if not isinstance(data, list) or not data:
        raise ValueError("DataSaudi public-finances response contains no quarterly observations.")
    if not isinstance(total, int) or total != len(data):
        raise ValueError("DataSaudi public-finances response is incomplete or has an invalid total.")

    rows: dict[str, dict[str, Any]] = {}
    for item in data:
        if not isinstance(item, dict):
            raise ValueError("DataSaudi public-finances response contains an invalid observation.")
        if item.get("Type ID") != 4 or item.get("Type") != "Capital Expenditures":
            continue
        period = item.get("Quarter")
        match = re.fullmatch(r"(\d{4})-Q([1-4])", period) if isinstance(period, str) else None
        value = item.get("SAR Billions")
        if not match:
            raise ValueError(f"DataSaudi public-finances response has an invalid quarter: {period!r}.")
        if period in rows:
            raise ValueError(f"DataSaudi public-finances response repeats capital expenditures for {period}.")
        if isinstance(value, bool) or not isinstance(value, (int, float)) or value <= 0:
            raise ValueError(f"DataSaudi public-finances response has an invalid value for {period}.")
        year, quarter = int(match.group(1)), int(match.group(2))
        rows[period] = make_quarter_fact(
            "KPI_16",
            year,
            quarter,
            value * 1000,
            "SAR million",
            "Government Revenues and Expenditures - Quarterly (DataSaudi/MOF)",
            DATASAUDI_CAPEX_PAGE,
            DATASAUDI_CAPEX_NOTE,
        )
    if not rows:
        raise ValueError("DataSaudi public-finances response contains no capital-expenditure observations.")
    return [rows[period] for period in sorted(rows)]


def extract_mof_annual_capex_budget(
    content: bytes,
    source_url: str = MOF_ANNUAL_CAPEX_URL,
) -> list[dict[str, Any]]:
    try:
        payload = json.loads(content)
    except (UnicodeDecodeError, json.JSONDecodeError) as error:
        raise ValueError("MOF expenditure response is not valid JSON.") from error
    rows = payload.get("values") if isinstance(payload, dict) else None
    if not isinstance(rows, list) or not rows:
        raise ValueError("MOF expenditure response contains no observations.")

    facts: dict[int, dict[str, Any]] = {}
    for row in rows:
        if not isinstance(row, dict):
            raise ValueError("MOF expenditure response contains an invalid observation.")
        if str(row.get("Category", "")).strip() != MOF_ANNUAL_CAPEX_CATEGORY:
            continue
        year, value = row.get("Year"), row.get("Value")
        kind = str(row.get("Type", "")).strip()
        if kind not in MOF_ANNUAL_CAPEX_TYPES:
            raise ValueError(f"MOF capital expenditure has an unexpected type for {year}: {kind!r}.")
        if str(row.get("Classification Level", "")).strip() != MOF_ANNUAL_CAPEX_LEVEL:
            raise ValueError("MOF capital expenditure has an unexpected classification level.")
        if str(row.get("Unit", "")).strip() != MOF_ANNUAL_CAPEX_UNIT:
            raise ValueError("MOF capital expenditure is not stated in SAR billions.")
        if isinstance(year, bool) or not isinstance(year, int) or not 1900 <= year <= 2200:
            raise ValueError(f"MOF capital expenditure has an invalid year: {year!r}.")
        if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value) or value <= 0:
            raise ValueError(f"MOF capital expenditure has an invalid value for {year}.")
        if year in facts:
            raise ValueError(f"MOF capital expenditure repeats {year}.")
        label, status = MOF_ANNUAL_CAPEX_TYPES[kind]
        fact = make_annual_fact(
            "KPI_36",
            year,
            round(float(value) * 1000, 6),
            "SAR million",
            label,
            source_url,
            MOF_ANNUAL_CAPEX_NOTE,
        )
        fact["ObservationStatus"] = status
        facts[year] = fact
    if not facts:
        raise ValueError("MOF expenditure response contains no capital expenditure observations.")
    return [facts[year] for year in sorted(facts)]


def mof_quarterly_capex_report_urls(fetch, report_pages: dict[int, str] | None = None) -> list[tuple[int, str]]:
    selected_pages = report_pages or MOF_CAPEX_REPORT_PAGES
    selected_reports: list[tuple[int, str]] = []
    for report_year, page_url in sorted(selected_pages.items()):
        page = fetch(page_url).decode("utf-8", errors="replace")
        workbook_links = re.findall(r"""href=["']([^"']+\.xlsx[^"']*)["']""", page, flags=re.IGNORECASE)
        candidates: list[tuple[int, str]] = []
        for href in workbook_links:
            decoded_href = unescape(href)
            workbook_path = unquote(decoded_href.replace("+", " "))
            match = re.search(r"Q([1-4])\D{0,16}(20\d{2})", workbook_path, flags=re.IGNORECASE)
            if match is None:
                match = re.search(r"(20\d{2})\D{0,16}Q([1-4])", workbook_path, flags=re.IGNORECASE)
                if match is None:
                    continue
                linked_year, linked_quarter = int(match.group(1)), int(match.group(2))
            else:
                linked_quarter, linked_year = int(match.group(1)), int(match.group(2))
            if linked_year != report_year:
                continue
            clean_href = decoded_href.split("?", maxsplit=1)[0]
            report_url = urljoin(page_url, clean_href) + "?download=true"
            candidates.append((linked_quarter, report_url))
        if not candidates:
            raise ValueError(f"MOF budget-performance page for {report_year} has no quarterly Excel report.")
        selected_quarter, selected_url = max(candidates, key=lambda item: item[0])
        selected_reports.append((report_year, selected_url))
    return selected_reports


def extract_mof_quarterly_capex(content: bytes, source_url: str) -> list[dict[str, Any]]:
    try:
        workbook = load_workbook(BytesIO(content), read_only=True, data_only=True)
    except (BadZipFile, InvalidFileException, OSError, ValueError) as error:
        raise ValueError("MOF budget-performance report is not a valid Excel workbook.") from error

    try:
        candidates: list[tuple[int, list[dict[str, Any]]]] = []
        for sheet in workbook.worksheets:
            if sheet.title.strip().casefold() != "expenditures":
                continue
            sheet_rows = list(sheet.iter_rows(values_only=True))
            for row_index, row in enumerate(sheet_rows):
                normalized = [
                    " ".join(str(value).replace("\xa0", " ").casefold().split())
                    if value is not None else ""
                    for value in row
                ]
                capex_columns = [
                    index for index, value in enumerate(normalized)
                    if value == "non-financial assets (capex)"
                    or value == "الأصول غير المالية (رأسمالي)"
                ]
                if not capex_columns:
                    continue

                for header_index in range(row_index - 1, max(-1, row_index - 16), -1):
                    header = sheet_rows[header_index]
                    quarter_columns = {
                        int(match.group(1)): index
                        for index, value in enumerate(header)
                        if isinstance(value, str)
                        and (match := re.fullmatch(r"\s*Q([1-4])\s*", value, flags=re.IGNORECASE))
                    }
                    if not quarter_columns:
                        continue

                    year_row = sheet_rows[header_index + 1] if header_index + 1 < len(sheet_rows) else ()
                    facts: list[dict[str, Any]] = []
                    for quarter, column_index in quarter_columns.items():
                        raw_year = year_row[column_index] if column_index < len(year_row) else None
                        if isinstance(raw_year, bool):
                            continue
                        if isinstance(raw_year, (int, float)) and math.isfinite(float(raw_year)) and float(raw_year).is_integer():
                            year = int(raw_year)
                        elif isinstance(raw_year, str) and (year_match := re.search(r"(?:19|20)\d{2}", raw_year)):
                            year = int(year_match.group())
                        else:
                            continue

                        raw_value = row[column_index] if column_index < len(row) else None
                        if (
                            isinstance(raw_value, bool)
                            or not isinstance(raw_value, (int, float))
                            or not math.isfinite(float(raw_value))
                            or raw_value < 0
                        ):
                            raise ValueError(
                                f"MOF capital expenditures has an invalid value for {year} Q{quarter}."
                            )
                        facts.append(make_quarter_fact(
                            "KPI_16_1",
                            year,
                            quarter,
                            float(raw_value),
                            "SAR million",
                            "MOF Quarterly Budget Performance Report - Non-financial Assets (CAPEX)",
                            source_url,
                            MOF_CAPEX_NOTE,
                        ))
                    if facts:
                        candidates.append((max(fact["Year"] for fact in facts), facts))
                    break

        if not candidates:
            raise ValueError("MOF report is missing quarterly capital-expenditure data.")
        _, latest_year_facts = max(candidates, key=lambda candidate: (candidate[0], len(candidate[1])))
        return sorted(latest_year_facts, key=lambda fact: fact["PeriodStart"])
    finally:
        workbook.close()


def sama_pos_report_urls(fetch, full_history: bool = False) -> list[str]:
    page_url = SAMA_POS_PAGE
    visited: set[str] = set()
    urls: list[str] = []
    while page_url:
        if page_url in visited:
            raise ValueError("SAMA POS report list returned a repeated pagination link.")
        visited.add(page_url)
        html = fetch(page_url).decode("utf-8", "replace")
        html = html.replace(r"\u002f", "/")
        paths = re.findall(r'"FileRef"\s*:\s*"([^"]+\.pdf)"', html, flags=re.IGNORECASE)
        paths = [path for path in paths if "/statistics/indices/pos_en/" in path.lower()]
        page_urls = list(dict.fromkeys(
            urljoin(SAMA_POS_PAGE, quote(path, safe="/%")) for path in paths
        ))
        if not page_urls:
            if not urls:
                title = re.search(r"<title[^>]*>(.*?)</title>", html, flags=re.IGNORECASE | re.DOTALL)
                page_title = re.sub(r"\s+", " ", title.group(1)).strip() if title else "unavailable"
                raise ValueError(
                    f"SAMA POS page did not contain weekly report PDF links "
                    f"(title={page_title!r}, response length={len(html)})."
                )
            raise ValueError("A SAMA POS report-list page contained no weekly report PDF links.")
        urls.extend(url for url in page_urls if url not in urls)
        if not full_history:
            break
        next_page = re.search(r'"NextHref"\s*:\s*"([^"]+)"', html, flags=re.IGNORECASE)
        if not next_page:
            break
        next_href = json.loads(f'"{next_page.group(1)}"')
        page_url = urljoin(SAMA_POS_PAGE, next_href)
    return urls if full_history else urls[:10]


def extract_sama_pos_pdf(content: bytes, source_url: str) -> list[dict[str, Any]]:
    try:
        reader = PdfReader(BytesIO(content))
        if not reader.pages:
            raise ValueError("SAMA POS report PDF has no pages.")
        text = reader.pages[0].extract_text() or ""
    except (PdfReadError, OSError, EOFError) as error:
        raise ValueError(f"Unable to read SAMA POS report PDF: {error}") from error

    return extract_sama_pos_text(text, source_url)


def extract_sama_pos_text(text: str, source_url: str) -> list[dict[str, Any]]:
    text = text.replace("\xa0", " ")
    text = re.sub(r"[\u2010-\u2015\u2212]", "-", text)
    date_token = r"\d{1,2}(?:\s+[A-Za-z]{3})?(?:,\s*\d{2}|\s+\d{4})?"
    period_pattern = (
        rf"({date_token})\s*-\s*({date_token})"
    )
    report_date_match = re.search(
        r"(\d{1,2})(?:st|nd|rd|th)?[\s_-]*([A-Za-z]{3,9})[,\s_-]*(20\d{2})",
        unquote(source_url),
        flags=re.IGNORECASE,
    )
    years_to_date = re.findall(r"\bYear to Date\s+(\d{4})\b", text, flags=re.IGNORECASE)
    reference_year = int(years_to_date[-1]) if years_to_date else None
    report_date = None
    if report_date_match:
        month_format = "%b" if len(report_date_match.group(2)) == 3 else "%B"
        report_date = datetime.strptime(
            f"{report_date_match.group(1)} {report_date_match.group(2)} "
            f"{report_date_match.group(3)}",
            f"%d {month_format} %Y",
        ).date()
    else:
        report_note = re.search(
            r"\bNote:\s*Until\s+([A-Za-z]{3,9})\s+(\d{1,2})(?:st|nd|rd|th)?"
            r"(?:,\s*(20\d{2}))?",
            text,
            flags=re.IGNORECASE,
        )
        note_year = int(report_note.group(3)) if report_note and report_note.group(3) else reference_year
        if report_note and note_year:
            month_format = "%b" if len(report_note.group(1)) == 3 else "%B"
            report_date = datetime.strptime(
                f"{report_note.group(2)} {report_note.group(1)} {note_year}",
                f"%d {month_format} %Y",
            ).date()
    reference_year = report_date.year if report_date else int(years_to_date[-1]) if years_to_date else None

    def period_range(period: tuple[str, str]) -> tuple[date, date]:
        def components(value: str) -> tuple[int, int | None, int | None]:
            match = re.fullmatch(
                r"(\d{1,2})(?:\s+([A-Za-z]{3}))?(?:(?:,\s*(\d{2}))|(?:\s+(\d{4})))?",
                value,
            )
            if not match:
                raise ValueError("SAMA POS report contains an invalid weekly date.")
            day = int(match.group(1))
            month = datetime.strptime(match.group(2), "%b").month if match.group(2) else None
            year_text = match.group(3) or match.group(4)
            year = (
                datetime.strptime(year_text, "%y").year
                if year_text and len(year_text) == 2
                else int(year_text) if year_text else None
            )
            return day, month, year

        start_day, start_month, start_year = components(period[0])
        end_day, end_month, end_year = components(period[1])
        if start_month is None and end_month is None:
            if not report_date:
                raise ValueError("SAMA POS report dates omit months and provide no report date.")
            if end_day < start_day:
                end_month = report_date.month
                start_month = (end_month - 2) % 12 + 1
            else:
                start_month = end_month = report_date.month
        elif start_month is None:
            start_month = end_month - int(start_day > end_day)
            if start_month == 0:
                start_month = 12
        elif end_month is None:
            end_month = start_month + int(end_day < start_day)
            if end_month == 13:
                end_month = 1
        if end_year is None:
            if report_date:
                end_year = report_date.year - int(
                    (end_month, end_day) > (report_date.month, report_date.day)
                )
            elif reference_year:
                end_year = reference_year
            else:
                raise ValueError("SAMA POS report dates omit a year and provide no year reference.")
        if start_year is None:
            start_year = end_year - int((start_month, start_day) > (end_month, end_day))
        return date(start_year, start_month, start_day), date(end_year, end_month, end_day)

    period_sequences = []
    period_matches = []
    for line in text.splitlines():
        line_periods = [
            tuple(re.sub(r"\s+", " ", value).strip() for value in period)
            for period in re.findall(period_pattern, line)
            if any(re.search(r"[A-Za-z]{3}", value) for value in period)
        ]
        period_matches.extend(line_periods)
        if len(line_periods) >= 2:
            period_sequences.append(line_periods)
    descending_sequence = next(
        (
            sequence for sequence in reversed(period_sequences)
            if all(
                period_range(sequence[index])[0] > period_range(sequence[index + 1])[0]
                for index in range(len(sequence) - 1)
            )
        ),
        None,
    )
    if descending_sequence:
        periods = sorted(
            set(period_matches),
            key=lambda period: period_range(period)[0],
            reverse=True,
        )[:4]
    elif period_sequences and len(period_sequences[-1]) >= 4:
        periods = period_sequences[-1][-4:]
    else:
        periods = list(dict.fromkeys(period_matches))
    total = re.search(
        r"(?m)^\s*Total[ \t]*(?:\r?\n[ \t]*)?([^\r\n]+)",
        text,
    )
    if len(periods) != 4 or not total:
        raise ValueError("SAMA POS report is missing its four weekly periods or total activity row.")

    total_row = re.sub(r"(?<=\d),\s+(?=\d)", ",", total.group(1))
    values = re.findall(r"(?<![\w.])-?\d[\d,]*(?:\.\d+)?", total_row)
    if len(values) < 8:
        raise ValueError("SAMA POS total row does not contain four count/value pairs.")
    try:
        date_ranges = [period_range(period) for period in periods]
        pairs = [(float(values[index].replace(",", "")), float(values[index + 1].replace(",", "")))
                 for index in range(0, 8, 2)]
    except ValueError as error:
        raise ValueError("SAMA POS report contains an invalid date or total value.") from error

    rows = []
    for (period_start, period_end), (count, value) in zip(date_ranges, pairs):
        if period_end < period_start or count < 0 or value < 0:
            raise ValueError("SAMA POS report contains an invalid weekly period or total.")
        for measure, amount, unit in (
            ("transaction count", count, "thousand transactions"),
            ("transaction value", value, "SAR thousand"),
        ):
            fact = make_fact(
                "KPI_18",
                period_start.year,
                period_start.month,
                amount,
                unit,
                f"SAMA POS total {measure}",
                source_url,
                "Weekly total across all activities from the SAMA weekly POS transactions report; "
                "the source reports both measures in thousands.",
            )
            fact["PeriodStart"] = period_start.isoformat()
            fact["PeriodEnd"] = period_end.isoformat()
            fact["MonthName"] = f"{period_start.strftime('%b %d')}-{period_end.strftime('%b %d')}"
            rows.append(fact)
    return rows


ARABIC_MONTHS = {
    "يناير": 1,
    "فبراير": 2,
    "مارس": 3,
    "ابريل": 4,
    "أبريل": 4,
    "مايو": 5,
    "يونيو": 6,
    "يونيه": 6,
    "يوليو": 7,
    "اغسطس": 8,
    "أغسطس": 8,
    "سبتمبر": 9,
    "اكتوبر": 10,
    "أكتوبر": 10,
    "نوفمبر": 11,
    "ديسمبر": 12,
}


def _html_table_cells(table_html: str) -> list[list[str]]:
    rows = re.findall(r"<tr\b[^>]*>(.*?)</tr>", table_html, flags=re.IGNORECASE | re.DOTALL)
    parsed = []
    for row in rows:
        cells = re.findall(
            r"<(?:th|td)\b[^>]*>(.*?)</(?:th|td)>",
            row,
            flags=re.IGNORECASE | re.DOTALL,
        )
        parsed.append(
            [
                re.sub(r"\s+", " ", unescape(re.sub(r"<[^>]+>", " ", cell))).strip()
                for cell in cells
            ]
        )
    return parsed


def extract_yamama_cement(content: bytes, source_url: str) -> list[dict[str, Any]]:
    page = content.decode("utf-8", "replace")
    table_match = re.search(
        r'<table\b[^>]*id=["\']monthlySalesOfCementTable["\'][^>]*>.*?</table>',
        page,
        flags=re.IGNORECASE | re.DOTALL,
    )
    if not table_match:
        raise ValueError("Yamama Cement page is missing its monthly company sales table.")

    table = _html_table_cells(table_match.group())
    if len(table) < 11 or len(table[0]) < 2:
        raise ValueError("Yamama Cement monthly sales table is incomplete.")

    periods: list[tuple[int, int]] = []
    for label in table[0][1:]:
        match = re.fullmatch(r"(\d{4})-(.+)", label)
        month = ARABIC_MONTHS.get(match.group(2).strip()) if match else None
        if not match or not month:
            raise ValueError(f"Yamama Cement table contains an unknown month label: {label!r}.")
        periods.append((int(match.group(1)), month))
    if len(periods) != len(set(periods)):
        raise ValueError("Yamama Cement monthly sales table repeats a month.")

    totals = [0.0] * len(periods)
    companies = 0
    for row in table[1:]:
        if len(row) != len(periods) + 1 or not row[0]:
            raise ValueError("Yamama Cement monthly sales table has a malformed company row.")
        values = row[1:]
        if not any(value.strip() for value in values):
            continue
        companies += 1
        for index, value in enumerate(values):
            if not value.strip() or value.strip() == "-":
                continue
            try:
                amount = float(value.replace(",", ""))
            except ValueError as error:
                raise ValueError(
                    f"Yamama Cement table contains an invalid sales value for {periods[index]}."
                ) from error
            if amount < 0:
                raise ValueError(f"Yamama Cement table contains negative sales for {periods[index]}.")
            totals[index] += amount
    if companies < 10:
        raise ValueError(f"Yamama Cement table contained only {companies} company rows.")

    rows = []
    for (year, month), value in zip(periods, totals):
        if value == 0:
            continue
        rows.append(
            make_fact(
                "KPI_03",
                year,
                month,
                value,
                "thousand tonnes",
                f"Yamama Cement monthly sales total ({companies} Saudi cement companies)",
                source_url,
                "Sum of monthly sales across the Saudi cement companies listed in Yamama Cement's report. "
                f"Argaam's September 2026 report independently confirms 4,439 thousand tonnes "
                f"({ARGAAM_CEMENT_REFERENCE_URL}).",
            )
        )
    if not rows:
        raise ValueError("Yamama Cement monthly sales table contains no reported totals.")
    return sorted(rows, key=lambda row: row["PeriodStart"])


def yamama_cement_report_url() -> str:
    latest = datetime.now(RIYADH_TZ)
    query = urlencode(
        {
            "IsRequested": "true",
            "FirstYear": 2000,
            "FirstMonth": 1,
            "SecondYear": latest.year,
            "SecondMonth": latest.month,
            "ReportType": 4,
        }
    )
    return f"{YAMAMA_CEMENT_URL}?{query}"


def monthly_rows(sheet, year_index: int, month_index: int):
    for row in sheet.iter_rows(values_only=True):
        if len(row) <= max(year_index, month_index):
            continue
        month = MONTHS.get(str(row[month_index] or "").strip().lower())
        if not month:
            continue
        try:
            year = int(str(row[year_index]).replace("*", "").strip())
        except (TypeError, ValueError):
            continue
        yield year, month, row


def extract_trade(content: bytes, source_url: str) -> dict[str, list[dict[str, Any]]]:
    workbook = load_workbook(BytesIO(content), read_only=True, data_only=True)
    result: dict[str, list[dict[str, Any]]] = {
        key: [] for key in ("KPI_05", "KPI_07", "KPI_08", "KPI_11", "KPI_12")
    }
    for year, month, row in monthly_rows(workbook["1.1"], 0, 2):
        if row[6] is not None:
            result["KPI_05"].append(make_fact(
                "KPI_05", year, month, row[6], "SAR million",
                "GASTAT ITR 1.1 - monthly goods imports", source_url,
                "Extracted from the source workbook's monthly imports value column.",
            ))
        if row[3] is not None:
            result["KPI_12"].append(make_fact(
                "KPI_12", year, month, row[3], "SAR million",
                "GASTAT ITR 1.1 - monthly goods exports", source_url,
                "Extracted from the source workbook's monthly exports value column.",
            ))

    for year, month, row in monthly_rows(workbook["1.2"], 0, 2):
        observation_status = "Preliminary" if "*" in str(row[0]) else "Reported"
        if row[7] is not None:
            result["KPI_11"].append(make_fact(
                "KPI_11", year, month, row[7], "SAR million",
                "GASTAT ITR 1.2 - monthly oil exports", source_url,
                "Oil exports value, not export volume.",
                observation_status,
            ))
        for value, source_table, source_note in (
            (
                row[3],
                "GASTAT ITR 1.2 - national non-oil exports",
                "National non-oil exports, excluding re-exports.",
            ),
            (
                row[11],
                "GASTAT ITR 1.2 - re-exports",
                "Re-exports, reported separately from national non-oil exports.",
            ),
        ):
            if value is None:
                continue
            fact = make_fact(
                "KPI_08", year, month, value, "SAR million",
                source_table, source_url, source_note, observation_status,
            )
            result["KPI_08"].append(fact)
            result.setdefault("KPI_08_Components", []).append(dict(fact))

    sheet = workbook["7.2"]
    header_years = next(sheet.iter_rows(min_row=5, max_row=5, values_only=True))
    header_months = next(sheet.iter_rows(min_row=6, max_row=6, values_only=True))
    section_headers = next(sheet.iter_rows(min_row=4, max_row=4, values_only=True))
    import_start = next(
        (
            index
            for index, value in enumerate(section_headers)
            if value and ("import" in str(value).lower() or "واردات" in str(value))
        ),
        None,
    )
    if import_start is None:
        workbook.close()
        raise ValueError("Could not locate the imports section in GASTAT ITR table 7.2")
    mapped_columns = []
    current_year = None
    for index in range(import_start, len(header_months)):
        year_value = header_years[index] if index < len(header_years) else None
        if year_value is not None:
            try:
                current_year = int(str(year_value).replace("*", "").strip())
            except ValueError:
                current_year = None
        raw_label = str(header_months[index] or "")
        label = raw_label.splitlines()[-1].strip().lower() if raw_label.strip() else ""
        month = next(
            (value for name, value in MONTHS.items() if label in {name, name[:3]}),
            None,
        )
        if current_year and month:
            mapped_columns.append((index, current_year, month))
    for row in sheet.iter_rows(min_row=7, values_only=True):
        code = str(row[0]).strip() if row and row[0] is not None else ""
        if code not in BEC_CODES:
            continue
        for index, year, month in mapped_columns:
            if index < len(row) and row[index] is not None:
                result["KPI_07"].append(
                    make_fact(
                        "KPI_07", year, month, row[index], "SAR million",
                        "GASTAT ITR 7.2 - BEC Rev.5 capital imports",
                        source_url,
                        f"Gross Fixed Capital Formation goods, BEC code {code}.",
                    )
                    | {
                        "BEC_Code": code,
                        "BEC_Description_English": (
                            str(row[56]).strip()
                            if len(row) > 56 and row[56]
                            else f"BEC Rev.5 code {code}"
                        ),
                    }
                )
    workbook.close()

    monthly_totals: dict[tuple[int, int], float] = {}
    for row in result["KPI_07"]:
        key = (row["Year"], row["Month"])
        monthly_totals[key] = monthly_totals.get(key, 0.0) + row["Value"]
    result["KPI_07_BEC"] = result["KPI_07"]
    result["KPI_07"] = [
        make_fact(
            "KPI_07", year, month, total, "SAR million",
            "GASTAT ITR 7.2 - BEC Rev.5 capital-goods aggregate",
            source_url,
            "Calculated from eight BEC Rev.5 Gross Fixed Capital Formation goods categories.",
        )
        for (year, month), total in sorted(monthly_totals.items())
    ]
    return result


def extract_building_permits(content: bytes, source_url: str) -> list[dict[str, Any]]:
    workbook = load_workbook(BytesIO(content), read_only=True, data_only=True)
    result = []
    for row in workbook["7"].iter_rows(min_row=10, values_only=True):
        if len(row) < 13:
            continue
        try:
            year = int(row[0])
        except (TypeError, ValueError):
            continue
        for month, value in enumerate(row[1:13], start=1):
            if value is not None:
                raw_value = str(value).strip()
                observation_status = "Preliminary" if "*" in raw_value else "Reported"
                numeric_value = float(raw_value.replace(",", "").replace("*", ""))
                result.append(make_fact(
                    "KPI_13", year, month, numeric_value, "permits",
                    "GASTAT STS table 7 - issued building permits", source_url,
                    "Extracted from the official monthly time-series table.",
                    observation_status,
                ))
    workbook.close()
    return result


def extract_business_confidence(content: bytes, source_url: str) -> list[dict[str, Any]]:
    try:
        workbook = load_workbook(BytesIO(content), read_only=True, data_only=True)
    except Exception as error:
        raise ValueError(f"Unable to read GASTAT Business Confidence Index workbook: {error}") from error

    try:
        facts: list[dict[str, Any]] = []
        seen: set[tuple[str, str, str]] = set()
        has_overall_index = False
        has_overall_change = False
        for sheet_name, table_name, measure, unit, multiplier in (
            ("2", "Table 2", "Index Value", "index points", 1.0),
            ("3", "Table 3", "Monthly Rate of Change", "percent", 100.0),
        ):
            if sheet_name not in workbook.sheetnames:
                raise ValueError(f"GASTAT Business Confidence Index workbook has no {table_name} time series.")
            rows = list(workbook[sheet_name].iter_rows(values_only=True))
            if len(rows) < 9:
                raise ValueError(f"GASTAT Business Confidence Index {table_name} is missing its period or series rows.")
            periods = {
                index: value.date() if isinstance(value, datetime) else value
                for index, value in enumerate(rows[7])
                if index >= 2 and isinstance(value, (date, datetime))
            }
            if not periods:
                raise ValueError(f"GASTAT Business Confidence Index {table_name} contains no monthly periods.")

            for row in rows[8:]:
                series = row[1] if len(row) > 1 else None
                if not isinstance(series, str) or not re.search(
                    r"Business\s+Confidence\s+Index", series, re.IGNORECASE
                ):
                    continue
                series = series.strip()
                for index, period in periods.items():
                    if index >= len(row):
                        continue
                    raw_value = row[index]
                    if raw_value is None or (
                        isinstance(raw_value, str) and raw_value.strip() in {"", "-", "–", "—"}
                    ):
                        continue
                    if isinstance(raw_value, bool):
                        raise ValueError(f"Invalid BCI {measure} for {series} in {period:%Y-%m}.")
                    try:
                        value = float(str(raw_value).replace(",", "").replace("*", "").strip()) * multiplier
                    except (TypeError, ValueError) as error:
                        raise ValueError(f"Invalid BCI {measure} for {series} in {period:%Y-%m}.") from error
                    key = (period.isoformat(), series, measure)
                    if key in seen:
                        raise ValueError(
                            f"GASTAT Business Confidence Index repeats {series} {measure} for {period:%Y-%m}."
                        )
                    seen.add(key)
                    facts.append(make_fact(
                        "KPI_21",
                        period.year,
                        period.month,
                        value,
                        unit,
                        f"GASTAT BCI {table_name} - {series} - {measure}",
                        source_url,
                        f"{GASTAT_BCI_NOTE} Series: {series}; measure: {measure}."
                        + (" Source ratio converted to percent." if multiplier != 1 else ""),
                        "Preliminary" if isinstance(raw_value, str) and "*" in raw_value else "Reported",
                    ))
                    if re.search(r"\bOverall\b", series, re.IGNORECASE):
                        if measure == "Index Value":
                            has_overall_index = True
                        else:
                            has_overall_change = True
        if not facts or not has_overall_index or not has_overall_change:
            raise ValueError(
                "GASTAT Business Confidence Index workbook is missing the overall index or rate-of-change series."
            )
        return sorted(facts, key=lambda fact: (fact["PeriodStart"], fact["SourceTable"]))
    finally:
        workbook.close()


class MartService:
    def __init__(self, workbook_path: Path, refresh_minutes: int) -> None:
        self.workbook_path = workbook_path
        self.refresh_minutes = refresh_minutes
        self._lock = threading.RLock()
        self._refreshing = False
        self._data: dict[str, Any] = {"catalog": [], "sources": {}, "facts": [], "components": []}
        self._last_refresh: str | None = None
        self._last_error: str | None = None
        self._next_refresh: str | None = None
        self._refresh_states: dict[str, dict[str, Any]] = {}
        self._kpi18_history_complete = False
        self.refresh()

    def refresh(
        self,
        live: bool = False,
        kpi18_history_complete: bool | None = None,
    ) -> dict[str, Any]:
        with self._lock:
            if self._refreshing:
                return {"ok": False, "message": "A refresh is already running."}
            if kpi18_history_complete is not None:
                self._kpi18_history_complete = kpi18_history_complete
            self._refreshing = True
        started = time.monotonic()
        try:
            data = workbook_data(self.workbook_path)
            timestamp = datetime.now(RIYADH_TZ).isoformat(timespec="seconds")
            with self._lock:
                self._data = data
                self._last_refresh = timestamp
                self._last_error = None
                counts: dict[str, int] = {}
                for fact in data["facts"]:
                    counts[fact["KPI_ID"]] = counts.get(fact["KPI_ID"], 0) + 1
                self._refresh_states = {}
                for item in data["catalog"]:
                    kpi_id = item["KPI_ID"]
                    excluded = kpi_id == "KPI_10"
                    paused = kpi_id in PAUSED_KPI_IDS
                    has_data = counts.get(kpi_id, 0) > 0
                    self._refresh_states[kpi_id] = {
                        "status": "paused" if paused else "green" if has_data and not excluded else "red",
                        "label": (
                            "Paused by request"
                            if paused
                            else
                            "Excluded by request"
                            if excluded
                            else "Snapshot loaded; awaiting live extraction"
                            if has_data
                            else "No observations loaded"
                        ),
                        "note": (
                            PAUSED_KPI_NOTES[kpi_id]
                            if paused
                            else "Live provider extraction has not run yet."
                        ),
                        "checkedAt": timestamp,
                    }
                self._next_refresh = (
                    datetime.now(RIYADH_TZ) + timedelta(minutes=self.refresh_minutes)
                ).isoformat(timespec="seconds")
            if live:
                self._extract_live_sources(
                    timestamp,
                    full_kpi18_history=not self._kpi18_history_complete,
                )
            return {
                "ok": True,
                "lastRefresh": timestamp,
                "kpiCount": len(data["catalog"]),
                "factCount": len(self._data["facts"]),
                "durationSeconds": round(time.monotonic() - started, 3),
                "message": (
                    "DataSaudi, configured GASTAT reports, and source data were fetched."
                    if live
                    else "Workbook loaded; no new provider values were fetched."
                ),
            }
        except (OSError, ValueError, KeyError) as error:
            with self._lock:
                self._last_error = str(error)
                self._next_refresh = None
            raise
        finally:
            with self._lock:
                self._refreshing = False

    def _extract_live_sources(self, timestamp: str, full_kpi18_history: bool = False) -> None:
        with self._lock:
            sources = dict(self._data["sources"])
            existing_facts = list(self._data["facts"])
        downloaded: dict[str, bytes] = {}
        errors: dict[str, str] = {}
        extracted: dict[str, list[dict[str, Any]]] = {}
        notes: dict[str, str] = {}

        def fetch(url: str) -> bytes:
            if not url:
                raise ValueError("No direct source workbook URL is configured.")
            if url not in downloaded:
                downloaded[url] = download_bytes(url)
            return downloaded[url]

        try:
            extracted["KPI_17"] = extract_datasaudi_pmi(fetch(DATASAUDI_PMI_URL))
            notes["KPI_17"] = (
                "Extracted from DataSaudi's public PMI monthly data endpoint; the series is attributed "
                "to Riyad Bank and links the S&P Global PMI release archive."
            )
        except (OSError, ValueError, KeyError, IndexError) as error:
            errors["KPI_17"] = str(error)

        try:
            lending_content = fetch(DATASAUDI_PRIVATE_LENDING_URL)
        except (OSError, ValueError, KeyError, IndexError) as error:
            errors["KPI_04"] = str(error)
            errors["KPI_27"] = str(error)
        else:
            try:
                extracted["KPI_04"] = extract_datasaudi_private_lending(lending_content)
                notes["KPI_04"] = (
                    "Extracted DataSaudi's monthly Grand Total for banks' claims on the private sector, "
                    "sourced to SAMA; unit is SAR million."
                )
            except (OSError, ValueError, KeyError, IndexError) as error:
                errors["KPI_04"] = str(error)
            try:
                extracted["KPI_27"] = extract_datasaudi_bank_lending(lending_content)
                notes["KPI_27"] = DATASAUDI_KPI27_NOTE
            except (OSError, ValueError, KeyError, IndexError) as error:
                errors["KPI_27"] = str(error)

        try:
            extracted["KPI_09"] = extract_datasaudi_saibor(fetch(DATASAUDI_SAIBOR_URL))
            notes["KPI_09"] = (
                "Extracted DataSaudi's monthly Saudi Interbank Offered Rate (source: SAMA, "
                f"{SAMA_MONTHLY_STATS_PAGE}); unit is percent."
            )
        except (OSError, ValueError, KeyError, IndexError) as error:
            errors["KPI_09"] = str(error)

        try:
            extracted["KPI_16"] = extract_datasaudi_capex(fetch(DATASAUDI_CAPEX_URL))
            notes["KPI_16"] = DATASAUDI_CAPEX_NOTE
        except (OSError, ValueError, KeyError, IndexError) as error:
            errors["KPI_16"] = str(error)

        try:
            extracted["KPI_36"] = extract_mof_annual_capex_budget(fetch(MOF_ANNUAL_CAPEX_URL))
            notes["KPI_36"] = MOF_ANNUAL_CAPEX_NOTE
        except (OSError, ValueError, KeyError, IndexError) as error:
            errors["KPI_36"] = str(error)

        try:
            mof_capex_facts: dict[tuple[int, int], dict[str, Any]] = {}
            for report_year, report_url in mof_quarterly_capex_report_urls(fetch):
                report_facts = extract_mof_quarterly_capex(fetch(report_url), report_url)
                for fact in report_facts:
                    if fact["Year"] != report_year:
                        raise ValueError(
                            f"MOF quarterly report page for {report_year} returned data for {fact['Year']}."
                        )
                    period = (fact["Year"], int(fact["MonthName"][1:]))
                    if period in mof_capex_facts:
                        raise ValueError(
                            f"MOF budget-performance reports repeat capital expenditures for "
                            f"{period[0]} Q{period[1]}."
                        )
                    mof_capex_facts[period] = fact
            if not mof_capex_facts:
                raise ValueError("MOF budget-performance reports contain no quarterly capital-expenditure data.")
            extracted["KPI_16_1"] = sorted(
                mof_capex_facts.values(),
                key=lambda fact: fact["PeriodStart"],
            )
            notes["KPI_16_1"] = MOF_CAPEX_NOTE
        except (OSError, ValueError, KeyError, IndexError) as error:
            errors["KPI_16_1"] = str(error)

        if "KPI_15" not in PAUSED_KPI_IDS:
            try:
                previous = json.loads(
                    download_bytes(
                        PUBLISHED_KPI_URL.format(kpi_id="KPI_15") + f"?t={int(time.time())}"
                    )
                )
                if not isinstance(previous, dict) or not isinstance(previous.get("data"), list):
                    raise ValueError("Published KPI 15 history has an invalid data format.")
                published_history = previous["data"]
                if not any(
                    isinstance(fact, dict) and fact.get("KPI_ID") == "KPI_15"
                    for fact in published_history
                ):
                    raise ValueError("Published KPI 15 history contains no daily observations.")
                known_history = merge_tasi_history(existing_facts, published_history)
                api_note = None
                try:
                    recent_tasi, api_note = extract_saudi_exchange_tasi_api(
                        download_saudi_exchange_tasi_api(),
                        datetime.now(timezone(timedelta(hours=3))),
                        known_history,
                    )
                except (OSError, ValueError, KeyError, IndexError) as api_error:
                    try:
                        recent_tasi = extract_saudi_exchange_tasi(download_saudi_exchange_tasi_page())
                    except (OSError, ValueError, KeyError, IndexError) as page_error:
                        raise OSError(
                            f"Saudi Exchange API failed ({api_error}); Historical Reports fallback failed ({page_error})."
                        ) from page_error
                extracted["KPI_15"] = merge_tasi_history(
                    existing_facts,
                    published_history,
                    recent_tasi,
                )
                if recent_tasi:
                    latest_tasi = recent_tasi[-1]
                    notes["KPI_15"] = (
                        f"Updated {len(recent_tasi)} recent daily closes from the Saudi Exchange; "
                        f"latest final close is {latest_tasi['Value']} index points on {latest_tasi['PeriodEnd']}. "
                        "Existing daily history was retained."
                    )
                else:
                    notes["KPI_15"] = api_note or "Saudi Exchange API was checked; existing daily history was retained."
            except (OSError, ValueError, KeyError, IndexError) as error:
                errors["KPI_15"] = str(error)

        try:
            report_urls = sama_pos_report_urls(fetch, full_history=full_kpi18_history)
            pos_facts: dict[tuple[str, str], dict[str, Any]] = {}
            report_errors: list[tuple[str, str]] = []

            def extract_report(report_url: str) -> tuple[str, list[dict[str, Any]]]:
                for attempt in range(2):
                    try:
                        return report_url, extract_sama_pos_pdf(fetch(report_url), report_url)
                    except OSError:
                        if attempt == 1:
                            raise
                        time.sleep(1)
                raise RuntimeError(f"Unable to extract SAMA POS report: {report_url}")

            with ThreadPoolExecutor(max_workers=4) as executor:
                report_futures = {
                    executor.submit(extract_report, report_url): report_url
                    for report_url in report_urls
                }
                for future in as_completed(report_futures):
                    report_url = report_futures[future]
                    try:
                        _, report_facts = future.result()
                    except (OSError, ValueError, KeyError, IndexError) as error:
                        report_errors.append((report_url, str(error)))
                        continue
                    for fact in report_facts:
                        pos_facts.setdefault((fact["PeriodStart"], fact["SourceTable"]), fact)
            if report_errors:
                failures = "; ".join(
                    f"{url.rsplit('/', 1)[-1]}: {error}"
                    for url, error in report_errors[:5]
                )
                raise ValueError(
                    f"Could not extract {len(report_errors)} of {len(report_urls)} SAMA POS reports. "
                    f"Examples: {failures}"
                )
            extracted["KPI_18"] = sorted(
                pos_facts.values(),
                key=lambda fact: (fact["PeriodStart"], fact["SourceTable"]),
            )
            notes["KPI_18"] = (
                "Loaded all available historical weekly POS reports from SAMA's paginated archive; "
                "weekly transaction counts and values are retained as separate observations. "
                "Subsequent refreshes update recent reports and preserve the accumulated history. "
                "Source page: https://www.sama.gov.sa/en-US/Statistics/Indices/Pages/POS.aspx"
                if full_kpi18_history else
                "Updated the latest SAMA weekly POS reports while preserving the full previously loaded history; "
                "weekly transaction counts and values are separate observations. "
                "Source page: https://www.sama.gov.sa/en-US/Statistics/Indices/Pages/POS.aspx"
            )
        except (OSError, ValueError, KeyError, IndexError) as error:
            errors["KPI_18"] = str(error)

        cement_url = yamama_cement_report_url()
        try:
            extracted["KPI_03"] = extract_yamama_cement(fetch(cement_url), cement_url)
            notes["KPI_03"] = (
                "Extracted monthly total cement sales from Yamama Cement's company-level report; "
                "the latest available month is cross-checked against Argaam's Saudi-wide report."
            )
        except (OSError, ValueError, KeyError, IndexError) as error:
            errors["KPI_03"] = str(error)

        try:
            extracted["KPI_05"] = extract_imports_cpc(fetch_gastat_imports(), GASTAT_IMPORTS_REPORT_URL)
            notes["KPI_05"] = "Extracted from the GASTAT database report Imports Value by CPC2.1."
        except (OSError, ValueError, KeyError, IndexError) as error:
            errors["KPI_05"] = str(error)

        try:
            extracted["KPI_07"] = extract_gfcf_imports(fetch_gastat_end_use_imports(), GASTAT_END_USE_REPORT_URL)
            notes["KPI_07"] = "Extracted from the GASTAT database report Imports Value by End Use (Gross Fixed Capital Formation)."
        except (OSError, ValueError, KeyError, IndexError) as error:
            errors["KPI_07"] = str(error)

        extracted_components: list[dict[str, Any]] = []
        try:
            itr_source_url = latest_itr_workbook_url(download_bytes(GASTAT_KPI08_SOURCE_PAGE))
            trade = extract_trade(fetch(itr_source_url), itr_source_url)
            extracted["KPI_08"] = trade["KPI_08"]
            extracted["KPI_11"] = trade["KPI_11"]
            extracted_components = list(trade.get("KPI_08_Components", []))
            notes["KPI_08"] = KPI08_ITR_NOTE
            notes["KPI_11"] = KPI11_ITR_NOTE
        except (OSError, ValueError, KeyError, IndexError) as error:
            errors["KPI_08"] = str(error)
            errors["KPI_11"] = str(error)

        try:
            national_accounts = fetch_gastat_gfcf()
        except (OSError, ValueError, KeyError, IndexError) as error:
            errors["KPI_02"] = errors["KPI_39"] = str(error)
        else:
            try:
                extracted["KPI_02"] = extract_gastat_gfcf(national_accounts, GASTAT_GFCF_REPORT_URL)
                notes["KPI_02"] = GASTAT_KPI02_NOTE
            except (OSError, ValueError, KeyError, IndexError) as error:
                errors["KPI_02"] = str(error)
            try:
                extracted["KPI_39"] = extract_gastat_savings_rate(national_accounts, GASTAT_GFCF_REPORT_URL)
                notes["KPI_39"] = GASTAT_KPI39_NOTE
            except (OSError, ValueError, KeyError, IndexError) as error:
                errors["KPI_39"] = str(error)

        try:
            extracted["KPI_12"] = extract_total_exports(fetch_gastat_total_exports(), GASTAT_TOTAL_EXPORTS_REPORT_URL)
            notes["KPI_12"] = "Extracted from the GASTAT database report Exports Value by End Use."
        except (OSError, ValueError, KeyError, IndexError) as error:
            errors["KPI_12"] = str(error)

        try:
            permits_page = download_bytes(GASTAT_KPI13_SOURCE_PAGE)
            permits_url = latest_sts_workbook_url(permits_page)
            extracted["KPI_13"] = extract_building_permits(fetch(permits_url), permits_url)
            notes["KPI_13"] = (
                "Extracted from the newest monthly GASTAT STS workbook linked on the statistics page."
            )
        except (OSError, ValueError, KeyError, IndexError) as error:
            errors["KPI_13"] = str(error)

        try:
            bci_page = download_bytes(GASTAT_BCI_SOURCE_PAGE)
            bci_url = latest_bci_workbook_url(bci_page)
            extracted["KPI_21"] = extract_business_confidence(fetch(bci_url), bci_url)
            notes["KPI_21"] = GASTAT_BCI_NOTE
        except (OSError, ValueError, KeyError, IndexError) as error:
            errors["KPI_21"] = str(error)

        gdp_url = ""
        try:
            gdp_url = latest_gdp_workbook_url(download_bytes(GASTAT_KPI02_1_SOURCE_PAGE))
            extracted["KPI_02_1"] = extract_gastat_gdp_gfcf(fetch(gdp_url), gdp_url)
            notes["KPI_02_1"] = GASTAT_KPI02_1_NOTE
        except (OSError, ValueError, KeyError, IndexError) as error:
            errors["KPI_02_1"] = str(error)

        try:
            fdi_url = latest_fdi_workbook_url(download_bytes(GASTAT_KPI01_SOURCE_PAGE))
            extracted["KPI_01"] = extract_gastat_fdi(fetch(fdi_url), fdi_url)
            notes["KPI_01"] = GASTAT_KPI01_NOTE
        except (OSError, ValueError, KeyError, IndexError) as error:
            errors["KPI_01"] = str(error)

        sbs_url = ""
        try:
            sbs_url = latest_sbs_workbook_url(download_bytes(GASTAT_KPI25_SOURCE_PAGE))
            extracted["KPI_25"] = extract_gastat_operating_surplus_report(fetch(sbs_url), sbs_url)
            notes["KPI_25"] = GASTAT_KPI25_NOTE
        except (OSError, ValueError, KeyError, IndexError) as error:
            errors["KPI_25"] = str(error)

        try:
            bulletin_url = latest_sama_bulletin_url(download_bytes(SAMA_KPI06_SOURCE_PAGE))
            bulletin_content = fetch(bulletin_url)
        except (OSError, ValueError, KeyError, IndexError) as error:
            errors["KPI_06"] = str(error)
            errors["KPI_26"] = str(error)
        else:
            try:
                extracted["KPI_06"] = extract_sama_private_imports(bulletin_content, bulletin_url)
                notes["KPI_06"] = KPI06_NOTE
            except (OSError, ValueError, KeyError, IndexError) as error:
                errors["KPI_06"] = str(error)
            try:
                extracted["KPI_26"] = extract_sama_sme_credit_facilities(bulletin_content, bulletin_url)
                notes["KPI_26"] = SAMA_KPI26_NOTE
            except (OSError, ValueError, KeyError, IndexError) as error:
                errors["KPI_26"] = str(error)

        mc_url = ""
        try:
            mc_url, mc_year, mc_quarter = latest_mc_bulletin(download_bytes(MC_NEWSLETTER_PAGE))
            extracted["KPI_35"] = extract_mc_commercial_registrations(fetch(mc_url), mc_url, mc_year, mc_quarter)
            notes["KPI_35"] = MC_KPI35_NOTE
        except (OSError, ValueError, KeyError, IndexError) as error:
            errors["KPI_35"] = str(error)

        replace_ids = {
            "KPI_01", "KPI_02", "KPI_02_1", "KPI_17", "KPI_18", "KPI_03", "KPI_04", "KPI_05", "KPI_06", "KPI_07", "KPI_08",
            "KPI_09", "KPI_11", "KPI_12", "KPI_13", "KPI_15", "KPI_16", "KPI_16_1", "KPI_21",
            "KPI_25", "KPI_26", "KPI_27", "KPI_35", "KPI_36", "KPI_39",
        }
        successful = {
            kpi_id: rows for kpi_id, rows in extracted.items()
            if kpi_id in replace_ids and rows and kpi_id not in errors
        }
        if "KPI_18" in successful:
            pos_facts_by_period = {
                (fact.get("PeriodStart"), fact.get("SourceTable")): fact
                for fact in existing_facts
                if fact.get("KPI_ID") == "KPI_18"
            }
            pos_facts_by_period.update({
                (fact.get("PeriodStart"), fact.get("SourceTable")): fact
                for fact in successful["KPI_18"]
            })
            successful["KPI_18"] = sorted(
                pos_facts_by_period.values(),
                key=lambda fact: (fact["PeriodStart"], fact["SourceTable"]),
            )
        if "KPI_35" in successful:
            # Each bulletin reports one quarter, so the newest quarter is merged into the retained history.
            registrations = {
                (fact["Year"], fact["MonthName"]): fact
                for fact in existing_facts
                if fact.get("KPI_ID") == "KPI_35"
            }
            registrations.update({
                (fact["Year"], fact["MonthName"]): fact for fact in successful["KPI_35"]
            })
            successful["KPI_35"] = sorted(registrations.values(), key=lambda fact: fact["PeriodStart"])
        replacement_facts = [row for rows in successful.values() for row in rows]
        with self._lock:
            self._data["facts"] = [
                row for row in existing_facts if row["KPI_ID"] not in successful
            ] + replacement_facts
            if "KPI_08" in successful and extracted_components:
                self._data["kpi08_components"] = extracted_components
            for kpi_id in ("KPI_08", "KPI_11"):
                if kpi_id in successful:
                    self._data["sources"].setdefault(kpi_id, {"KPI_ID": kpi_id})["ExtractedDataURL"] = itr_source_url
            if "KPI_16" in successful:
                self._data["sources"].setdefault("KPI_16", {"KPI_ID": "KPI_16"})["ExtractedDataURL"] = DATASAUDI_CAPEX_URL
            if "KPI_16_1" in successful:
                self._data["sources"].setdefault("KPI_16_1", {"KPI_ID": "KPI_16_1"})[
                    "ExtractedDataURL"
                ] = MOF_BUDGET_PERFORMANCE_PAGE
            if "KPI_13" in successful:
                self._data["sources"].setdefault("KPI_13", {"KPI_ID": "KPI_13"})["ExtractedDataURL"] = permits_url
            if "KPI_21" in successful:
                self._data["sources"].setdefault("KPI_21", {"KPI_ID": "KPI_21"})["ExtractedDataURL"] = bci_url
            if "KPI_25" in successful:
                self._data["sources"].setdefault("KPI_25", {"KPI_ID": "KPI_25"})["ExtractedDataURL"] = sbs_url
            if "KPI_06" in successful:
                self._data["sources"].setdefault("KPI_06", {"KPI_ID": "KPI_06"})["ExtractedDataURL"] = bulletin_url
            if "KPI_26" in successful:
                self._data["sources"].setdefault("KPI_26", {"KPI_ID": "KPI_26"})["ExtractedDataURL"] = bulletin_url
            if "KPI_01" in successful:
                self._data["sources"].setdefault("KPI_01", {"KPI_ID": "KPI_01"})["ExtractedDataURL"] = fdi_url
            if "KPI_02_1" in successful:
                self._data["sources"].setdefault("KPI_02_1", {"KPI_ID": "KPI_02_1"})["ExtractedDataURL"] = gdp_url
            if "KPI_35" in successful:
                self._data["sources"].setdefault("KPI_35", {"KPI_ID": "KPI_35"})["ExtractedDataURL"] = mc_url
            if "KPI_36" in successful:
                self._data["sources"].setdefault("KPI_36", {"KPI_ID": "KPI_36"})["ExtractedDataURL"] = MOF_ANNUAL_CAPEX_URL
            for kpi_id in (
                *DATABASE_REPORT_URLS,
                "KPI_01",
                "KPI_02_1",
                "KPI_06",
                "KPI_08",
                "KPI_11",
                "KPI_15",
                "KPI_16",
                "KPI_16_1",
                "KPI_21",
                "KPI_25",
                "KPI_26",
                "KPI_39",
                "KPI_35",
                "KPI_36",
            ):
                if kpi_id in successful:
                    periods = sorted(
                        str(row["PeriodStart"])[:10]
                        if kpi_id == "KPI_15"
                        else f"{row['Year']}"
                        if row.get("Month") is None and row.get("MonthName") == "Annual"
                        else f"{row['Year']}-{row['MonthName']}"
                        if row.get("Month") is None and re.fullmatch(r"Q[1-4]", str(row.get("MonthName")))
                        else row["PeriodStart"][:7]
                        for row in successful[kpi_id]
                    )
                    self._data["sources"].setdefault(kpi_id, {"KPI_ID": kpi_id}).update({
                        "ObservedFrom": periods[0],
                        "ObservedTo": periods[-1],
                        "ObservationCount": len(periods),
                    })
            for item in self._data["catalog"]:
                kpi_id = item["KPI_ID"]
                if kpi_id in {"KPI_08", "KPI_11"} and kpi_id in successful:
                    item["API_or_DataRoute"] = f"GASTAT monthly ITR workbook: {itr_source_url}"
                if kpi_id == "KPI_16" and kpi_id in successful:
                    item["API_or_DataRoute"] = f"DataSaudi Public Finances API: {DATASAUDI_CAPEX_URL}"
                if kpi_id == "KPI_36" and kpi_id in successful:
                    item["API_or_DataRoute"] = f"Ministry of Finance budget dashboard data (JSON): {MOF_ANNUAL_CAPEX_URL}"
                if kpi_id == "KPI_16_1" and kpi_id in successful:
                    item["API_or_DataRoute"] = (
                        f"MOF quarterly budget-performance reports: {MOF_BUDGET_PERFORMANCE_PAGE}"
                    )
                if kpi_id == "KPI_21" and kpi_id in successful:
                    item["API_or_DataRoute"] = f"GASTAT BCI workbook: {bci_url}"
                if kpi_id == "KPI_25" and kpi_id in successful:
                    item["API_or_DataRoute"] = (
                        "GASTAT Structural Business Statistics workbook (sheet 'Operating Surplus by Economic "
                        f"Activity and Size' and the time-series sheet): {sbs_url}"
                    )
                if kpi_id == "KPI_01" and kpi_id in successful:
                    item["API_or_DataRoute"] = f"GASTAT quarterly Foreign Direct Investment workbook: {fdi_url}"
                if kpi_id == "KPI_02_1" and kpi_id in successful:
                    item["API_or_DataRoute"] = (
                        f"GASTAT quarterly Gross Domestic Product workbook (sheet {GASTAT_KPI02_1_SHEET}): {gdp_url}"
                    )
                if kpi_id == "KPI_26" and kpi_id in successful:
                    item["API_or_DataRoute"] = f"SAMA monthly statistical bulletin workbook (sheet {SAMA_KPI26_SHEET}): {bulletin_url}"
                if kpi_id == "KPI_39" and kpi_id in successful:
                    item["API_or_DataRoute"] = f"GASTAT database report (Build Reports API): {GASTAT_GFCF_REPORT_URL}"
                if kpi_id == "KPI_35" and kpi_id in successful:
                    item["API_or_DataRoute"] = f"Ministry of Commerce quarterly business-sector bulletin (PDF): {mc_url}"
                if kpi_id == "KPI_13" and kpi_id in successful:
                    item["API_or_DataRoute"] = f"GASTAT STS workbook: {permits_url}"
                if kpi_id == "KPI_10":
                    self._refresh_states[kpi_id] = {
                        "status": "red",
                        "label": "Excluded by request",
                        "note": "MISA extraction remains excluded per user instruction.",
                        "checkedAt": timestamp,
                    }
                elif kpi_id in PAUSED_KPI_IDS:
                    self._refresh_states[kpi_id] = {
                        "status": "paused",
                        "label": "Paused by request",
                        "note": PAUSED_KPI_NOTES[kpi_id],
                        "checkedAt": timestamp,
                    }
                elif kpi_id in errors:
                    self._refresh_states[kpi_id] = {
                        "status": "red",
                        "label": "Live extraction failed",
                        "note": errors[kpi_id],
                        "checkedAt": timestamp,
                    }
                elif kpi_id in successful:
                    if kpi_id == "KPI_18" and full_kpi18_history:
                        self._kpi18_history_complete = True
                    self._refresh_states[kpi_id] = {
                        "status": "green",
                        "label": "Live extraction succeeded",
                        "note": notes.get(kpi_id, "Extracted from the configured official source workbook."),
                        "checkedAt": timestamp,
                        "historicalHistoryComplete": (
                            self._kpi18_history_complete if kpi_id == "KPI_18" else None
                        ),
                    }
                elif kpi_id == "KPI_15" and any(
                    fact.get("KPI_ID") == "KPI_15" for fact in self._data["facts"]
                ):
                    self._refresh_states[kpi_id] = {
                        "status": "green",
                        "label": "Historical baseline loaded",
                        "note": TASI_BASELINE_NOTE,
                        "checkedAt": timestamp,
                    }
                elif kpi_id in replace_ids:
                    self._refresh_states[kpi_id] = {
                        "status": "red",
                        "label": "No live observations extracted",
                        "note": "The configured source workbook did not yield observations.",
                        "checkedAt": timestamp,
                    }
                else:
                    self._refresh_states[kpi_id] = {
                        "status": "red",
                        "label": "No live connector configured",
                        "note": "No verified automated provider connector is available for this KPI.",
                        "checkedAt": timestamp,
                    }

    def snapshot(self) -> dict[str, Any]:
        with self._lock:
            catalog = list(self._data["catalog"])
            sources = dict(self._data["sources"])
            facts = list(self._data["facts"])
            last_refresh = self._last_refresh
            last_error = self._last_error
            next_refresh = self._next_refresh
            refreshing = self._refreshing
            refresh_states = dict(self._refresh_states)

        counts: dict[str, int] = {}
        latest: dict[str, str] = {}
        latest_facts: dict[str, list[dict[str, Any]]] = {}
        for fact in facts:
            kpi_id = fact["KPI_ID"]
            counts[kpi_id] = counts.get(kpi_id, 0) + 1
            period = fact.get("PeriodEnd") or fact.get("PeriodStart") or ""
            if period and period > latest.get(kpi_id, ""):
                latest[kpi_id] = period
                latest_facts[kpi_id] = [fact]
            elif period and period == latest.get(kpi_id):
                latest_facts.setdefault(kpi_id, []).append(fact)

        kpis = []
        for item in catalog:
            kpi_id = item.get("KPI_ID")
            count = counts.get(kpi_id, 0)
            declared_status = str(item.get("ExtractionStatus") or "")
            arabic_name = item.get("KPI_Name_Arabic")
            if not arabic_name or "?" in str(arabic_name):
                arabic_name = item.get("KPI_Name_Original")
            frequency = item.get("Frequency_or_TimeFrame")
            if frequency and "?" in str(frequency) and "/" in str(frequency):
                frequency = str(frequency).rsplit("/", 1)[-1].strip()
            is_excluded = kpi_id == "KPI_10" or "Excluded" in declared_status
            state = refresh_states.get(kpi_id, {})
            status = state.get("status", "green" if count and not is_excluded else "red")
            source = sources.get(kpi_id, {})
            kpis.append(
                {
                    "id": kpi_id,
                    "name": KPI_NAMES_EN.get(kpi_id, item.get("KPI_Name_Original")),
                    "nameArabic": arabic_name,
                    "source": item.get("Source"),
                    "sourceUrl": item.get("SourceURL"),
                    "frequency": frequency,
                    "extractionStatus": declared_status,
                    "observationCount": count,
                    "latestObservation": latest.get(kpi_id),                     "latestValues": [                         {                             "value": fact.get("Value"),                             "unit": fact.get("Unit"),                             "sourceTable": fact.get("SourceTable"),                         }                         for fact in latest_facts.get(kpi_id, [])                     ],
                    "refreshStatus": status,
                    "refreshLabel": state.get("label") or (
                        "Excluded by request" if is_excluded else
                        "Workbook data loaded" if count else "No observations loaded"
                    ),
                    "refreshNote": state.get("note") or item.get("ExtractionNote") or source.get("ExtractionNote"),
                    "lastChecked": state.get("checkedAt"),
                    "historicalHistoryComplete": (
                        self._kpi18_history_complete if kpi_id == "KPI_18" else None
                    ),
                    "observedFrom": source.get("ObservedFrom"),
                    "observedTo": source.get("ObservedTo"),
                    "sourceAccessStatus": source.get("ExtractionStatus"),
                    "liveExtractionConfigured": kpi_id in {
                        "KPI_01", "KPI_02", "KPI_02_1", "KPI_17", "KPI_18", "KPI_03", "KPI_04", "KPI_05", "KPI_06", "KPI_07", "KPI_08",
                        "KPI_09", "KPI_11", "KPI_12", "KPI_13", "KPI_16", "KPI_16_1", "KPI_21",
                        "KPI_25", "KPI_26", "KPI_27", "KPI_35", "KPI_36", "KPI_39"
                    },
                }
            )

        return {
            "kpis": kpis,
            "lastRefresh": last_refresh,
            "nextRefresh": next_refresh,
            "refreshIntervalMinutes": self.refresh_minutes,
            "refreshing": refreshing,
            "lastError": last_error,
            "liveExtractionConfigured": True,
            "notice": (
                "Scheduled refresh extracts DataSaudi's PMI series for KPI 17 and private-sector bank claims "
                "for KPI 04, SAMA weekly POS reports for KPI 18, and Yamama Cement monthly sales for KPI 03; "
                "it downloads official Excel reports "
                "from GASTAT for KPIs 05, 07, and 12 (fixed database-report routes), reads the newest monthly "
                "ITR workbook for KPIs 08 and 11, the newest monthly STS workbook for KPI 13, and the newest "
                "Business Confidence Index workbook for KPI 21 from their "
                "GASTAT statistics pages, and uses DataSaudi's Ministry of Finance "
                "quarterly capital-expenditure series for KPI 16 and the separate quarterly MOF "
                "budget-performance reports for KPI 16.1. "
                "KPI 15 live refresh is paused by request; its daily TASI history remains available. "
                "KPI 25 reads the annual operating-surplus total (2019 onward) from the newest yearly GASTAT "
                "Structural Business Statistics workbook. "
                "KPI 36 reads annual capital expenditure (actual, estimated and budget) from the Ministry of Finance budget dashboard data. "
                "KPI 27 reads DataSaudi's monthly bank-lending series (loans, bills discounted, private securities and total). "
                "KPI 2 reads quarterly Gross Fixed Capital Formation from the GASTAT national-accounts database report. "
                "KPI 2.1 reads the same item from sheet 1.7 of the newest GASTAT quarterly GDP workbook. "
                "KPI 1 reads quarterly foreign direct investment inflows, outflows and net flows from the newest "
                "GASTAT quarterly FDI workbook. "
                "KPI 26 reads quarterly SME credit-facility measures from Table 14 of the newest SAMA "
                "Monthly Statistical Bulletin workbook. "
                "KPI 39 calculates the quarterly gross domestic savings rate from GDP and final consumption in the same "
                "GASTAT national-accounts report. "
                "KPI 35 reads the total number of existing commercial registrations from the newest Ministry of "
                "Commerce quarterly business-sector bulletin (PDF). "
                "KPI 14 live refresh is also paused by request; its existing observations remain available. "
                "Other KPIs need verified provider-specific connectors."
            ),
            "factCount": len(facts),
        }

    def _with_kpi_names(self, facts: list[dict[str, Any]]) -> list[dict[str, Any]]:
        with self._lock:
            names = {
                item["KPI_ID"]: KPI_NAMES_EN.get(item["KPI_ID"], item.get("KPI_Name_Original"))
                for item in self._data["catalog"]
            }
        return [
            {
                **fact,
                "KPI_Name": KPI_NAMES_EN.get(fact["KPI_ID"], names.get(fact["KPI_ID"])),
            }
            for fact in facts
        ]

    def facts_for(self, kpi_id: str | None = None) -> list[dict[str, Any]]:
        with self._lock:
            facts = list(self._data["facts"])
        if kpi_id:
            facts = [row for row in facts if row["KPI_ID"] == kpi_id]
        return self._with_kpi_names(facts)

    def retain_last_known_facts(self, previously_published_facts: list[dict[str, Any]]) -> None:
        with self._lock:
            catalog_kpi_ids = {item["KPI_ID"] for item in self._data["catalog"]}
            fallback_kpi_ids = {
                kpi_id
                for kpi_id in catalog_kpi_ids
                if kpi_id == "KPI_18"
                or (
                    self._refresh_states.get(kpi_id, {}).get("status") in {"red", "paused"}
                    and self._refresh_states.get(kpi_id, {}).get("label") != "Excluded by request"
                )
            }
            previous_by_kpi: dict[str, list[dict[str, Any]]] = {}
            for fact in previously_published_facts:
                kpi_id = fact.get("KPI_ID")
                if kpi_id in fallback_kpi_ids:
                    previous_by_kpi.setdefault(kpi_id, []).append(fact)

            def latest_period(facts: list[dict[str, Any]]) -> str:
                return max((fact.get("PeriodEnd") or fact.get("PeriodStart") or ""
                            for fact in facts), default="")

            for kpi_id, previous in previous_by_kpi.items():
                current = [fact for fact in self._data["facts"] if fact["KPI_ID"] == kpi_id]
                if kpi_id == "KPI_18":
                    merged = {
                        (fact.get("PeriodStart"), fact.get("SourceTable")): fact
                        for fact in previous
                    }
                    merged.update({
                        (fact.get("PeriodStart"), fact.get("SourceTable")): fact
                        for fact in current
                    })
                    self._data["facts"] = [
                        fact for fact in self._data["facts"] if fact["KPI_ID"] != kpi_id
                    ] + sorted(
                        merged.values(),
                        key=lambda fact: (fact["PeriodStart"], fact["SourceTable"]),
                    )
                elif not current or latest_period(previous) >= latest_period(current):
                    self._data["facts"] = [
                        fact for fact in self._data["facts"] if fact["KPI_ID"] != kpi_id
                    ] + previous

    def workbook_path_for_export(self) -> Path:
        return self.workbook_path

    def export_bytes(self) -> bytes:
        facts = self.facts_for()
        with self._lock:
            components = list(self._data.get("components", []))
            export_components = list(self._data.get("kpi08_components", []))
        components = self._with_kpi_names(components)
        export_components = self._with_kpi_names(export_components)
        workbook = Workbook()
        workbook.remove(workbook.active)
        used_names: set[str] = set()

        def add_table(sheet_name: str, rows: list[dict[str, Any]], headers: list[str]) -> None:
            # Drop columns with no values; keep the core columns when there is no data.
            populated = [h for h in headers if any(r.get(h) is not None for r in rows)]
            columns = populated or headers[:13]
            sheet = workbook.create_sheet(sheet_name)
            sheet.append(columns)
            for row in rows:
                sheet.append([row.get(h) for h in columns])
            if not rows:
                sheet.append([None] * len(columns))
            table_name = "tbl_" + sheet_name
            assert table_name not in used_names
            used_names.add(table_name)
            table = Table(displayName=table_name, ref=f"A1:{get_column_letter(len(columns))}{max(sheet.max_row, 2)}")
            table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
            sheet.add_table(table)
            sheet.freeze_panes = "A2"
            for index, column in enumerate(columns, start=1):
                width = max([len(str(column))] + [len(str(r.get(column))) for r in rows[:200] if r.get(column) is not None])
                sheet.column_dimensions[get_column_letter(index)].width = min(max(width + 2, 10), 60)

        for kpi_id in KPI_NAMES_EN:
            number = kpi_id[4:]
            add_table(
                f"KPI_{number}_{KPI_SHEET_SLUGS[kpi_id]}",
                [r for r in facts if r["KPI_ID"] == kpi_id],
                list(FACT_EXPORT_HEADERS),
            )
        if components:
            add_table("KPI_07_BEC_Detail", components, list(components[0]))
        if export_components:
            add_table("KPI_08_Components", export_components, list(export_components[0]))
        buffer = BytesIO()
        workbook.save(buffer)
        return buffer.getvalue()


HTML = r"""<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>GFCF and FDI Sources - Pulse</title>
<style>
:root{font-family:Inter,Segoe UI,Arial,sans-serif;color:#162238;background:#f3f6fb}
*{box-sizing:border-box}body{margin:0}.top{background:#102844;color:#fff;padding:24px max(22px,calc((100vw - 1200px)/2))}
.top h1{margin:0;font-size:25px}.top p{margin:8px 0 0;color:#cbd6e2}.wrap{max-width:1200px;margin:24px auto;padding:0 20px}
.notice{background:#fff7df;border:1px solid #f0d58b;color:#624b08;border-radius:10px;padding:14px 16px;line-height:1.45}
.toolbar{display:flex;flex-wrap:wrap;gap:10px;margin:18px 0;align-items:center}.btn{border:0;border-radius:8px;padding:10px 14px;font-weight:650;cursor:pointer;background:#1670d2;color:#fff;text-decoration:none}
.btn.secondary{background:#e8eef5;color:#18324f}.btn:disabled{opacity:.55;cursor:wait}.stats{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:14px;margin:18px 0}
.stat,.panel{background:white;border:1px solid #e1e8f0;border-radius:12px;padding:16px}.stat small{color:#66758a}.stat strong{display:block;font-size:23px;margin-top:6px}
.tablebox{overflow:auto;background:#fff;border:1px solid #e1e8f0;border-radius:12px}table{width:100%;border-collapse:collapse;min-width:900px}
th,td{text-align:left;padding:12px 13px;border-bottom:1px solid #edf1f5;vertical-align:top}th{font-size:12px;text-transform:uppercase;color:#65758a;background:#f8fafc;position:sticky;top:0}
td{font-size:13px}.status{display:inline-flex;align-items:center;gap:7px;font-weight:700;white-space:nowrap}
.dot{height:10px;width:10px;border-radius:50%;display:inline-block}.green .dot{background:#168344}.red .dot{background:#d53b3b}.muted{color:#758398}
a{color:#1268ba}.foot{font-size:12px;color:#6a788b;margin:14px 2px}#message{margin-left:auto;color:#40536b}
@media(max-width:700px){.stats{grid-template-columns:1fr}.top h1{font-size:21px}}
</style>
</head>
<body>
<header class="top"><h1>GFCF and FDI Sources - Pulse</h1>
<p>All KPIs · refresh monitoring · downloadable Excel · JSON API</p></header>
<main class="wrap">
<div id="notice" class="notice">Loading data and refresh status…</div>
<div class="toolbar">
<button id="refresh" class="btn" onclick="refreshNow()">Run live refresh</button>
<a class="btn secondary" href="/export.xlsx">Download Excel</a>
<a class="btn secondary" href="/api/kpis">KPI JSON</a>
<a class="btn secondary" href="/api/facts">Facts JSON</a>
<span id="message"></span>
</div>
<section class="stats">
<div class="stat"><small>KPIs tracked</small><strong id="kpiCount">—</strong></div>
<div class="stat"><small>KPIs with observations</small><strong id="readyCount">—</strong></div>
<div class="stat"><small>Fact observations</small><strong id="factCount">—</strong></div>
</section>
<div class="tablebox"><table><thead><tr>
<th>Refresh status</th><th>KPI</th><th>Source</th><th>Frequency</th><th>Records</th><th>Latest data</th><th>Extraction note</th>
</tr></thead><tbody id="rows"></tbody></table></div>
<p class="foot">Green means the configured source extraction succeeded, or snapshot data is loaded before the first live attempt. Red means extraction failed, is unavailable, or the KPI was excluded. A successful download does not guarantee a newer reporting period; check the latest observation date.</p>
</main>
<script>
function esc(v){return String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]))}
async function load(){
 const r=await fetch('/api/status'); const d=await r.json();
 document.getElementById('notice').textContent=d.notice+(d.lastRefresh?' Last refresh: '+d.lastRefresh+'.':'');
 document.getElementById('kpiCount').textContent=d.kpis.length;
 document.getElementById('readyCount').textContent=d.kpis.filter(k=>k.observationCount>0).length;
 document.getElementById('factCount').textContent=d.factCount;
 document.getElementById('rows').innerHTML=d.kpis.map(k=>`<tr>
 <td><span class="status ${esc(k.refreshStatus)}"><i class="dot"></i>${esc(k.refreshLabel)}</span></td>
 <td><strong>${esc(k.id)}</strong><br>${esc(k.name)}<br><span class="muted">${esc(k.nameArabic)}</span></td>
 <td>${k.sourceUrl?`<a href="${esc(k.sourceUrl)}" target="_blank" rel="noreferrer">${esc(k.source||'Source')}</a>`:esc(k.source||'Not specified')}</td>
 <td>${esc(k.frequency)}</td><td>${Number(k.observationCount).toLocaleString()}</td><td>${esc(k.latestObservation||'—')}</td>
 <td>${esc(k.refreshNote||k.extractionStatus||'No extraction details')}</td></tr>`).join('');
}
async function refreshNow(){
 const b=document.getElementById('refresh'),m=document.getElementById('message');b.disabled=true;m.textContent='Fetching configured source reports…';
 try{const r=await fetch('/api/refresh',{method:'POST'});const d=await r.json();if(!r.ok)throw new Error(d.error||'Refresh failed');m.textContent=d.message;await load();}
 catch(e){m.textContent=e.message}finally{b.disabled=false;setTimeout(()=>m.textContent='',6000)}
}
load();setInterval(load,30000);
</script>
</body></html>"""


class DashboardHandler(BaseHTTPRequestHandler):
    service: MartService

    def log_message(self, format: str, *args: Any) -> None:
        print(f"{self.address_string()} - {format % args}")

    def send_json(self, payload: Any, status: HTTPStatus = HTTPStatus.OK) -> None:
        body = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path == "/":
            body = HTML.encode("utf-8")
            self.send_response(HTTPStatus.OK)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
        elif parsed.path in {"/api/status", "/api/kpis"}:
            self.send_json(self.service.snapshot())
        elif parsed.path == "/api/facts":
            query = parse_qs(parsed.query)
            kpi_id = query.get("kpi_id", [None])[0]
            self.send_json({"count": len(self.service.facts_for(kpi_id)), "data": self.service.facts_for(kpi_id)})
        elif parsed.path.startswith("/api/kpis/"):
            kpi_id = parsed.path.rsplit("/", 1)[-1]
            result = next((k for k in self.service.snapshot()["kpis"] if k["id"] == kpi_id), None)
            if result is None:
                self.send_json({"error": "Unknown KPI id"}, HTTPStatus.NOT_FOUND)
            else:
                facts = self.service.facts_for(kpi_id)
                self.send_json({"kpi": result, "count": len(facts), "data": facts})
        elif parsed.path == "/export.xlsx":
            self.send_excel()
        else:
            self.send_json({"error": "Not found"}, HTTPStatus.NOT_FOUND)

    def do_POST(self) -> None:
        if urlparse(self.path).path != "/api/refresh":
            self.send_json({"error": "Not found"}, HTTPStatus.NOT_FOUND)
            return
        try:
            self.send_json(self.service.refresh(live=True))
        except (OSError, ValueError, KeyError) as error:
            self.send_json({"error": str(error)}, HTTPStatus.INTERNAL_SERVER_ERROR)

    def send_excel(self) -> None:
        try:
            content = self.service.export_bytes()
        except (OSError, ValueError, KeyError) as error:
            self.send_json({"error": f"Excel export unavailable: {error}"}, HTTPStatus.INTERNAL_SERVER_ERROR)
            return
        self.send_response(HTTPStatus.OK)
        self.send_header(
            "Content-Type",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        self.send_header("Content-Disposition", 'attachment; filename="Saudi_KPI_Extract.xlsx"')
        self.send_header("Content-Length", str(len(content)))
        self.end_headers()
        self.wfile.write(content)


def scheduler(service: MartService, stop: threading.Event) -> None:
    while not stop.wait(service.refresh_minutes * 60):
        try:
            result = service.refresh(live=True)
            print(f"Scheduled workbook refresh: {result}")
        except (OSError, ValueError, KeyError) as error:
            print(f"Scheduled workbook refresh failed: {error}")


def main() -> None:
    service = MartService(WORKBOOK_PATH, REFRESH_MINUTES)
    try:
        print(f"Initial live extraction: {service.refresh(live=True)}")
    except (OSError, ValueError, KeyError) as error:
        print(f"Initial live extraction failed: {error}")
    DashboardHandler.service = service
    stop = threading.Event()
    threading.Thread(target=scheduler, args=(service, stop), daemon=True).start()
    server = ThreadingHTTPServer((HOST, PORT), DashboardHandler)
    print(f"Dashboard: http://{HOST}:{PORT}")
    print(f"Workbook: {WORKBOOK_PATH}")
    print(f"Scheduled live refresh: every {REFRESH_MINUTES} minutes")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("Shutting down dashboard.")
    finally:
        stop.set()
        server.server_close()


if __name__ == "__main__":
    main()
