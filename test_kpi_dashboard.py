import json
from datetime import datetime, timedelta, timezone
import tempfile
import threading
import unittest
from http.server import ThreadingHTTPServer
from io import BytesIO
from pathlib import Path
from unittest.mock import patch
from urllib.error import HTTPError
from urllib.request import Request, urlopen

from openpyxl import Workbook, load_workbook

from publish_static import (
    add_change_status,
    add_last_extracted,
    archive_daily_snapshot,
    archive_refresh_run,
    build_refresh_log,
    last_successful_archive_facts,
    load_pre_refresh_snapshot,
    migrate_legacy_static_ids,
)
from kpi_dashboard import (
    DashboardHandler,
    MartService,
    DATASAUDI_CAPEX_PAGE,
    DATASAUDI_CAPEX_URL,
    GASTAT_BCI_SOURCE_PAGE,
    GASTAT_KPI25_SOURCE_PAGE,
    MOF_BUDGET_PERFORMANCE_PAGE,
    MOF_CAPEX_REPORT_PAGES,
    PUBLISHED_KPI_URL,
    INVESTING_CDS_URL,
    SAUDI_EXCHANGE_TASI_URL,
    SAUDI_EXCHANGE_TASI_API_URL,
    WORKBOOK_PATH,
    GASTAT_KPI08_SOURCE_PAGE,
    GASTAT_KPI13_SOURCE_PAGE,
    ITR_WORKBOOK_URL,
    apply_configured_source_metadata,
    extract_business_confidence,
    extract_gastat_operating_surplus_report,
    latest_sbs_workbook_url,
    extract_datasaudi_capex,
    extract_mof_quarterly_capex,
    mof_quarterly_capex_report_urls,
    extract_datasaudi_pmi,
    extract_gfcf_imports,
    extract_imports_cpc,
    latest_itr_workbook_url,
    latest_bci_workbook_url,
    latest_sts_workbook_url,
    extract_trade,
    extract_total_exports,
    extract_datasaudi_private_lending,
    extract_datasaudi_saibor,
    extract_investing_cds,
    merge_cds_history,
    extract_saudi_exchange_tasi,
    extract_saudi_exchange_tasi_api,
    merge_tasi_history,
    extract_datasaudi_tasi,
    workbook_data,
    extract_sama_pos_text,
    extract_yamama_cement,
    sama_pos_report_urls,
    extract_sama_private_imports,
    extract_sama_sme_credit_facilities,
    extract_gastat_fdi,
    extract_datasaudi_bank_lending,
    extract_mc_commercial_registrations,
    latest_mc_bulletin,
    mc_registration_total,
    MC_NEWSLETTER_PAGE,
    DATASAUDI_PRIVATE_LENDING_URL,
    extract_gastat_gfcf,
    extract_mof_annual_capex_budget,
    MOF_ANNUAL_CAPEX_URL,
    extract_gastat_gdp_gfcf,
    latest_gdp_workbook_url,
    GASTAT_KPI02_1_SOURCE_PAGE,
    extract_gastat_savings_rate,
    GASTAT_KPI39_SOURCE_PAGE,
    GASTAT_GFCF_INDEX,
    GASTAT_GFCF_REPORT_URL,
    latest_fdi_workbook_url,
    GASTAT_KPI01_SOURCE_PAGE,
    latest_sama_bulletin_url,
    KPI06_SHEETS,
    KPI_NAMES_EN,
    SAMA_KPI06_SOURCE_PAGE,
    SAMA_MONTHLY_STATS_PAGE,
)


class TasiApiSnapshotTests(unittest.TestCase):
    def setUp(self) -> None:
        self.history = [{"KPI_ID": "KPI_15", "PeriodStart": "2026-11-26", "PeriodEnd": "2026-11-26", "Value": 9923.65, "VolumeTraded": 62000000, "TradeCount": 130000}]

    def _response(self, *, status: int, previous_close: float = 9923.65) -> bytes:
        return json.dumps({"marketStatusCode": status, "tasiBean": {"tasiTodaysSummaryBean": {"openPrice": 9930.57, "indexPrice": 9953.77, "netChange": 30.12, "percentChange": 0.3, "previouseIndexPrice": previous_close, "volumeTraded": 62552514, "highPrice": 9976.69, "lowPrice": 9930.55, "turnOver": 820816266.24, "noOfTrades": 131790, "status": status}}}).encode("utf-8")

    def test_api_downloader_uses_same_origin_cookie_session(self) -> None:
        from unittest.mock import MagicMock
        from kpi_dashboard import (
            SAUDI_EXCHANGE_TASI_API_URL,
            SAUDI_EXCHANGE_TASI_URL,
            download_saudi_exchange_tasi_api,
        )

        response = MagicMock()
        response.__enter__.return_value.status = 200
        response.__enter__.return_value.read.return_value = b"{}"
        with patch("kpi_dashboard.build_opener") as build_opener:
            opener = build_opener.return_value
            opener.open.return_value = response

            self.assertEqual(download_saudi_exchange_tasi_api(), b"{}")

        self.assertEqual(opener.open.call_count, 2)
        page_request = opener.open.call_args_list[0][0][0]
        api_request = opener.open.call_args_list[1][0][0]
        self.assertEqual(page_request.full_url, SAUDI_EXCHANGE_TASI_URL)
        self.assertEqual(api_request.full_url, SAUDI_EXCHANGE_TASI_API_URL)
        self.assertEqual(api_request.get_header("Origin"), "https://www.saudiexchange.sa")
        self.assertEqual(api_request.get_header("X-requested-with"), "XMLHttpRequest")

    def test_records_only_post_close_daily_snapshot(self) -> None:
        from datetime import datetime, timedelta, timezone
        from kpi_dashboard import SAUDI_EXCHANGE_TASI_API_URL, extract_saudi_exchange_tasi_api
        observed_at = datetime(2026, 11, 29, 15, 30, tzinfo=timezone(timedelta(hours=3)))
        facts, note = extract_saudi_exchange_tasi_api(self._response(status=0), observed_at, self.history)
        self.assertEqual(len(facts), 1)
        self.assertEqual(facts[0]["PeriodStart"], "2026-11-29")
        self.assertEqual(facts[0]["Value"], 9953.77)
        self.assertEqual(facts[0]["SourceURL"], SAUDI_EXCHANGE_TASI_API_URL)
        self.assertIn("post-close", note)

    def test_intraday_snapshot_is_not_stored_as_final_close(self) -> None:
        from datetime import datetime, timedelta, timezone
        from kpi_dashboard import extract_saudi_exchange_tasi_api
        observed_at = datetime(2026, 11, 29, 11, 40, tzinfo=timezone(timedelta(hours=3)))
        facts, note = extract_saudi_exchange_tasi_api(self._response(status=2), observed_at, self.history)
        self.assertEqual(facts, [])
        self.assertIn("no intraday value", note)

    def test_previous_close_must_match_retained_history(self) -> None:
        from datetime import datetime, timedelta, timezone
        from kpi_dashboard import extract_saudi_exchange_tasi_api
        observed_at = datetime(2026, 11, 29, 15, 30, tzinfo=timezone(timedelta(hours=3)))
        with self.assertRaisesRegex(ValueError, "does not match retained history"):
            extract_saudi_exchange_tasi_api(self._response(status=0, previous_close=9900.0), observed_at, self.history)

    def test_weekend_snapshot_is_skipped(self) -> None:
        from datetime import datetime, timedelta, timezone
        from kpi_dashboard import extract_saudi_exchange_tasi_api
        observed_at = datetime(2026, 11, 27, 15, 30, tzinfo=timezone(timedelta(hours=3)))
        facts, note = extract_saudi_exchange_tasi_api(self._response(status=0), observed_at, self.history)
        self.assertEqual(facts, [])
        self.assertIn("No Saudi Exchange trading session", note)


class TasiInitialBaselineTests(unittest.TestCase):
    def test_metadata_registers_the_paused_daily_exchange_source(self) -> None:
        catalog = [{"KPI_ID": "KPI_15"}]
        sources = {}

        apply_configured_source_metadata(catalog, sources)

        self.assertEqual(catalog[0]["Source"], "Saudi Exchange")
        self.assertEqual(catalog[0]["Frequency_or_TimeFrame"], "Daily")
        self.assertEqual(catalog[0]["ExtractionStatus"], "Refresh paused by request")
        self.assertEqual(sources["KPI_15"]["PrimarySourceURL"], SAUDI_EXCHANGE_TASI_API_URL)

    def test_daily_initial_load_covers_full_source_history(self) -> None:
        rows = [
            fact for fact in workbook_data(WORKBOOK_PATH)["facts"]
            if fact["KPI_ID"] == "KPI_15"
        ]
        periods = [fact["PeriodStart"][:10] for fact in rows]
        self.assertEqual(len(rows), 4958)
        self.assertEqual(len(set(periods)), 4958)
        self.assertEqual(min(periods), "2007-01-06")
        self.assertEqual(max(periods), "2026-11-15")
        self.assertTrue(all(fact["Value"] == fact["Close"] for fact in rows))
        self.assertTrue(all(fact["Unit"] == "index points" for fact in rows))

    def test_live_refresh_skips_the_exchange_and_retains_the_daily_baseline(self) -> None:
        service = MartService(WORKBOOK_PATH, 1440)
        with (
            patch("kpi_dashboard.download_bytes", side_effect=OSError("source unavailable")) as download,
            patch("kpi_dashboard.download_saudi_exchange_tasi_api") as api,
            patch("kpi_dashboard.download_saudi_exchange_tasi_page") as page,
            patch("kpi_dashboard.post_json", side_effect=OSError("source unavailable")),
        ):
            result = service.refresh(live=True)

        self.assertTrue(result["ok"])
        api.assert_not_called()
        page.assert_not_called()
        self.assertFalse(any("KPI_15" in call.args[0] for call in download.call_args_list))
        rows = service.facts_for("KPI_15")
        self.assertEqual(len(rows), 4958)
        self.assertEqual(rows[0]["PeriodStart"][:10], "2007-01-06")
        self.assertEqual(rows[-1]["PeriodStart"][:10], "2026-11-15")
        kpi = next(item for item in service.snapshot()["kpis"] if item["id"] == "KPI_15")
        self.assertEqual(kpi["refreshLabel"], "Paused by request")
        self.assertEqual(kpi["refreshStatus"], "paused")
        self.assertEqual(kpi["observationCount"], 4958)
        self.assertFalse(kpi["liveExtractionConfigured"])

    def test_extracts_recent_final_closes_from_the_exchange_page(self) -> None:
        payload = [
            {
                "transactionDate": "2026/11/17",
                "todaysOpen": "10,189.07",
                "highPrice": "10,267.23",
                "lowPrice": "10,168.19",
                "previousClosePrice": "10,253.20",
                "volumeTraded": "176,165,508",
                "turnOver": "3,519,910,014.08",
                "noOfTrades": "350,177",
            },
            {
                "transactionDate": "2026/11/16",
                "todaysOpen": "10,252.96",
                "highPrice": "10,293.34",
                "lowPrice": "10,199.07",
                "previousClosePrice": "10,264.36",
                "volumeTraded": "207,854,420",
                "turnOver": "3,627,278,888.47",
                "noOfTrades": "406,630",
            },
        ]
        page = (
            '<option value="M:TASI" selected="selected">Tadawul All Share Index (TASI)</option>'
            f'<script>helpers.populateDataTable(JSON.stringify({json.dumps(payload)}), "perfSummary");</script>'
        )

        rows = extract_saudi_exchange_tasi(page.encode("utf-8"))

        self.assertEqual([row["PeriodStart"] for row in rows], ["2026-11-16", "2026-11-17"])
        self.assertEqual([row["Close"] for row in rows], [10264.36, 10253.2])
        self.assertEqual([row["Value"] for row in rows], [10264.36, 10253.2])
        self.assertEqual(rows[-1]["Unit"], "index points")
        self.assertEqual(rows[-1]["SourceURL"], SAUDI_EXCHANGE_TASI_URL)
        self.assertEqual(rows[-1]["VolumeTraded"], 176165508)
        self.assertEqual(rows[-1]["TurnoverSAR"], 3519910014.08)
        self.assertEqual(rows[-1]["TradeCount"], 350177)

    def test_rejects_exchange_page_without_selected_tasi_or_final_close(self) -> None:
        with self.assertRaisesRegex(ValueError, "selected entity"):
            extract_saudi_exchange_tasi(b"<html>No selected entity</html>")

        page = (
            '<option value="M:TASI" selected="selected">TASI</option>'
            '<script>populateDataTable(JSON.stringify([{"transactionDate":"2026/11/17",'
            '"previousClosePrice":"-"}]), "perfSummary");</script>'
        )
        with self.assertRaisesRegex(ValueError, "final close"):
            extract_saudi_exchange_tasi(page.encode("utf-8"))

    def test_merges_recent_closes_over_published_history_without_dropping_baseline(self) -> None:
        old = {"KPI_ID": "KPI_15", "PeriodStart": "2007-01-06T00:00:00", "PeriodEnd": "2007-01-06T00:00:00", "Value": 7967.7}
        published = {"KPI_ID": "KPI_15", "PeriodStart": "2026-11-16", "PeriodEnd": "2026-11-16", "Value": 10200.0}
        recent = {"KPI_ID": "KPI_15", "PeriodStart": "2026-11-16", "PeriodEnd": "2026-11-16", "Value": 10264.36}

        rows = merge_tasi_history([old, published], [recent])

        self.assertEqual([row["PeriodStart"] for row in rows], ["2007-01-06", "2026-11-16"])
        self.assertEqual(rows[-1]["Value"], 10264.36)


class PausedKpi14RefreshTests(unittest.TestCase):
    def test_live_refresh_skips_investing_and_retains_all_cds_observations(self) -> None:
        service = MartService(WORKBOOK_PATH, 1440)
        before = service.facts_for("KPI_14")
        with (
            patch("kpi_dashboard.download_bytes", side_effect=OSError("source unavailable")) as download,
            patch("kpi_dashboard.download_saudi_exchange_tasi_page", side_effect=OSError("source unavailable")),
            patch("kpi_dashboard.post_json", side_effect=OSError("source unavailable")),
        ):
            result = service.refresh(live=True)

        self.assertTrue(result["ok"])
        self.assertEqual(service.facts_for("KPI_14"), before)
        self.assertEqual(len(before), 468)
        self.assertEqual(max(fact["PeriodEnd"][:10] for fact in before), "2026-11-16")
        self.assertFalse(any(INVESTING_CDS_URL in call.args[0] for call in download.call_args_list))
        kpi = next(item for item in service.snapshot()["kpis"] if item["id"] == "KPI_14")
        self.assertEqual(kpi["refreshStatus"], "paused")
        self.assertEqual(kpi["refreshLabel"], "Paused by request")
        self.assertEqual(kpi["observationCount"], 468)
        self.assertFalse(kpi["liveExtractionConfigured"])


class SamaPrivateImportsTests(unittest.TestCase):
    def _workbook(self) -> bytes:
        from datetime import datetime
        workbook = Workbook()
        workbook.remove(workbook.active)
        for name, offset in (("20", 0), ("21", 1000)):
            sheet = workbook.create_sheet(name)
            sheet.append(["Table"])
            sheet.append(["Period", None, "Grand", "Total"][:2] + ["Other", "Grand"])
            sheet.append([1993, None, 1, offset + 111])
            sheet.append([datetime(2024, 12, 31), None, 1, offset + 222])
            sheet.append(["Q1", 1993, 1, offset + 333])
            sheet.append([datetime(2026, 8, 31), None, 1, offset + 5])
            sheet.append([datetime(2026, 9, 30), None, 1, None])
        buffer = BytesIO()
        workbook.save(buffer)
        return buffer.getvalue()

    def test_extracts_monthly_grand_total_only(self) -> None:
        facts = extract_sama_private_imports(self._workbook(), "https://example/file.xlsx")
        self.assertEqual(len(facts), 2)
        by_table = {fact["SourceTable"]: fact for fact in facts}
        self.assertEqual(set(by_table), set(KPI06_SHEETS.values()))
        self.assertEqual(by_table[KPI06_SHEETS["20"]]["Value"], 5.0)
        self.assertEqual(by_table[KPI06_SHEETS["21"]]["Value"], 1005.0)
        self.assertEqual(by_table[KPI06_SHEETS["20"]]["PeriodStart"], "2026-08-01")

    def test_picks_newest_bulletin(self) -> None:
        page = (
            b'{"FileRef":"\\u002far-sa\\u002fStatistics\\u002fMonthlyStatistics\\u002fMonthly_Statistical_Bulletin_For_Aug_2026.xlsx"}'
            b'{"FileRef":"/ar-sa/Statistics/MonthlyStatistics/Monthly_Statistical_Bulletin_For_Sep_2026.xlsx"}'
        )
        self.assertTrue(latest_sama_bulletin_url(page).endswith("For_Sep_2026.xlsx"))


class SamaSmeCreditFacilitiesTests(unittest.TestCase):
    SOURCE_URL = "https://www.sama.gov.sa/en-US/Statistics/MonthlyStatistics/Monthly_Statistical_Bulletin_For_Oct_2026.xlsx"

    @staticmethod
    def _workbook(quarters=None) -> bytes:
        quarters = quarters if quarters is not None else [
            ("Q1", 2026, 89085.736802926156, 169743.04577677278, 230358.96208831811, 489187.74466801703, 0.11847814940668495),
            ("Q2", 2026, 86759.553779772628, 172246.21401721536, 231793.30184844712, 490799.06964543514, 0.11675958205410776),
        ]
        workbook = Workbook()
        workbook.remove(workbook.active)
        sheet = workbook.create_sheet("14")
        sheet.append(["Table 14: Credit Facilities Provided To Micro, Small And Medium Enterprises"])
        sheet.append([None, None, "Credit Facilities Provided by Banks"] + [None] * 9 + ["Total Credit Facilities "])
        sheet.append(["Period", None, "Micro", "Small", "Medium", "Total", "Percentage of Total"]
                     + ["Micro", "Small", "Medium", "Total", "Percentage of Total"]
                     + ["Micro", "Small", "Medium", "Total", "Percentage of Total"])
        sheet.append([2025, None] + [1.0] * 15)
        for quarter, year, micro, small, medium, total, share in quarters:
            sheet.append([quarter, year, 1, 1, 1, 3, 0.5, 1, 1, 1, 3, 0.5, micro, small, medium, total, share])
        buffer = BytesIO()
        workbook.save(buffer)
        return buffer.getvalue()

    def test_extracts_only_the_quarterly_share_percent(self) -> None:
        facts = extract_sama_sme_credit_facilities(self._workbook(), self.SOURCE_URL)

        self.assertEqual(len(facts), 2)
        self.assertEqual([fact["MonthName"] for fact in facts], ["Q1", "Q2"])
        self.assertTrue(all(fact["KPI_ID"] == "KPI_26" for fact in facts))
        self.assertEqual({fact["Unit"] for fact in facts}, {"percent"})
        self.assertEqual(
            {fact["SourceTable"] for fact in facts},
            {"SAMA Monthly Bulletin Table 14 - Total Credit Facilities - Percentage of Total"},
        )
        self.assertAlmostEqual(facts[0]["Value"], 11.847814940668495)
        self.assertAlmostEqual(facts[1]["Value"], 11.675958205410776)
        self.assertEqual((facts[1]["PeriodStart"], facts[1]["PeriodEnd"]), ("2026-04-01", "2026-06-30"))
        self.assertIsNone(facts[1]["Month"])

    def test_skips_a_quarter_without_published_values(self) -> None:
        quarters = [
            ("Q1", 2026, 1, 2, 3, 6, 0.1),
            ("Q2", 2026, None, None, None, None, None),
        ]

        facts = extract_sama_sme_credit_facilities(self._workbook(quarters), self.SOURCE_URL)

        self.assertEqual({fact["MonthName"] for fact in facts}, {"Q1"})

    def test_rejects_components_that_do_not_reconcile_to_the_total(self) -> None:
        with self.assertRaisesRegex(ValueError, "do not reconcile"):
            extract_sama_sme_credit_facilities(
                self._workbook([("Q1", 2026, 1, 2, 3, 7, 0.1)]), self.SOURCE_URL
            )

    def test_rejects_a_workbook_without_sheet_14(self) -> None:
        workbook = Workbook()
        workbook.active.title = "13"
        content = BytesIO()
        workbook.save(content)

        with self.assertRaisesRegex(ValueError, "no sheet 14"):
            extract_sama_sme_credit_facilities(content.getvalue(), self.SOURCE_URL)

    def test_metadata_registers_the_monthly_bulletin_source(self) -> None:
        catalog = [{"KPI_ID": "KPI_26"}]
        sources = {"KPI_26": {"ExtractedDataURL": self.SOURCE_URL}}

        apply_configured_source_metadata(catalog, sources)

        self.assertEqual(catalog[0]["Source"], "Saudi Central Bank (SAMA)")
        self.assertEqual(catalog[0]["Frequency_or_TimeFrame"], "Quarterly")
        self.assertEqual(catalog[0]["SourceURL"], SAMA_MONTHLY_STATS_PAGE)
        self.assertEqual(catalog[0]["ExtractionStatus"], "Live workbook extraction configured")
        self.assertEqual(sources["KPI_26"]["ExtractedDataURL"], self.SOURCE_URL)

    def test_live_refresh_replaces_baseline_and_shares_the_bulletin_with_kpi_06(self) -> None:
        page = (
            b'{"FileRef":"/en-US/Statistics/MonthlyStatistics/Monthly_Statistical_Bulletin_For_Oct_2026.xlsx"}'
        )
        responses = {
            SAMA_KPI06_SOURCE_PAGE: page,
            "https://www.sama.gov.sa/en-US/Statistics/MonthlyStatistics/Monthly_Statistical_Bulletin_For_Oct_2026.xlsx":
                self._workbook(),
        }

        def fake_download(url: str) -> bytes:
            if url not in responses:
                raise OSError("External source skipped in this focused refresh test.")
            return responses[url]

        service = MartService(WORKBOOK_PATH, refresh_minutes=60)
        with (
            patch("kpi_dashboard.download_bytes", side_effect=fake_download),
            patch("kpi_dashboard.post_json", side_effect=OSError("External source skipped.")),
        ):
            service._extract_live_sources("2026-12-01T10:00:00+03:00")

        facts = service.facts_for("KPI_26")
        self.assertEqual(len(facts), 2)
        self.assertEqual({fact["Unit"] for fact in facts}, {"percent"})
        self.assertAlmostEqual(facts[-1]["Value"], 11.675958205410776)
        status = next(item for item in service.snapshot()["kpis"] if item["id"] == "KPI_26")
        self.assertEqual(status["refreshStatus"], "green")
        self.assertEqual(status["frequency"], "Quarterly")
        self.assertEqual(status["latestObservation"], "2026-06-30")
        self.assertEqual((status["observedFrom"], status["observedTo"]), ("2026-Q1", "2026-Q2"))
        self.assertTrue(status["liveExtractionConfigured"])
        self.assertEqual(len(status["latestValues"]), 1)
        self.assertEqual(status["latestValues"][0]["unit"], "percent")
        self.assertAlmostEqual(status["latestValues"][0]["value"], 11.675958205410776)

    def test_failed_bulletin_discovery_marks_kpi_26_failed_and_keeps_its_data(self) -> None:
        service = MartService(WORKBOOK_PATH, refresh_minutes=60)
        before = len(service.facts_for("KPI_26"))
        with (
            patch("kpi_dashboard.download_bytes", side_effect=OSError("SAMA unavailable.")),
            patch("kpi_dashboard.post_json", side_effect=OSError("External source skipped.")),
        ):
            service._extract_live_sources("2026-12-01T10:00:00+03:00")

        status = next(item for item in service.snapshot()["kpis"] if item["id"] == "KPI_26")
        self.assertEqual(status["refreshStatus"], "red")
        self.assertEqual(len(service.facts_for("KPI_26")), before)
        self.assertGreater(before, 0)

    def test_workbook_facts_value_is_the_share_percent(self) -> None:
        data = workbook_data(WORKBOOK_PATH)
        facts = [fact for fact in data["facts"] if fact["KPI_ID"] == "KPI_26"]
        self.assertEqual(len(facts), 34)
        self.assertEqual({fact["Unit"] for fact in facts}, {"percent"})
        self.assertTrue(all(fact["SourceTable"].endswith("Percentage of Total") for fact in facts))
        self.assertEqual(facts[0]["PeriodStart"], "2018-01-01")
        self.assertEqual(facts[-1]["PeriodEnd"], "2026-06-30")
        self.assertAlmostEqual(facts[-1]["Value"], 11.675958205410776)

        service = MartService(WORKBOOK_PATH, refresh_minutes=60)
        self.assertEqual([fact["Value"] for fact in service.facts_for("KPI_26")], [f["Value"] for f in facts])
        status = next(item for item in service.snapshot()["kpis"] if item["id"] == "KPI_26")
        self.assertEqual(status["observationCount"], 34)
        self.assertEqual(len(status["latestValues"]), 1)
        self.assertEqual(status["latestValues"][0]["unit"], "percent")
        self.assertAlmostEqual(status["latestValues"][0]["value"], 11.675958205410776)

        exported = load_workbook(BytesIO(service.export_bytes()), data_only=True)
        try:
            self.assertEqual(exported["KPI_26_SME_Credit_Facilities"].max_row, 35)
            self.assertNotIn("KPI_26_Components", exported.sheetnames)
        finally:
            exported.close()


class GastatFdiTests(unittest.TestCase):
    SOURCE_URL = "https://www.stats.gov.sa/documents/20117/2435267/Foreign+Direct+Investment%2C+Q2+of+2026.xlsx/abc"
    QUARTERS = (
        (2025, "Q1", 100.0, 40.0), (2025, "Q2", 120.0, 30.5), (2025, "Q3", 130.0, 30.0),
        (2025, "Q4", 140.0, 20.0), (2026, "Q1**", 150.0, 25.0), (2026, "Q2*", 160.0, 35.0),
    )

    @classmethod
    def _workbook(cls, quarters=None, net_error=0.0) -> bytes:
        quarters = quarters or cls.QUARTERS
        workbook = Workbook()
        workbook.active.title = "Contents"
        sheet = workbook.create_sheet("Flows")
        sheet.append([])
        sheet.append([])
        sheet.append(["Quarterly FDI 2026*"])
        sheet.append(["(Million SAR)"])
        sheet.append(["Total flows"] + [f"Quarter   {name}  " for _, name, _, _ in quarters] + ["Quarterly FDI by total flows"])
        sheet.append([])
        sheet.append([None] + [str(year) for year, *_ in quarters] + ["Expenditure Category"])
        sheet.append(["Inflow"] + [inflow for _, _, inflow, _ in quarters] + ["Inflows"])
        sheet.append(["Outflow"] + [outflow for _, _, _, outflow in quarters] + ["Outflows"])
        sheet.append(["Net"] + [inflow - outflow + net_error for _, _, inflow, outflow in quarters] + ["Net flows"])
        sheet.append(["* Preliminary data"])
        buffer = BytesIO()
        workbook.save(buffer)
        return buffer.getvalue()

    def test_extracts_inflows_outflows_and_net_flows_per_quarter(self) -> None:
        facts = extract_gastat_fdi(self._workbook(), self.SOURCE_URL)

        self.assertEqual(len(facts), 18)
        self.assertEqual({fact["KPI_ID"] for fact in facts}, {"KPI_01"})
        self.assertEqual({fact["Unit"] for fact in facts}, {"SAR million"})
        latest = {fact["SourceTable"].rsplit(" - ", 1)[-1]: fact for fact in facts if fact["PeriodStart"] == "2026-04-01"}
        self.assertEqual(list(latest), ["Inflows", "Outflows", "Net flows"])
        self.assertEqual([latest[m]["Value"] for m in latest], [160.0, 35.0, 125.0])
        self.assertEqual((latest["Inflows"]["PeriodStart"], latest["Inflows"]["PeriodEnd"]), ("2026-04-01", "2026-06-30"))
        self.assertEqual(latest["Inflows"]["MonthName"], "Q2")
        self.assertIsNone(latest["Inflows"]["Month"])
        self.assertEqual(latest["Inflows"]["ObservationStatus"], "Preliminary")
        updated = next(f for f in facts if f["PeriodStart"] == "2026-01-01")
        self.assertEqual(updated["ObservationStatus"], "Reported")

    def test_rejects_net_flows_that_do_not_reconcile(self) -> None:
        with self.assertRaisesRegex(ValueError, "do not equal inflows less outflows"):
            extract_gastat_fdi(self._workbook(net_error=5.0), self.SOURCE_URL)

    def test_rejects_a_workbook_without_the_flows_table(self) -> None:
        workbook = Workbook()
        content = BytesIO()
        workbook.save(content)

        with self.assertRaisesRegex(ValueError, "no quarterly flows table"):
            extract_gastat_fdi(content.getvalue(), self.SOURCE_URL)

    @staticmethod
    def _page() -> bytes:
        def item(title: str, periodicity: str, link: str) -> str:
            return (
                '<div class="accordion-item"><span class="td">' + title + '</span>'
                '<span class="td">' + periodicity + '</span>'
                '<a href="/documents/20117/2435267/' + link + '.pdf/x"></a>'
                '<a href="/documents/20117/2435267/' + link + '.xlsx/y"></a></div>'
                '<!-- PUBLICATION ACCORDION ITEM -->'
            )
        return "".join([
            item("Annual Foreign Direct Investment 2025", "Yearly", "annual2025"),
            item("Foreign Direct Investment, Quarter 4 2025", "Quarterly", "q4_2025"),
            item("Foreign Direct Investment, Q2 of 2026", "Quarterly", "q2_2026"),
            item("Foreign Direct Investment, Quarter 1 2026", "Quarterly", "q1_2026"),
        ]).encode("utf-8")

    def test_picks_the_newest_quarterly_workbook_and_ignores_annual(self) -> None:
        self.assertEqual(
            latest_fdi_workbook_url(self._page()),
            "https://www.stats.gov.sa/documents/20117/2435267/q2_2026.xlsx/y",
        )
        with self.assertRaisesRegex(ValueError, "No quarterly Foreign Direct Investment workbook"):
            latest_fdi_workbook_url(b"<html></html>")

    def test_metadata_registers_the_gastat_source(self) -> None:
        catalog = [{"KPI_ID": "KPI_01"}]
        sources = {}

        apply_configured_source_metadata(catalog, sources)

        self.assertEqual(catalog[0]["Source"], "General Authority for Statistics (GASTAT)")
        self.assertEqual(catalog[0]["Frequency_or_TimeFrame"], "Quarterly")
        self.assertEqual(catalog[0]["SourceURL"], GASTAT_KPI01_SOURCE_PAGE)
        self.assertEqual(catalog[0]["ExtractionStatus"], "Live workbook extraction configured")
        self.assertEqual(sources["KPI_01"]["ExtractedDataURL"], GASTAT_KPI01_SOURCE_PAGE)

    def test_live_refresh_loads_the_newest_workbook_and_reports_all_three_measures(self) -> None:
        responses = {
            GASTAT_KPI01_SOURCE_PAGE: self._page(),
            "https://www.stats.gov.sa/documents/20117/2435267/q2_2026.xlsx/y": self._workbook(),
        }

        def fake_download(url: str) -> bytes:
            if url not in responses:
                raise OSError("External source skipped in this focused refresh test.")
            return responses[url]

        service = MartService(WORKBOOK_PATH, refresh_minutes=60)
        with (
            patch("kpi_dashboard.download_bytes", side_effect=fake_download),
            patch("kpi_dashboard.post_json", side_effect=OSError("External source skipped.")),
        ):
            service._extract_live_sources("2026-12-02T10:00:00+03:00")

        self.assertEqual(len(service.facts_for("KPI_01")), 18)
        status = next(item for item in service.snapshot()["kpis"] if item["id"] == "KPI_01")
        self.assertEqual(status["refreshStatus"], "green")
        self.assertEqual(status["frequency"], "Quarterly")
        self.assertEqual(status["latestObservation"], "2026-06-30")
        self.assertEqual((status["observedFrom"], status["observedTo"]), ("2025-Q1", "2026-Q2"))
        self.assertTrue(status["liveExtractionConfigured"])
        self.assertEqual([v["value"] for v in status["latestValues"]], [160.0, 35.0, 125.0])

    def test_workbook_holds_the_published_history_through_q2_2026(self) -> None:
        facts = [fact for fact in workbook_data(WORKBOOK_PATH)["facts"] if fact["KPI_ID"] == "KPI_01"]
        self.assertEqual(len(facts), 42)
        self.assertEqual(facts[0]["PeriodStart"], "2023-01-01")
        self.assertEqual(facts[-1]["PeriodEnd"], "2026-06-30")
        latest = {f["SourceTable"].rsplit(" - ", 1)[-1]: f["Value"] for f in facts if f["PeriodStart"] == "2026-04-01"}
        self.assertAlmostEqual(latest["Inflows"], 22260.295800956021)
        self.assertAlmostEqual(latest["Net flows"], 19095.926323412754)

        service = MartService(WORKBOOK_PATH, refresh_minutes=60)
        status = next(item for item in service.snapshot()["kpis"] if item["id"] == "KPI_01")
        self.assertEqual(status["observationCount"], 42)
        self.assertEqual(status["name"], "Foreign Direct Investment (FDI) [Actual]")
        exported = load_workbook(BytesIO(service.export_bytes()), data_only=True)
        try:
            self.assertEqual(exported["KPI_01_FDI_Actual"].max_row, 43)
        finally:
            exported.close()


class GastatGfcfTests(unittest.TestCase):
    @staticmethod
    def _payload(quarters=(("2026-Q1", 358282), ("2026-Q2", 344641))) -> dict:
        def agg(item, value, quarter=None):
            keys = {"EXPENDITURE_ITEMS_ENGL": item}
            if quarter:
                keys["YEAR_QUARTER_TIME"] = quarter
            return {"values": {"OBSVALUE_OBSV": {"sum": value}}, "keys": keys}

        aggs = [{"values": {"OBSVALUE_OBSV": {"sum": 999}}}]  # grand total
        aggs.append(agg("Gross Fixed Capital Formation", 703000))
        aggs.append(agg("Gross Domestic Product", 2539338))
        for quarter, value in quarters:
            aggs.append(agg("Gross Fixed Capital Formation", value, quarter))
            aggs.append(agg("Gross Domestic Product", value * 3.5, quarter))
        return {"aggs": aggs, "page": 0, "pageTotal": 1}

    def test_extracts_only_the_gross_fixed_capital_formation_quarters(self) -> None:
        facts = extract_gastat_gfcf(self._payload(), GASTAT_GFCF_REPORT_URL)

        self.assertEqual([(f["Year"], f["MonthName"], f["Value"]) for f in facts], [(2026, "Q1", 358282.0), (2026, "Q2", 344641.0)])
        self.assertEqual({f["KPI_ID"] for f in facts}, {"KPI_02"})
        self.assertEqual({f["Unit"] for f in facts}, {"SAR million"})
        self.assertEqual((facts[1]["PeriodStart"], facts[1]["PeriodEnd"]), ("2026-04-01", "2026-06-30"))
        self.assertIsNone(facts[1]["Month"])
        self.assertEqual(facts[1]["SourceURL"], GASTAT_GFCF_REPORT_URL)

    def test_rejects_a_repeated_quarter_and_an_empty_response(self) -> None:
        repeated = self._payload()
        repeated["aggs"].append(repeated["aggs"][3])
        with self.assertRaisesRegex(ValueError, "repeats Gross Fixed Capital Formation"):
            extract_gastat_gfcf(repeated, GASTAT_GFCF_REPORT_URL)
        with self.assertRaisesRegex(ValueError, "no 'Gross Fixed Capital Formation' observations"):
            extract_gastat_gfcf({"aggs": [], "pageTotal": 1}, GASTAT_GFCF_REPORT_URL)
        with self.assertRaisesRegex(ValueError, "paged"):
            extract_gastat_gfcf({"aggs": [], "pageTotal": 2}, GASTAT_GFCF_REPORT_URL)

    def test_metadata_registers_the_database_report(self) -> None:
        catalog = [{"KPI_ID": "KPI_02"}]
        sources = {}

        apply_configured_source_metadata(catalog, sources)

        self.assertEqual(catalog[0]["Source"], "General Authority for Statistics (GASTAT)")
        self.assertEqual(catalog[0]["Frequency_or_TimeFrame"], "Quarterly")
        self.assertEqual(catalog[0]["SourceURL"], GASTAT_GFCF_REPORT_URL)
        self.assertIn(GASTAT_GFCF_REPORT_URL, catalog[0]["API_or_DataRoute"])
        self.assertEqual(sources["KPI_02"]["ExtractedDataURL"], GASTAT_GFCF_REPORT_URL)

    def test_live_refresh_requests_the_national_accounts_index(self) -> None:
        requested = []

        def fake_post(url: str, body: dict) -> dict:
            requested.append(body["index"])
            if body["index"] != GASTAT_GFCF_INDEX:
                raise OSError("External source skipped in this focused refresh test.")
            return self._payload()

        service = MartService(WORKBOOK_PATH, refresh_minutes=60)
        with (
            patch("kpi_dashboard.download_bytes", side_effect=OSError("External source skipped.")),
            patch("kpi_dashboard.post_json", side_effect=fake_post),
        ):
            service._extract_live_sources("2026-12-02T10:00:00+03:00")

        self.assertIn(GASTAT_GFCF_INDEX, requested)
        self.assertEqual([f["Value"] for f in service.facts_for("KPI_02")], [358282.0, 344641.0])
        status = next(item for item in service.snapshot()["kpis"] if item["id"] == "KPI_02")
        self.assertEqual(status["refreshStatus"], "green")
        self.assertEqual(status["latestObservation"], "2026-06-30")
        self.assertEqual((status["observedFrom"], status["observedTo"]), ("2026-Q1", "2026-Q2"))
        self.assertTrue(status["liveExtractionConfigured"])
        self.assertEqual([v["value"] for v in status["latestValues"]], [344641.0])

    def test_workbook_holds_the_quarterly_history_from_2010(self) -> None:
        facts = [fact for fact in workbook_data(WORKBOOK_PATH)["facts"] if fact["KPI_ID"] == "KPI_02"]
        self.assertEqual(len(facts), 66)
        self.assertEqual((facts[0]["PeriodStart"], facts[0]["Value"]), ("2010-01-01", 116618.0))
        self.assertEqual((facts[-1]["PeriodEnd"], facts[-1]["Value"]), ("2026-06-30", 344641.0))

        service = MartService(WORKBOOK_PATH, refresh_minutes=60)
        status = next(item for item in service.snapshot()["kpis"] if item["id"] == "KPI_02")
        self.assertEqual(status["observationCount"], 66)
        self.assertEqual(status["name"], "Gross Fixed Capital Formation (GFCF) [Actual]")
        exported = load_workbook(BytesIO(service.export_bytes()), data_only=True)
        try:
            self.assertEqual(exported["KPI_02_GFCF_Actual"].max_row, 67)
        finally:
            exported.close()


class GastatSavingsRateTests(unittest.TestCase):
    ITEMS = (
        "Gross Domestic Product", "Gross Final Consumption Expenditure",
        "Govt. Final Consumption Expenditure", "Private Final Consumption Expenditure",
    )

    @classmethod
    def _payload(cls, quarters=(("2026-Q1", 1000.0, 600.0, 200.0, 400.0), ("2026-Q2", 2000.0, 1500.0, 500.0, 1000.0))) -> dict:
        def agg(item, value, quarter=None):
            keys = {"EXPENDITURE_ITEMS_ENGL": item}
            if quarter:
                keys["YEAR_QUARTER_TIME"] = quarter
            return {"values": {"OBSVALUE_OBSV": {"sum": value}}, "keys": keys}

        aggs = [{"values": {"OBSVALUE_OBSV": {"sum": 999}}}, agg("Gross Domestic Product", 5000.0)]
        aggs.append(agg("Gross Fixed Capital Formation", 1.0, "2026-Q1"))
        for quarter, gdp, consumption, government, private in quarters:
            for item, value in zip(cls.ITEMS, (gdp, consumption, government, private)):
                aggs.append(agg(item, value, quarter))
        return {"aggs": aggs, "page": 0, "pageTotal": 1}

    def test_calculates_the_quarterly_rate_from_gdp_and_final_consumption(self) -> None:
        facts = extract_gastat_savings_rate(self._payload(), GASTAT_GFCF_REPORT_URL)

        self.assertEqual([(f["Year"], f["MonthName"], f["Value"]) for f in facts], [(2026, "Q1", 40.0), (2026, "Q2", 25.0)])
        self.assertEqual({(f["KPI_ID"], f["Unit"]) for f in facts}, {("KPI_39", "percent")})
        self.assertEqual((facts[1]["PeriodStart"], facts[1]["PeriodEnd"]), ("2026-04-01", "2026-06-30"))
        self.assertIsNone(facts[1]["Month"])

    def test_rejects_unreconciled_missing_and_repeated_data(self) -> None:
        bad = self._payload((("2026-Q1", 1000.0, 600.0, 200.0, 300.0),))
        with self.assertRaisesRegex(ValueError, "do not sum to the total"):
            extract_gastat_savings_rate(bad, GASTAT_GFCF_REPORT_URL)
        missing = self._payload()
        missing["aggs"] = [a for a in missing["aggs"] if (a.get("keys") or {}).get("EXPENDITURE_ITEMS_ENGL") != "Govt. Final Consumption Expenditure"]
        with self.assertRaisesRegex(ValueError, "final consumption is missing"):
            extract_gastat_savings_rate(missing, GASTAT_GFCF_REPORT_URL)
        repeated = self._payload()
        repeated["aggs"].append(repeated["aggs"][3])
        with self.assertRaisesRegex(ValueError, "repeats"):
            extract_gastat_savings_rate(repeated, GASTAT_GFCF_REPORT_URL)
        with self.assertRaisesRegex(ValueError, "no 'Gross Domestic Product' observations"):
            extract_gastat_savings_rate({"aggs": [], "pageTotal": 1}, GASTAT_GFCF_REPORT_URL)

    def test_metadata_points_to_the_statistics_page_and_the_report(self) -> None:
        catalog = [{"KPI_ID": "KPI_39"}]
        sources = {}
        apply_configured_source_metadata(catalog, sources)

        self.assertEqual(catalog[0]["SourceURL"], GASTAT_KPI39_SOURCE_PAGE)
        self.assertEqual(catalog[0]["Frequency_or_TimeFrame"], "Quarterly")
        self.assertIn(GASTAT_GFCF_REPORT_URL, catalog[0]["API_or_DataRoute"])
        self.assertEqual(sources["KPI_39"]["ExtractedDataURL"], GASTAT_GFCF_REPORT_URL)

    def test_live_refresh_shares_one_report_download_with_kpi_2(self) -> None:
        requested = []

        def fake_post(url: str, body: dict) -> dict:
            requested.append(body["index"])
            if body["index"] != GASTAT_GFCF_INDEX:
                raise OSError("External source skipped in this focused refresh test.")
            payload = self._payload()
            payload["aggs"].append({
                "values": {"OBSVALUE_OBSV": {"sum": 300.0}},
                "keys": {"EXPENDITURE_ITEMS_ENGL": "Gross Fixed Capital Formation", "YEAR_QUARTER_TIME": "2026-Q2"},
            })
            return payload

        service = MartService(WORKBOOK_PATH, refresh_minutes=60)
        with (
            patch("kpi_dashboard.download_bytes", side_effect=OSError("External source skipped.")),
            patch("kpi_dashboard.post_json", side_effect=fake_post),
        ):
            service._extract_live_sources("2026-12-03T10:00:00+03:00")

        self.assertEqual(requested.count(GASTAT_GFCF_INDEX), 1)
        self.assertEqual([f["Value"] for f in service.facts_for("KPI_39")], [40.0, 25.0])
        status = next(item for item in service.snapshot()["kpis"] if item["id"] == "KPI_39")
        self.assertEqual(status["refreshStatus"], "green")
        self.assertEqual(status["latestObservation"], "2026-06-30")
        self.assertEqual((status["observedFrom"], status["observedTo"]), ("2026-Q1", "2026-Q2"))
        self.assertTrue(status["liveExtractionConfigured"])

    def test_workbook_holds_the_quarterly_rates_from_2010(self) -> None:
        facts = [fact for fact in workbook_data(WORKBOOK_PATH)["facts"] if fact["KPI_ID"] == "KPI_39"]
        self.assertEqual(len(facts), 66)
        self.assertEqual((facts[0]["PeriodStart"], round(facts[0]["Value"], 2)), ("2010-01-01", 47.38))
        self.assertEqual((facts[-1]["PeriodEnd"], round(facts[-1]["Value"], 2)), ("2026-06-30", 34.42))
        self.assertEqual({round(f["Value"], 2) for f in facts if f["Year"] == 2025}, {35.41, 31.91, 31.4, 33.39})

        baseline = load_workbook(WORKBOOK_PATH, data_only=True)
        try:
            self.assertIn("39_KPI", baseline.sheetnames)
            self.assertEqual(list(baseline["39_KPI"].tables.keys()), ["T_KPI39"])
        finally:
            baseline.close()

        service = MartService(WORKBOOK_PATH, refresh_minutes=60)
        status = next(item for item in service.snapshot()["kpis"] if item["id"] == "KPI_39")
        self.assertEqual((status["observationCount"], status["name"]), (66, "Gross Domestic Savings Rate"))
        exported = load_workbook(BytesIO(service.export_bytes()), data_only=True)
        try:
            self.assertEqual(exported["KPI_39_Domestic_Savings_Rate"].max_row, 67)
        finally:
            exported.close()


class GastatGdpGfcfTests(unittest.TestCase):
    URL = "https://www.stats.gov.sa/documents/20117/2435267/GDP_Q3_2026_EN+%281%29.xlsx/ccc?t=3"
    TITLE = "Gross Domestic Product By Expenditure Components at Current Prices"
    COLUMNS = [(2023, q) for q in range(1, 5)] + [(2024, q) for q in range(1, 5)] + [(2025, q) for q in range(1, 5)] + [(2026, 1), (2026, 2)]

    @classmethod
    def _workbook(cls, *, sheet="1.7", title=None, mismatch=False) -> bytes:
        totals = [100.0 + 10 * index for index in range(len(cls.COLUMNS))]
        government = [float(int(total * 0.4)) for total in totals]
        non_government = [total - part for total, part in zip(totals, government)]
        if mismatch:
            non_government[-1] += 5
        years, quarters = [None] * 3, [None] * 3
        for year, quarter in cls.COLUMNS:
            years.append((f"{year}*" if year >= 2025 else year) if quarter == 1 else None)
            quarters.append(f"Q{quarter}")
        workbook = Workbook()
        sheet_ = workbook.active
        sheet_.title = sheet
        sheet_.append([None, None, None, "Home Page"])
        sheet_.append([title or cls.TITLE])
        sheet_.append(["(Million SAR)"])
        sheet_.append(years)
        sheet_.append(quarters)
        sheet_.append(["2-", "Gross Capital Formation", None, *[total + 500 for total in totals]])
        sheet_.append(["2.1-", "Gross Fixed Capital Formation", None, *totals])
        sheet_.append([None, "a)", "Government ", *government])
        sheet_.append([None, "b)", "Non-Government ", *non_government])
        buffer = BytesIO()
        workbook.save(buffer)
        return buffer.getvalue()

    def test_extracts_the_total_quarters_and_flags_starred_years_as_preliminary(self) -> None:
        facts = extract_gastat_gdp_gfcf(self._workbook(), self.URL)

        self.assertEqual(len(facts), 14)
        self.assertEqual((facts[0]["Year"], facts[0]["MonthName"], facts[0]["Value"]), (2023, "Q1", 100.0))
        self.assertEqual((facts[-1]["PeriodStart"], facts[-1]["PeriodEnd"], facts[-1]["Value"]), ("2026-04-01", "2026-06-30", 230.0))
        self.assertEqual({f["KPI_ID"] for f in facts}, {"KPI_02_1"})
        self.assertEqual({f["Unit"] for f in facts}, {"SAR million"})
        self.assertEqual({f["SourceURL"] for f in facts}, {self.URL})
        self.assertEqual(
            {f["ObservationStatus"] for f in facts if f["Year"] <= 2024}, {"Reported"},
        )
        self.assertEqual(
            {f["ObservationStatus"] for f in facts if f["Year"] >= 2025}, {"Preliminary"},
        )

    def test_rejects_unreconciled_totals_and_the_wrong_sheet(self) -> None:
        with self.assertRaisesRegex(ValueError, "does not equal government plus non-government"):
            extract_gastat_gdp_gfcf(self._workbook(mismatch=True), self.URL)
        with self.assertRaisesRegex(ValueError, "no sheet 1.7"):
            extract_gastat_gdp_gfcf(self._workbook(sheet="1.8"), self.URL)
        with self.assertRaisesRegex(ValueError, "not GDP by expenditure components at current prices"):
            extract_gastat_gdp_gfcf(self._workbook(title="Gross Domestic Product By Expenditure Components at Constant Prices"), self.URL)
        with self.assertRaisesRegex(ValueError, "Unable to read"):
            extract_gastat_gdp_gfcf(b"not a workbook", self.URL)

    def test_discovery_picks_the_newest_english_quarterly_workbook(self) -> None:
        page = (
            '<a href="/documents/20117/2435267/GDP+Q3+2026+EN.pdf/p?t=1"></a>'
            '<a href="/documents/20117/2435267/GDP_Q2_2026_EN.xlsx/aaa?t=1"></a>'
            '<a href="/documents/20117/2435267/GDP_Q3_2026_AR.xlsx/bbb?t=2"></a>'
            '<a href="/documents/20117/2435267/GDP_Q3_2026_EN+%281%29.xlsx/ccc?t=3"></a>'
            '<a href="/documents/20117/2435267/Annual+National+Accounts+Publication+2025_EN+%283%29.xlsx/ddd?t=4"></a>'
        ).encode("utf-8")

        self.assertEqual(latest_gdp_workbook_url(page), self.URL)
        with self.assertRaisesRegex(ValueError, "No quarterly Gross Domestic Product workbook"):
            latest_gdp_workbook_url(b'<a href="/documents/x/Annual.xlsx/y"></a>')

    def test_metadata_points_to_the_statistics_page(self) -> None:
        catalog = [{"KPI_ID": "KPI_02_1"}]
        sources = {"KPI_02_1": {"KPI_ID": "KPI_02_1", "ExtractedDataURL": self.URL}}
        apply_configured_source_metadata(catalog, sources)

        self.assertEqual(catalog[0]["SourceURL"], GASTAT_KPI02_1_SOURCE_PAGE)
        self.assertEqual(catalog[0]["Frequency_or_TimeFrame"], "Quarterly")
        self.assertIn("sheet 1.7", catalog[0]["API_or_DataRoute"])
        self.assertEqual(sources["KPI_02_1"]["ExtractedDataURL"], self.URL)

    def test_live_refresh_replaces_the_series_from_the_discovered_workbook(self) -> None:
        page = f'<a href="{self.URL}"></a>'.encode("utf-8")

        def fake_download(url: str) -> bytes:
            if url == GASTAT_KPI02_1_SOURCE_PAGE:
                return page
            if url == self.URL:
                return self._workbook()
            raise OSError("External source skipped in this focused refresh test.")

        service = MartService(WORKBOOK_PATH, refresh_minutes=60)
        with (
            patch("kpi_dashboard.download_bytes", side_effect=fake_download),
            patch("kpi_dashboard.post_json", side_effect=OSError("External source skipped.")),
        ):
            service._extract_live_sources("2026-12-14T10:00:00+03:00")

        self.assertEqual(len(service.facts_for("KPI_02_1")), 14)
        status = next(item for item in service.snapshot()["kpis"] if item["id"] == "KPI_02_1")
        self.assertEqual(status["refreshStatus"], "green")
        self.assertEqual(status["latestObservation"], "2026-06-30")
        self.assertEqual((status["observedFrom"], status["observedTo"]), ("2023-Q1", "2026-Q2"))
        self.assertEqual([v["value"] for v in status["latestValues"]], [230.0])
        self.assertTrue(status["liveExtractionConfigured"])

    def test_workbook_holds_the_quarterly_history_through_q3_2026(self) -> None:
        facts = [fact for fact in workbook_data(WORKBOOK_PATH)["facts"] if fact["KPI_ID"] == "KPI_02_1"]
        self.assertEqual(len(facts), 67)
        self.assertEqual((facts[0]["PeriodStart"], facts[0]["Value"]), ("2010-01-01", 116618.0))
        self.assertEqual((facts[-1]["PeriodEnd"], facts[-1]["Value"]), ("2026-09-30", 361891.0))
        self.assertEqual(sum(f["ObservationStatus"] == "Preliminary" for f in facts), 7)

        service = MartService(WORKBOOK_PATH, refresh_minutes=60)
        status = next(item for item in service.snapshot()["kpis"] if item["id"] == "KPI_02_1")
        self.assertEqual((status["observationCount"], status["frequency"]), (67, "Quarterly"))
        self.assertEqual(status["name"], "Gross Fixed Capital Formation (GDP publication, KPI 2.1)")
        exported = load_workbook(BytesIO(service.export_bytes()), data_only=True)
        try:
            self.assertEqual(exported["KPI_02_1_GFCF_GDP_Publication"].max_row, 68)
        finally:
            exported.close()


class MofAnnualCapexBudgetTests(unittest.TestCase):
    @staticmethod
    def _row(year, value, kind, category="Non-Financial Assets (CAPEX)", level="Non-Financial Assets", unit="Billion Riyals"):
        return {
            "Category": category, "Classification Level": level, "Classification": "Expenditures",
            "Type": kind, "Year": year, "Unit": unit, "Value": value,
        }

    @classmethod
    def _payload(cls, rows=None) -> bytes:
        rows = rows if rows is not None else [
            cls._row(2025, 168.5133149, "Actual "), cls._row(2026, 182.04, "Estimated"), cls._row(2027, 178.2, "Budget "),
            cls._row(2027, 302.0, "Budget ", category="Expenses (OPEX)", level="Goods & Services"),
        ]
        return json.dumps({"fileName": "x.csv", "values": rows}).encode("utf-8")

    def test_reads_every_capex_row_with_its_type_as_source_table(self) -> None:
        facts = extract_mof_annual_capex_budget(self._payload())

        self.assertEqual(
            [(f["Year"], f["Value"], f["SourceTable"], f["ObservationStatus"]) for f in facts],
            [(2025, 168513.3149, "Actual", "Reported"), (2026, 182040.0, "Estimated", "Estimated"), (2027, 178200.0, "Budget", "Budget")],
        )
        fact = facts[-1]
        self.assertEqual((fact["KPI_ID"], fact["Unit"], fact["SourceURL"]), ("KPI_36", "SAR million", MOF_ANNUAL_CAPEX_URL))
        self.assertEqual((fact["MonthName"], fact["PeriodStart"], fact["PeriodEnd"]), ("Annual", "2027-01-01", "2027-12-31"))

    def test_rejects_unknown_types_units_values_and_repeated_years(self) -> None:
        with self.assertRaisesRegex(ValueError, "unexpected type"):
            extract_mof_annual_capex_budget(self._payload([self._row(2027, 1.0, "Revised")]))
        with self.assertRaisesRegex(ValueError, "not stated in SAR billions"):
            extract_mof_annual_capex_budget(self._payload([self._row(2027, 1.0, "Budget ", unit="Million Riyals")]))
        with self.assertRaisesRegex(ValueError, "unexpected classification level"):
            extract_mof_annual_capex_budget(self._payload([self._row(2027, 1.0, "Budget ", level="Other")]))
        with self.assertRaisesRegex(ValueError, "invalid value"):
            extract_mof_annual_capex_budget(self._payload([self._row(2027, -5.0, "Budget ")]))
        with self.assertRaisesRegex(ValueError, "repeats 2027"):
            extract_mof_annual_capex_budget(self._payload([self._row(2027, 1.0, "Budget "), self._row(2027, 2.0, "Estimated")]))
        with self.assertRaisesRegex(ValueError, "no capital expenditure observations"):
            extract_mof_annual_capex_budget(self._payload([self._row(2027, 1.0, "Budget ", category="Expenses (OPEX)")]))
        with self.assertRaisesRegex(ValueError, "no observations"):
            extract_mof_annual_capex_budget(json.dumps({"values": []}).encode("utf-8"))
        with self.assertRaisesRegex(ValueError, "not valid JSON"):
            extract_mof_annual_capex_budget(b"<html>")

    def test_metadata_registers_the_dashboard_data_source(self) -> None:
        catalog = [{"KPI_ID": "KPI_36"}]
        sources = {}
        apply_configured_source_metadata(catalog, sources)

        self.assertEqual(catalog[0]["Source"], "Ministry of Finance (MOF)")
        self.assertEqual((catalog[0]["Frequency_or_TimeFrame"], catalog[0]["SourceURL"]), ("Yearly", MOF_ANNUAL_CAPEX_URL))
        self.assertIn("/en_US/", MOF_ANNUAL_CAPEX_URL)
        self.assertEqual(sources["KPI_36"]["ExtractedDataURL"], MOF_ANNUAL_CAPEX_URL)

    def test_live_refresh_replaces_the_series_with_the_current_source_rows(self) -> None:
        rows = [self._row(2026, 180.0, "Actual "), self._row(2027, 178.2, "Estimated"), self._row(2028, 190.0, "Budget ")]

        def fake_download(url: str) -> bytes:
            if url == MOF_ANNUAL_CAPEX_URL:
                return self._payload(rows)
            raise OSError("External source skipped in this focused refresh test.")

        service = MartService(WORKBOOK_PATH, refresh_minutes=60)
        with (
            patch("kpi_dashboard.download_bytes", side_effect=fake_download),
            patch("kpi_dashboard.post_json", side_effect=OSError("External source skipped.")),
        ):
            service._extract_live_sources("2026-12-16T10:00:00+03:00")

        self.assertEqual(
            [(f["Year"], f["SourceTable"]) for f in service.facts_for("KPI_36")],
            [(2026, "Actual"), (2027, "Estimated"), (2028, "Budget")],
        )
        status = next(item for item in service.snapshot()["kpis"] if item["id"] == "KPI_36")
        self.assertEqual((status["refreshStatus"], status["latestObservation"]), ("green", "2028-12-31"))
        self.assertEqual([(v["value"], v["sourceTable"]) for v in status["latestValues"]], [(190000.0, "Budget")])

    def test_workbook_holds_all_ten_years_with_the_three_types(self) -> None:
        facts = [fact for fact in workbook_data(WORKBOOK_PATH)["facts"] if fact["KPI_ID"] == "KPI_36"]
        self.assertEqual([f["Year"] for f in facts], list(range(2018, 2028)))
        self.assertEqual([f["SourceTable"] for f in facts], ["Actual"] * 8 + ["Estimated", "Budget"])
        self.assertEqual({f["Unit"] for f in facts}, {"SAR million"})
        self.assertEqual((facts[0]["Value"], facts[-2]["Value"], facts[-1]["Value"]), (188320.2, 182040.0, 178200.0))

        service = MartService(WORKBOOK_PATH, refresh_minutes=60)
        status = next(item for item in service.snapshot()["kpis"] if item["id"] == "KPI_36")
        self.assertEqual((status["name"], status["frequency"], status["observationCount"]), ("Capital Expenditure Budget Announcement", "Yearly", 10))
        exported = load_workbook(BytesIO(service.export_bytes()), data_only=True)
        try:
            self.assertEqual(exported["KPI_36_Capex_Budget"].max_row, 11)
        finally:
            exported.close()


class DataSaudiBankLendingTests(unittest.TestCase):
    @staticmethod
    def _content(months=(("2026-09", 100.0, 10.0, 5.0), ("2026-10", 110.0, 12.0, 8.0)), total_error=0.0) -> bytes:
        data = []
        for month, loans, bills, securities in months:
            for name, value in (
                ("Loans, Advances & Overdrafts", loans), ("Investments in Private Securities", securities),
                ("Bills Discounted", bills), ("Grand Total", loans + bills + securities + total_error),
            ):
                data.append({"Month ID": 1, "Month": month, "Lending Type ID": 1, "Lending Type": name, "Million SAR": value})
        return json.dumps({
            "columns": ["Month ID", "Month", "Lending Type ID", "Lending Type", "Million SAR"],
            "data": data, "page": {"limit": 0, "offset": 0, "total": len(data)},
        }).encode("utf-8")

    def test_extracts_each_lending_type_per_month_with_the_total_last(self) -> None:
        facts = extract_datasaudi_bank_lending(self._content())

        self.assertEqual(len(facts), 8)
        self.assertEqual({fact["KPI_ID"] for fact in facts}, {"KPI_27"})
        self.assertEqual({fact["Unit"] for fact in facts}, {"SAR million"})
        october = [fact for fact in facts if fact["PeriodStart"] == "2026-10-01"]
        self.assertEqual(
            [(fact["SourceTable"].split(" - ")[1].replace(" (DataSaudi/SAMA)", ""), fact["Value"]) for fact in october],
            [("Loans, Advances & Overdrafts", 110.0), ("Bills Discounted", 12.0),
             ("Investments in Private Securities", 8.0), ("Grand Total", 130.0)],
        )
        self.assertEqual((october[0]["Year"], october[0]["Month"]), (2026, 10))

    def test_rejects_components_that_do_not_sum_to_the_total(self) -> None:
        with self.assertRaisesRegex(ValueError, "do not sum to the grand total"):
            extract_datasaudi_bank_lending(self._content(total_error=5.0))

    def test_rejects_a_month_with_a_missing_lending_type(self) -> None:
        payload = json.loads(self._content())
        payload["data"] = [row for row in payload["data"] if row["Lending Type"] != "Bills Discounted"]
        payload["page"]["total"] = len(payload["data"])
        with self.assertRaisesRegex(ValueError, "missing Bills Discounted"):
            extract_datasaudi_bank_lending(json.dumps(payload).encode("utf-8"))

    def test_rejects_an_unexpected_type_and_an_incomplete_response(self) -> None:
        payload = json.loads(self._content())
        payload["data"][0]["Lending Type"] = "Mortgages"
        with self.assertRaisesRegex(ValueError, "unexpected lending type"):
            extract_datasaudi_bank_lending(json.dumps(payload).encode("utf-8"))
        payload = json.loads(self._content())
        payload["page"]["total"] += 1
        with self.assertRaisesRegex(ValueError, "incomplete"):
            extract_datasaudi_bank_lending(json.dumps(payload).encode("utf-8"))

    def test_live_refresh_shares_one_download_between_kpi_4_and_kpi_27(self) -> None:
        def fake_download(url: str) -> bytes:
            if url != DATASAUDI_PRIVATE_LENDING_URL:
                raise OSError("External source skipped in this focused refresh test.")
            return self._content()

        service = MartService(WORKBOOK_PATH, refresh_minutes=60)
        with (
            patch("kpi_dashboard.download_bytes", side_effect=fake_download),
            patch("kpi_dashboard.post_json", side_effect=OSError("External source skipped.")),
        ):
            service._extract_live_sources("2026-12-02T10:00:00+03:00")

        self.assertEqual([f["Value"] for f in service.facts_for("KPI_04")], [115.0, 130.0])
        self.assertEqual(len(service.facts_for("KPI_27")), 8)
        status = next(item for item in service.snapshot()["kpis"] if item["id"] == "KPI_27")
        self.assertEqual(status["refreshStatus"], "green")
        self.assertEqual(status["frequency"], "Monthly")
        self.assertEqual(status["latestObservation"], "2026-10-31")
        self.assertTrue(status["liveExtractionConfigured"])
        self.assertEqual([v["value"] for v in status["latestValues"]], [110.0, 12.0, 8.0, 130.0])

    def test_workbook_holds_the_monthly_history_from_1993(self) -> None:
        facts = [fact for fact in workbook_data(WORKBOOK_PATH)["facts"] if fact["KPI_ID"] == "KPI_27"]
        self.assertEqual(len(facts), 1624)
        self.assertEqual(facts[0]["PeriodStart"], "1993-01-01")
        total = [f for f in facts if f["SourceTable"].startswith("Banks' Claims on Private Sector - Grand Total")]
        self.assertEqual((total[-1]["PeriodStart"], total[-1]["Value"]), ("2026-10-01", 3327831.0))

        service = MartService(WORKBOOK_PATH, refresh_minutes=60)
        status = next(item for item in service.snapshot()["kpis"] if item["id"] == "KPI_27")
        self.assertEqual(status["observationCount"], 1624)
        self.assertEqual(status["name"], "Bank lending to the private sector")
        exported = load_workbook(BytesIO(service.export_bytes()), data_only=True)
        try:
            self.assertEqual(exported["KPI_27_Private_Bank_Lending"].max_row, 1625)
        finally:
            exported.close()


class McCommercialRegistrationsTests(unittest.TestCase):
    URL = "https://mc.gov.sa/ar/mediacenter/Documents/MCAQ32026.pdf"
    LAYOUT = (
        "     646,198              1,259,108                                   1.9\n"
        "     363,504               910,081                                     47\n"
        "                                                1,905,306\n"
        "      58,472     85,727      89,028      90,584     269,038     368,527     586,074\n"
    )

    @staticmethod
    def _listing() -> bytes:
        cards = "".join(
            f'<div class="mc-card mc-card--box"><span class="text"> {title}</span>'
            f'<a target="_blank" href="https://mc.gov.sa/ar/mediacenter/Documents/{name}.pdf" '
            f'class="mc-card-down"></a></div>'
            for title, name in (
                ("النشرة الربعية لقطاع الأعمال الربع الثاني 2026م", "MCAQ2-2026"),
                ("النشرة الربعية لقطاع الأعمال الربع الثالث 2026", "MCAQ32026"),
                ("النشرة الربعية لقطاع الأعمال الربع الرابع 2025م", "MCQ4-2025"),
            )
        )
        return f"<html><body>{cards}</body></html>".encode("utf-8")

    @staticmethod
    def _reader(cover: str, layout: str):
        class Page:
            def __init__(self, text: str) -> None:
                self.text = text

            def extract_text(self, **_kwargs) -> str:
                return self.text

        class Reader:
            def __init__(self, _stream) -> None:
                self.pages = [Page(cover), Page(layout)]

        return Reader

    def _extract(self, cover: str = "mc.gov.sa\n2026 الربع الثالث15 :العدد\n", layout: str | None = None):
        with patch("kpi_dashboard.PdfReader", self._reader(cover, self.LAYOUT if layout is None else layout)):
            return extract_mc_commercial_registrations(b"%PDF", self.URL, 2026, 3)

    def test_picks_the_newest_quarter_regardless_of_file_name(self) -> None:
        self.assertEqual(latest_mc_bulletin(self._listing()), (self.URL, 2026, 3))

    def test_total_is_trusted_only_when_the_two_counts_add_up_to_it(self) -> None:
        self.assertEqual(mc_registration_total(self.LAYOUT), 1_905_306)
        self.assertIsNone(mc_registration_total(self.LAYOUT.replace("1,905,306", "1,905,307")))

    def test_extracts_one_quarter_end_fact(self) -> None:
        (fact,) = self._extract()

        self.assertEqual((fact["KPI_ID"], fact["Value"], fact["Unit"]), ("KPI_35", 1_905_306.0, "registrations"))
        self.assertEqual((fact["Year"], fact["MonthName"], fact["Month"]), (2026, "Q3", None))
        self.assertEqual((fact["PeriodStart"], fact["PeriodEnd"]), ("2026-07-01", "2026-09-30"))
        self.assertEqual(fact["SourceURL"], self.URL)

    def test_cover_with_kashida_still_matches_and_a_different_quarter_is_rejected(self) -> None:
        self.assertEqual(len(self._extract(cover="2026 الربع الثــالث15")), 1)
        with self.assertRaisesRegex(ValueError, "cover does not show 2026 Q3"):
            self._extract(cover="2026 الربع الثاني")

    def test_rejects_a_bulletin_without_a_reconciled_total(self) -> None:
        with self.assertRaisesRegex(ValueError, "no unique reconciled"):
            self._extract(layout=self.LAYOUT.replace("1,905,306", "1,905,307"))

    def test_live_refresh_merges_the_newest_quarter_into_the_workbook_history(self) -> None:
        def fake_download(url: str) -> bytes:
            if url == MC_NEWSLETTER_PAGE:
                return self._listing()
            if url == self.URL:
                return b"%PDF"
            raise OSError("External source skipped in this focused refresh test.")

        service = MartService(WORKBOOK_PATH, refresh_minutes=60)
        with (
            patch("kpi_dashboard.download_bytes", side_effect=fake_download),
            patch("kpi_dashboard.post_json", side_effect=OSError("External source skipped.")),
            patch("kpi_dashboard.PdfReader", self._reader("2026 الربع الثالث15", self.LAYOUT)),
        ):
            service._extract_live_sources("2026-12-02T10:00:00+03:00")

        facts = service.facts_for("KPI_35")
        self.assertEqual(len(facts), 11)
        self.assertEqual(facts[-1]["SourceURL"], self.URL)
        status = next(item for item in service.snapshot()["kpis"] if item["id"] == "KPI_35")
        self.assertEqual(status["refreshStatus"], "green")
        self.assertEqual(status["frequency"], "Quarterly")
        self.assertEqual(status["latestObservation"], "2026-09-30")
        self.assertTrue(status["liveExtractionConfigured"])

    def test_workbook_holds_the_quarterly_history_from_2024(self) -> None:
        facts = [fact for fact in workbook_data(WORKBOOK_PATH)["facts"] if fact["KPI_ID"] == "KPI_35"]
        self.assertEqual(len(facts), 11)
        self.assertEqual((facts[0]["PeriodStart"], facts[0]["Value"]), ("2024-01-01", 1_456_043.0))
        self.assertEqual((facts[-1]["PeriodEnd"], facts[-1]["Value"]), ("2026-09-30", 1_905_306.0))

        service = MartService(WORKBOOK_PATH, refresh_minutes=60)
        status = next(item for item in service.snapshot()["kpis"] if item["id"] == "KPI_35")
        self.assertEqual(status["observationCount"], 11)
        self.assertEqual(status["name"], "Commercial registrations (total)")
        exported = load_workbook(BytesIO(service.export_bytes()), data_only=True)
        try:
            self.assertEqual(exported["KPI_35_Commercial_Registrations"].max_row, 12)
        finally:
            exported.close()


class GastatTotalExportsTests(unittest.TestCase):
    def test_end_use_categories_are_summed_per_month(self) -> None:
        def item(category, period, value):
            return {"values": {"OBS_VALUE": {"sum": value}}, "keys": {"ENDU_EN": category, "YEAR_MONTH": period}}
        payload = {"aggs": [item("Other", "2026 / 07", 1_000_000_000), item("Final Consumption", "2026 / 07", 2_000_000_000),
                            {"values": {"OBS_VALUE": {"sum": 9}}, "keys": {"YEAR_MONTH": "2026 / 07"}}], "pageTotal": 1}
        rows = extract_total_exports(payload, "u")
        self.assertEqual([(r["PeriodStart"], r["Value"], r["KPI_ID"]) for r in rows], [("2026-07-01", 3000.0, "KPI_12")])


class GastatItrSourceTests(unittest.TestCase):
    def test_source_page_is_reported_separately_from_extraction_route(self) -> None:
        catalog = [{"KPI_ID": "KPI_08"}, {"KPI_ID": "KPI_11"}]
        sources = {}
        apply_configured_source_metadata(catalog, sources)
        self.assertEqual(catalog[0]["SourceURL"], GASTAT_KPI08_SOURCE_PAGE)
        self.assertEqual(sources["KPI_08"]["PrimarySourceURL"], GASTAT_KPI08_SOURCE_PAGE)
        self.assertEqual(sources["KPI_08"]["ExtractedDataURL"], ITR_WORKBOOK_URL)
        self.assertEqual(catalog[1]["SourceURL"], GASTAT_KPI08_SOURCE_PAGE)
        self.assertEqual(sources["KPI_11"]["PrimarySourceURL"], GASTAT_KPI08_SOURCE_PAGE)
        self.assertEqual(sources["KPI_11"]["ExtractedDataURL"], ITR_WORKBOOK_URL)

    def test_it_extracts_oil_export_value_from_monthly_itr(self) -> None:
        workbook = Workbook()
        workbook.active.title = "1.1"
        exports = workbook.create_sheet("1.2")
        row = ["2026*", None, "January", 120.0, None, None, None, 540.0, None, None, None, 20.0]
        exports.append(row)
        end_use = workbook.create_sheet("7.2")
        end_use.cell(row=4, column=1, value="Imports")
        end_use.cell(row=5, column=1, value="Year")
        end_use.cell(row=6, column=1, value="Month")
        content = BytesIO()
        workbook.save(content)

        result = extract_trade(content.getvalue(), "itr-url")

        self.assertEqual(len(result["KPI_11"]), 1)
        fact = result["KPI_11"][0]
        self.assertEqual((fact["PeriodStart"], fact["Value"], fact["Unit"]),
                         ("2026-01-01", 540.0, "SAR million"))
        self.assertEqual(fact["SourceURL"], "itr-url")
        self.assertEqual(fact["ObservationStatus"], "Preliminary")

        kpi08_facts = result["KPI_08"]
        self.assertEqual(
            [
                (fact["PeriodStart"], fact["Value"], fact["SourceTable"])
                for fact in kpi08_facts
            ],
            [
                ("2026-01-01", 120.0, "GASTAT ITR 1.2 - national non-oil exports"),
                ("2026-01-01", 20.0, "GASTAT ITR 1.2 - re-exports"),
            ],
        )
        self.assertEqual(
            [fact["SourceTable"] for fact in result["KPI_08_Components"]],
            [fact["SourceTable"] for fact in kpi08_facts],
        )
        self.assertTrue(all(fact["ObservationStatus"] == "Preliminary" for fact in kpi08_facts))

    def test_newest_monthly_itr_workbook_is_selected(self) -> None:
        page = (
            '<a href="/documents/20117/2435267/ITR+Jun+2026.xlsx/aaa?t=1">x</a>'
            '<a href="/documents/20117/2435267/ITR_non_oil_Sep2026.xlsx/bbb?t=2">x</a>'
            '<a href="/documents/20117/2435267/ITR_Aug+2026.xlsx/ccc?t=3">x</a>'
            '<a href="/documents/20117/2435267/ITR+Aug+2026+AR.pdf/ddd?t=4">x</a>'
            '<a href="/documents/20117/2435267/ITR_Oct_-2025_AR-EN_%283%29.xlsx_fixed_1/eee?t=5">x</a>'
        ).encode()
        self.assertEqual(
            latest_itr_workbook_url(page),
            "https://www.stats.gov.sa/documents/20117/2435267/ITR_Aug+2026.xlsx/ccc?t=3",
        )

    def test_page_without_monthly_itr_workbook_is_rejected(self) -> None:
        with self.assertRaises(ValueError):
            latest_itr_workbook_url(b'<a href="/documents/20117/2435267/ITR_non_oil_Sep2026.xlsx/x">x</a>')


class GastatBusinessConfidenceTests(unittest.TestCase):
    def test_merged_workbook_keeps_bci_facts_and_kpi_16_1(self) -> None:
        facts = workbook_data(WORKBOOK_PATH)["facts"]
        bci_facts = [fact for fact in facts if fact["KPI_ID"] == "KPI_21"]

        self.assertEqual(len(bci_facts), 364)
        self.assertEqual(sum("Index Value" in fact["SourceTable"] for fact in bci_facts), 184)
        self.assertEqual(
            sum("Monthly Rate of Change" in fact["SourceTable"] for fact in bci_facts),
            180,
        )
        self.assertTrue(any(fact["KPI_ID"] == "KPI_16_1" for fact in facts))
        workbook = load_workbook(WORKBOOK_PATH, read_only=False, data_only=True)
        try:
            self.assertIn("21_KPI", workbook.sheetnames)
            self.assertEqual(
                workbook["21_KPI"].tables["tbl_KPI_21_Business_Confidence"].ref,
                "A4:M368",
            )
        finally:
            workbook.close()

    def test_selects_latest_monthly_workbook_from_publication_page(self) -> None:
        page = b"""
        <!-- PUBLICATION ACCORDION ITEM -->
        <span>Business Confidence Index for September 2026</span>
        <a href="/documents/20117/2435267/Business_Confidence_Index.xlsx/sep?t=1"></a>
        <!-- PUBLICATION ACCORDION ITEM -->
        <span>Business Confidence Index for October 2026</span>
        <a href="/documents/20117/2435267/Business_Confidence_Index.xlsx/oct?t=2"></a>
        """
        self.assertEqual(
            latest_bci_workbook_url(page),
            "https://www.stats.gov.sa/documents/20117/2435267/Business_Confidence_Index.xlsx/oct?t=2",
        )

    def test_extracts_index_and_percent_change_as_distinct_facts(self) -> None:
        from datetime import datetime

        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "2"
        for _ in range(7):
            sheet.append([None, None, None, None])
        sheet.append([None, None, datetime(2026, 9, 1), datetime(2026, 10, 1)])
        sheet.append([None, "Overall Business Confidence Index", 55.5, 56.0])
        sheet.append([None, "Business Confidence Index for the Industry Sector", 54.0, "53.5*"])
        change_sheet = workbook.create_sheet("3")
        for _ in range(7):
            change_sheet.append([None, None, None, None])
        change_sheet.append([None, None, datetime(2026, 9, 1), datetime(2026, 10, 1)])
        change_sheet.append([None, "Overall Business Confidence Index", "-", 0.015])
        change_sheet.append([None, "Business Confidence Index for the Industry Sector", "-", -0.02])
        content = BytesIO()
        workbook.save(content)

        facts = extract_business_confidence(content.getvalue(), "https://example/bci.xlsx")

        self.assertEqual(len(facts), 6)
        overall = next(fact for fact in facts if "Overall" in fact["SourceTable"])
        preliminary = next(fact for fact in facts if fact["ObservationStatus"] == "Preliminary")
        overall_change = next(
            fact for fact in facts
            if "Overall" in fact["SourceTable"] and "Monthly Rate of Change" in fact["SourceTable"]
        )
        self.assertEqual(overall["PeriodStart"], "2026-09-01")
        self.assertEqual(overall["Value"], 55.5)
        self.assertEqual(overall["Unit"], "index points")
        self.assertEqual(preliminary["Value"], 53.5)
        self.assertEqual(overall_change["PeriodStart"], "2026-10-01")
        self.assertEqual(overall_change["Value"], 1.5)
        self.assertEqual(overall_change["Unit"], "percent")
        self.assertTrue(all(fact["KPI_ID"] == "KPI_21" for fact in facts))
        self.assertEqual(len({fact["SourceTable"] for fact in facts}), 4)

    def test_metadata_uses_gastat_page_and_monthly_frequency(self) -> None:
        catalog = [{"KPI_ID": "KPI_21"}]
        sources = {"KPI_21": {"ExtractedDataURL": "https://example/bci.xlsx"}}

        apply_configured_source_metadata(catalog, sources)

        self.assertEqual(catalog[0]["Source"], "General Authority for Statistics (GASTAT)")
        self.assertEqual(catalog[0]["SourceURL"], GASTAT_BCI_SOURCE_PAGE)
        self.assertEqual(catalog[0]["Frequency_or_TimeFrame"], "Monthly")
        self.assertEqual(sources["KPI_21"]["PrimarySourceURL"], GASTAT_BCI_SOURCE_PAGE)
        self.assertEqual(sources["KPI_21"]["ExtractedDataURL"], "https://example/bci.xlsx")


class GastatOperatingSurplusTests(unittest.TestCase):
    SBS_URL = "https://www.stats.gov.sa/documents/20117/2435267/Structural+Business+Statistics+2025.xlsx/uuid?t=1"

    @staticmethod
    def _sbs_workbook(
        *, year=2025, total=20.0, section_b=15.0, unit="Thousand SR", series_shift=0.0, decoys=False,
        with_series=True, series_total_2024=17.0,
    ) -> bytes:
        """A workbook shaped like GASTAT's: sheet 6 for the latest year and a time-series sheet for 2024 and 2025."""
        workbook = Workbook()
        first = workbook.active
        first.title = "1"
        if decoys:
            first.append([])
            first.append([])
            first.append(["إجمالي تكوين رأس المال الثابت"])
            first.append([f"Gross Fixed Capital Formation by Economic Activity {year}"])
            growth = workbook.create_sheet("5.1")
            growth.append([None])
            growth.append([None])
            growth.append(["النمو السنوي لفائض التشغيل"])
            growth.append([f"Annual Growth of Operating Surplus by Economic Activity and Size {year}"])
        sheet = workbook.create_sheet("6" if not decoys else "5")
        sheet.append([])
        sheet.append([])
        sheet.append(["فائض التشغيل حسب النشاط الاقتصادي وحجم المنشأة"])
        sheet.append([f"Operating Surplus by Economic Activity and Size {year}"])
        sheet.append([f"( آلاف الريالات    {unit})"])
        sheet.append([])
        sheet.append(["الرمز", "النشاط", "*منشآت", "كبيرة", "الإجمالي", "Economic activity", "Code"])
        sheet.append([None, None, "Micro, small and medium establishments*", "Large establishments**", "Total"])
        sheet.append(["ب", "التعدين", 5.0, 10.0, section_b, "Mining", "B"])
        sheet.append(["5", "الفحم", 2.0, "-", 2.0, "Coal", "5"])
        sheet.append(["6", "النفط", 3.0, 10.0, 13.0, "Oil", "6"])
        sheet.append(["ج", "الصناعة", 1.0, 4.0, 5.0, "Manufacturing", "C"])
        sheet.append(["10", "الغذاء", 1.0, 4.0, 5.0, "Food", "10"])
        sheet.append(["الإجمالي", None, 6.0, 14.0, total, "Total"])
        sheet.append(["*منشآت متناهية الصغر"])
        if with_series:
            series = workbook.create_sheet("11")
            series.append([])
            series.append(["السلسلة الزمنية لفائض التشغيل"])
            series.append(["Time Series of Operating Surplus by Economic Activity and Establishment Size"])
            series.append([f"( آلاف الريالات    {unit})"])
            series.append([])
            series.append(["الرمز", "النشاط", 2024, None, None, 2025, None, None, "Economic activity", "Code"])
            series.append([None, None, "*", "**", "الإجمالي", "*", "**", "الإجمالي"])
            series.append([None, None, "Micro", "Large", "Total", "Micro", "Large", "Total"])
            series.append(["ب", "التعدين", 4.0, 8.0, 12.0, 5.0, 10.0 + series_shift, 15.0 + series_shift, "Mining", "B"])
            series.append(["5", "الفحم", 1.0, "-", 1.0, 2.0, "-", 2.0, "Coal", "5"])
            series.append(["6", "النفط", 3.0, 8.0, 11.0, 3.0, 10.0 + series_shift, 13.0 + series_shift, "Oil", "6"])
            series.append(["ج", "الصناعة", 2.0, 3.0, 5.0, 1.0, 4.0, 5.0, "Manufacturing", "C"])
            series.append(["10", "الغذاء", 2.0, 3.0, 5.0, 1.0, 4.0, 5.0, "Food", "10"])
            series.append(
                ["الإجمالي", None, 6.0, 11.0, series_total_2024, 6.0, 14.0 + series_shift, 20.0 + series_shift, "Total"]
            )
        content = BytesIO()
        workbook.save(content)
        return content.getvalue()

    def test_reads_every_year_from_the_workbook_with_the_latest_from_sheet_6(self) -> None:
        facts = extract_gastat_operating_surplus_report(self._sbs_workbook(), self.SBS_URL)

        self.assertEqual([(f["Year"], f["Value"]) for f in facts], [(2024, 17.0), (2025, 20.0)])
        latest = facts[-1]
        self.assertEqual((latest["KPI_ID"], latest["MonthName"], latest["Unit"]), ("KPI_25", "Annual", "thousand SR"))
        self.assertEqual((latest["PeriodStart"], latest["PeriodEnd"]), ("2025-01-01", "2025-12-31"))
        self.assertEqual({f["SourceURL"] for f in facts}, {self.SBS_URL})
        self.assertIn("(sheet 6)", latest["SourceTable"])
        self.assertIn("time series (sheet 11)", facts[0]["SourceTable"])
        self.assertFalse(any("EconomicActivity" in key or "EmployeeSize" in key for key in latest))

    def test_finds_the_sheets_by_title_and_ignores_similar_sheets(self) -> None:
        facts = extract_gastat_operating_surplus_report(self._sbs_workbook(decoys=True), self.SBS_URL)

        self.assertEqual([f["Value"] for f in facts], [17.0, 20.0])
        self.assertIn("(sheet 5)", facts[-1]["SourceTable"])

    def test_rejects_unreconciled_unlabelled_or_mismatched_publications(self) -> None:
        with self.assertRaisesRegex(ValueError, "sections for 2025 do not sum to the Total row"):
            extract_gastat_operating_surplus_report(self._sbs_workbook(total=25.0), self.SBS_URL)
        with self.assertRaisesRegex(ValueError, "divisions of section B for 2025 do not sum"):
            extract_gastat_operating_surplus_report(self._sbs_workbook(section_b=18.0, total=23.0), self.SBS_URL)
        with self.assertRaisesRegex(ValueError, "sections for 2024 do not sum to the Total row"):
            extract_gastat_operating_surplus_report(self._sbs_workbook(series_total_2024=30.0), self.SBS_URL)
        with self.assertRaisesRegex(ValueError, "does not match sheet 6 for 2025"):
            extract_gastat_operating_surplus_report(self._sbs_workbook(series_shift=6.0), self.SBS_URL)
        with self.assertRaisesRegex(ValueError, "does not identify its unit"):
            extract_gastat_operating_surplus_report(self._sbs_workbook(unit="Million SR"), self.SBS_URL)
        with self.assertRaisesRegex(ValueError, "workbook is for 2024"):
            extract_gastat_operating_surplus_report(
                self._sbs_workbook(), self.SBS_URL.replace("Statistics+2025", "Statistics+2024")
            )
        with self.assertRaisesRegex(ValueError, "exactly one 'Operating Surplus"):
            extract_gastat_operating_surplus_report(self._sbs_workbook(with_series=False), self.SBS_URL)
        with self.assertRaisesRegex(ValueError, "not a valid Excel workbook"):
            extract_gastat_operating_surplus_report(b"not a workbook", self.SBS_URL)

    def test_discovery_picks_the_newest_yearly_workbook_and_skips_sector_files(self) -> None:
        page = (
            '<a href="/documents/20117/2435267/Structural_Business_Statistics_2023.xlsx_fixed_1/a?t=1"></a>'
            '<a href="/documents/20117/2435267/Structural+Business+Statistics+2025+EN.pdf/b?t=2"></a>'
            '<a href="/documents/20117/2435267/industrial_activities_during_2024_(1).xlsx_fixed_2/c?t=3"></a>'
            '<a href="/documents/20117/2435267/Structural_Business_Statistics_for_Other_Services_Activities_2026.xlsx/d?t=4"></a>'
            '<a href="/documents/20117/2435267/%E2%80%8F%E2%80%8FStructural+Business+Statistics+2025.xlsx/e?t=5"></a>'
            '<a href="/documents/20117/2435267/Structural_Business_Statistics_2024_%281%29.xlsx_fixed_3/f?t=6"></a>'
        ).encode("utf-8")

        self.assertEqual(
            latest_sbs_workbook_url(page),
            "https://www.stats.gov.sa/documents/20117/2435267/%E2%80%8F%E2%80%8FStructural+Business+Statistics+2025.xlsx/e?t=5",
        )
        with self.assertRaisesRegex(ValueError, "No yearly Structural Business Statistics workbook"):
            latest_sbs_workbook_url(b'<a href="/documents/20117/2435267/Annual.xlsx/x"></a>')

    def test_metadata_registers_the_workbook_source(self) -> None:
        catalog = [{"KPI_ID": "KPI_25"}]
        sources = {}

        apply_configured_source_metadata(catalog, sources)

        self.assertEqual(catalog[0]["Source"], "General Authority for Statistics (GASTAT)")
        self.assertEqual(catalog[0]["SourceURL"], GASTAT_KPI25_SOURCE_PAGE)
        self.assertIn("delta=10&start=1", GASTAT_KPI25_SOURCE_PAGE)
        self.assertEqual(catalog[0]["Frequency_or_TimeFrame"], "Yearly")
        self.assertIn(GASTAT_KPI25_SOURCE_PAGE, catalog[0]["API_or_DataRoute"])
        self.assertNotIn("api.stats.gov.sa", catalog[0]["API_or_DataRoute"])
        self.assertEqual(catalog[0]["ExtractionStatus"], "Live workbook extraction configured")
        self.assertEqual(sources["KPI_25"]["ExtractedDataURL"], GASTAT_KPI25_SOURCE_PAGE)

    def test_baseline_holds_only_the_workbook_years_2019_to_2025(self) -> None:
        data = workbook_data(WORKBOOK_PATH)
        facts = [fact for fact in data["facts"] if fact["KPI_ID"] == "KPI_25"]
        self.assertEqual([fact["Year"] for fact in facts], list(range(2019, 2026)))
        self.assertEqual({fact["Unit"] for fact in facts}, {"thousand SR"})
        self.assertAlmostEqual(facts[0]["Value"], 1843844020.7734766, places=3)
        self.assertAlmostEqual(facts[-1]["Value"], 2542193135.010106, places=3)
        self.assertEqual(
            {fact["SourceURL"] for fact in facts},
            {next(f["SourceURL"] for f in facts)},
        )

        service = MartService(WORKBOOK_PATH, refresh_minutes=60)
        status = next(item for item in service.snapshot()["kpis"] if item["id"] == "KPI_25")
        self.assertEqual(status["frequency"], "Yearly")
        self.assertEqual(status["observationCount"], 7)
        self.assertEqual(status["latestObservation"], "2025-12-31")
        self.assertEqual((status["observedFrom"], status["observedTo"]), ("2019", "2025"))

        exported = load_workbook(BytesIO(service.export_bytes()), data_only=True)
        try:
            sheet = exported["KPI_25_Operating_Surplus"]
            headers = [cell.value for cell in sheet[1]]
            self.assertNotIn("EconomicActivityCode", headers)
            self.assertEqual(sheet.max_row, len(facts) + 1)
        finally:
            exported.close()

    def test_live_refresh_replaces_the_series_from_the_discovered_workbook(self) -> None:
        responses = {
            GASTAT_KPI25_SOURCE_PAGE: f'<a href="{self.SBS_URL}"></a>'.encode("utf-8"),
            self.SBS_URL: self._sbs_workbook(),
        }

        def fake_download(url: str) -> bytes:
            if url not in responses:
                raise OSError("External source skipped in this focused refresh test.")
            return responses[url]

        service = MartService(WORKBOOK_PATH, refresh_minutes=60)
        with (
            patch("kpi_dashboard.download_bytes", side_effect=fake_download),
            patch("kpi_dashboard.post_json", side_effect=OSError("External source skipped.")),
        ):
            service._extract_live_sources("2026-12-01T10:00:00+03:00")

        facts = service.facts_for("KPI_25")
        self.assertEqual([(fact["Year"], fact["Value"]) for fact in facts], [(2024, 17.0), (2025, 20.0)])
        self.assertEqual({fact["SourceURL"] for fact in facts}, {self.SBS_URL})
        status = next(item for item in service.snapshot()["kpis"] if item["id"] == "KPI_25")
        self.assertEqual(status["refreshStatus"], "green")
        self.assertEqual(status["latestObservation"], "2025-12-31")
        route = next(item for item in service._data["catalog"] if item["KPI_ID"] == "KPI_25")["API_or_DataRoute"]
        self.assertIn(self.SBS_URL, route)

    def test_a_failed_extraction_keeps_the_baseline_series(self) -> None:
        service = MartService(WORKBOOK_PATH, refresh_minutes=60)
        with (
            patch("kpi_dashboard.download_bytes", side_effect=OSError("External source skipped.")),
            patch("kpi_dashboard.post_json", side_effect=OSError("External source skipped.")),
        ):
            service._extract_live_sources("2026-12-01T10:00:00+03:00")

        self.assertEqual([fact["Year"] for fact in service.facts_for("KPI_25")], list(range(2019, 2026)))
        status = next(item for item in service.snapshot()["kpis"] if item["id"] == "KPI_25")
        self.assertEqual(status["refreshStatus"], "red")


class GastatStsFileTests(unittest.TestCase):
    def test_source_metadata_uses_listing_page_and_retains_latest_file(self) -> None:
        catalog = [{"KPI_ID": "KPI_13"}]
        sources = {"KPI_13": {"ExtractedDataURL": "https://www.stats.gov.sa/old.xlsx"}}
        apply_configured_source_metadata(catalog, sources)
        self.assertEqual(catalog[0]["SourceURL"], GASTAT_KPI13_SOURCE_PAGE)
        self.assertIn(GASTAT_KPI13_SOURCE_PAGE, catalog[0]["API_or_DataRoute"])
        self.assertEqual(sources["KPI_13"]["PrimarySourceURL"], GASTAT_KPI13_SOURCE_PAGE)
        self.assertEqual(sources["KPI_13"]["ExtractedDataURL"], "https://www.stats.gov.sa/old.xlsx")

    def test_newest_monthly_sts_workbook_is_selected_and_pdfs_skipped(self) -> None:
        page = (
            '<a href="/documents/20117/2435267/STS+July+2026+(1).xlsx/old?t=1">July workbook</a>'
            '<a href="/documents/20117/2435267/STS+August+2026+-+AR.pdf/pdf?t=2">August report</a>'
            '<a href="/documents/20117/2435267/STS+Aug+2026+(1).xlsx/new?t=3">August workbook</a>'
            '<a href="/documents/20117/2435267/STS+Sep+2025.xlsx/older?t=4">Old workbook</a>'
        ).encode()
        self.assertEqual(
            latest_sts_workbook_url(page),
            "https://www.stats.gov.sa/documents/20117/2435267/STS+Aug+2026+(1).xlsx/new?t=3",
        )

    def test_page_without_monthly_sts_workbook_is_rejected(self) -> None:
        page = b'<a href="/documents/20117/2435267/STS+August+2026+AR.pdf/pdf">PDF</a>'
        with self.assertRaises(ValueError):
            latest_sts_workbook_url(page)


class GastatGfcfImportsTests(unittest.TestCase):
    def test_only_gfcf_end_use_is_extracted(self) -> None:
        def item(category, period, value):
            return {"values": {"OBS_VALUE": {"sum": value}}, "keys": {"ENDU_EN": category, "YEAR_MONTH": period}}
        payload = {"aggs": [
            item("Gross Fixed Capital Formation", "2026 / 02", 10_000_000_000),
            item("Final Consumption", "2026 / 02", 99_000_000_000),
            item("Gross Fixed Capital Formation", "2026 / 01", 12_500_000_000),
            {"values": {"OBS_VALUE": {"sum": 1}}},
        ], "pageTotal": 1}
        rows = extract_gfcf_imports(payload, "u")
        self.assertEqual([(r["PeriodStart"], r["Value"], r["KPI_ID"]) for r in rows],
                         [("2026-01-01", 12500.0, "KPI_07"), ("2026-02-01", 10000.0, "KPI_07")])

    def test_missing_category_is_rejected(self) -> None:
        with self.assertRaises(ValueError):
            extract_gfcf_imports({"aggs": [], "pageTotal": 1}, "u")


class GastatImportsTests(unittest.TestCase):
    def test_monthly_totals_are_converted_to_sar_million_and_sorted(self) -> None:
        payload = {"aggs": [
            {"values": {"OBS_VALUE": {"sum": 2_500_000_000.0}}, "keys": {"YEAR_MONTH": "2026 / 02"}},
            {"values": {"OBS_VALUE": {"sum": 1_000_000_000}}, "keys": {"YEAR_MONTH": "2025 / 12"}},
            {"values": {"OBS_VALUE": {"sum": 3_500_000_000.0}}},
        ], "page": 0, "pageTotal": 1}
        rows = extract_imports_cpc(payload, "https://database.stats.gov.sa/x")
        self.assertEqual([(r["PeriodStart"], r["Value"], r["KPI_ID"]) for r in rows],
                         [("2025-12-01", 1000.0, "KPI_05"), ("2026-02-01", 2500.0, "KPI_05")])

    def test_empty_or_paged_response_is_rejected(self) -> None:
        with self.assertRaises(ValueError):
            extract_imports_cpc({"aggs": [], "pageTotal": 1}, "u")
        with self.assertRaises(ValueError):
            extract_imports_cpc({"aggs": [], "pageTotal": 2}, "u")


class RefreshLogTests(unittest.TestCase):
    def test_builds_summary_and_entries_from_latest_snapshot(self) -> None:
        log = build_refresh_log(
            {
                "lastRefresh": "2026-11-04T08:00:00+03:00",
                "lastError": None,
                "kpis": [
                    {
                        "id": "KPI_17",
                        "name": "PMI",
                        "refreshStatus": "green",
                        "refreshLabel": "Live extraction succeeded",
                        "observationCount": 12,
                        "latestObservation": "2026-10-31",
                        "refreshNote": "Extracted successfully",
                        "lastChecked": "2026-11-04T08:00:00+03:00",
                    },
                    {
                        "id": "KPI_18",
                        "name": "POS",
                        "refreshStatus": "red",
                        "refreshLabel": "Live extraction failed",
                        "observationCount": 0,
                        "refreshNote": "Source timed out",
                    },
                    {
                        "id": "KPI_14",
                        "name": "CDS",
                        "refreshStatus": "paused",
                        "refreshLabel": "Paused by request",
                        "observationCount": 468,
                        "latestObservation": "2026-11-16",
                    },
                ],
            },
            "2026-11-04T08:01:00+03:00",
        )
        self.assertEqual(log["summary"], {
            "kpiCount": 3,
            "successCount": 1,
            "pausedCount": 1,
            "failedCount": 1,
        })
        self.assertEqual(log["entries"][0]["timestamp"], "2026-11-04T08:00:00+03:00")
        self.assertEqual(log["entries"][1]["detail"], "Source timed out")
        self.assertEqual(log["entries"][1]["timestamp"], "2026-11-04T08:00:00+03:00")

    def test_archives_every_workflow_run_and_indexes_newest_first(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            history = Path(directory)
            older_log = {
                "generatedAt": "2026-11-11T08:00:00+03:00",
                "summary": {"kpiCount": 16, "successCount": 14, "failedCount": 2},
                "entries": [{"kpiId": "KPI_17", "status": "green"}],
            }
            newer_log = {
                "generatedAt": "2026-11-11T09:00:00+03:00",
                "summary": {"kpiCount": 16, "successCount": 15, "failedCount": 1},
                "entries": [{"kpiId": "KPI_17", "status": "green"}],
            }
            older = archive_refresh_run(history, older_log, "101", "51", "1", "schedule")
            newer = archive_refresh_run(history, newer_log, "102", "52", "1", "push")
            repeated = archive_refresh_run(history, older_log, "101", "51", "1", "schedule")
            retry_log = {
                **older_log,
                "generatedAt": "2026-11-11T08:30:00+03:00",
            }
            retry = archive_refresh_run(history, retry_log, "101", "51", "2", "schedule")

            index = json.loads((history / "index.json").read_text(encoding="utf-8"))
            self.assertEqual(
                [(run["runId"], run["attempt"]) for run in index["runs"]],
                [("102", "1"), ("101", "2"), ("101", "1")],
            )
            self.assertEqual(older["event"], "schedule")
            self.assertEqual(newer["event"], "push")
            self.assertEqual(repeated, older)
            self.assertEqual(retry["attempt"], "2")
            self.assertEqual(
                json.loads((history / older["url"]).read_text(encoding="utf-8"))["log"],
                older_log,
            )


class DailyArchiveTests(unittest.TestCase):
    def test_failed_kpi_keeps_the_timestamp_of_its_last_successful_extraction(self) -> None:
        def entry(kpi_id, label, timestamp):
            return {"kpiId": kpi_id, "label": label, "timestamp": timestamp}

        ok, failed = "Live extraction succeeded", "Live extraction failed"
        with tempfile.TemporaryDirectory() as directory:
            history = Path(directory)
            for run_id, generated, entries in (
                ("1", "2026-12-01T08:00:00+03:00", [entry("KPI_08", ok, "2026-12-01T08:00:00+03:00"),
                                                    entry("KPI_15", ok, "2026-12-01T08:00:00+03:00")]),
                ("2", "2026-12-01T09:00:00+03:00", [entry("KPI_08", ok, "2026-12-01T09:00:00+03:00"),
                                                    entry("KPI_15", failed, "2026-12-01T09:00:00+03:00")]),
                ("3", "2026-12-01T10:00:00+03:00", [entry("KPI_08", failed, "2026-12-01T10:00:00+03:00"),
                                                    entry("KPI_15", failed, "2026-12-01T10:00:00+03:00"),
                                                    entry("KPI_10", "Excluded by request", "2026-12-01T10:00:00+03:00")]),
            ):
                archive_refresh_run(
                    history,
                    {"generatedAt": generated, "summary": {"kpiCount": len(entries)}, "entries": entries},
                    run_id, run_id, "1", "schedule",
                )
            snapshot = {
                "lastRefresh": "2026-12-02T10:00:00+03:00",
                "kpis": [
                    {"id": "KPI_03", "refreshLabel": ok, "lastChecked": "2026-12-02T10:00:00+03:00"},
                    {"id": "KPI_08", "refreshLabel": failed, "lastChecked": "2026-12-02T10:00:00+03:00"},
                    {"id": "KPI_15", "refreshLabel": failed, "lastChecked": "2026-12-02T10:00:00+03:00"},
                    {"id": "KPI_10", "refreshLabel": "Excluded by request", "lastChecked": "2026-12-02T10:00:00+03:00"},
                ],
            }

            add_last_extracted(snapshot, history)

        extracted = {kpi["id"]: kpi["lastExtracted"] for kpi in snapshot["kpis"]}
        self.assertEqual(extracted, {
            "KPI_03": "2026-12-02T10:00:00+03:00",
            "KPI_08": "2026-12-01T09:00:00+03:00",
            "KPI_15": "2026-12-01T08:00:00+03:00",
            "KPI_10": None,
        })

    def test_last_extracted_is_none_without_refresh_history(self) -> None:
        snapshot = {"kpis": [{"id": "KPI_08", "refreshLabel": "Live extraction failed"}]}
        with tempfile.TemporaryDirectory() as directory:
            add_last_extracted(snapshot, Path(directory))
        self.assertIsNone(snapshot["kpis"][0]["lastExtracted"])

    def test_creates_one_immutable_snapshot_per_riyadh_date(self) -> None:
        import gzip

        with tempfile.TemporaryDirectory() as directory:
            archive_dir = Path(directory)
            status = {"kpis": [{"id": "KPI_17"}]}
            facts = [{"KPI_ID": "KPI_17", "Value": 10}]
            first = archive_daily_snapshot(
                archive_dir, status, facts, "2026-11-11T10:07:00+03:00"
            )
            path = archive_dir / "2026-11-11.json.gz"
            with gzip.open(path, "rt", encoding="utf-8") as file:
                archived = json.load(file)
            second = archive_daily_snapshot(
                archive_dir, status, [{"KPI_ID": "KPI_17", "Value": 99}],
                "2026-11-11T15:00:00+03:00",
            )

            self.assertTrue(first["created"])
            self.assertEqual(archived["facts"], facts)
            self.assertFalse(second["created"])
            with gzip.open(path, "rt", encoding="utf-8") as file:
                self.assertEqual(json.load(file)["facts"], facts)

            index = json.loads((archive_dir / "index.json").read_text(encoding="utf-8"))
            self.assertEqual(len(index["snapshots"]), 1)
            self.assertEqual(index["snapshots"][0]["factCount"], 1)

    def test_indexes_snapshots_in_newest_first_order(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            archive_dir = Path(directory)
            for timestamp in (
                "2026-11-10T10:07:00+03:00",
                "2026-11-11T10:07:00+03:00",
            ):
                archive_daily_snapshot(archive_dir, {"kpis": []}, [], timestamp)

            index = json.loads((archive_dir / "index.json").read_text(encoding="utf-8"))
            self.assertEqual(
                [item["date"] for item in index["snapshots"]],
                ["2026-11-11", "2026-11-10"],
            )

    @patch.dict("publish_static.LEGACY_KPI_IDS", {"KPI_01": "KPI_17", "KPI_02": "KPI_18"})
    def test_loads_latest_successful_facts_when_newer_archive_is_red(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            archive_dir = Path(directory)
            last_good_fact = {"KPI_ID": "KPI_02", "PeriodEnd": "2026-11-07", "Value": 250}
            archive_daily_snapshot(
                archive_dir,
                {"kpis": [{"id": "KPI_02", "refreshStatus": "green", "observationCount": 1}]},
                [last_good_fact],
                "2026-11-14T10:07:00+03:00",
            )
            archive_daily_snapshot(
                archive_dir,
                {"kpis": [{"id": "KPI_18", "refreshStatus": "red", "observationCount": 0}]},
                [],
                "2026-11-15T10:07:00+03:00",
            )

            facts = last_successful_archive_facts(archive_dir, {"KPI_18"})

            self.assertEqual(facts, [{**last_good_fact, "KPI_ID": "KPI_18"}])

    @patch.dict("publish_static.LEGACY_KPI_IDS", {"KPI_01": "KPI_17", "KPI_02": "KPI_18"})
    def test_migrates_legacy_ids_in_daily_archives_and_refresh_history(self) -> None:
        import gzip

        with tempfile.TemporaryDirectory() as directory:
            docs_dir = Path(directory)
            archive_dir = docs_dir / "archive"
            history_dir = docs_dir / "refresh-history"
            archive_daily_snapshot(
                archive_dir,
                {"kpis": [{"id": "KPI_01"}, {"id": "KPI_02"}, {"id": "KPI_28"}], "notice": "KPI 28"},
                [{"KPI_ID": "KPI_01"}, {"KPI_ID": "KPI_02"}, {"KPI_ID": "KPI_28"}],
                "2026-11-11T10:07:00+03:00",
            )
            history_dir.mkdir()
            history_path = history_dir / "old-run.json"
            history_path.write_text(
                json.dumps({
                    "run": {},
                    "log": {
                        "entries": [
                            {"kpiId": "KPI_01"},
                            {"kpiId": "KPI_02"},
                            {"kpiId": "KPI_28"},
                        ],
                    },
                }),
                encoding="utf-8",
            )

            migrate_legacy_static_ids(docs_dir)

            with gzip.open(archive_dir / "2026-11-11.json.gz", "rt", encoding="utf-8") as file:
                archived = json.load(file)
            history = json.loads(history_path.read_text(encoding="utf-8"))
            self.assertEqual(
                [kpi["id"] for kpi in archived["status"]["kpis"]],
                ["KPI_17", "KPI_18", "KPI_39"],
            )
            self.assertEqual(archived["status"]["notice"], "KPI 39")
            self.assertEqual(
                [fact["KPI_ID"] for fact in archived["facts"]],
                ["KPI_17", "KPI_18", "KPI_39"],
            )
            self.assertEqual(
                [entry["kpiId"] for entry in history["log"]["entries"]],
                ["KPI_17", "KPI_18", "KPI_39"],
            )

    def test_treats_paused_archive_as_retained_facts(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            archive_dir = Path(directory)
            retained_fact = {"KPI_ID": "KPI_14", "PeriodEnd": "2026-11-16", "Value": 67.61}
            archive_daily_snapshot(
                archive_dir,
                {"kpis": [{"id": "KPI_14", "refreshStatus": "paused", "observationCount": 468}]},
                [retained_fact],
                "2026-11-17T10:07:00+03:00",
            )

            facts = last_successful_archive_facts(archive_dir, {"KPI_14"})

            self.assertEqual(facts, [retained_fact])

    @patch.dict("publish_static.LEGACY_KPI_IDS", {"KPI_01": "KPI_17", "KPI_02": "KPI_18"})
    def test_uses_current_published_dataset_for_pre_refresh_archive(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            data_dir = Path(directory) / "data"
            published_status = {
                "generatedAt": "2026-11-11T10:07:00+03:00",
                "kpis": [
                    {"id": "KPI_01", "name": "PMI"},
                    {"id": "KPI_02", "name": "POS", "historicalHistoryComplete": True},
                ],
            }
            published_facts = [
                {"KPI_ID": "KPI_01", "Value": 10},
                {"KPI_ID": "KPI_02", "Value": 20},
            ]
            responses = {
                "https://muhannadfallatah.github.io/gfcf-and-fdi-sources-pulse/data/status.json":
                    json.dumps(published_status).encode("utf-8"),
                "https://muhannadfallatah.github.io/gfcf-and-fdi-sources-pulse/data/facts.json":
                    json.dumps({"count": len(published_facts), "data": published_facts}).encode("utf-8"),
            }
            status, facts, published = load_pre_refresh_snapshot(
                data_dir,
                {"generatedAt": "fallback"},
                [{"KPI_ID": "KPI_17", "Value": 20}],
                fetch=lambda url: responses[url],
            )

            self.assertEqual([kpi["id"] for kpi in status["kpis"]], ["KPI_17", "KPI_18"])
            self.assertTrue(status["kpis"][1]["historicalHistoryComplete"])
            self.assertEqual([fact["KPI_ID"] for fact in facts], ["KPI_17", "KPI_18"])
            self.assertTrue(published)

    def test_falls_back_to_newest_daily_archive_before_stale_local_data(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            docs = Path(directory)
            data_dir = docs / "data"
            data_dir.mkdir()
            (data_dir / "status.json").write_text(json.dumps({"kpis": [{"id": "KPI_17"}]}), encoding="utf-8")
            (data_dir / "facts.json").write_text(
                json.dumps({"count": 1, "data": [{"KPI_ID": "KPI_17", "Value": 1}]}), encoding="utf-8"
            )
            for stamp, value in (("2026-12-01T10:00:00+03:00", 5), ("2026-12-02T10:00:00+03:00", 9)):
                archive_daily_snapshot(
                    docs / "archive",
                    {"kpis": [{"id": "KPI_15"}]},
                    [{"KPI_ID": "KPI_15", "Value": value}],
                    stamp,
                )

            def unavailable(_url: str) -> bytes:
                raise OSError("site unavailable")

            with self.assertWarns(RuntimeWarning):
                status, facts, published = load_pre_refresh_snapshot(data_dir, {}, [], fetch=unavailable)

        self.assertEqual([kpi["id"] for kpi in status["kpis"]], ["KPI_15"])
        self.assertEqual(facts, [{"KPI_ID": "KPI_15", "Value": 9}])
        self.assertFalse(published)

    @patch.dict("publish_static.LEGACY_KPI_IDS", {"KPI_01": "KPI_17", "KPI_02": "KPI_18"})
    def test_falls_back_to_local_data_when_site_unavailable(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            data_dir = root / "data"
            data_dir.mkdir()
            status = {
                "generatedAt": "2026-11-10T10:07:00+03:00",
                "kpis": [{"id": "KPI_01"}, {"id": "KPI_02"}],
            }
            facts = [{"KPI_ID": "KPI_01", "Value": 10}, {"KPI_ID": "KPI_02", "Value": 20}]
            (data_dir / "status.json").write_text(json.dumps(status), encoding="utf-8")
            (data_dir / "facts.json").write_text(
                json.dumps({"count": len(facts), "data": facts}),
                encoding="utf-8",
            )

            def unavailable(_url: str) -> bytes:
                raise OSError("site unavailable")

            with self.assertWarns(RuntimeWarning):
                archived_status, archived_facts, published = load_pre_refresh_snapshot(
                    data_dir,
                    {"generatedAt": "fallback"},
                    [],
                    fetch=unavailable,
                )

            self.assertFalse(published)
            self.assertEqual(
                [kpi["id"] for kpi in archived_status["kpis"]],
                ["KPI_17", "KPI_18"],
            )
            self.assertEqual(
                [fact["KPI_ID"] for fact in archived_facts],
                ["KPI_17", "KPI_18"],
            )


class ChangeStatusTests(unittest.TestCase):
    def test_compares_latest_value_with_previous_value(self) -> None:
        old_values = [
            {"value": 1, "unit": "SAR", "sourceTable": "A"},
            {"value": 2, "unit": "SAR", "sourceTable": "B"},
        ]
        previous = {"kpis": [{"id": "KPI_01", "latestValues": old_values}]}
        current = {"kpis": [{"id": "KPI_01", "latestValues": [
            {"value": 2.0, "unit": "SAR", "sourceTable": "B"},
            {"value": 1.0, "unit": "SAR", "sourceTable": "A"},
        ]}]}
        add_change_status(current, previous)
        kpi = current["kpis"][0]
        self.assertEqual(kpi["changeStatus"], "No Update")
        self.assertEqual(kpi["previousValues"], old_values)
        kpi["latestValues"][0]["value"] = 3
        add_change_status(current, previous)
        self.assertEqual(kpi["changeStatus"], "Updated")

    def test_status_is_unavailable_without_a_previous_value(self) -> None:
        current = {"kpis": [{"id": "KPI_01", "latestValues": [{"value": 1, "unit": "SAR", "sourceTable": "A"}]}]}
        add_change_status(current, None)
        self.assertIsNone(current["kpis"][0]["changeStatus"])
        self.assertEqual(current["kpis"][0]["previousValues"], [])
        add_change_status(current, {"kpis": [{"id": "KPI_01", "latestValues": []}]})
        self.assertIsNone(current["kpis"][0]["changeStatus"])


class DataSaudiCapexTests(unittest.TestCase):
    def test_metadata_uses_public_finances_page_and_api(self) -> None:
        catalog = [{"KPI_ID": "KPI_16"}]
        sources = {}
        apply_configured_source_metadata(catalog, sources)
        self.assertEqual(catalog[0]["Source"], "DataSaudi (Ministry of Finance)")
        self.assertEqual(catalog[0]["SourceURL"], DATASAUDI_CAPEX_PAGE)
        self.assertEqual(sources["KPI_16"]["PrimarySourceURL"], DATASAUDI_CAPEX_PAGE)
        self.assertEqual(sources["KPI_16"]["ExtractedDataURL"], DATASAUDI_CAPEX_URL)
        self.assertEqual(catalog[0]["Frequency_or_TimeFrame"], "Quarterly")

    def test_extracts_only_quarterly_capital_expenditure_and_converts_units(self) -> None:
        payload = {
            "columns": ["Quarter ID", "Quarter", "Type ID", "Type", "SAR Billions"],
            "page": {"total": 5},
            "data": [
                {"Quarter ID": 20261, "Quarter": "2026-Q1", "Type ID": 1, "Type": "Oil Revenues", "SAR Billions": 300.0},
                {"Quarter ID": 20261, "Quarter": "2026-Q1", "Type ID": 3, "Type": "Current Expenditures", "SAR Billions": 250.0},
                {"Quarter ID": 20261, "Quarter": "2026-Q1", "Type ID": 4, "Type": "Capital Expenditures", "SAR Billions": 43.433},
                {"Quarter ID": 20262, "Quarter": "2026-Q2", "Type ID": 4, "Type": "Capital Expenditures", "SAR Billions": 46.226},
                {"Quarter ID": 20263, "Quarter": "2026-Q3", "Type ID": 5, "Type": "Deficit Surplus (Actual)", "SAR Billions": 20.0},
            ],
        }
        rows = extract_datasaudi_capex(json.dumps(payload).encode())
        self.assertEqual(
            [(row["PeriodStart"], row["PeriodEnd"], row["Value"], row["Unit"]) for row in rows],
            [
                ("2026-01-01", "2026-03-31", 43433.0, "SAR million"),
                ("2026-04-01", "2026-06-30", 46226.0, "SAR million"),
            ],
        )
        self.assertEqual(rows[0]["SourceURL"], DATASAUDI_CAPEX_PAGE)

    def test_rejects_incomplete_api_response(self) -> None:
        payload = {
            "columns": ["Quarter", "Type ID", "Type", "SAR Billions"],
            "page": {"total": 1},
            "data": [],
        }
        with self.assertRaises(ValueError):
            extract_datasaudi_capex(json.dumps(payload).encode())


class MOFCapexTests(unittest.TestCase):
    @staticmethod
    def _workbook(
        rows: list[tuple[object, ...]],
    ) -> bytes:
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Expenditures "
        sheet.append(["Quarterly Budget Performance Report"])
        sheet.append(["Expenditures*", "Total", "Q2", "Q1", "Expenditures*"])
        sheet.append(["", "", 2024, 2024, ""])
        for row in rows:
            sheet.append(row)
        content = BytesIO()
        workbook.save(content)
        return content.getvalue()

    def test_extracts_quarterly_mof_capital_expenditure(self) -> None:
        source_url = "https://www.mof.gov.sa/sample-quarterly-report.xlsx"
        rows = extract_mof_quarterly_capex(
            self._workbook([
                ("الأصول غير المالية (رأسمالي)", 200000, 155088, 44912, "Non-financial Assets (CAPEX)"),
            ]),
            source_url,
        )
        self.assertEqual(
            [
                (row["KPI_ID"], row["Year"], row["PeriodStart"], row["PeriodEnd"],
                 row["Month"], row["MonthName"], row["Value"], row["Unit"])
                for row in rows
            ],
            [
                ("KPI_16_1", 2024, "2024-01-01", "2024-03-31", None, "Q1", 44912.0, "SAR million"),
                ("KPI_16_1", 2024, "2024-04-01", "2024-06-30", None, "Q2", 155088.0, "SAR million"),
            ],
        )
        self.assertTrue(all(row["SourceURL"] == source_url for row in rows))

    def test_rejects_workbook_without_capital_expenditure_column(self) -> None:
        with self.assertRaisesRegex(ValueError, "missing quarterly capital-expenditure data"):
            extract_mof_quarterly_capex(
                self._workbook([
                    ("Employee compensation", 100000, 50000, 50000, "Compensation of Employees"),
                ]),
                "https://www.mof.gov.sa/sample-quarterly-report.xlsx",
            )

    def test_discovers_latest_quarterly_report_for_each_year(self) -> None:
        page_url = MOF_CAPEX_REPORT_PAGES[2026]
        content = (
            b'<a href="/documents/Q1+2026.xlsx/first?t=1&amp;download=true">Q1</a>'
            b'<a href="/documents/Q3+2026.xlsx/latest?t=2&amp;download=true">Q3</a>'
        )
        reports = mof_quarterly_capex_report_urls(lambda url: content, {2026: page_url})
        self.assertEqual(
            reports,
            [(2026, "https://www.mof.gov.sa/documents/Q3+2026.xlsx/latest?download=true")],
        )

    def test_metadata_registers_mof_as_a_separate_quarterly_kpi(self) -> None:
        catalog = [{"KPI_ID": "KPI_16_1"}]
        sources = {}
        apply_configured_source_metadata(catalog, sources)
        self.assertEqual(catalog[0]["Source"], "Saudi Ministry of Finance (MOF)")
        self.assertEqual(catalog[0]["SourceURL"], MOF_BUDGET_PERFORMANCE_PAGE)
        self.assertEqual(catalog[0]["Frequency_or_TimeFrame"], "Quarterly")
        self.assertIn("Q1 2022", catalog[0]["Access_Caveat"])
        self.assertEqual(sources["KPI_16_1"]["PrimarySourceURL"], MOF_BUDGET_PERFORMANCE_PAGE)
        self.assertEqual(sources["KPI_16_1"]["ExtractedDataURL"], MOF_BUDGET_PERFORMANCE_PAGE)

    def test_source_mart_and_excel_keep_kpi_16_series_separate(self) -> None:
        facts = workbook_data(WORKBOOK_PATH)["facts"]
        quarterly = [row for row in facts if row["KPI_ID"] == "KPI_16"]
        mof_quarterly = [row for row in facts if row["KPI_ID"] == "KPI_16_1"]
        self.assertTrue(quarterly)
        self.assertEqual(len(mof_quarterly), 19)
        self.assertEqual(
            (mof_quarterly[0]["Year"], mof_quarterly[0]["MonthName"],
             mof_quarterly[-1]["Year"], mof_quarterly[-1]["MonthName"]),
            (2022, "Q1", 2026, "Q3"),
        )
        self.assertTrue(all(row["Month"] is None and row["MonthName"].startswith("Q") for row in mof_quarterly))
        self.assertTrue(all(row["Unit"] == "SAR million" for row in mof_quarterly))

        source_workbook = load_workbook(WORKBOOK_PATH, data_only=True)
        self.assertEqual(
            source_workbook["Fact_All"].tables["T_FactAll"].ref,
            f"A1:T{source_workbook['Fact_All'].max_row}",
        )
        self.assertEqual(source_workbook["16_1_KPI"].max_row, 20)
        source_workbook.close()

        service = MartService(WORKBOOK_PATH, refresh_minutes=60)
        workbook = load_workbook(BytesIO(service.export_bytes()), data_only=True)
        self.assertIn("KPI_16_Govt_Capex", workbook.sheetnames)
        self.assertIn("KPI_16_1_MOF_Capex", workbook.sheetnames)
        self.assertEqual(
            list(workbook["KPI_16_1_MOF_Capex"].tables),
            ["tbl_KPI_16_1_MOF_Capex"],
        )
        sheet = workbook["KPI_16_1_MOF_Capex"]
        headers = [cell.value for cell in sheet[1]]
        self.assertIn("KPI_Name", headers)
        self.assertEqual(
            sheet.cell(2, headers.index("KPI_Name") + 1).value,
            KPI_NAMES_EN["KPI_16_1"],
        )
        self.assertEqual(sheet.max_row, 20)

    def test_live_refresh_replaces_only_the_mof_series(self) -> None:
        content = self._workbook([
            ("الأصول غير المالية (رأسمالي)", 190000, 100000, 90000, "Non-financial Assets (CAPEX)"),
        ])
        report_url = "https://www.mof.gov.sa/sample-quarterly-report.xlsx"

        def download(url: str) -> bytes:
            if url == report_url:
                return content
            raise OSError("not mocked")

        service = MartService(WORKBOOK_PATH, refresh_minutes=60)
        with (
            patch("kpi_dashboard.mof_quarterly_capex_report_urls", return_value=[(2024, report_url)]),
            patch("kpi_dashboard.download_bytes", side_effect=download),
            patch("kpi_dashboard.post_json", side_effect=OSError("not mocked")),
        ):
            service.refresh(live=True)

        self.assertEqual(len(service.facts_for("KPI_16")), 39)
        self.assertEqual(
            [(row["Year"], row["MonthName"], row["Value"]) for row in service.facts_for("KPI_16_1")],
            [(2024, "Q1", 90000.0), (2024, "Q2", 100000.0)],
        )


class DataSaudiPmiTests(unittest.TestCase):
    def test_extracts_monthly_pmi_facts(self) -> None:
        payload = {
            "page": {"total": 2},
            "columns": ["Month ID", "Month", "Purchasing Manager Index"],
            "data": [
                {"Month ID": 202609, "Month": "2026-09", "Purchasing Manager Index": 55.26107857},
                {"Month ID": 202608, "Month": "2026-08", "Purchasing Manager Index": 53.75571254},
            ],
        }
        rows = extract_datasaudi_pmi(json.dumps(payload).encode("utf-8"))
        self.assertEqual([row["PeriodStart"] for row in rows], ["2026-08-01", "2026-09-01"])
        self.assertEqual({row["KPI_ID"] for row in rows}, {"KPI_17"})
        self.assertEqual(rows[-1]["Value"], 55.26107857)
        self.assertEqual(rows[-1]["Unit"], "index points")
        self.assertEqual(rows[-1]["SourceURL"], "https://datasaudi.sa/en/#purchasing-manager-index")

    def test_rejects_incomplete_api_response(self) -> None:
        payload = {
            "page": {"total": 2},
            "columns": ["Month", "Purchasing Manager Index"],
            "data": [{"Month": "2026-09", "Purchasing Manager Index": 55.3}],
        }
        with self.assertRaisesRegex(ValueError, "incomplete"):
            extract_datasaudi_pmi(json.dumps(payload).encode("utf-8"))


class InvestingCdsTests(unittest.TestCase):
    def test_tasi_extracts_only_index_indicator(self) -> None:
        payload = {
            "page": {"total": 3},
            "data": [
                {"Month": "2026-09", "Indicator": "Index", "Value": 10440.64},
                {"Month": "2026-09", "Indicator": "Banks", "Value": 999.0},
                {"Month": "2026-08", "Indicator": "Index", "Value": 11127.08},
            ],
        }
        rows = extract_datasaudi_tasi(json.dumps(payload).encode("utf-8"))
        self.assertEqual([row["PeriodStart"] for row in rows], ["2026-08-01", "2026-09-01"])
        self.assertEqual(rows[1]["KPI_ID"], "KPI_15")
        self.assertEqual(rows[1]["Value"], 10440.64)
    def test_extracts_daily_close(self) -> None:
        record = {
            "rowDateTimestamp": "2026-10-29T00:00:00Z", "last_closeRaw": "68.1", "last_openRaw": "69.2",
            "last_maxRaw": "69.3", "last_minRaw": "68.0",
        }
        state = {"props": {"pageProps": {"state": {"historicalDataStore": {"historicalData": {"data": [record]}}}}}}
        html = f'<script id="__NEXT_DATA__" type="application/json">{json.dumps(state)}</script>'
        rows = extract_investing_cds(html.encode("utf-8"))
        self.assertEqual(rows[0]["KPI_ID"], "KPI_14")
        self.assertEqual(rows[0]["PeriodStart"], "2026-10-29")
        self.assertEqual(rows[0]["Close"], 68.1)
        self.assertEqual(rows[0]["High"], 69.3)

    def test_rejects_blocked_page(self) -> None:
        with self.assertRaisesRegex(ValueError, "blocked"):
            extract_investing_cds(b"<html>Just a moment</html>")

    def test_history_merge_retains_one_time_initial_load(self) -> None:
        initial = {"KPI_ID": "KPI_14", "PeriodStart": "2025-01-01T00:00:00", "Value": 64.69}
        old_recent = {"KPI_ID": "KPI_14", "PeriodStart": "2026-11-04T00:00:00", "Value": 66.0}
        live_recent = {"KPI_ID": "KPI_14", "PeriodStart": "2026-11-04", "Value": 67.07}
        merged = merge_cds_history([initial, old_recent], [], [live_recent])
        self.assertEqual([fact["PeriodStart"] for fact in merged], ["2025-01-01", "2026-11-04"])
        self.assertEqual(merged[-1]["PeriodEnd"], "2026-11-04")
        self.assertEqual(merged[-1]["Value"], 67.07)


class DataSaudiSaiborTests(unittest.TestCase):
    def test_extracts_monthly_rate(self) -> None:
        payload = {
            "page": {"total": 2},
            "data": [
                {"Month": "2026-09", "Saudi Interbank Offered Rates": 5.0127},
                {"Month": "2026-08", "Saudi Interbank Offered Rates": 4.83},
            ],
        }
        rows = extract_datasaudi_saibor(json.dumps(payload).encode("utf-8"))
        self.assertEqual([row["PeriodStart"] for row in rows], ["2026-08-01", "2026-09-01"])
        self.assertEqual(rows[1]["KPI_ID"], "KPI_09")
        self.assertEqual(rows[1]["Value"], 5.0127)

    def test_rejects_incomplete_response(self) -> None:
        payload = {"page": {"total": 3}, "data": [{"Month": "2026-09", "Saudi Interbank Offered Rates": 5.0}]}
        with self.assertRaisesRegex(ValueError, "incomplete"):
            extract_datasaudi_saibor(json.dumps(payload).encode("utf-8"))


class DataSaudiPrivateLendingTests(unittest.TestCase):
    def test_extracts_only_monthly_grand_total(self) -> None:
        payload = {
            "page": {"total": 4},
            "columns": ["Month", "Lending Type", "Million SAR"],
            "data": [
                {"Month": "2026-08", "Lending Type": "Loans, Advances & Overdrafts", "Million SAR": 3165439.25},
                {"Month": "2026-08", "Lending Type": "Bills Discounted", "Million SAR": 22006.04},
                {"Month": "2026-08", "Lending Type": "Investments in Private Securities", "Million SAR": 109217.17},
                {"Month": "2026-08", "Lending Type": "Grand Total", "Million SAR": 3296662.5},
            ],
        }
        rows = extract_datasaudi_private_lending(json.dumps(payload).encode("utf-8"))
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["KPI_ID"], "KPI_04")
        self.assertEqual(rows[0]["PeriodStart"], "2026-08-01")
        self.assertEqual(rows[0]["Value"], 3296662.5)
        self.assertEqual(rows[0]["Unit"], "SAR million")

    def test_rejects_incomplete_response(self) -> None:
        payload = {
            "page": {"total": 2},
            "columns": ["Month", "Lending Type", "Million SAR"],
            "data": [{"Month": "2026-08", "Lending Type": "Grand Total", "Million SAR": 10}],
        }
        with self.assertRaisesRegex(ValueError, "incomplete"):
            extract_datasaudi_private_lending(json.dumps(payload).encode("utf-8"))


class SamaPosTests(unittest.TestCase):
    def test_finds_report_pdf_links_in_sharepoint_list_data(self) -> None:
        html = r'''{"FileRef":"\u002fen-US\u002fStatistics\u002fIndices\u002fPOS_EN\u002fWeekly_Points_of_Sale_Transactions_Report.pdf"}'''
        urls = sama_pos_report_urls(lambda _: html.encode("utf-8"))
        self.assertEqual(len(urls), 1)
        self.assertTrue(urls[0].endswith("/POS_EN/Weekly_Points_of_Sale_Transactions_Report.pdf"))

    def test_encodes_spaces_in_report_file_names(self) -> None:
        html = (
            r'{"FileRef":"\u002fen-US\u002fStatistics\u002fIndices\u002fPOS_EN\u002f'
            r'Weekly_Points_of_Sale_Transactions_Report 26th-Oct-2024.pdf"}'
        )
        urls = sama_pos_report_urls(lambda _: html.encode("utf-8"))

        self.assertIn("Report%2026th-Oct-2024.pdf", urls[0])

    def test_follows_all_pages_for_historical_report_links(self) -> None:
        page_one = (
            r'{"FileRef":"\u002fen-US\u002fStatistics\u002fIndices\u002fPOS_EN\u002fnew.pdf",'
            r'"NextHref":"?Paged=TRUE&p_ID=1"}'
        )
        page_two = (
            r'{"FileRef":"\u002fen-US\u002fStatistics\u002fIndices\u002fPOS_EN\u002fold.pdf"}'
        )
        responses = {
            "https://www.sama.gov.sa/en-US/Statistics/Indices/Pages/POS.aspx": page_one,
            "https://www.sama.gov.sa/en-US/Statistics/Indices/Pages/POS.aspx?Paged=TRUE&p_ID=1":
                page_two,
        }
        requested = []

        def fetch(url: str) -> bytes:
            requested.append(url)
            return responses[url].encode("utf-8")

        urls = sama_pos_report_urls(fetch, full_history=True)

        self.assertEqual(len(requested), 2)
        self.assertEqual([url.rsplit("/", 1)[-1] for url in urls], ["new.pdf", "old.pdf"])

    def test_regular_refresh_limits_report_page_to_ten_files(self) -> None:
        html = "".join(
            rf'{{"FileRef":"\u002fen-US\u002fStatistics\u002fIndices\u002fPOS_EN\u002f{index}.pdf"}}'
            for index in range(12)
        )
        urls = sama_pos_report_urls(lambda _: html.encode("utf-8"))

        self.assertEqual(len(urls), 10)

    def test_extracts_weekly_count_and_value_as_separate_rows(self) -> None:
        text = """
        27 Sep,26 - 03 Oct,26 04 Oct,26 - 10 Oct,26 11 Oct,26 - 17 Oct,26 18 Oct,26 - 24 Oct,26
        Number of Transactions Value of Transactions
        Total 273,924 16,507,357 253,359 13,525,658 246,421 12,602,805 229,116 11,779,845 -7.0 -6.5
        """
        rows = extract_sama_pos_text(text, "https://www.sama.gov.sa/report.pdf")
        self.assertEqual(len(rows), 8)
        self.assertEqual({row["KPI_ID"] for row in rows}, {"KPI_18"})
        latest = [row for row in rows if row["PeriodStart"] == "2026-10-18"]
        self.assertEqual({row["SourceTable"] for row in latest}, {
            "SAMA POS total transaction count",
            "SAMA POS total transaction value",
        })
        count = next(row for row in latest if row["Unit"] == "thousand transactions")
        value = next(row for row in latest if row["Unit"] == "SAR thousand")
        self.assertEqual((count["Value"], count["PeriodEnd"]), (229116.0, "2026-10-24"))
        self.assertEqual(value["Value"], 11779845.0)

    def test_extracts_total_from_older_report_with_repeated_headers_and_wrapped_total(self) -> None:
        periods = (
            "22 Jun,25 - 28 Jun,25 29 Jun,25 - 05 Jul,25 "
            "06 Jul,25 - 12 Jul,25 13 Jul,25 - 19 Jul,25"
        )
        text = f"""
        {periods}
        Number of Transactions Value of Transactions
        Clothing & Footwear 6,182 830,956
        Total
        219,952 13,615,757 230,488 14,299,229 223,571 13,128,222 212,732 12,193,511 -4.8 -7.1
        Table 2
        {periods}
        """

        rows = extract_sama_pos_text(text, "https://www.sama.gov.sa/report.pdf")

        self.assertEqual(len(rows), 8)
        latest_count = next(
            row for row in rows
            if row["PeriodStart"] == "2025-07-13" and row["Unit"] == "thousand transactions"
        )
        self.assertEqual(latest_count["Value"], 212732.0)

    def test_extracts_total_with_nonbreaking_spaces_and_unicode_date_hyphens(self) -> None:
        text = (
            "Total\u00a0\u00a0الإجمالي 192,099 11,097,564 227,769 15,164,681 "
            "214,579 13,435,403 212,147 13,234,850 -1.1 -1.5\n"
            "20\u00a0Oct,24\u00a0\u00a0\u2010\u00a0\u00a026\u00a0Oct,24 "
            "Weekly Change 10\u00a0Nov,24\u00a0\u2010\u00a016\u00a0Nov,24\n"
            "20\u00a0Oct,24\u00a0\u2010\u00a026\u00a0Oct,24 "
            "27\u00a0Oct,24\u00a0\u2010\u00a002\u00a0Nov,24 "
            "03\u00a0Nov,24\u00a0\u2010\u00a009\u00a0Nov,24\n"
            "10\u00a0Nov,24\u00a0\u2010\u00a016\u00a0Nov,24"
            "03\u00a0Nov,24\u00a0\u2010\u00a009\u00a0Nov,24"
            "27\u00a0Oct,24\u00a0\u2010\u00a002\u00a0Nov,24"
            "20\u00a0Oct,24\u00a0\u2010\u00a026\u00a0Oct,24"
        )

        rows = extract_sama_pos_text(text, "https://www.sama.gov.sa/report.pdf")

        latest_count = next(
            row for row in rows
            if row["PeriodStart"] == "2024-11-10" and row["Unit"] == "thousand transactions"
        )
        self.assertEqual((latest_count["Value"], latest_count["PeriodEnd"]), (192099.0, "2024-11-16"))

    def test_extracts_yearless_legacy_dates_from_report_filename(self) -> None:
        text = (
            "Total 70,091 7,229,498 76,623 8,647,581 80,816 9,004,770 76,453 7,976,889\n"
            "15 Nov - 21 Nov Weekly Change 06 Dec - 12 Dec\n"
            "15 Nov - 21 Nov 22 Nov - 28 Nov 29 Nov - 05 Dec\n"
            "06 Dec - 12 Dec 29 Nov - 05 Dec 22 Nov - 28 Nov"
        )
        source_url = (
            "https://www.sama.gov.sa/en-US/Statistics/Indices/POS_EN/"
            "Weekly_Point_of_Sales_Transactions_Report_12Dec2020.pdf"
        )

        rows = extract_sama_pos_text(text, source_url)

        latest_count = next(
            row for row in rows
            if row["PeriodStart"] == "2020-12-06" and row["Unit"] == "thousand transactions"
        )
        self.assertEqual((latest_count["Value"], latest_count["PeriodEnd"]), (70091.0, "2020-12-12"))

    def test_assigns_yearless_cross_year_weeks_around_report_date(self) -> None:
        text = (
            "Total 100 200 300 400 500 600 700 800\n"
            "03 Jan - 09 Jan\n"
            "03 Jan - 09 Jan 27 Dec - 02 Jan 20 Dec - 26 Dec 13 Dec - 19 Dec"
        )
        source_url = "https://www.sama.gov.sa/Weekly_Point_of_Sales_Report_09Jan2021.pdf"

        rows = extract_sama_pos_text(text, source_url)

        starts = sorted({row["PeriodStart"] for row in rows})
        self.assertEqual(starts, ["2020-12-13", "2020-12-20", "2020-12-27", "2021-01-03"])

    def test_extracts_abbreviated_2020_dates_and_spaced_thousands(self) -> None:
        text = (
            "Total 67,353 7,331,647 64,385 6,878,859 67,003 7,677, 157 "
            "75,427 9,029,472 12. 6 17.6\n"
            "06 - 12 Sep 13 - 19 Sep 20 - 26 Sep\n"
            "27 Sep - 03 Oct20 - 26 Sep13 - 19 Sep06 - 12 Sep"
        )
        source_url = (
            "https://www.sama.gov.sa/en-US/Statistics/Indices/POS_EN/"
            "Weekly%20Point%20of%20Sales%20Transactions%20Report%2003%20Oct2020.pdf"
        )

        rows = extract_sama_pos_text(text, source_url)

        latest_count = next(
            row for row in rows
            if row["PeriodStart"] == "2020-09-27" and row["Unit"] == "thousand transactions"
        )
        self.assertEqual((latest_count["Value"], latest_count["PeriodEnd"]), (67353.0, "2020-10-03"))
        week_value = next(
            row for row in rows
            if row["PeriodStart"] == "2020-09-13" and row["Unit"] == "SAR thousand"
        )
        self.assertEqual(week_value["Value"], 7677157.0)

    def test_uses_note_and_year_to_date_for_undated_report(self) -> None:
        text = (
            "Total 48,209 7,295,830 46,704 7,261,242 53,786 9,191,345 "
            "62,811 10,467,067\n"
            "Year to Date 2019 Year to Date 2020\n"
            "Note: Until July 4th\n"
            "28 Jun - 4 Jul\n"
            "28 Jun - 4 Jul21 - 27 Jun14 - 20 Jun7 - 13 Jun"
        )

        rows = extract_sama_pos_text(
            text,
            "https://www.sama.gov.sa/en-US/Statistics/Indices/POS_EN/"
            "Z3-Weekly_Point_of_Sales_Transactions.pdf",
        )

        latest_count = next(
            row for row in rows
            if row["PeriodStart"] == "2020-06-28" and row["Unit"] == "thousand transactions"
        )
        self.assertEqual((latest_count["Value"], latest_count["PeriodEnd"]), (48209.0, "2020-07-04"))

    def test_uses_explicit_year_from_note_for_undated_report(self) -> None:
        text = (
            "Total 41,324 6,491,277 29,082 3,253,178 50,281 7,854,373 48,209 7,295,830\n"
            "Note: Until June 13, 2020\n"
            "17 - 23 May 24 - 30 May 31 May - 06 Jun\n"
            "07 - 13 Jun 31 May - 06 Jun 24 - 30 May 17 - 23 May"
        )

        rows = extract_sama_pos_text(
            text,
            "https://www.sama.gov.sa/en-US/Statistics/Indices/POS_EN/"
            "Weekly_Point_of_Sales_Transactions-2.pdf",
        )

        latest_count = next(
            row for row in rows
            if row["PeriodStart"] == "2020-06-07" and row["Unit"] == "thousand transactions"
        )
        self.assertEqual((latest_count["Value"], latest_count["PeriodEnd"]), (41324.0, "2020-06-13"))

    def test_rejects_report_without_total_or_periods(self) -> None:
        with self.assertRaisesRegex(ValueError, "four weekly periods or total"):
            extract_sama_pos_text("Weekly Points of Sale Transactions", "u")


class YamamaCementTests(unittest.TestCase):
    def test_sums_company_sales_by_month(self) -> None:
        rows = ['<table id="monthlySalesOfCementTable"><tr><th>Company</th><td>2026-سبتمبر</td><td>2026-أغسطس</td></tr>']
        rows.extend(
            f"<tr><th>Company {index}</th><td>100</td><td>90</td></tr>"
            for index in range(10)
        )
        rows.append("</table>")
        facts = extract_yamama_cement("".join(rows).encode("utf-8"), "https://yamama.example/report")
        self.assertEqual(len(facts), 2)
        self.assertEqual(facts[0]["PeriodStart"], "2026-08-01")
        self.assertEqual(facts[0]["Value"], 900.0)
        self.assertEqual(facts[1]["PeriodStart"], "2026-09-01")
        self.assertEqual(facts[1]["Value"], 1000.0)
        self.assertEqual(facts[1]["Unit"], "thousand tonnes")

    def test_rejects_missing_company_sales_table(self) -> None:
        with self.assertRaisesRegex(ValueError, "missing its monthly company sales table"):
            extract_yamama_cement(b"<html></html>", "u")


def make_workbook(path: Path) -> None:
    workbook = Workbook()
    catalog = workbook.active
    catalog.title = "KPI_Catalog"
    catalog.append(
        [
            "KPI_ID",
            "KPI_Name_Arabic",
            "KPI_Name_Original",
            "Source",
            "SourceURL",
            "Frequency_or_TimeFrame",
            "ExtractionStatus",
            "ExtractionNote",
        ]
    )
    catalog.append(["KPI_05", "الواردات", "Imports", "GASTAT", "", "Monthly", "Extracted", "Fixture"])
    catalog.append(["KPI_10", "التراخيص", "Licences", "MISA", "", "Monthly", "Excluded", "Excluded by request"])

    sources = workbook.create_sheet("Source_Register")
    sources.append(["KPI_ID", "ObservedFrom", "ObservedTo", "ExtractionStatus", "ExtractionNote"])
    sources.append(["KPI_05", "2025-01", "2025-01", "Extracted", "Fixture"])
    sources.append(["KPI_10", None, None, "Excluded", "Excluded by request"])

    facts = workbook.create_sheet("Fact_All")
    facts.append(
        [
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
        ]
    )
    facts.append(
        [
            "SAU",
            "KPI_05",
            "2025-01-01",
            "2025-01-31",
            2025,
            1,
            "January",
            12.5,
            "SAR million",
            "Test table",
            "Reported",
            "",
            "",
            None,
            None,
            None,
            None,
            None,
            None,
            None,
        ]
    )
    workbook.save(path)


class MartServiceTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp_dir = tempfile.TemporaryDirectory()
        self.workbook_path = Path(self.temp_dir.name) / "test.xlsx"
        make_workbook(self.workbook_path)
        self.service = MartService(self.workbook_path, refresh_minutes=60)

    def tearDown(self) -> None:
        self.temp_dir.cleanup()

    def test_status_includes_all_kpis_and_distinguishes_missing_data(self) -> None:
        result = self.service.snapshot()
        self.assertEqual(len(result["kpis"]), 2)
        self.assertEqual(result["factCount"], 1)
        self.assertEqual(result["kpis"][0]["refreshStatus"], "green")
        self.assertEqual(result["kpis"][0]["name"], "Total goods imports")
        self.assertEqual(result["kpis"][0]["nameArabic"], "الواردات")
        self.assertEqual(result["kpis"][0]["frequency"], "Monthly")
        self.assertEqual(result["kpis"][1]["refreshLabel"], "Excluded by request")
        self.assertEqual(result["kpis"][1]["refreshStatus"], "red")

    def test_status_includes_every_measure_for_the_latest_period(self) -> None:
        second_measure = self.service._data["facts"][0].copy()
        second_measure.update({"Value": 15.0, "SourceTable": "Second test table"})
        self.service._data["facts"].append(second_measure)

        kpi = self.service.snapshot()["kpis"][0]
        self.assertEqual(kpi["latestValues"], [
            {"value": 12.5, "unit": "SAR million", "sourceTable": "Test table"},
            {"value": 15.0, "unit": "SAR million", "sourceTable": "Second test table"},
        ])

    def test_failed_kpi_uses_last_published_facts_without_changing_red_status(self) -> None:
        kpi_id = "KPI_18"
        catalog_item = self.service._data["catalog"][0].copy()
        catalog_item.update({"KPI_ID": kpi_id, "KPI_Name_Original": "POS"})
        self.service._data["catalog"].append(catalog_item)
        self.service._refresh_states[kpi_id] = {
            "status": "red",
            "label": "Live extraction failed",
            "note": "The source timed out.",
        }
        previous_fact = self.service._data["facts"][0].copy()
        previous_fact.update({
            "KPI_ID": kpi_id,
            "Value": 250.0,
            "Unit": "transactions",
            "PeriodStart": "2026-10-25",
            "PeriodEnd": "2026-10-31",
        })

        self.service.retain_last_known_facts([previous_fact])

        kpi = next(item for item in self.service.snapshot()["kpis"] if item["id"] == kpi_id)
        self.assertEqual(kpi["refreshStatus"], "red")
        self.assertEqual(kpi["observationCount"], 1)
        self.assertEqual(kpi["latestObservation"], "2026-10-31")
        self.assertEqual(kpi["latestValues"], [
            {"value": 250.0, "unit": "transactions", "sourceTable": "Test table"},
        ])

    def test_paused_kpi_retains_last_published_facts(self) -> None:
        catalog_item = self.service._data["catalog"][0].copy()
        catalog_item.update({"KPI_ID": "KPI_14", "KPI_Name_Original": "CDS"})
        self.service._data["catalog"].append(catalog_item)
        self.service._refresh_states["KPI_14"] = {
            "status": "paused",
            "label": "Paused by request",
        }
        previous_fact = self.service._data["facts"][0].copy()
        previous_fact.update({
            "KPI_ID": "KPI_14",
            "Value": 67.61,
            "Unit": "basis points",
            "PeriodStart": "2026-11-16",
            "PeriodEnd": "2026-11-16",
        })

        self.service.retain_last_known_facts([previous_fact])

        retained = self.service.facts_for("KPI_14")
        self.assertEqual(len(retained), 1)
        self.assertEqual(retained[0]["Value"], 67.61)
        kpi = next(item for item in self.service.snapshot()["kpis"] if item["id"] == "KPI_14")
        self.assertEqual(kpi["refreshStatus"], "paused")
        self.assertEqual(kpi["latestObservation"], "2026-11-16")

    def test_failed_kpi_prefers_newer_published_facts_over_workbook_baseline(self) -> None:
        self.service._refresh_states["KPI_05"] = {
            "status": "red",
            "label": "Live extraction failed",
        }
        previous = self.service._data["facts"][0].copy()
        previous.update({"PeriodStart": "2099-01-01", "PeriodEnd": "2099-01-31", "Value": 42.0})

        self.service.retain_last_known_facts([previous])

        kpi = self.service.snapshot()["kpis"][0]
        self.assertEqual(kpi["refreshStatus"], "red")
        self.assertEqual(kpi["observationCount"], 1)
        self.assertEqual(kpi["latestValues"][0]["value"], 42.0)

    def test_successful_kpi18_refresh_preserves_old_weeks_and_updates_overlap(self) -> None:
        catalog_item = self.service._data["catalog"][0].copy()
        catalog_item.update({"KPI_ID": "KPI_18", "KPI_Name_Original": "POS"})
        self.service._data["catalog"].append(catalog_item)
        self.service._refresh_states["KPI_18"] = {
            "status": "green",
            "label": "Live extraction succeeded",
        }
        old_fact = self.service._data["facts"][0].copy()
        old_fact.update({
            "KPI_ID": "KPI_18",
            "PeriodStart": "2020-08-02",
            "PeriodEnd": "2020-08-08",
            "Value": 10.0,
            "Unit": "thousand transactions",
        })
        overlap_fact = old_fact.copy()
        overlap_fact.update({
            "PeriodStart": "2026-11-01",
            "PeriodEnd": "2026-11-07",
            "Value": 99.0,
        })
        previous_overlap = overlap_fact.copy()
        previous_overlap["Value"] = 90.0
        self.service._data["facts"].append(overlap_fact)

        self.service.retain_last_known_facts([old_fact, previous_overlap])

        pos_facts = self.service.facts_for("KPI_18")
        self.assertEqual(len(pos_facts), 2)
        latest = next(fact for fact in pos_facts if fact["PeriodEnd"] == "2026-11-07")
        self.assertEqual(latest["Value"], 99.0)

    def test_failed_kpi_keeps_newer_workbook_facts(self) -> None:
        self.service._refresh_states["KPI_05"] = {
            "status": "red",
            "label": "Live extraction failed",
        }
        previous = self.service._data["facts"][0].copy()
        previous.update({"PeriodStart": "1900-01-01", "PeriodEnd": "1900-01-31", "Value": 42.0})

        self.service.retain_last_known_facts([previous])

        kpi = self.service.snapshot()["kpis"][0]
        self.assertEqual(kpi["observationCount"], 1)
        self.assertEqual(kpi["latestValues"][0]["value"], 12.5)

    def test_facts_can_be_filtered(self) -> None:
        self.assertEqual(len(self.service.facts_for("KPI_05")), 1)
        self.assertEqual(self.service.facts_for("KPI_10"), [])

    def test_refresh_reloads_updated_workbook(self) -> None:
        result = self.service.refresh()
        self.assertTrue(result["ok"])
        self.assertEqual(result["factCount"], 1)
        self.assertIsNotNone(self.service.snapshot()["lastRefresh"])

    def test_source_mart_uses_renumbered_kpi_ids_and_fact_sheets(self) -> None:
        data = workbook_data(WORKBOOK_PATH)
        catalog = {item["KPI_ID"]: item for item in data["catalog"]}
        self.assertEqual(catalog["KPI_17"]["FactSheet"], "17_KPI")
        self.assertEqual(catalog["KPI_18"]["FactSheet"], "18_KPI")
        self.assertEqual(catalog["KPI_01"]["FactSheet"], "01_KPI")
        self.assertEqual(catalog["KPI_02"]["FactSheet"], "02_KPI")

        source_workbook = load_workbook(WORKBOOK_PATH, read_only=True, data_only=True)
        self.assertIn("17_KPI", source_workbook.sheetnames)
        self.assertIn("18_KPI", source_workbook.sheetnames)
        self.assertIn("01_KPI", source_workbook.sheetnames)
        self.assertIn("02_KPI", source_workbook.sheetnames)
        source_workbook.close()

        exported = load_workbook(
            BytesIO(MartService(WORKBOOK_PATH, refresh_minutes=60).export_bytes()),
            read_only=True,
            data_only=True,
        )
        self.assertIn("KPI_17_PMI", exported.sheetnames)
        self.assertIn("KPI_18_POS_Transactions", exported.sheetnames)
        exported.close()

    def test_excel_export_has_one_named_table_per_kpi(self) -> None:
        workbook = load_workbook(BytesIO(self.service.export_bytes()), data_only=True)
        kpi_sheets = [name for name in workbook.sheetnames if name.startswith("KPI_")]
        self.assertEqual(len(kpi_sheets), len(KPI_NAMES_EN))
        self.assertNotIn("Refresh_Status", workbook.sheetnames)
        self.assertNotIn("Fact_All", workbook.sheetnames)
        sheet = workbook["KPI_05_Total_Goods_Imports"]
        self.assertEqual(list(sheet.tables), ["tbl_KPI_05_Total_Goods_Imports"])
        self.assertEqual(sheet.max_row, 2)
        headers = [cell.value for cell in sheet[1]]
        self.assertIn("KPI_Name", headers)
        self.assertEqual(sheet.cell(2, headers.index("KPI_Name") + 1).value, "Total goods imports")
        self.assertEqual(
            list(workbook["KPI_16_1_MOF_Capex"].tables),
            ["tbl_KPI_16_1_MOF_Capex"],
        )

    def test_excel_export_adds_kpi_names_to_component_sheets(self) -> None:
        self.service._data["components"] = [{"KPI_ID": "KPI_07", "Value": 1.0}]
        self.service._data["kpi08_components"] = [{"KPI_ID": "KPI_08", "Value": 2.0}]
        workbook = load_workbook(BytesIO(self.service.export_bytes()), data_only=True)

        for sheet_name, expected_name in (
            ("KPI_07_BEC_Detail", "Capital imports"),
            ("KPI_08_Components", "Non-oil exports including re-exports"),
        ):
            sheet = workbook[sheet_name]
            headers = [cell.value for cell in sheet[1]]
            self.assertIn("KPI_Name", headers)
            self.assertEqual(sheet.cell(2, headers.index("KPI_Name") + 1).value, expected_name)


class DashboardApiTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp_dir = tempfile.TemporaryDirectory()
        path = Path(self.temp_dir.name) / "test.xlsx"
        make_workbook(path)
        DashboardHandler.service = MartService(path, refresh_minutes=60)
        self.server = ThreadingHTTPServer(("127.0.0.1", 0), DashboardHandler)
        self.thread = threading.Thread(target=self.server.serve_forever, daemon=True)
        self.thread.start()
        self.base_url = f"http://127.0.0.1:{self.server.server_port}"

    def tearDown(self) -> None:
        self.server.shutdown()
        self.server.server_close()
        self.thread.join(timeout=2)
        self.temp_dir.cleanup()

    def test_kpi_api_returns_json(self) -> None:
        with urlopen(f"{self.base_url}/api/kpis") as response:
            self.assertIn("charset=utf-8", response.headers["Content-Type"])
            raw = response.read()
            self.assertIn("الواردات".encode("utf-8"), raw)
            body = json.loads(raw.decode("utf-8"))
        self.assertEqual(len(body["kpis"]), 2)

    def test_filtered_fact_api_returns_rows(self) -> None:
        with urlopen(f"{self.base_url}/api/facts?kpi_id=KPI_05") as response:
            body = json.loads(response.read())
        self.assertEqual(body["count"], 1)
        self.assertEqual(body["data"][0]["Value"], 12.5)
        self.assertEqual(body["data"][0]["KPI_Name"], "Total goods imports")

    def test_unknown_kpi_returns_404(self) -> None:
        with self.assertRaises(HTTPError) as error:
            urlopen(f"{self.base_url}/api/kpis/KPI_99")
        self.assertEqual(error.exception.code, 404)

    def test_refresh_endpoint_returns_status(self) -> None:
        with patch.object(DashboardHandler.service, "refresh", return_value={"ok": True, "kpiCount": 2}):
            request = Request(f"{self.base_url}/api/refresh", method="POST")
            with urlopen(request) as response:
                body = json.loads(response.read())
        self.assertTrue(body["ok"])
        self.assertEqual(body["kpiCount"], 2)

    def test_excel_download_returns_workbook(self) -> None:
        with urlopen(f"{self.base_url}/export.xlsx") as response:
            self.assertEqual(response.status, 200)
            self.assertIn("spreadsheetml", response.headers["Content-Type"])
            workbook = load_workbook(BytesIO(response.read()), read_only=True, data_only=True)
        self.assertIn("KPI_05_Total_Goods_Imports", workbook.sheetnames)
        self.assertEqual(workbook["KPI_05_Total_Goods_Imports"].max_row, 2)


if __name__ == "__main__":
    unittest.main()


class GastatDownloadTests(unittest.TestCase):
        class Response:
                    status = 200
                    headers = {"Content-Type": "text/html"}

            def __init__(self, content: bytes) -> None:
                            self.content = content

        def __enter__(self):
                        return self

        def __exit__(self, *_args) -> None:
                        return None

        def read(self) -> bytes:
                        return self.content

    def test_request_rejection_reports_the_gastat_support_id(self) -> None:
                response = self.Response(
                                b"<html><head><title>Request Rejected</title></head>"
                                b"<body>support ID is: <123456789></body></html>"
                )
                with patch("kpi_dashboard.urlopen", return_value=response):
                                with self.assertRaisesRegex(OSError, r"WAF/CAPTCHA challenge.*support ID 123456789"):
                                                    download_bytes(GASTAT_KPI01_SOURCE_PAGE)

                        def test_captcha_page_is_not_returned_as_source_content(self) -> None:
                                    response = self.Response(b'<html><body><img id="captcha_audio"></body></html>')
                                    with patch("kpi_dashboard.urlopen", return_value=response):
                                                    with self.assertRaisesRegex(OSError, "WAF/CAPTCHA challenge"):
                                                                        download_bytes(GASTAT_KPI01_SOURCE_PAGE)

                                            def test_binary_workbook_response_is_returned_unchanged(self) -> None:
                                                        content = b"PK\x03\x04workbook"
                                                        response = self.Response(content)
                                                        response.headers = {
                                                                        "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                                                        }
                                                        with patch("kpi_dashboard.urlopen", return_value=response):
                                                                        self.assertEqual(download_bytes(ITR_WORKBOOK_URL), content)
                                                            
