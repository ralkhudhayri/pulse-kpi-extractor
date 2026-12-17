"""Offline tests: parsers and storage logic with synthetic inputs (no network)."""
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
from datetime import date, datetime, timedelta
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import extract_kpis as ek  # noqa: E402
from openpyxl import Workbook  # noqa: E402


def xlsx_bytes(sheets: dict) -> bytes:
    wb = Workbook()
    wb.remove(wb.active)
    for name, rows in sheets.items():
        ws = wb.create_sheet(name)
        for row in rows:
            ws.append(row)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def months_ago(n: int) -> tuple[int, int]:
    """(year, month) n months before the current month, Riyadh time."""
    today = ek.datetime.now(ek.RIYADH).date()
    index = today.year * 12 + today.month - 1 - n
    return index // 12, index % 12 + 1


def run_jobs(jobs, reset=frozenset()):
    orig, pause = ek.JOBS, ek.RETRY_PAUSE_SECONDS
    ek.JOBS, ek.RETRY_PAUSE_SECONDS = jobs, 0
    try:
        return ek.run(None, set(reset))
    finally:
        ek.JOBS, ek.RETRY_PAUSE_SECONDS = orig, pause


def result(report, kpi_id):
    return next(r for r in report["results"] if r["kpi_id"] == kpi_id)


def stored_obs(kpi_id=None):
    rows = json.loads((ek.DATA_DIR / "observations.json").read_text())["observations"]
    return [o for o in rows if kpi_id is None or o["kpi_id"] == kpi_id]


class FakeResponse:
    def __init__(self, payload=None, text="", content=b""):
        self._payload, self.text, self.content, self.status_code = payload, text, content, 200

    def json(self):
        return self._payload


class Helpers(unittest.TestCase):
    def test_num(self):
        self.assertEqual(ek.num("1,234.5"), 1234.5)
        self.assertEqual(ek.num("12*"), 12.0)
        self.assertEqual(ek.num("(3.5)"), -3.5)
        self.assertEqual(ek.num("١٢٣٬٤٥٦"), 123456.0)
        self.assertIsNone(ek.num("-"))
        self.assertIsNone(ek.num(True))
        self.assertEqual(ek.prelim("5*"), "Preliminary")

    def test_periods_in_names(self):
        self.assertEqual(ek.month_in_name("ITR_Sep2026 (1).xlsx"), (2026, 9))
        self.assertEqual(ek.month_in_name("ITR Aug 2026.xlsx"), (2026, 8))
        self.assertEqual(ek.quarter_in_text("GDP_Q2_2026_EN (2).xlsx"), (2026, 2))
        self.assertEqual(ek.quarter_in_text("MCAQ32026.pdf"), (2026, 3))
        self.assertEqual(ek.quarter_in_text("MCQ1-2026.pdf"), (2026, 1))
        self.assertEqual(ek.quarter_in_text("Quarterly Budget Performance Report - Q1 2026 - V1.xlsx"), (2026, 1))
        self.assertEqual(ek.quarter_in_text("2025 Q4"), (2025, 4))


class GastatDb(unittest.TestCase):
    def setUp(self):
        self._fetch_json = ek.fetch_json

    def tearDown(self):
        ek.fetch_json = self._fetch_json

    def test_fdi(self):
        aggs = [{"keys": {"CL_INDICATORS_BIIT_EN": "INFLOW"}, "values": {"OBS_VALUE": {"sum": 1}}}]
        data = {("INFLOW", "First Quarter"): 25991127537.6336, ("OUTFLOW", "First Quarter"): 2339000000.0,
                ("NETINFLOW", "First Quarter"): 23652000000.0, ("NETINFLOW", "Fourth Quarter"): 48381000000.0}
        for (ind, q), v in data.items():
            aggs.append({"keys": {"CL_INDICATORS_BIIT_EN": ind, "PERIOD": 2025, "CL_QUARTER_GEN_EN": q},
                         "values": {"OBS_VALUE": {"sum": v}}})
        aggs.append({"keys": {"PERIOD": 2025, "CL_QUARTER_GEN_EN": "First Quarter"}, "values": {"OBS_VALUE": {"sum": 9}}})

        def fake(url, **kw):
            if "reportapi" in url:
                return {"data": {"dataSource": "DSD_FDI_Q_BIIT_V_MV"}}
            return {"pageTotal": 1, "aggs": aggs}
        ek.fetch_json = fake
        out, meta = ek.job_gastat_fdi()
        by = {(o.series, o.period): o.value for o in out["K-001"]}
        self.assertAlmostEqual(by[("Inflow", "2025-Q1")], 25991.1275376336)
        self.assertAlmostEqual(by[("Net inflow", "2025-Q4")], 48381.0)
        self.assertEqual(meta["index"], "DSD_FDI_Q_BIIT_V_MV")

    def test_monthly_sum_and_gfcf(self):
        aggs = [{"keys": {}, "values": {"OBS_VALUE": {"sum": 0}}},
                {"keys": {"ENDU_EN": "Gross Fixed Capital Formation", "YEAR_MONTH": "2026 / 09"},
                 "values": {"OBS_VALUE": {"sum": 11332800000}}},
                {"keys": {"ENDU_EN": "Other", "YEAR_MONTH": "2026 / 09"}, "values": {"OBS_VALUE": {"sum": 5e9}}},
                {"keys": {"YEAR_MONTH": "2026 / 09"}, "values": {"OBS_VALUE": {"sum": 16.3e9}}}]

        def fake(url, **kw):
            if "reportapi" in url:
                return {"data": {"dataSource": "DPV_IMP_ENDU_EFFT020101"}}
            return {"pageTotal": 1, "aggs": aggs}
        ek.fetch_json = fake
        out, _ = ek.job_gastat_imports_gfcf()
        self.assertEqual([(o.period, round(o.value, 1)) for o in out["K-007"]], [("2026-09", 11332.8)])
        out, _ = ek.job_gastat_exports()
        self.assertEqual([(o.period, round(o.value, 1)) for o in out["K-012"]], [("2026-09", 16332.8)])


def fdi_agg(dim, flow, code, name, year, million):
    return {"keys": {"CL_INDICATORS_BIIT_EN": flow, dim: code, dim + "_EN": name, "PERIOD": year},
            "values": {"OBS_VALUE": {"sum": None if million is None else million * 1e6}}}


class FdiBreakdown(unittest.TestCase):
    """GASTAT database, yearly FDI by sector (ISIC) and by country, in SAR. Each dataset has a 'TOT' member. The
    database's net inflow by country is 0 for most countries before 2024, so it is calculated."""
    SECTORS = {  # code, name: year: (inflow, outflow, net) in SAR million; net as published
        ("TOT", "All economic activities"): {2023: (35439.8, 2537.9, 32901.9), 2024: (35629.4, 16812.6, 18866.8)},
        ("A", "Agriculture, forestry and fishing"): {2023: (1000.0, 200.0, 800.0), 2024: (500.0, 100.0, 450.0)},
        ("C", "Manufacturing"): {2023: (34439.8, 2337.9, 32101.9), 2024: (35129.4, 16712.6, 18416.8)},
    }
    COUNTRIES = {
        ("TOT", "World"): {2023: (22005.2, 3158.8, 18846.4), 2024: (34690.4, 20023.6, 14666.8)},  # found by code
        ("784", "United Arab Emirates"): {2023: (18463.6, 2158.2, 0.0), 2024: (18381.1, 9149.7, 9231.4)},
        ("276", "Germany"): {2023: (2500.3, 514.5, 0.0), 2024: (14947.6, 10774.0, 4173.6)},
        ("NOT_DEFINED", "Not Defined"): {2023: (1041.3, 486.1, 555.2), 2024: (1361.7, 99.9, 1261.8)},
    }
    FLOWS = ("INFLOW_Y", "OUTFLOW_Y", "NETINFLOW_Y")

    def aggs(self, dim, table, skip=()):
        out = [{"keys": {}, "values": {"OBS_VALUE": {"sum": 1}}},  # grand total and sub-totals have fewer keys
               {"keys": {"CL_INDICATORS_BIIT_EN": "INFLOW_Y", "PERIOD": 2024}, "values": {"OBS_VALUE": {"sum": 1}}}]
        for (code, name), years in table.items():
            for year, values in years.items():
                out += [fdi_agg(dim, flow, code, name, year, v) for flow, v in zip(self.FLOWS, values)
                        if flow not in skip]
                out.append(fdi_agg(dim, "Stock", code, name, year, 999999.0))
        return out

    def run_job(self, sectors=None, countries=None):
        answers = {"DSD_FDI_Y_ISIC_BIIT_V_MV": sectors or self.aggs("CL_ISIC_FT", self.SECTORS),
                   "DSD_FDI_Y_COUNTRY_BIIT_V_MV": countries or self.aggs("CL_COUNTRY_ENR", self.COUNTRIES)}

        def fake(url, **kw):
            if "reportapi" in url:  # report definitions are down: the known datasets are used
                raise ek.SourceError("HTTP 502 for " + url)
            return {"pageTotal": 1, "aggs": answers[kw["json_body"]["index"]]}
        with mock.patch.object(ek, "fetch_json", side_effect=fake):
            return {(o.series, o.period): o for o in ek.job_gastat_fdi_breakdown()[0]["K-001"]}

    def test_yearly_totals_and_sectors_as_published(self):
        out = self.run_job()
        self.assertEqual({k: round(o.value, 1) for k, o in out.items() if "country" not in k[0]}, {
            ("Inflow (yearly)", "2023"): 35439.8, ("Inflow (yearly)", "2024"): 35629.4,
            ("Outflow (yearly)", "2023"): 2537.9, ("Outflow (yearly)", "2024"): 16812.6,
            ("Net inflow (yearly)", "2023"): 32901.9, ("Net inflow (yearly)", "2024"): 18866.8,
            ("Inflow by sector: Agriculture, forestry and fishing", "2023"): 1000.0,
            ("Inflow by sector: Agriculture, forestry and fishing", "2024"): 500.0,
            ("Outflow by sector: Agriculture, forestry and fishing", "2023"): 200.0,
            ("Outflow by sector: Agriculture, forestry and fishing", "2024"): 100.0,
            ("Net inflow by sector: Agriculture, forestry and fishing", "2023"): 800.0,
            ("Net inflow by sector: Agriculture, forestry and fishing", "2024"): 450.0,  # published, not 500 - 100
            ("Inflow by sector: Manufacturing", "2023"): 34439.8, ("Inflow by sector: Manufacturing", "2024"): 35129.4,
            ("Outflow by sector: Manufacturing", "2023"): 2337.9, ("Outflow by sector: Manufacturing", "2024"): 16712.6,
            ("Net inflow by sector: Manufacturing", "2023"): 32101.9,
            ("Net inflow by sector: Manufacturing", "2024"): 18416.8})
        self.assertEqual({o.frequency for o in out.values()}, {"Yearly"})
        self.assertIn("reportData=9514898", out[("Inflow by sector: Manufacturing", "2024")].source_url)
        self.assertIn("reportData=9514904", out[("Net inflow (yearly)", "2024")].source_url)

    def test_country_net_inflow_is_inflow_minus_outflow(self):
        out = self.run_job()
        self.assertEqual({k: round(o.value, 1) for k, o in out.items() if "country" in k[0]}, {
            ("Inflow by country: United Arab Emirates", "2023"): 18463.6,
            ("Inflow by country: United Arab Emirates", "2024"): 18381.1,
            ("Outflow by country: United Arab Emirates", "2023"): 2158.2,
            ("Outflow by country: United Arab Emirates", "2024"): 9149.7,
            ("Net inflow by country: United Arab Emirates", "2023"): 16305.4,  # the database says 0
            ("Net inflow by country: United Arab Emirates", "2024"): 9231.4,
            ("Inflow by country: Germany", "2023"): 2500.3, ("Inflow by country: Germany", "2024"): 14947.6,
            ("Outflow by country: Germany", "2023"): 514.5, ("Outflow by country: Germany", "2024"): 10774.0,
            ("Net inflow by country: Germany", "2023"): 1985.8, ("Net inflow by country: Germany", "2024"): 4173.6,
            ("Inflow by country: Not Defined", "2023"): 1041.3, ("Inflow by country: Not Defined", "2024"): 1361.7,
            ("Outflow by country: Not Defined", "2023"): 486.1, ("Outflow by country: Not Defined", "2024"): 99.9,
            ("Net inflow by country: Not Defined", "2023"): 555.2, ("Net inflow by country: Not Defined", "2024"): 1261.8})
        net = out[("Net inflow by country: Germany", "2023")]
        self.assertIn("inflow minus outflow", net.note)
        self.assertIn("reportData=9514905", net.source_url)
        self.assertIn("reportData=9514902", out[("Outflow by country: Germany", "2023")].source_url)

    def test_sectors_that_do_not_add_up_to_the_total_are_an_error(self):
        sectors = {**self.SECTORS, ("C", "Manufacturing"): {**self.SECTORS[("C", "Manufacturing")],
                                                             2024: (25129.4, 16712.6, 18416.8)}}
        with self.assertRaisesRegex(ek.SourceError, "Inflow by sector does not add up to the total for 2024"):
            self.run_job(sectors=self.aggs("CL_ISIC_FT", sectors))

    def test_countries_that_do_not_add_up_to_the_total_are_an_error(self):
        countries = {**self.COUNTRIES, ("276", "Germany"): {2023: (2500.3, 1514.5, 0.0),
                                                           2024: self.COUNTRIES[("276", "Germany")][2024]}}
        with self.assertRaisesRegex(ek.SourceError, "Outflow by country does not add up to the total for 2023"):
            self.run_job(countries=self.aggs("CL_COUNTRY_ENR", countries))

    def test_missing_flow_is_an_error(self):
        with self.assertRaisesRegex(ek.SourceError, "Outflow by country"):
            self.run_job(countries=self.aggs("CL_COUNTRY_ENR", self.COUNTRIES, skip=("OUTFLOW_Y",)))

    def test_missing_total_is_an_error(self):
        sectors = {k: v for k, v in self.SECTORS.items() if k[0] != "TOT"}
        with self.assertRaisesRegex(ek.SourceError, "no total"):
            self.run_job(sectors=self.aggs("CL_ISIC_FT", sectors))

    def test_two_members_with_one_name_are_an_error(self):
        countries = {**self.COUNTRIES, ("785", "Germany"): {2023: (0.0, 0.0, 0.0), 2024: (0.0, 0.0, 0.0)}}
        with self.assertRaisesRegex(ek.SourceError, "two members named 'Germany'"):
            self.run_job(countries=self.aggs("CL_COUNTRY_ENR", countries))

    def test_country_name_with_a_lost_accent_is_repaired(self):
        countries = {**self.COUNTRIES, ("384", "C?te d'Ivoire"): {2023: (0.0, 0.0, 0.0), 2024: (0.0, 0.0, 0.0)}}
        out = self.run_job(countries=self.aggs("CL_COUNTRY_ENR", countries))
        self.assertIn(("Inflow by country: C\u00f4te d'Ivoire", "2024"), out)
        self.assertFalse([k for k in out if "?" in k[0]])

    def test_value_missing_is_an_error(self):
        countries = {**self.COUNTRIES, ("276", "Germany"): {2023: (2500.3, None, 0.0),
                                                           2024: self.COUNTRIES[("276", "Germany")][2024]}}
        with self.assertRaisesRegex(ek.SourceError, "without a value"):
            self.run_job(countries=self.aggs("CL_COUNTRY_ENR", countries))


class DataSaudi(unittest.TestCase):
    def setUp(self):
        self._fetch_json = ek.fetch_json

    def tearDown(self):
        ek.fetch_json = self._fetch_json

    def test_lending_and_capex(self):
        def fake(url, params=None, **kw):
            if params["cube"] == "lending_private_sector":
                data = [{"Month": "2026-10", "Lending Type": "Grand Total", "Million SAR": 3327831},
                        {"Month": "2026-10", "Lending Type": "Loans", "Million SAR": 1}]
            else:
                data = [{"Quarter": "2026-Q3", "Type ID": 4, "Type": "Capital Expenditures", "SAR Billions": 47.974},
                        {"Quarter": "2026-Q3", "Type ID": 1, "Type": "Revenues", "SAR Billions": 300}]
            return {"data": data, "page": {"total": len(data)}}
        ek.fetch_json = fake
        out, _ = ek.job_datasaudi_lending()
        self.assertEqual(out["K-004"][0].value, 3327831)
        self.assertEqual(out["K-027"][0].period, "2026-10")
        out, _ = ek.job_datasaudi_capex()
        self.assertEqual((out["K-016"][0].period, out["K-016"][0].value), ("2026-Q3", 47974.0))


class Workbooks(unittest.TestCase):
    def test_sama_bulletin(self):
        header = [["Table 20"], [None, "Food", "Grand"], [None, None, "Total"]]
        rows = header + [[2024, 1, 2], ["Q1", 1, 2], ["Q2", 1, 2], [datetime(2026, 9, 1), 5, 20000.5],
                         [datetime(2026, 10, 1), 5, 21000.0]]
        content = xlsx_bytes({"20": rows, "21": rows})
        orig_url, orig_fetch = ek.sama_bulletin_url, ek.fetch
        ek.sama_bulletin_url = lambda: "https://x/Monthly_Statistical_Bulletin_October_2026.xlsx"
        ek.fetch = lambda url, **kw: FakeResponse(content=content)
        try:
            out, _ = ek.job_sama_bulletin()
        finally:
            ek.sama_bulletin_url, ek.fetch = orig_url, orig_fetch
        values = {(o.series, o.period): o.value for o in out["K-006"]}
        self.assertEqual(values[("LCs settled and bills received", "2026-10")], 21000.0)
        self.assertEqual(len(values), 4)

    def itr_rows(self, extra_col=False, oil_sep=86000.0):
        def r(*cells):
            cells = list(cells)
            return cells[:3] + ["x"] + cells[3:] if extra_col else cells
        n = None
        return [
            [n] * 16, r("الصادرات السلعية، شهري، القيمة"), r("Goods exports, monthly, value"),
            r("السنة Year", "الشهر", "Month", "الصادرات الوطنية National exports", n, n, n, n, n, n, n,
              "إعادة تصدير Re-exports", n, n, n, "إجمالي الصادرات Total exports"),
            r(n, n, n, "الصادرات غير بترولية Non-oil exports", n, "التغير على أساس: Change based on", n,
              "الصادرات البترولية Oil exports", n, "التغير على أساس: Change based on", n, n, n, "Change", n, n),
            r(n, n, n, "القيمة Value", "(%) total", "دوري Period", "سنوي Yearly", "القيمة Value", "(%) total",
              "دوري Period", "سنوي Yearly", "القيمة Value", "(%) total", "دوري Period", "سنوي Yearly", "القيمة Value"),
            r("2026", "أغسطس", "August", 18000.0, 1, 2, 3, 85000.0, 1, 2, 3, 10000.0, 1, 2, 3, 113000.0),
            r("2026*", "سبتمبر", "September", 18223.8, 1, 2, 3, oil_sep, 1, 2, 3, 10142.6, 1, 2, 3,
              18223.8 + 86000.0 + 10142.6),
            r("2026", "الربع الثالث", "Q3", 50000.0, 1, n, n, 250000.0, 1, n, n, 30000.0, 1, n, n, 330000.0),
        ]

    def run_itr(self, rows):
        content = xlsx_bytes({"1.2": rows})
        orig = ek.gastat_documents, ek.fetch
        ek.gastat_documents = lambda *a, **k: ("p", [("ITR_Sep2026 (1).xlsx", "u", 0)], "")
        ek.fetch = lambda url, **kw: FakeResponse(content=content)
        try:
            return ek.job_gastat_itr()[0]
        finally:
            ek.gastat_documents, ek.fetch = orig

    def test_itr_columns_found_by_header(self):
        for extra in (False, True):  # an inserted column must not shift the values
            out = self.run_itr(self.itr_rows(extra_col=extra))
            oil = {o.period: (o.value, o.status) for o in out["K-011"]}
            self.assertEqual(oil, {"2026-08": (85000.0, "Reported"), "2026-09": (86000.0, "Preliminary")})
            k8 = {(o.series, o.period): o.value for o in out["K-008"]}
            self.assertAlmostEqual(k8[("Non-oil exports incl. re-exports", "2026-09")], 28366.4)
        with self.assertRaises(ek.SourceError):  # parts no longer add up to total exports
            self.run_itr(self.itr_rows(oil_sep=-4.6))

    def test_mof_capex(self):
        rows = [["Expenditures"], [None, "Budget 2026", "Q1", "Q2", "Q3"], [None, None, 2026, 2026, 2026],
                ["Compensation", 500000, 130000, 131000, 132000],
                ["Non-financial Assets (CAPEX)", 180000, 43433, 46226, 47974]]
        content = xlsx_bytes({"Expenditures": rows})
        facts = ek.parse_mof_capex(content, "u")
        self.assertEqual([(o.period, o.value) for o in facts], [("2026-Q1", 43433), ("2026-Q2", 46226), ("2026-Q3", 47974)])

    def test_period_columns_two_row_header(self):
        rows = [["GDP by expenditure at current prices"], [None, 2025, None, None, None, 2026, None],
                [None, "Q1", "Q2", "Q3", "Q4", "Q1", "Q2"],
                ["Gross Fixed Capital Formation", 1, 2, 3, 4, 5, 6]]
        cols = ek._period_columns(rows)
        self.assertEqual(cols[1], (2025, 1))
        self.assertEqual(cols[6], (2026, 2))

    def test_newest_quarter_without_label_and_preliminary_years(self):
        # GASTAT table 1.7 (Q2 2026 edition): the last column has a value but no 'Q2' label
        rows = [["GDP By Expenditure Components at Current Prices"], [None, 2024, None, None, None, "2025*", None,
                                                                       None, None, "2026*", None],
                [None, "Q1", "Q2", "Q3", "Q4", "Q1", "Q2", "Q3", "Q4", "Q1", None],
                ["Gross Fixed Capital Formation", 1, 2, 3, 4, 5, 6, 7, 8, 358282, 344641]]
        cols = ek._period_columns(rows)
        self.assertEqual(cols[10], (2026, 2))
        starred = ek._starred_columns(rows)
        self.assertIn(10, starred)
        self.assertIn(5, starred)
        self.assertNotIn(4, starred)


class Html(unittest.TestCase):
    def test_yamama(self):
        months = ["2026-يوليو", "2026-أغسطس"]
        head = "<tr><th>Company</th>" + "".join(f"<th>{m}</th>" for m in months) + "</tr>"
        body = "".join(f"<tr><td>C{i}</td><td>100</td><td>1,000</td></tr>" for i in range(12))
        html = f'<table id="monthlySalesOfCementTable">{head}{body}</table>'
        out = ek.parse_yamama(html, "u")
        self.assertEqual([(o.period, o.value) for o in out], [("2026-07", 1200.0), ("2026-08", 12000.0)])

    def test_tasi(self):
        rows = [{"transactionDate": "2026/11/30", "previousClosePrice": "11,234.5"},
                {"transactionDate": "2026/11/27", "previousClosePrice": "11,100"}]
        html = ('<option value="M:TASI" selected>TASI</option><script>populateDataTable(JSON.stringify(' +
                json.dumps(rows) + "), 'perfSummary')</script>")
        out = ek.parse_tasi_page(html)
        self.assertEqual([(o.period, o.value) for o in out], [("2026-11-27", 11100.0), ("2026-11-30", 11234.5)])

class Browser(unittest.TestCase):
    """fetch_with_browser drives a local Chrome; subprocess is faked so the tests stay offline."""
    DENIED = ("<html><head><title>Access Denied</title></head><body><h1>Access Denied</h1>"
              "Reference #18.df21402.1797264245.27483be</body></html>")

    def fake_chrome(self, page="", error=None):
        calls = []

        def run(command, **kwargs):
            calls.append(command)
            if "--version" in command:
                return subprocess.CompletedProcess(command, 0, "Google Chrome 159.0.8154.58\n", "")
            if error:
                raise error
            return subprocess.CompletedProcess(command, 0, page, "")

        patches = [mock.patch.object(ek, "find_chrome", return_value="/fake/chrome"),
                   mock.patch.object(ek.subprocess, "run", side_effect=run)]
        for p in patches:
            p.start()
            self.addCleanup(p.stop)
        return calls

    def test_user_agent_is_a_normal_chrome_one(self):
        self.assertEqual(ek.chrome_user_agent("Google Chrome 159.0.8154.58", "linux"),
                         "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) "
                         "Chrome/159.0.0.0 Safari/537.36")
        self.assertIn("(Macintosh; Intel Mac OS X 10_15_7)",
                      ek.chrome_user_agent("Chromium 131.0.6778.85 built on Debian", "darwin"))

    def test_page_is_loaded_without_the_headless_user_agent(self):
        calls = self.fake_chrome(page="<html><title>Historical Reports</title></html>")
        html = ek.fetch_with_browser("https://example.test/page")
        self.assertIn("Historical Reports", html)
        command = calls[-1]
        self.assertEqual(command[-1], "https://example.test/page")
        user_agent = next(a for a in command if a.startswith("--user-agent="))
        self.assertNotIn("Headless", user_agent)
        self.assertIn("Chrome/159.0.0.0", user_agent)

    def test_access_denied_page_is_an_error_not_data(self):
        self.fake_chrome(page=self.DENIED)
        with self.assertRaisesRegex(ek.SourceError, "Access Denied"):
            ek.fetch_with_browser("https://example.test/page")

    def test_missing_chrome_is_a_clear_error(self):
        with mock.patch.object(ek, "find_chrome", return_value=None):
            with self.assertRaisesRegex(ek.SourceError, "Chrome"):
                ek.fetch_with_browser("https://example.test/page")

    def test_chrome_timeout_counts_as_a_network_problem(self):
        self.fake_chrome(error=subprocess.TimeoutExpired("chrome", 120))
        with self.assertRaises(ek.SourceError) as caught:
            ek.fetch_with_browser("https://example.test/page")
        self.assertRegex(str(caught.exception), ek.TRANSIENT_ERROR)

    @unittest.skipIf(not ek.find_chrome() or os.environ.get("GITHUB_ACTIONS"), "drives a real Chrome: local runs only")
    def test_script_result_comes_back_from_a_real_page(self):
        with tempfile.TemporaryDirectory() as tmp:
            page = Path(tmp) / "page.html"
            page.write_text("<title>t</title><p id='x'>41</p>", encoding="utf-8")
            script = "(async () => ({n: +document.getElementById('x').textContent + 1, ua: navigator.userAgent}))()"
            value = ek.run_in_browser(page.as_uri(), script, timeout=60)
        self.assertEqual(value["n"], 42)
        self.assertNotIn("Headless", value["ua"])


def tasi_close(day: str, value=10000.0):
    return ek.obs_day("K-015", "TASI close", date.fromisoformat(day), value, "index points", "u")


class Tasi(unittest.TestCase):
    """The page embeds the last month of closes; its date filter reaches back to 6 Jan 2007."""
    PAGE = ('<option class="opt" value="M:TASI" selected="selected">TASI</option><script>'
            'populateDataTable(JSON.stringify([{"transactionDate":"2026/12/14","previousClosePrice":"9,992.91"},'
            '{"transactionDate":"2026/12/13","previousClosePrice":"10,092.71"}]), \'perfSummary\')</script>')
    OLD = {"transactionDate": "2007/01/06", "previousClosePrice": "7,967.70"}

    def run_job(self, stored=(), history=None):
        """history: what the date filter returns, or the exception it raises."""
        blocked = ek.SourceError("HTTP 403 - the site blocks this runner")  # what requests gets from the CDN
        with mock.patch.object(ek, "fetch", side_effect=blocked), \
                mock.patch.object(ek, "fetch_with_browser", return_value=self.PAGE) as page, \
                mock.patch.object(ek, "run_in_browser", side_effect=[history]) as script:
            out, meta = ek.job_tadawul(list(stored))
        self.assertEqual(page.call_args.args[0], ek.TADAWUL_HIST + "?locale=en")
        return [(o.period, o.value) for o in out["K-015"]], meta, script

    def test_complete_history_needs_only_the_page(self):
        closes, meta, script = self.run_job([tasi_close("2007-01-06"), tasi_close("2026-12-13")])
        self.assertEqual(closes, [("2026-12-13", 10092.71), ("2026-12-14", 9992.91)])
        script.assert_not_called()

    def test_missing_older_days_are_read_from_2007(self):
        closes, meta, script = self.run_job([tasi_close("2026-12-13")], {"total": 1, "rows": [self.OLD]})
        self.assertEqual(closes, [("2007-01-06", 7967.70), ("2026-12-13", 10092.71), ("2026-12-14", 9992.91)])
        self.assertIn('"06-01-2007"', script.call_args.args[1])
        self.assertEqual(meta["report_errors"], [])

    def test_gap_after_an_outage_is_read_from_the_last_stored_day(self):
        row = {"transactionDate": "2026/10/05", "previousClosePrice": "10,500.00"}
        closes, _, script = self.run_job([tasi_close("2007-01-06"), tasi_close("2026-10-01")],
                                         {"total": 1, "rows": [row]})
        self.assertIn(("2026-10-05", 10500.0), closes)
        self.assertIn('"01-10-2026"', script.call_args.args[1])

    def test_failed_backfill_keeps_the_page_and_warns(self):
        closes, meta, _ = self.run_job(history=ek.SourceError("Chrome timed out"))
        self.assertEqual(len(closes), 2)
        self.assertIn("Chrome timed out", meta["report_errors"][0])

    def test_incomplete_backfill_is_a_warning_and_not_stored(self):
        closes, meta, _ = self.run_job(history={"total": 4979, "rows": [self.OLD]})  # would look complete if stored
        self.assertEqual(len(closes), 2)
        self.assertIn("1 of 4979", meta["report_errors"][0])


class Gastat(unittest.TestCase):
    def test_gastat_documents(self):
        html = ('<a href="/documents/20117/2435267/ITR+Sep2026.xlsx/abc-123?t=1">x</a>'
                '<a href="https://www.stats.gov.sa/documents/20117/2435267/ITR+non-oil+Oct2026.xlsx/zz?t=2">y</a>'
                '<a href="/documents/20117/2435267/ITR+Aug+2026.xlsx/def?t=3">z</a>')
        orig = ek.fetch
        ek.fetch = lambda url, **kw: FakeResponse(text=html)
        try:
            _, docs, _ = ek.gastat_documents(123481)
        finally:
            ek.fetch = orig
        period, name, url = ek.newest_doc(docs, include=r"^ITR", exclude=r"non", ext=".xlsx", period=ek.month_in_name)
        self.assertEqual((period, name), ((2026, 9), "ITR Sep2026.xlsx"))
        self.assertTrue(url.startswith("https://www.stats.gov.sa/documents/20117/2435267/ITR+Sep2026.xlsx/abc-123"))


class Sbs(unittest.TestCase):
    """GASTAT Structural Business Statistics: a one-year summary (sheet 1) and, since 2025, a time series by year
    with three columns each (small and medium, large, total)."""
    NAME = "Structural Business Statistics 2025.xlsx"
    SUMMARY = [["Statistical Indicators Summary for Structural Business Statistics 2025"], ["Thousands of riyals"],
               [6, "إجمالي فائض التشغيل", 2542193135.0, -0.0006, "Total Operating Surplus", 6]]
    SIZES_AR = ["*المنشآت متناهية الصغر والصغيرة والمتوسطة", "المنشآت الكبيرة**", "الإجمالي"]
    SIZES = ["Micro, small and medium establishments*", "Large establishments**", "Total"]
    SERIES = [["Time Series of Operating Surplus by Economic Activity and Establishment Size"],
              ["( آلاف الريالات    Thousand SR)"],
              ["الرمز", "النشاط الاقتصادي", 2024, None, None, 2025, None, None, "Economic activity", "Code"],
              [None, None, *SIZES_AR, *SIZES_AR],
              [None, None, *SIZES, *SIZES],
              ["ب", "التعدين", 5521204.0, 871030174.0, 876551378.0, 5796084.0, 758701356.0, 764497440.0, "Mining", "B"],
              ["الإجمالي", None, 713545798.0, 1830174491.0, 2543720289.0, 777472792.0, 1764720343.0, 2542193135.0,
               "Total"]]
    OTHER = [["Time Series of Operating Revenues by Economic Activity and Establishment Size"], *SERIES[1:]]

    def run_job(self, sheets):
        doc = (self.NAME, "https://www.stats.gov.sa/documents/sbs.xlsx", 0)
        with mock.patch.object(ek, "gastat_documents", return_value=("page", [doc], "html")), \
                mock.patch.object(ek, "fetch", return_value=FakeResponse(content=xlsx_bytes(sheets))):
            return [(o.period, o.value) for o in ek.job_gastat_sbs()[0]["K-025"]]

    def test_every_year_of_the_time_series_is_read(self):
        self.assertEqual(self.run_job({"1": self.SUMMARY, "8": self.OTHER, "11": self.SERIES}),
                         [("2024", 2543720.289), ("2025", 2542193.135)])

    def test_workbook_without_a_time_series_gives_its_own_year(self):
        self.assertEqual(self.run_job({"1": self.SUMMARY, "8": self.OTHER}), [("2025", 2542193.135)])

    def test_time_series_that_contradicts_the_summary_is_an_error(self):
        shifted = [*self.SERIES[:-1], ["الإجمالي", *self.SERIES[-1][2:], None]]  # total row one column to the left
        with self.assertRaisesRegex(ek.SourceError, "time series"):
            self.run_job({"1": self.SUMMARY, "11": shifted})


class Pos(unittest.TestCase):
    def test_pos_text(self):
        text = ("Weekly Points of Sale Transactions\n"
                "Sector 2 - 8 Nov 9 - 15 Nov 16 - 22 Nov 23 - 29 Nov\n"
                "Food 1 2 3 4 5 6 7 8\n"
                "Total 210,500 14,250,300 215,000 14,600,100 220,100 15,000,000 230,000 15,500,000\n")
        url = "https://www.sama.gov.sa/x/Weekly_Points_of_Sale_Transactions_Report_29_Nov_2026.pdf"
        out = ek.parse_pos_text(text, url)
        values = {(o.series, o.period): o.value for o in out}
        self.assertEqual(values[("Transactions (count)", "2026-11-02/2026-11-08")], 210500.0)
        self.assertAlmostEqual(values[("Transactions (value)", "2026-11-23/2026-11-29")], 15500.0)

    def test_total_row_is_oldest_week_first_even_when_a_header_line_runs_newest_first(self):
        # Report of 23 Nov 2024: the text layer repeats the week headers newest-first on one line, but the
        # Total row runs oldest-first; the weekly change (-8.7%) is newest vs the week before.
        text = ("Total الإجمالي 227,769 15,164,681 214,579 13,435,403 212,147 13,234,850 193,588 11,500,389 -8.7 -13.1\n"
                "27 Oct,24  -  02 Nov,24 Weekly Change التغير الأسبوعي \n"
                "17 Nov,24  -  23 Nov,24\n"
                "27 Oct,24  -  02 Nov,24 03 Nov,24  -  09 Nov,24 10 Nov,24  -  16 Nov,24\n"
                "17 Nov,24  -  23 Nov,2410 Nov,24  -  16 Nov,2403 Nov,24  -  09 Nov,24\n")
        url = "https://www.sama.gov.sa/x/Weekly_Points_of_Sale_Transactions_Report_23rd_Nov_2024.pdf"
        counts = {o.period: o.value for o in ek.parse_pos_text(text, url) if o.series == "Transactions (count)"}
        self.assertEqual(counts, {"2024-10-27/2024-11-02": 227769.0, "2024-11-03/2024-11-09": 214579.0,
                                  "2024-11-10/2024-11-16": 212147.0, "2024-11-17/2024-11-23": 193588.0})

    def test_total_row_that_contradicts_its_weekly_change_is_an_error(self):
        text = ("Sector 2 - 8 Nov 9 - 15 Nov 16 - 22 Nov 23 - 29 Nov\n"
                "Total 230,000 15,500,000 220,100 15,000,000 215,000 14,600,100 210,500 14,250,300 4.5 3.3\n")
        url = "https://www.sama.gov.sa/x/Weekly_Points_of_Sale_Transactions_Report_29_Nov_2026.pdf"
        with self.assertRaisesRegex(ek.SourceError, "weekly change"):
            ek.parse_pos_text(text, url)

    def test_weekly_changes_printed_without_a_space(self):
        # Report of 20 Mar 2021: "-2.1-1.1" is two changes, -2.1% (count) and -1.1% (value).
        text = ("Total  الإجمالي 74,531 7,341,772 91,204 9,879,423 87,814 8,548,601 86,005 8,458,197 -2.1-1.1\n"
                "21 Feb,21  -  27 Feb,21 28 Feb,21  -  06 Mar,21 07 Mar,21  -  13 Mar,21\n"
                "14 Mar,21  -  20 Mar,2107 Mar,21  -  13 Mar,2128 Feb,21  -  06 Mar,2121 Feb,21  -  27 Feb,21 Weekly\n")
        url = "https://www.sama.gov.sa/x/Weekly%20Point%20of%20Sales%20Transactions%20Report%2020Mar2021.pdf"
        counts = {o.period: o.value for o in ek.parse_pos_text(text, url) if o.series == "Transactions (count)"}
        self.assertEqual(counts["2021-02-21/2021-02-27"], 74531.0)
        self.assertEqual(counts["2021-03-14/2021-03-20"], 86005.0)


def pos_list_page(names, next_href="") -> str:
    """One page of SAMA's POS list view: SharePoint list data, "/" written as \\u002f."""
    rows = ", ".join('{"FileRef": "%s"}' % ("/en-US/Statistics/Indices/POS_EN/" + n).replace("/", ek.ESCAPED_SLASH)
                     for n in names)
    more = f'"NextHref" : "{next_href}", ' if next_href else ""
    return 'var WPQ1ListData = { "Row" : [' + rows + '], "FirstRow" : 1, ' + more + '"RowLimit" : 10 };'


def pos_week(end: date, value, url):
    return ek.obs_range("K-018", "Transactions (count)", end - timedelta(days=6), end, value, "thousand transactions", url)


class PosJob(unittest.TestCase):
    """The page lists 10 reports per page, newest first; "NextHref" links to the next 10."""
    PAGES = [[f"Report_{n:03d}.pdf" for n in range(start, start + 10)] for start in (1, 11, 21, 31)]

    def run_job(self, known=None, reports=None):
        """reports: file name -> observations; by default report n gives one week, n - 1 weeks before Dec 5."""
        fetched, read = [], []

        def fetch(url, **kwargs):
            fetched.append(url)
            first = re.search(r"PageFirstRow=(\d+)", url)
            page = (int(first.group(1)) - 1) // 10 if first else 0
            more = f"?Paged=TRUE&p_ID=9&PageFirstRow={page * 10 + 11}&View=x" if page + 1 < len(self.PAGES) else ""
            return FakeResponse(text=pos_list_page(self.PAGES[page], more))

        def report(url):
            name = url.rsplit("/", 1)[-1]
            read.append(name)
            if reports is not None:
                return reports[name]
            n = int(re.search(r"(\d+)\.pdf", name).group(1))
            return [pos_week(date(2026, 12, 5) - timedelta(weeks=n - 1), 1000 + n, url)]

        with mock.patch.object(ek, "fetch", side_effect=fetch), \
                mock.patch.object(ek, "_pos_report", side_effect=report):
            out, meta = ek.job_sama_pos(known)
        return out["K-018"], meta, fetched, read

    def url(self, n):
        return ek.SAMA + f"/en-US/Statistics/Indices/POS_EN/Report_{n:03d}.pdf"

    def test_every_list_page_is_read(self):
        out, meta, fetched, read = self.run_job()
        self.assertEqual(len(fetched), 4)
        self.assertEqual(len(read), 40)
        self.assertEqual((out[0].period_end, out[-1].period_end), ("2026-03-07", "2026-12-05"))  # 40 weeks
        self.assertEqual(meta["reports"], 40)

    def test_stored_reports_are_not_downloaded_again_except_the_newest_ten(self):
        known = {self.url(n) for n in range(1, 41) if n != 15}
        out, meta, fetched, read = self.run_job(known)
        self.assertEqual(read, [f"Report_{n:03d}.pdf" for n in list(range(1, 11)) + [15]])
        self.assertEqual(len(fetched), 3)  # page 3 holds only stored reports: older pages are not listed

    def test_week_overlapping_a_newer_reports_week_is_dropped(self):
        # The 30 Jun 2020 report prints "20 - 27 Jun"; the next reports print 21 - 27 Jun.
        self.PAGES = [["Report_001.pdf", "Report_002.pdf"]]
        newer, older = self.url(1), self.url(2)
        out, _, _, _ = self.run_job(reports={
            "Report_001.pdf": [pos_week(date(2020, 6, 27), 53786, newer)],
            "Report_002.pdf": [pos_week(date(2020, 6, 20), 46704, older),
                               ek.obs_range("K-018", "Transactions (count)", date(2020, 6, 20), date(2020, 6, 27),
                                            53786, "thousand transactions", older)]})
        self.assertEqual([(o.period, o.source_url) for o in out],
                         [("2020-06-14/2020-06-20", older), ("2020-06-21/2020-06-27", newer)])


def visual(text: str) -> str:
    return text[::-1]  # pdfplumber returns Arabic lines in visual order


def mc_overview_page() -> str:
    """Overview page of the Q3 2026 bulletin: the total only rounded ('1.9 million'; 1،9 with an Arabic comma)."""
    lines = ["نظره عامه علي", "سجل تجاري قائم في", "9" + chr(0x60C) + "1 05 سجل تجاري مصدر خلال",
             "المملكه حتي نهايه الربع", "مليون الف الربع الثالث 6202"]
    return "\n".join(visual(line) for line in lines)


def mc_statistics_page(establishments="1,259,108", companies="646,198", total="1,905,306", label="") -> str:
    """Statistics page of a bulletin (Q3 2026 figures by default): rounded total, establishments and companies,
    branch records, the 13 regions over two lines, then the exact total. Numbers come in reading order."""
    return "\n".join(["1.9", f"{companies} {establishments}", "48", "563,140 1,024,439",
                      "662,726 394,724 299,036 100,893 94,891 93,075 62,608",
                      "60,703 44,473 40,862 21,419 17,275 12,621",
                      total + (" " + visual(label) if label else "")])


class Mc(unittest.TestCase):
    def test_exact_total_from_the_statistics_page(self):
        self.assertEqual(ek.parse_mc_total_crs([mc_overview_page(), mc_statistics_page()]), 1905306.0)

    def test_total_labelled_for_all_regions(self):
        # Q1 2023 layout: establishments + companies (1,320,207) do not add up to the printed total
        page = mc_statistics_page(establishments="1,083,821", companies="236,386", total="1,319,907",
                                  label="سجل تجاري قائم في جميع مناطق المملكة")
        self.assertEqual(ek.parse_mc_total_crs([page]), 1319907.0)

    def test_rounded_total_alone_is_an_error(self):
        with self.assertRaises(ek.SourceError):
            ek.parse_mc_total_crs([mc_overview_page()])

    def test_unconfirmed_large_numbers_are_ignored(self):
        page = "\n".join(["22220022", "111122228888", "1,500,000"])  # doubled glyphs and an amount
        with self.assertRaises(ek.SourceError):
            ek.parse_mc_total_crs([page])


class McJob(unittest.TestCase):
    PAGE = ('<a href="/ar/mediacenter/Documents/MCQ1-2026.pdf">Q1</a>'
            '<a href="/ar/mediacenter/Documents/MCAQ2-2026.pdf">Q2</a>'
            '<a href="/ar/mediacenter/Documents/MCAQ32026.pdf">Q3</a>')
    BULLETINS = {"MCQ1-2026.pdf": [mc_statistics_page("1,272,264", "623,082", "1,895,346")],
                 "MCAQ2-2026.pdf": [mc_statistics_page("1,280,505", "638,007", "1,918,512")],
                 "MCAQ32026.pdf": [mc_overview_page(), mc_statistics_page()]}

    def run_job(self, bulletins):
        """bulletins: file name -> page texts, or an exception raised when that file is read."""
        def fetch(url, **kwargs):
            if url == ek.MC_BULLETINS:
                return FakeResponse(text=self.PAGE)
            return FakeResponse(content=url.rsplit("/", 1)[-1].encode())

        def pdf_pages(content, max_pages=None):
            pages = bulletins[content.decode()]
            if isinstance(pages, Exception):
                raise pages
            return pages

        with mock.patch.object(ek, "fetch", side_effect=fetch), \
                mock.patch.object(ek, "pdf_text_pages", side_effect=pdf_pages):
            return ek.job_mc()

    def test_every_bulletin_on_the_page_is_read(self):
        out, meta = self.run_job(self.BULLETINS)
        self.assertEqual([(o.period, o.value) for o in out["K-035"]],
                         [("2026-Q1", 1895346.0), ("2026-Q2", 1918512.0), ("2026-Q3", 1905306.0)])
        self.assertTrue(out["K-035"][0].source_url.endswith("/MCQ1-2026.pdf"))
        self.assertEqual(meta["report_errors"], [])

    def test_unreadable_older_bulletin_is_a_warning(self):
        out, meta = self.run_job(dict(self.BULLETINS, **{"MCQ1-2026.pdf": [mc_overview_page()]}))
        self.assertEqual([o.period for o in out["K-035"]], ["2026-Q2", "2026-Q3"])
        self.assertEqual(len(meta["report_errors"]), 1)
        self.assertIn("MCQ1-2026.pdf", meta["report_errors"][0])

    def test_unreadable_newest_bulletin_fails_the_job(self):
        with self.assertRaisesRegex(ek.SourceError, "MCAQ32026.pdf"):
            self.run_job(dict(self.BULLETINS, **{"MCAQ32026.pdf": [mc_overview_page()]}))


def capex_row(kind, year, value, category="Non-Financial Assets (CAPEX)", unit="Billion Riyals"):
    return {"Category": category, "Classification Level": "Non-Financial Assets", "Classification": "Expenditures",
            "Type": kind, "Year": year, "Unit": unit, "Value": value}


class MofCapexTypes(unittest.TestCase):
    """MoF operational and capital expenditures (JSON): one type per year, and some type names end with a space."""
    ROWS = [capex_row("Actual ", 2024, 190.6642), capex_row("Actual ", 2025, 168.5133149),
            capex_row("Actual ", 2025, 560.2, category="Expenses (OPEX)"),
            capex_row("Estimated", 2026, 182.04), capex_row("Budget ", 2027, 178.2)]

    def run_job(self, rows):
        with mock.patch.object(ek, "fetch_json", return_value={"fileName": "x.csv", "values": rows}):
            return ek.job_mof_capex_types()[0]["K-036"]

    def test_actual_estimated_and_budget_capex_are_separate_series(self):
        out = self.run_job(self.ROWS)
        self.assertEqual([(o.series, o.period, o.value, o.unit) for o in out],
                         [("Actual", "2024", 190664.2, "SAR million"), ("Actual", "2025", 168513.3149, "SAR million"),
                          ("Estimated", "2026", 182040.0, "SAR million"), ("Budget", "2027", 178200.0, "SAR million")])

    def test_rows_that_cannot_be_trusted_are_an_error(self):
        for problem, rows in {
            "no CAPEX rows": [r for r in self.ROWS if "OPEX" in r["Category"]],
            "unit": [*self.ROWS, capex_row("Budget ", 2028, 180000.0, unit="Million Riyals")],
            "type": [*self.ROWS, capex_row("Forecast", 2028, 180.0)],
            "twice": [*self.ROWS, capex_row("Budget", 2027, 179.0)],
            "value None": [*self.ROWS, capex_row("Budget ", 2028, None)],
            "value 178200": [*self.ROWS, capex_row("Budget ", 2028, 178200.0)],
            "year": [*self.ROWS, capex_row("Budget ", None, 180.0)],
        }.items():
            with self.subTest(problem), self.assertRaisesRegex(ek.SourceError, problem):
                self.run_job(rows)

    def test_answer_without_values_is_an_error(self):
        for answer in ([], {"message": "no data"}, {"values": None}):
            with self.subTest(answer), mock.patch.object(ek, "fetch_json", return_value=answer), \
                    self.assertRaisesRegex(ek.SourceError, "no CAPEX rows"):
                ek.job_mof_capex_types()


class Sama14(unittest.TestCase):
    def rows(self):
        n = None
        q = lambda label, year, banks, fin, total: [label, year, *banks, *fin, *total]  # noqa: E731
        return [
            ["القائمة الرئيسية Main List"] + [n] * 15 + ["قائمة الإحصاءات النقدية والمالية Money and Banking"],
            [],
            ["Table 14: Credit Facilities Provided To MSMEs"] + [n] * 15 + ["جدول 14: حجم التسهيلات المقدمة"],
            ["(Million)"] + [n] * 15 + ["(مليون)"],
            [n, n, "حجم التسهيلات المقدم من القطاع المصرفي", n, n, n, n, "حجم التسهيلات المقدم من قطاع شركات التمويل",
             n, n, n, n, "إجمالي حجم التسهيلات", n, n, n, n],
            ["نهاية", n, "Credit Facilities Provided by Banks", n, n, n, n,
             "Credit Facilities Provided by Finance Companies", n, n, n, n, "Total Credit Facilities", n, n, n, n],
            ["الفترة", n] + ["متناهية", "صغيرة", "متوسطة", "الإجمالي", "نسبة من إجمالي"] * 3,
            ["End of", n, "الصغر", n, n, n, "تسهيلات المصارف", "الصغر", n, n, n, "تسهيلات شركات التمويل",
             "الصغر", n, n, n, "التسهيلات"],
            ["Period", n, "Micro", "Small", "Medium", "Total", "Percentage of Total", "Micro", "Small", "Medium",
             "Total", "Percentage of Total Finance", "Micro", "Small", "Medium", "Total", "Percentage of Total"],
            [n] * 6 + ["Banks' Credit Facilities", n, n, n, n, "Companies' Credit Facilities", n, n, n, n,
                       "Credit Facilities"],
            q(2024, n, [39598.2, 113976.5, 179926.5, 333501.2, 0.0937882], [2587.6, 8274.0, 7355.6, 18217.2, 0.1892965],
              [42185.8, 122250.5, 187282.2, 351718.4, 0.0963049]),
            q(2025, n, [80073.0, 154418.9, 212155.7, 446647.6, 0.1128559], [3216.5, 9353.4, 9355.9, 21925.8, 0.2036030],
              [83289.5, 163772.3, 221511.5, 468573.3, 0.1152597]),
            [],
            q("Q4", 2025, [80073.0, 154418.9, 212155.7, 446647.6, 0.1128559], [3216.5, 9353.4, 9355.9, 21925.8, 0.2036030],
              [83289.5, 163772.3, 221511.5, 468573.3, 0.1152597]),
            q("Q1", 2026, [85547.7, 160364.8, 220746.9, 466659.4, 0.1161251], [3538.0, 9378.3, 9612.1, 22528.4, 0.2041763],
              [89085.7, 169743.0, 230359.0, 489187.7, 0.1184781]),
            q("Q2", 2026, [82740.6, 162688.4, 222174.8, 467603.8, 0.1143115], [4018.9, 9557.8, 9618.5, 23195.2, 0.2054665],
              [86759.6, 172246.2, 231793.3, 490799.1, 0.1167596]),
            [],
            ["Note: According to the classification of MSMEs"] + [n] * 15 + ["ملاحظة: التصنيفات أعلاه"],
        ]

    def test_layout_of_the_bulletin(self):
        out = ek.parse_sama_msme(self.rows(), "u")
        values = {(o.series, o.period): (round(o.value, 3), o.unit) for o in out}
        self.assertEqual(values[("Total Credit Facilities | Percentage of Total Credit Facilities", "2026-Q2")],
                         (11.676, "percent"))
        self.assertEqual(values[("Credit Facilities Provided by Banks | Percentage of Total Banks' Credit Facilities",
                                 "2026-Q2")], (11.431, "percent"))
        self.assertEqual(values[("Credit Facilities Provided by Banks | Total", "2025-Q4")], (446647.6, "SAR million"))
        self.assertIn(("Credit Facilities Provided by Finance Companies | Percentage of Total Finance Companies' "
                       "Credit Facilities", "2026-Q1"), values)
        self.assertEqual(len({o.series for o in out}), 15)
        self.assertEqual(sorted({o.period for o in out}), ["2025-Q4", "2026-Q1", "2026-Q2"])  # annual rows skipped


class Storage(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())
        self._data = ek.DATA_DIR
        ek.DATA_DIR = self.tmp / "data"

    def tearDown(self):
        ek.DATA_DIR = self._data
        shutil.rmtree(self.tmp)

    def permits(self, months, value=lambda i: 5000 + i, start=1):
        return [ek.obs_month("K-013", "Building permits issued", *months_ago(n), value(n), "permits", "u")
                for n in range(start, start + months)]

    def test_history_is_kept_and_new_periods_added(self):
        last, year_before = months_ago(1), months_ago(13)
        ek.write_outputs([ek.obs_month("K-005", "Total imports", *year_before, 60000, "SAR million", "u")],
                         {"results": []})
        report = run_jobs([
            ek.Job("t1", ("K-005",), lambda: ({"K-005": [ek.obs_month("K-005", "Total imports", *last, 74131.1,
                                                                      "SAR million", "u")]}, {})),
            ek.Job("t3", ("K-015",), lambda: (_ for _ in ()).throw(ek.SourceError("HTTP 403"))),
        ])
        self.assertEqual(len(stored_obs("K-005")), 2)  # the older period is kept
        status = {r["kpi_id"]: r["status"] for r in report["results"]}
        self.assertEqual((status["K-005"], status["K-015"], status["K-010"]), ("ok", "failed", "manual"))
        latest = json.loads((ek.DATA_DIR / "latest.json").read_text())["latest"]
        self.assertAlmostEqual(latest[0]["yoy_growth_pct"], round((74131.1 / 60000 - 1) * 100, 4))
        self.assertIn("K-005", ek.markdown_summary(report))

    def test_budget_of_a_year_is_kept_when_the_source_turns_it_into_an_estimate(self):
        for kind, value in (("Budget ", 178.2), ("Estimated", 181.5), ("Actual ", 180.9)):  # 2027, a year apart
            with mock.patch.object(ek, "fetch_json", return_value={"values": [capex_row(kind, 2027, value)]}):
                run_jobs([next(job for job in ek.JOBS if job.kpis == ("K-036",))])
        self.assertEqual({o["series"]: round(o["value"]) for o in stored_obs("K-036")},
                         {"Budget": 178200, "Estimated": 181500, "Actual": 180900})

    def test_shrinking_source_does_not_delete_history(self):
        ek.write_outputs(self.permits(24), {"results": []})
        report = run_jobs([ek.Job("sts", ("K-013",), lambda: ({"K-013": self.permits(2)}, {}))])
        self.assertEqual(len(stored_obs("K-013")), 24)
        self.assertEqual(result(report, "K-013")["status"], "ok")

    def test_consistency_guard_blocks_shifted_values(self):
        ek.write_outputs(self.permits(12), {"results": []})
        shifted = lambda: ({"K-013": self.permits(12, value=lambda i: -4.6 * i)}, {})  # noqa: E731 - wrong column
        report = run_jobs([ek.Job("sts", ("K-013",), shifted)])
        row = next(r for r in report["results"] if r["kpi_id"] == "K-013")
        self.assertEqual(row["status"], "failed")
        self.assertIn("Consistency check failed", row["message"])
        self.assertTrue(all(o["value"] >= 5000 for o in stored_obs("K-013")))  # stored values untouched
        report = run_jobs([ek.Job("sts", ("K-013",), shifted)], reset={"K-013"})  # a genuine change: --reset
        self.assertEqual(next(r for r in report["results"] if r["kpi_id"] == "K-013")["status"], "ok")
        self.assertTrue(all(o["value"] <= 0 for o in stored_obs("K-013")))

    def test_small_revisions_pass_the_guard(self):
        ek.write_outputs(self.permits(12), {"results": []})
        revised = lambda: ({"K-013": self.permits(12, value=lambda i: 5000 + i + (300 if i < 3 else 0))}, {})  # noqa
        report = run_jobs([ek.Job("sts", ("K-013",), revised)])
        self.assertEqual(result(report, "K-013")["status"], "ok")

    def test_reset_keeps_series_of_a_failed_job(self):
        q = ek.obs_quarter
        y = months_ago(3)[0]
        ek.write_outputs([q("K-016", "DataSaudi (MoF)", y, 1, 40000, "SAR million", "u"),
                          q("K-016", "MoF actual", y, 1, 41000, "SAR million", "u")], {"results": []})
        run_jobs([ek.Job("ds", ("K-016",), lambda: ({"K-016": [q("K-016", "DataSaudi (MoF)", y, 2, 42000,
                                                                 "SAR million", "u")]}, {})),
                  ek.Job("mof", ("K-016",), lambda: (_ for _ in ()).throw(ek.SourceError("HTTP 404")))],
                 reset={"K-016"})
        series = sorted({(o["series"], o["period"]) for o in stored_obs("K-016")})
        self.assertEqual(series, [("DataSaudi (MoF)", f"{y}-Q2"), ("MoF actual", f"{y}-Q1")])

    def test_jobs_see_the_stored_report_urls_except_for_reset_kpis(self):
        ek.write_outputs([pos_week(date(2026, 12, 5), 268886, "u1")], {"results": []})
        seen = []
        job = ek.Job("pos", ("K-018",), lambda: (seen.append(set(ek.stored_sources("K-018"))), ({}, {}))[1])
        run_jobs([job])
        run_jobs([job], reset={"K-018"})
        self.assertEqual(seen, [{"u1"}, set()])

    def test_stale_source_is_flagged(self):
        old = [ek.obs_month("K-013", "Building permits issued", *months_ago(n), 5000, "permits", "u")
               for n in (30, 31)]
        report = run_jobs([ek.Job("sts", ("K-013",), lambda: ({"K-013": old}, {}))])
        row = result(report, "K-013")
        self.assertEqual(row["status"], "stale")
        self.assertIn("has not published newer data", row["message"])

    def test_job_errors_become_warnings(self):
        job = ek.Job("mof", ("K-016",), lambda: ({"K-016": [ek.obs_quarter("K-016", "MoF actual", *months_ago(4)[:1],
                                                                            1, 1.0, "SAR million", "u")]},
                                                 {"errors": ["2025: HTTP 500"]}))
        report = run_jobs([job])
        self.assertEqual(result(report, "K-016")["warnings"], ["mof: 2025: HTTP 500"])

    def test_second_attempt_after_network_error(self):
        calls = {"n": 0}

        def flaky():
            calls["n"] += 1
            if calls["n"] == 1:
                raise ek.SourceError("Network error for https://example: ReadTimeout")
            return {"K-013": [ek.obs_month("K-013", "Building permits issued", *months_ago(1), 1200, "permits",
                                           "u")]}, {}

        report = run_jobs([ek.Job("flaky", ("K-013",), flaky),
                           ek.Job("blocked", ("K-015",), lambda: (_ for _ in ()).throw(ek.SourceError("HTTP 403")))])
        rows = {r["kpi_id"]: r for r in report["results"]}
        self.assertEqual(calls["n"], 2)
        self.assertEqual(rows["K-013"]["status"], "ok")
        self.assertEqual(rows["K-013"]["attempts"], 2)
        self.assertEqual(rows["K-015"]["status"], "failed")  # HTTP 403 is not retried
        self.assertNotIn("attempts", rows["K-015"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
