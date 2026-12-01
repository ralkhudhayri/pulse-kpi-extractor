"""Offline tests: parsers and storage logic with synthetic inputs (no network)."""
import io
import json
import shutil
import sys
import tempfile
import unittest
from datetime import datetime
from pathlib import Path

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


class Mc(unittest.TestCase):
    visual = staticmethod(lambda text: text[::-1])  # pdfplumber returns Arabic lines in visual order

    def test_total_crs_full_number(self):
        v = self.visual
        pages = [v("عدد السجلات التجارية المصدرة") + " 120,000\n" +
                 v("إجمالي السجلات التجارية القائمة") + " 1,712,345\n" +
                 v("السجلات القائمة للتجارة الإلكترونية") + " 52,259\n"]
        self.assertEqual(ek.parse_mc_total_crs(pages), (1712345.0, "exact"))
        with self.assertRaises(ek.SourceError):
            ek.parse_mc_total_crs([v("إجمالي السجلات") + " 1,000,000 2,000,000"])

    def test_total_crs_in_millions(self):
        # Overview page of the Q3 2026 bulletin (two text columns interleaved; 1،9 = 1.9 with an Arabic comma)
        lines = ["نظره عامه علي", "نمو السجلات التجاريه", "سجل تجاري قائم في",
                 "9" + chr(0x60C) + "1 05 سجل تجاري مصدر خلال", "المملكه حتي نهايه الربع",
                 "مليون الف الربع الثالث 6202", "الثالث 6202", "سجل تجاري قائم نمو السجلات القائمه",
                 "2.1 للمؤسسات حتي نهايه 01% للمؤسسات خلال 5"]
        page = "\n".join(self.visual(line) for line in lines)
        ecommerce = "\n".join(self.visual(line) for line in ["52% 952,25", "سجل تجاري بنهايه الربع",
                                                             "للتجاره الالكترونيه بنهايه"])
        self.assertEqual(ek.parse_mc_total_crs([ecommerce, page]), (1900000, "rounded"))


class BudgetStatement(unittest.TestCase):
    def test_capex_budget_of_the_statement_year(self):
        visual = lambda lines: "\n".join(line[::-1] for line in lines)  # noqa: E731
        outturn = visual(["تطورات اداء الماليه العامه (مليار ما لم يذكر غير ذلك)",
                          "فعلي ميزانيه توقعات التغير السنوي *", "5202م 6202م 6202م",
                          "االصول غير الماليه (النفقات الراسماليه) 961 261 281 0.8%"])
        estimates = visual(["تقديرات اداء الماليه العامه (مليار ما لم يذكر غير ذلك)", "ميزانيه توقعات ميزانيه",
                            "6202م 6202م 7202م", "االيرادات", "اجمالي االيرادات 741,1 191,1 202,1",
                            "المصروفات (النفقات التشغيليه) 151,1 452,1 412,1",
                            "االصول غير الماليه (النفقات الراسماليه) 261 281 871", "عجز الميزانيه -561 -542 -191"])
        obs = ek.parse_budget_statement_capex([outturn, estimates], "u")
        self.assertEqual((obs.period, obs.value, obs.unit), ("2027", 178000.0, "SAR million"))
        with self.assertRaises(ek.SourceError):
            ek.parse_budget_statement_capex([outturn], "u")  # budget year appears twice: not the estimates table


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

    def test_run_merge_latest(self):
        old = [ek.obs_month("K-005", "Total imports", 2025, 9, 60000, "SAR million", "u"),
               ek.obs_range("K-018", "Transactions (count)", ek.date(2026, 1, 1), ek.date(2026, 1, 7), 5, "t", "u")]
        ek.write_outputs(old, {"results": []})
        fresh_jobs = [
            ek.Job("t1", ("K-005",), lambda: ({"K-005": [ek.obs_month("K-005", "Total imports", 2026, 9, 74131.1,
                                                                      "SAR million", "u")]}, {})),
            ek.Job("t2", ("K-018",), lambda: ({"K-018": [ek.obs_range("K-018", "Transactions (count)",
                                                                      ek.date(2026, 11, 2), ek.date(2026, 11, 8), 9,
                                                                      "t", "u")]}, {}), merge=True),
            ek.Job("t3", ("K-015",), lambda: (_ for _ in ()).throw(ek.SourceError("HTTP 403")), merge=True),
        ]
        orig = ek.JOBS
        ek.JOBS = fresh_jobs
        try:
            report = ek.run(None, set())
        finally:
            ek.JOBS = orig
        stored = json.loads((ek.DATA_DIR / "observations.json").read_text())["observations"]
        k5 = [o for o in stored if o["kpi_id"] == "K-005"]
        k18 = [o for o in stored if o["kpi_id"] == "K-018"]
        self.assertEqual([o["period"] for o in k5], ["2026-09"])          # replaced
        self.assertEqual(len(k18), 2)                                      # merged
        status = {r["kpi_id"]: r["status"] for r in report["results"]}
        self.assertEqual(status["K-005"], "ok")
        self.assertEqual(status["K-015"], "failed")
        self.assertEqual(status["K-010"], "manual")
        latest = ek.build_latest([ek.obs_month("K-005", "T", 2025, 9, 100, "SAR million", "u"),
                                  ek.obs_month("K-005", "T", 2026, 9, 110, "SAR million", "u")])
        self.assertAlmostEqual(latest[0]["yoy_growth_pct"], 10.0)
        self.assertIn("K-005", ek.markdown_summary(report))

    def test_second_attempt_after_network_error(self):
        calls = {"n": 0}

        def flaky():
            calls["n"] += 1
            if calls["n"] == 1:
                raise ek.SourceError("Network error for https://example: ReadTimeout")
            return {"K-013": [ek.obs_month("K-013", "Building permits issued", 2026, 9, 1200, "permits", "u")]}, {}

        orig, pause = ek.JOBS, ek.RETRY_PAUSE_SECONDS
        ek.JOBS = [ek.Job("flaky", ("K-013",), flaky),
                   ek.Job("blocked", ("K-015",), lambda: (_ for _ in ()).throw(ek.SourceError("HTTP 403")))]
        ek.RETRY_PAUSE_SECONDS = 0
        try:
            report = ek.run(None, set())
        finally:
            ek.JOBS, ek.RETRY_PAUSE_SECONDS = orig, pause
        rows = {r["kpi_id"]: r for r in report["results"]}
        self.assertEqual(calls["n"], 2)
        self.assertEqual(rows["K-013"]["status"], "ok")
        self.assertEqual(rows["K-013"]["attempts"], 2)
        self.assertEqual(rows["K-015"]["status"], "failed")  # HTTP 403 is not retried
        self.assertNotIn("attempts", rows["K-015"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
