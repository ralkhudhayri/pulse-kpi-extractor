# pulse-kpi-extractor

Daily extractor for the PULSE Golden List (Phase 1) KPIs, for DataLexing.
One script, `extract_kpis.py`, reads every KPI that has a public source and writes clean,
dated observations to `data/`. GitHub Actions runs it every day.

## الخلاصة

- سكربت واحد (`extract_kpis.py`) يسحب كل الـKPIs اللي لها مصدر عام، ويشتغل على GitHub Actions كل ساعة ونص (16 مرة باليوم، منها 9:30 الصبح بتوقيت الرياض).
- المصادر: GASTAT (API + ملفات Excel)، DataSaudi (API)، SAMA (Excel + PDF)، وزارة المالية (Excel + PDF + JSON)، وزارة التجارة (PDF)، اليمامة (HTML)، وتداول (HTML).
- يُقرأ من PDF في اثنين من الـ KPIs: K-018 (نقاط البيع من SAMA)، K-035 (نشرة وزارة التجارة). الباقي يُقرأ من Excel أو API لأنها أدق.
- موقع الهيئة العامة للإحصاء (www.stats.gov.sa) صار عليه حماية من البوتات من 21 ديسمبر 2026، فصفحاته وملفاته تُقرأ من داخل Chrome (متصفح واحد لكل تشغيل). لو رفض الموقع طلب، السكربت يوقف التواصل معه لين التشغيل الجاي.
- لو فشل مصدر بسبب الشبكة، السكربت يعيد المحاولة مرة ثانية بعد دقيقتين. لو فشل نهائياً، يتسجل الخطأ في `data/run_report.json` وتبقى آخر قيم محفوظة كما هي.
- التاريخ ما ينمسح أبداً في التشغيل العادي. ولو تغيّر شكل ملف المصدر، السكربت يفشل بوضوح بدل ما يكتب أرقام غلط. ولو مصدر وقف تحديث، تطلع حالته "stale".

## How it runs

- Schedule: every 90 minutes, 16 runs a day (00:30, 02:00, 03:30 ... 23:00 UTC; this includes 06:30 UTC, 09:30 Riyadh). GitHub can start scheduled runs late or skip one under heavy load.
- Every run installs the requirements, runs the offline unit tests, extracts all automated KPIs and commits `data/` back to the repo.
- A job that fails on a network problem (timeout, HTTP 5xx) gets a second attempt after 2 minutes. GASTAT's site is sometimes slow or returns 502.
- GASTAT's website (www.stats.gov.sa) has had a bot check (F5) since 21 Dec 2026. It answers plain HTTP clients with a JavaScript challenge page, rejects Chrome when Chrome says it is driven by a script (`navigator.webdriver`), and blocks an address for a while (from 10 minutes to several hours, seen in December 2026) after repeated attempts or after a client reuses a browser's cookies. So its pages and files are read inside one headless Chrome per run: the check is passed once, then every page and file is fetched from inside the page. If the site rejects a request ("Request Rejected"), the run stops contacting it until the next run, so a block is not made longer. The GASTAT database (database.stats.gov.sa) has no such check and is read directly.
- The last step turns the run red if an automated KPI failed, except K-015 (kept out until a GitHub-hosted run confirms that Chrome gets past Saudi Exchange's CDN).
- A KPI whose newest period is too old (monthly data older than 200 days after the period ends, quarterly 300, yearly 760, weekly 45) gets the status "stale": the source has stopped publishing. It does not turn the run red, but it shows in the summary and in `run_report.json`.
- A push that changes the script also writes `debug/` (structure dumps of some source files).

Manual run: Actions > PULSE KPI extraction > Run workflow. The options are:

| Option | Effect |
|---|---|
| extract | Run the extraction (on by default) |
| inspect | Write the `debug/` dumps |
| raw | Save the newest source files (Excel, PDF, HTML) to the `raw-sources` branch, for repairing a parser offline |
| raw_only | With raw: only files whose name matches this regular expression (e.g. `mof_`) |

Run locally (needs internet access to the Saudi sources; K-015 and the KPIs read from GASTAT's website (K-001, K-002, K-008, K-011, K-013, K-021, K-025, K-039) also need Google Chrome or Chromium):

    pip install -r requirements.txt
    python extract_kpis.py                  # all KPIs
    python extract_kpis.py --only K-005,K-017
    python extract_kpis.py --inspect        # write debug/ dumps
    python extract_kpis.py --save-raw raw   # download the source files into raw/

## Outputs (data/)

| File | Content |
|---|---|
| observations.csv / observations.json | Every observation: kpi_id, series, period, frequency, period_start, period_end, value, unit, status, source_url, note |
| latest.json | Latest value per KPI and series, with the same period last year and YoY growth % |
| kpi/K-xxx.json | One file per KPI: catalogue entry + all observations |
| run_report.json | Status of each KPI in the last run (ok, failed, pending, manual, no_source...) with the error message |
| kpi_catalog.csv | For all 43 KPIs: source, approved link, what the link really provides, extraction method |

Units: money is in SAR million (divide by 1,000 for SAR billion). Each row carries its own unit.
`status` is "Preliminary" when the source marks a figure as preliminary (GASTAT's `*`).
History is never deleted by a normal run: fresh values replace stored values of the same period, and periods a source no longer shows are kept.

Safety checks, so that a changed source layout makes a KPI fail instead of writing wrong numbers:

- Columns are found by their header text where tables have headers (ITR, STS, SAMA table 14, BCI).
- Values must pass range checks. For example, the ITR parts must add up to total exports, and the BCI index must stay in range.
- If most stored periods of a series would change by more than 20%, or its unit changes, nothing is written. The KPI fails with "Consistency check failed".

## KPI coverage

| KPI | Name | Source | Data format | Method |
|---|---|---|---|---|
| K-001 | FDI (Actual) | GASTAT FDI publications | Excel | Inflow, Outflow and Net inflow: quarterly from 2023 Q1 (newest quarterly workbook), and yearly from 2016 as totals, by sector (18 ISIC sections; Public administration is counted under Other service activities) and by country (167 countries and "Not Defined") (newest annual workbook). FDI stock at the end of each year from 2015, as a total, by sector and by country (newest annual workbook). Each run reads the newest files GASTAT has published |
| K-002 | GFCF (Actual) | GASTAT | Excel + PDF (quarterly GDP) | Tables 1.7 (current prices) and 2.17 (real, chain-linked) |
| K-003 | Cement sales | Yamama Cement | HTML table | Sum of companies, monthly |
| K-004 | Bank credit to private sector (12a) | DataSaudi (SAMA) | JSON API | Grand total |
| K-005 | Total imports | GASTAT database | JSON API | Monthly |
| K-006 | Private sector imports | SAMA | Excel (monthly bulletin) | Tables 20 and 21 |
| K-007 | Capital goods imports | GASTAT database | JSON API | End use = GFCF |
| K-008 | Non-oil exports | GASTAT | Excel + PDF (ITR) | National non-oil, re-exports and their sum |
| K-009 | SAIBOR | DataSaudi (SAMA) | JSON API | Monthly average |
| K-011 | Oil exports | GASTAT | Excel + PDF (ITR) | Table 1.2 |
| K-012 | Exports | GASTAT database | JSON API | Monthly |
| K-013 | Building permits | GASTAT | Excel + PDF (STS) | Table 7 |
| K-015 | TASI | Saudi Exchange | HTML + JSON | Loaded in headless Chrome (the CDN refuses plain HTTP clients); daily closes since 6 Jan 2007: a run reads the page's last ~22 trading days, and older days only while they are not stored yet |
| K-016 | Government CAPEX | MoF + DataSaudi | Excel + PDF; JSON API | Two series |
| K-017 | PMI | DataSaudi | JSON API | Monthly |
| K-018 | POS | SAMA | PDF only | Weekly totals from May 2020: every report in the page's list (10 a page); the newest 10 are read every run, older ones only until their weeks are stored |
| K-021 | Business Confidence Index | GASTAT | Excel + PDF | Index and monthly change, overall and 3 sectors |
| K-025 | Operating surplus | GASTAT | Excel + PDF (SBS) | Yearly total from 2019, from the newest workbook's time-series sheet |
| K-026 | SME credit share | SAMA | Interactive report; the same table is in the monthly bulletin (Excel, table 14) | 15 quarterly series: amounts and shares for banks, finance companies and total |
| K-027 | Bank lending to private sector | DataSaudi (SAMA) | JSON API | Same series as K-004 |
| K-035 | Total commercial registrations | Ministry of Commerce | PDF only | Every quarterly bulletin on the page (Q1 2023 on); exact total from each bulletin's statistics page |
| K-036 | CAPEX budget announcement | MoF | JSON | Category "Non-Financial Assets (CAPEX)", yearly: Actual (2018 on), Estimated and Budget as separate series |
| K-039 | Gross domestic savings rate | GASTAT | Excel + PDF (national accounts) | Calculated, yearly: (GDP - final consumption) / GDP; also gross saving / GDP |

Not automated (no public link): K-001-B, K-002-B, K-010, K-022, K-023, K-033 (internal/manual);
K-014, K-019, K-020, K-024, K-034, K-037, K-040, K-041 (no source); K-029 to K-032 (on hold); K-028, K-038 (excluded).

## Open points for the KPI owners

- K-001: on 2026-12-23 the owner moved K-001 from the GASTAT database (approved report 9514900, "Quarterly Outflow") to GASTAT's FDI publications (category 123583). All three series are extracted until the owner picks one. FDI stock (the annual workbook's tables 1.1 and 2.1, assets/liabilities methodology) is stored as "Stock (yearly)", "Stock by sector: ..." and "Stock by country: ..."; some stock cells are negative as published (55 in the 2025 workbook). Each run reads the newest quarterly and the newest annual workbook: a file's period comes from its name, and a workbook whose name gives none is opened when it is listed above the newest named ones (GASTAT lists the newest first). A newer file revises the periods it shows; periods it drops stay stored. **2025 differs between the two files:** the Q2 2026 quarterly workbook (30 Sep 2026) gives 2025 quarters that add up to inflow 135,811, outflow 13,869 and net 121,943 (SAR million); the annual 2025 workbook (15 Oct 2026) gives inflow 159,114, outflow 77,723 and net 81,391 for 2025, with revised quarters on its sheet 3.1. The stored quarters follow the quarterly workbook until GASTAT publishes the next one. Countries and sectors keep the names their series had (`FDI_COUNTRY_NAMES`, `ISIC_SECTIONS`); "Congo, Republic of" is stored as the files name it (the database called the same figures "Congo (the Democratic Republic of )"). The switch changed 28 stored values: 2025 Q4 (inflow, outflow, net), Other service activities 2016-2020 (it now includes Public administration, as GASTAT's files do) and the net inflow of Burundi, Channel Islands and Côte d'Ivoire 2016-2020.
- K-007: the approved link (9516309) has no capital-goods split; report 9516308 (end use = GFCF) is used.
- K-026: table 14 has several shares. Which one is the KPI: banks' MSME share of bank credit, or the total including finance companies?
- K-035: the overview page rounds the total (e.g. 1.9 million), but each bulletin's statistics page prints the exact count (establishments + companies, also the sum of the 13 regions). That exact count is used; Q1 2023's parts do not add up, so its labelled total is taken.
- K-036: the source gives each year one type (in December 2026: Actual to 2025, Estimated 2026, Budget 2027). When a year moves on, its earlier figure stays stored, so budget, estimate and actual can be compared. Budget 2026 (SAR 162 billion) is not in this source; it was read from the MoF Budget Statement (PDF), the source until December 2026. `--reset K-036` would lose it.
- K-039: two definitions are extracted: gross domestic savings (GDP minus final consumption) and gross national saving, both as % of GDP.
- K-015: Saudi Exchange's CDN (Akamai) answers HTTP 403 to plain HTTP clients such as `requests` from any network, and to headless Chrome when it says "HeadlessChrome". The page is loaded in Chrome with a normal User-Agent instead. This works from GitHub-hosted runners (since 15 Dec 2026). Older closes come from the page's own date filter, which has nothing before 6 Jan 2007.
- K-004 and K-027 are the same DataSaudi series.

## Maintenance

- A failing KPI shows in the run summary and in `data/run_report.json` with the exact error.
- To repair a parser: run the workflow with extract off and raw on, fetch the `raw-sources` branch, and test the parser locally on the saved files.
- After a genuine change at the source (a rebase, a new unit) that the consistency check blocks, or after a parser fix: `python extract_kpis.py --only K-002 --reset K-002` drops that KPI's stored history and keeps the fresh data.
- Library versions are pinned in `requirements.txt` (only the CA bundle `certifi` is left open). To upgrade, change a version, push, and check that the tests and the run stay green.
- www.mof.gov.sa does not send its intermediate certificate; `certs/` holds the public DigiCert intermediate used to verify it.
