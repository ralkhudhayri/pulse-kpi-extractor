#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PULSE KPI extractor (DataLexing)
================================

Daily job that pulls every automatable KPI of the PULSE Golden List (Phase 1)
from its approved public source and writes normalised outputs to ./data.

Usage
    python extract_kpis.py                    extract all automated KPIs
    python extract_kpis.py --only K-005,K-017 extract selected KPIs
    python extract_kpis.py --reset K-002      drop the stored history of a KPI and keep only fresh data
    python extract_kpis.py --inspect          dump source-file structures to ./debug
    python extract_kpis.py --save-raw DIR     download the newest source files into DIR (parser work)
    python extract_kpis.py --summary FILE     also write a Markdown run summary
    python extract_kpis.py --strict           exit 1 if an automated KPI failed

Outputs (./data)
    observations.csv / observations.json  every observation (history is kept)
    latest.json                           latest value per KPI and series (+ same period last year)
    kpi/<KPI_ID>.json                     one file per KPI (catalogue entry + observations)
    run_report.json                       per-KPI status of the last run
    kpi_catalog.csv                       source, approved link, data format and method per KPI
"""
from __future__ import annotations

import argparse
import calendar
import csv
import io
import json
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import threading
import traceback
from dataclasses import asdict, dataclass, fields
from datetime import date, datetime, timedelta, timezone
from html import unescape
from pathlib import Path
from typing import Callable
from urllib.parse import unquote, urljoin

import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

ROOT = Path(__file__).resolve().parent
DATA_DIR = ROOT / "data"
DEBUG_DIR = ROOT / "debug"
RIYADH = timezone(timedelta(hours=3), "Asia/Riyadh")
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36")

GASTAT = "https://www.stats.gov.sa"
GASTAT_DB = "https://database.stats.gov.sa/Build_Reports"
DATASAUDI_API = "https://api.datasaudi.sa/tesseract/data.jsonrecords"
SAMA = "https://www.sama.gov.sa"
SAMA_MONTHLY_PAGES = (
    SAMA + "/ar-sa/statistics/pages/monthlystatistics.aspx",
    SAMA + "/en-US/Statistics/Pages/MonthlyStatistics.aspx",
)
SAMA_POS_PAGE = SAMA + "/en-US/Statistics/Indices/Pages/POS.aspx"
SAMA_SME_REPORT = SAMA + "/en-US/Publications/EconomicReports/Pages/report.aspx?cid=55"
MOF_LIST = "https://www.mof.gov.sa/ar/budget-performance-reports"
MOF_CAPEX_TYPES = ("https://ncgrintegration-ncgr-prod.lfr.cloud/dashboard-data/en_US/expenditures/"
                   "operational-capital")
MC_BULLETINS = "https://mc.gov.sa/ar/mediacenter/Pages/newslettes.aspx"
YAMAMA = "https://www.yamamacement.com/ar/Reports/FullReport"
TADAWUL_HIST = ("https://www.saudiexchange.sa/wps/portal/saudiexchange/newsandreports/"
                "reports-publications/historical-reports")

SAR_MN = "SAR million"
ESCAPED_SLASH = "\\" + "u002f"  # SharePoint JSON writes "/" as backslash-u002f


# --------------------------------------------------------------------------------------
# KPI catalogue (Golden List V1.4, column "Link approved by internal owner")
# --------------------------------------------------------------------------------------
@dataclass(frozen=True)
class Kpi:
    id: str
    name: str
    source: str
    link: str
    data_format: str   # what the approved link actually provides
    method: str        # how this script reads it
    frequency: str
    status: str        # automated | manual | no_source | on_hold | excluded
    note: str = ""


GS_DB = GASTAT_DB + "/main/home/build-report?reportData={}&fetchSavedSlice=true"
GS_TAB = GASTAT + "/{}/statistics-tabs?tab=436312&category={}"

CATALOG: list[Kpi] = [
    Kpi("K-001", "Foreign Direct Investment (FDI) [Actual]", "GASTAT", GS_DB.format(9514900),
        "JSON API (GASTAT database) + Excel (GASTAT FDI publications)",
        "API: flexmonster select on DSD_FDI_Q_BIIT_V_MV; yearly by sector and by country on DSD_FDI_Y_ISIC_BIIT_V_MV "
        "and DSD_FDI_Y_COUNTRY_BIIT_V_MV. Excel: newest quarterly and annual FDI workbooks (GASTAT category 123583) "
        "for the periods the database does not have", "Quarterly; yearly by sector and country",
        "automated",
        "Approved report 9514900 is 'Quarterly Outflow'. Per decision, Inflow, Outflow and Net inflow are all extracted. "
        "Yearly totals and by sector and by country come from the database's yearly FDI reports (9514898 to 9514905). "
        "Net inflow by country = inflow minus outflow: the database has 0 for most countries before 2024. GASTAT's FDI "
        "workbooks add the periods the database does not have (quarters from 2023 to the newest, the newest year by "
        "sector and by country); for a period both have, the database's value is kept."),
    Kpi("K-001-B", "Foreign Direct Investment (FDI) [Forecasting]", "MISA (E-Views)", "OneDrive (internal)",
        "Internal Excel", "Manual upload", "Quarterly", "manual"),
    Kpi("K-002", "Gross Fixed Capital Formation (GFCF) [Actual]", "GASTAT",
        GASTAT + "/ar/statistics?index=119021&subindex=120034",
        "Landing page; data in the quarterly GDP publication (Excel + PDF)",
        "Excel: newest 'GDP Qn YYYY' workbook on category 120038", "Quarterly", "automated",
        "Approved link is the National Accounts landing page, not a file."),
    Kpi("K-002-B", "Gross Fixed Capital Formation (GFCF) [Forecasting]", "MISA (E-Views)", "OneDrive (internal)",
        "Internal Excel", "Manual upload", "Quarterly", "manual"),
    Kpi("K-003", "Yamama Cement (cement sales)", "Yamama Cement", YAMAMA,
        "HTML table", "HTML scrape: sum of companies per month", "Monthly", "automated",
        "Unit is thousand tonnes (Golden List says Billion Riyals)."),
    Kpi("K-004", "Bank Credit to the Private Sector (12a)", "DataSaudi (SAMA)",
        "https://datasaudi.sa/ar#lending-to-the-private-sector", "JSON API (DataSaudi)",
        "API: cube lending_private_sector, Grand Total", "Monthly", "automated",
        "Same series as K-027."),
    Kpi("K-005", "Total Imports", "GASTAT", GS_DB.format(9516309), "JSON API (GASTAT database)",
        "API: DPV_IMP_CP21_EFFT020101, monthly sum of all CPC sections", "Monthly", "automated"),
    Kpi("K-006", "Private Sector Imports", "SAMA", SAMA + "/en-US/Statistics/Pages/MonthlyStatistics.aspx",
        "Excel (Monthly Statistical Bulletin)", "Excel: bulletin tables 20 and 21, Grand Total", "Monthly", "automated"),
    Kpi("K-007", "Capital Goods Imports", "GASTAT", GS_DB.format(9516309), "JSON API (GASTAT database)",
        "API: DPV_IMP_ENDU_EFFT020101 (report 9516308), end use 'Gross Fixed Capital Formation'", "Monthly",
        "automated", "Owner link is 9516309 (CPC sections), which has no capital-goods split; 9516308 is used."),
    Kpi("K-008", "Non-oil Exports", "GASTAT", GS_TAB.format("ar", 123481), "Excel + PDF (monthly ITR)",
        "Excel: newest ITR workbook, table 1.2 (national non-oil + re-exports)", "Monthly", "automated"),
    Kpi("K-009", "Monthly Average SAIBOR Interest Rate", "DataSaudi (SAMA)", "https://datasaudi.sa/ar#lending-rates",
        "JSON API (DataSaudi)", "API: cube sama_interest_rates_month", "Monthly", "automated"),
    Kpi("K-010", "Number of Investment Registrations", "MISA (SAP BW)", "Internal integration",
        "Internal database", "Database connector (not in this script)", "Daily", "manual"),
    Kpi("K-011", "Oil Exports", "GASTAT", GS_TAB.format("ar", 123481), "Excel + PDF (monthly ITR)",
        "Excel: newest ITR workbook, table 1.2 oil exports", "Monthly", "automated"),
    Kpi("K-012", "Exports", "GASTAT", GS_DB.format(9516298), "JSON API (GASTAT database)",
        "API: DPV_EXP_ENDU_EFFT010101, monthly sum of all end uses", "Monthly", "automated"),
    Kpi("K-013", "Building Permits Issued", "GASTAT", GS_TAB.format("ar", 123342), "Excel + PDF (monthly STS)",
        "Excel: newest STS workbook, table 7", "Monthly", "automated"),
    Kpi("K-014", "CDS Spreads", "Bloomberg", "Subscription needed", "Paid terminal", "-", "Monthly", "no_source"),
    Kpi("K-015", "Stock Market Index Performance (TASI)", "Saudi Exchange", TADAWUL_HIST,
        "HTML page with embedded JSON", "Page loaded in headless Chrome; TASI daily closes from its embedded JSON",
        "Daily", "automated",
        "Closes since 6 Jan 2007, read once through the page's date filter. The CDN answers HTTP 403 to plain HTTP "
        "clients, so this needs Chrome/Chromium."),
    Kpi("K-016", "Government Capital Expenditures", "MoF + DataSaudi", MOF_LIST + " | https://datasaudi.sa/ar/#public-finances",
        "MoF: Excel + PDF quarterly reports; DataSaudi: JSON API",
        "Excel: MoF 'Expenditures' sheet, Non-financial assets (CAPEX); API: DataSaudi public finances",
        "Quarterly", "automated", "Two series: 'MoF actual' and 'DataSaudi'. GASTAT source has no link."),
    Kpi("K-017", "Purchasing Managers Index (Non-oil)", "DataSaudi (Riyad Bank / S&P Global)",
        "https://datasaudi.sa/en/#purchasing-manager-index", "JSON API (DataSaudi)", "API: cube pmi", "Monthly", "automated"),
    Kpi("K-018", "Point of Sale (POS)", "SAMA", SAMA_POS_PAGE, "PDF only (weekly reports)",
        "PDF: page-1 'Total' row of every weekly report in the page's list", "Weekly", "automated",
        "The list has every report since June 2020, 10 a page; the newest 10 are read every run, older ones once."),
    Kpi("K-019", "Composite Investment Environment Index", "Unknown", "-", "-", "-", "Half Year", "no_source"),
    Kpi("K-020", "Investor Confidence Index", "Unknown", "-", "-", "-", "Half Year", "no_source"),
    Kpi("K-021", "Business Confidence Index", "GASTAT", GS_TAB.format("en", 1340144), "Excel + PDF (monthly BCI)",
        "Excel: newest BCI workbook, tables 2 and 3", "Monthly", "automated",
        "GASTAT now publishes monthly (Golden List says Half Year)."),
    Kpi("K-022", "PIF Capital Expenditures", "PIF", "Email", "Excel by email", "Manual upload", "Quarterly", "manual"),
    Kpi("K-023", "Shareek Program Capital Expenditures", "Shareek", "Email", "Excel by email", "Manual upload",
        "Quarterly", "manual"),
    Kpi("K-024", "Corporate Bond Issuances", "Unknown", "-", "-", "-", "Monthly", "no_source"),
    Kpi("K-025", "Operating Surplus Value", "GASTAT", GS_TAB.format("en", 123038), "Excel + PDF (yearly SBS)",
        "Excel: newest Structural Business Statistics workbook, time series of total operating surplus", "Yearly",
        "automated", "2019 on. GASTAT's older Economic Survey (2005-2018) is a different survey and is not mixed in."),
    Kpi("K-026", "Credit Facilities to SMEs (% Share)", "SAMA", SAMA_SME_REPORT,
        "Interactive report (ASP.NET); the same table is in the SAMA monthly bulletin (Excel, table 14)",
        "Excel: SAMA Monthly Statistical Bulletin, table 14", "Quarterly", "automated"),
    Kpi("K-027", "Bank Lending to Private Sector", "DataSaudi (SAMA)", "https://datasaudi.sa/ar/#lending-to-the-private-sector",
        "JSON API (DataSaudi)", "API: cube lending_private_sector, Grand Total", "Monthly", "automated",
        "Same series as K-004."),
    Kpi("K-028", "Machinery and Equipment Imports", "-", "Excluded", "-", "-", "Monthly", "excluded"),
    Kpi("K-029", "Planned and Completed Deals in KSA", "HEAM office", "NA", "-", "-", "-", "on_hold"),
    Kpi("K-030", "Value of Bankable Opportunities", "HEAM office", "NA", "-", "-", "-", "on_hold"),
    Kpi("K-031", "Number of Bankable Opportunities", "HEAM office", "NA", "-", "-", "-", "on_hold"),
    Kpi("K-032", "Opportunity-to-Deal Conversion Rate", "HEAM office", "NA", "-", "-", "-", "on_hold"),
    Kpi("K-033", "Drop-off Rate Between Registration and Actual Investment", "MISA + external", "Integration",
        "Internal + external integration", "-", "Quarterly", "manual"),
    Kpi("K-034", "FDI Announcements", "fDi Markets / fDi Monitor", "Subscription needed", "-", "-", "-", "no_source"),
    Kpi("K-035", "Total Number of Commercial Registrations", "Ministry of Commerce", "https://mc.gov.sa/nl",
        "PDF only (quarterly business-sector bulletin)", "PDF: every bulletin on the page, statistics page",
        "Quarterly", "automated",
        "Bulletin is quarterly (Golden List says Monthly); exact total = establishments + companies, Q1 2023 on."),
    Kpi("K-036", "Capital Expenditure Budget Announcement", "MoF", MOF_CAPEX_TYPES,
        "JSON", "JSON: category 'Non-Financial Assets (CAPEX)', one series per type", "Yearly", "automated",
        "Actual, Estimated and Budget (SAR billion converted to SAR million). The source has one type per year; a "
        "year's earlier figures are kept. Budget 2026 is from the MoF Budget Statement (PDF), the source until "
        "Dec 2026."),
    Kpi("K-037", "Domestic Investment Flow Series", "Unknown", "-", "-", "-", "-", "no_source"),
    Kpi("K-038", "Committed Capex Plan - National Center for Privatization", "-", "Excluded", "-", "-", "-", "excluded"),
    Kpi("K-039", "Gross Domestic Savings Rate", "GASTAT", GS_TAB.format("en", 120038),
        "Excel + PDF (annual national accounts)", "Excel: newest Annual National Accounts workbook", "Yearly",
        "automated"),
    Kpi("K-040", "Committed Capital in Commercial Registrations", "Unknown", "-", "-", "-", "-", "no_source"),
    Kpi("K-041", "Committed Capex for Deals of VROs and NIC", "Unknown", "-", "-", "-", "-", "no_source"),
]
CATALOG_BY_ID = {k.id: k for k in CATALOG}
EXPECTED_BLOCKED = {"K-015"}  # failures here do not fail --strict


# --------------------------------------------------------------------------------------
# Observation model
# --------------------------------------------------------------------------------------
@dataclass
class Obs:
    kpi_id: str
    series: str
    period: str
    frequency: str
    period_start: str
    period_end: str
    value: float
    unit: str
    status: str = "Reported"
    source_url: str = ""
    note: str = ""

    def key(self) -> tuple[str, str, str]:
        return (self.kpi_id, self.series, self.period)


def _month_end(y: int, m: int) -> date:
    return date(y, m, calendar.monthrange(y, m)[1])


def obs_month(kpi, series, y, m, value, unit, url, status="Reported", note=""):
    return Obs(kpi, series, f"{y:04d}-{m:02d}", "Monthly", date(y, m, 1).isoformat(),
               _month_end(y, m).isoformat(), float(value), unit, status, url, note)


def obs_quarter(kpi, series, y, q, value, unit, url, status="Reported", note=""):
    m1 = 3 * q - 2
    return Obs(kpi, series, f"{y:04d}-Q{q}", "Quarterly", date(y, m1, 1).isoformat(),
               _month_end(y, m1 + 2).isoformat(), float(value), unit, status, url, note)


def obs_year(kpi, series, y, value, unit, url, status="Reported", note=""):
    return Obs(kpi, series, f"{y:04d}", "Yearly", date(y, 1, 1).isoformat(), date(y, 12, 31).isoformat(),
               float(value), unit, status, url, note)


def obs_day(kpi, series, d: date, value, unit, url, status="Reported", note=""):
    return Obs(kpi, series, d.isoformat(), "Daily", d.isoformat(), d.isoformat(), float(value), unit, status, url, note)


def obs_range(kpi, series, start: date, end: date, value, unit, url, freq="Weekly", status="Reported", note=""):
    return Obs(kpi, series, f"{start.isoformat()}/{end.isoformat()}", freq, start.isoformat(), end.isoformat(),
               float(value), unit, status, url, note)


class SourceError(RuntimeError):
    """A source responded unexpectedly (blocked, layout changed, file missing...)."""


# --------------------------------------------------------------------------------------
# HTTP
# --------------------------------------------------------------------------------------
def _ca_bundle():
    """certifi + certs/*.pem (www.mof.gov.sa does not send its DigiCert intermediate)."""
    try:
        import certifi
    except ImportError:
        return True
    extra = sorted((ROOT / "certs").glob("*.pem"))
    if not extra:
        return certifi.where()
    bundle = Path(tempfile.gettempdir()) / "pulse_kpi_ca_bundle.pem"
    parts = [Path(certifi.where()).read_text(encoding="utf-8")] + [p.read_text(encoding="utf-8") for p in extra]
    bundle.write_text("\n".join(parts), encoding="utf-8")
    return str(bundle)


def _session() -> requests.Session:
    s = requests.Session()
    retry = Retry(total=3, connect=3, read=2, status=3, backoff_factor=3,
                  status_forcelist=(429, 500, 502, 503, 504),
                  allowed_methods=frozenset({"GET", "POST"}), raise_on_status=False)
    adapter = HTTPAdapter(max_retries=retry, pool_connections=10, pool_maxsize=10)
    s.mount("https://", adapter)
    s.mount("http://", adapter)
    s.headers.update({"User-Agent": UA, "Accept-Language": "en-US,en;q=0.9,ar;q=0.8"})
    return s


SESSION = _session()
VERIFY = _ca_bundle()
TIMEOUT = (20, 150)


def _short(url: str, n: int = 120) -> str:
    return url if len(url) <= n else url[:n] + "..."


_HOST_FAILURES: dict[str, int] = {}
BROWSER_HOSTS = {"www.stats.gov.sa"}  # read only through Chrome: their bot check refuses plain HTTP clients
MAX_BROWSER_STARTS = 2  # per site and run: a session, and one more if the site challenges it again
_BROWSERS: dict[str, "SiteBrowser"] = {}  # host -> the run's Chrome for it, closed when the run ends
_BROWSER_STARTS: dict[str, int] = {}
_BLOCKED: dict[str, str] = {}  # host -> why: it rejected a request (bot protection); not contacted again this run
_BROWSER_LOCK = threading.Lock()


class Rejected(SourceError):
    """The site's bot protection rejected the request (F5's 'Request Rejected' page)."""


def fetch(url: str, *, method: str = "GET", params=None, headers=None, json_body=None,
          timeout=TIMEOUT, max_seconds: float = 240) -> requests.Response:
    """HTTP request with retries, a hard limit on total download time (slow sites trickle data)
    and a per-run circuit breaker: after two network failures a host is skipped for the rest of the run.
    Sites in BROWSER_HOSTS are read inside Chrome instead (GET only)."""
    host = requests.utils.urlparse(url).hostname or ""
    if host in _BLOCKED:
        raise SourceError(_BLOCKED[host])
    if _HOST_FAILURES.get(host, 0) >= 2:
        raise SourceError(f"Skipped: {host} failed twice earlier in this run")
    try:
        if host in BROWSER_HOSTS and method == "GET" and not params and not json_body:
            return _fetch_in_browser(url, host, max_seconds)
        return _fetch(url, method, params, headers, json_body, timeout, max_seconds)
    except Rejected as error:
        _BLOCKED[host] = (f"{host} rejected a request earlier in this run (bot protection); "
                          "not contacted again until the next run")
        raise
    except SourceError as error:
        if "HTTP " not in str(error):  # network errors and slow downloads count; HTTP answers do not
            _HOST_FAILURES[host] = _HOST_FAILURES.get(host, 0) + 1
        raise


def bot_check(r: requests.Response) -> str | None:
    """'challenge' when an HTML answer is F5's JavaScript challenge page instead of the content, 'rejected'
    when it is F5's block page, else None."""
    if "html" not in (r.headers.get("Content-Type") or "").lower():
        return None
    head = r.content[:30000]
    if re.search(rb"<title>\s*Request Rejected\s*</title>", head, re.I):
        return "rejected"
    if b"/TSPD/" in head and BOT_CHALLENGE_TEXT.encode() in head:
        return "challenge"
    return None


def _fetch_in_browser(url: str, host: str, seconds: float) -> requests.Response:
    """GET from inside the run's Chrome for the site (opened on first use; opened again, once, if the site
    challenges it again). F5 blocks the address of a client that reuses a browser's cookies, so the site only ever
    sees the browser."""
    with _BROWSER_LOCK:
        while True:
            browser = _BROWSERS.get(host)
            if browser is None:
                starts = _BROWSER_STARTS.get(host, 0)
                if starts >= MAX_BROWSER_STARTS:
                    raise SourceError(f"{host} still answers with its bot protection challenge after {starts} "
                                      "Chrome sessions in this run")
                _BROWSER_STARTS[host] = starts + 1
                browser = _BROWSERS[host] = open_site_browser(f"https://{host}/")
            status, content_type, body = browser.get(url, timeout=seconds)
            r = requests.Response()
            r.status_code, r._content, r._content_consumed, r.url = status, body, True, url
            r.headers["Content-Type"] = content_type
            r.encoding = requests.utils.get_encoding_from_headers(r.headers)
            check = bot_check(r)
            if check == "rejected":
                support = re.search(rb"support ID is:\s*<?(\d+)", body)
                _BROWSERS.pop(host).close()
                raise Rejected(f"{host} rejected the request (bot protection; support ID "
                               f"{support.group(1).decode() if support else '?'}): {_short(url)}")
            if check == "challenge":
                _BROWSERS.pop(host).close()
                continue
            if status != 200:
                raise SourceError(f"HTTP {status} for {_short(url)}")
            return r


def close_site_browsers() -> None:
    while _BROWSERS:
        _BROWSERS.popitem()[1].close()


def _fetch(url, method, params, headers, json_body, timeout, max_seconds) -> requests.Response:
    started = time.monotonic()
    try:
        r = SESSION.request(method, url, params=params, headers=headers, json=json_body,
                            timeout=timeout, verify=VERIFY, stream=True)
        if r.status_code == 200:
            chunks = []
            for chunk in r.iter_content(chunk_size=65536):
                chunks.append(chunk)
                if time.monotonic() - started > max_seconds:
                    r.close()
                    raise SourceError(f"Download exceeded {max_seconds:.0f}s: {_short(url)}")
            r._content = b"".join(chunks)
    except requests.exceptions.SSLError as error:
        raise SourceError(f"TLS error for {_short(url)}: {error}") from error
    except requests.exceptions.RequestException as error:
        raise SourceError(f"Network error for {_short(url)}: {type(error).__name__}: {error}") from error
    if r.status_code != 200:
        hint = " - the site blocks this runner" if r.status_code in (401, 403) else ""
        raise SourceError(f"HTTP {r.status_code} for {_short(url)}{hint}")
    return r


CHROME_NAMES = ("google-chrome", "google-chrome-stable", "chromium", "chromium-browser",
                "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome")
_UA_SYSTEMS = {"darwin": "Macintosh; Intel Mac OS X 10_15_7", "win32": "Windows NT 10.0; Win64; x64"}


def find_chrome() -> str | None:
    """Chrome or Chromium: $CHROME_BIN, else the usual names (GitHub's Ubuntu runners have google-chrome)."""
    names = ((os.environ["CHROME_BIN"],) if os.environ.get("CHROME_BIN") else ()) + CHROME_NAMES
    return next((path for path in map(shutil.which, names) if path), None)


def chrome_user_agent(version_output: str, platform: str = sys.platform) -> str:
    """The User-Agent a normal Chrome of this version sends. Headless Chrome says "HeadlessChrome",
    which Saudi Exchange's CDN refuses."""
    m = re.search(r"\b(\d+)\.\d+\.\d+\.\d+\b", version_output)
    if not m:
        raise SourceError(f"Unexpected Chrome version output: {version_output.strip()[:80]!r}")
    system = _UA_SYSTEMS.get(platform, "X11; Linux x86_64")
    return f"Mozilla/5.0 ({system}) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/{m.group(1)}.0.0.0 Safari/537.36"


def _chrome_command(chrome: str, profile: str) -> list[str]:
    """Headless Chrome with a throwaway profile and the User-Agent of a normal Chrome. Driven through its
    DevTools port, Chrome tells pages it is automated (navigator.webdriver); GASTAT's bot check rejects that,
    so it is switched off, as it already is for --dump-dom."""
    version = subprocess.run([chrome, "--version"], capture_output=True, text=True, timeout=30).stdout
    command = [chrome, "--headless=new", "--disable-gpu", "--no-first-run", "--no-default-browser-check",
               "--disable-blink-features=AutomationControlled",
               f"--user-data-dir={profile}", f"--user-agent={chrome_user_agent(version)}"]
    if os.environ.get("GITHUB_ACTIONS") == "true":
        command.insert(1, "--no-sandbox")  # throwaway CI VM; Chrome's sandbox can fail to start there
    return command


def fetch_with_browser(url: str, *, timeout: float = 120) -> str:
    """Page HTML as headless Chrome renders it. Saudi Exchange's CDN (Akamai) answers 403 "Access Denied"
    to scripted HTTP clients such as requests, whatever headers they send, but serves a real browser."""
    chrome = find_chrome()
    if not chrome:
        raise SourceError(f"Chrome/Chromium not found (install it or set CHROME_BIN); needed for {_short(url)}")
    try:
        with tempfile.TemporaryDirectory() as profile:
            command = _chrome_command(chrome, profile) + ["--virtual-time-budget=15000", "--dump-dom", url]
            done = subprocess.run(command, capture_output=True, text=True, encoding="utf-8", errors="replace",
                                  timeout=timeout)
    except subprocess.TimeoutExpired as error:
        raise SourceError(f"Chrome timed out after {timeout:.0f}s loading {_short(url)}") from error
    except OSError as error:
        raise SourceError(f"Chrome could not start ({chrome}): {error}") from error
    html = done.stdout
    if re.search(r"<title>\s*Access Denied", html, re.I):
        raise SourceError(f"Access Denied (HTTP 403) for {_short(url)} even in Chrome - the site blocks this runner")
    if done.returncode != 0 or not html.strip():
        raise SourceError(f"Chrome failed (exit {done.returncode}) for {_short(url)}: {done.stderr.strip()[-300:]}")
    return html


class Chrome:
    """Headless Chrome on a throwaway profile, opened on url and driven through its DevTools port on localhost.
    limit() sets the time the next steps may take; a step that runs out raises a SourceError saying so."""

    def __init__(self, url: str, *, timeout: float, doing: str):
        import websocket
        self.url, self.process, self.connection, self.calls = url, None, None, 0
        chrome = find_chrome()
        if not chrome:
            raise SourceError(f"Chrome/Chromium not found (install it or set CHROME_BIN); needed for {_short(url)}")
        self.profile = tempfile.TemporaryDirectory(ignore_cleanup_errors=True)
        self.limit(timeout, doing)
        try:
            self.process = subprocess.Popen(_chrome_command(chrome, self.profile.name) + ["--remote-debugging-port=0", url],
                                            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            port_file = Path(self.profile.name) / "DevToolsActivePort"  # Chrome writes the port it picked here
            while not (port_file.exists() and port_file.read_text().strip()):
                if self.process.poll() is not None:
                    raise SourceError(f"Chrome failed (exit {self.process.returncode}) for {_short(url)}")
                time.sleep(min(0.2, self.left()))
            port = port_file.read_text().split()[0]
            tabs = requests.get(f"http://127.0.0.1:{port}/json/list", timeout=min(10, self.left())).json()
            target = next(tab["webSocketDebuggerUrl"] for tab in tabs if tab["type"] == "page")
            self.connection = websocket.create_connection(target, timeout=self.left(), suppress_origin=True)
        except BaseException as error:
            self.close()
            converted = self._converted(error)
            if converted is error:
                raise
            raise converted from error

    def limit(self, seconds: float, doing: str, target: str | None = None) -> None:
        self.deadline = time.monotonic() + seconds
        self.late = SourceError(f"Chrome timed out after {seconds:.0f}s {doing} {_short(target or self.url)}")

    def left(self) -> float:
        if time.monotonic() >= self.deadline:
            raise self.late
        return self.deadline - time.monotonic()

    def _converted(self, error: BaseException) -> BaseException:
        import websocket
        if isinstance(error, websocket.WebSocketTimeoutException):
            return self.late
        if isinstance(error, (OSError, StopIteration, requests.RequestException, websocket.WebSocketException)):
            return SourceError(f"Chrome could not be driven for {_short(self.url)}: {type(error).__name__}: {error}")
        return error

    def call(self, method: str, params: dict | None = None) -> dict:
        """The command's result; empty when the command failed (as while the page navigates)."""
        try:
            self.calls += 1
            number = self.calls
            self.connection.send(json.dumps({"id": number, "method": method, "params": params or {}}))
            while True:
                self.connection.settimeout(self.left())
                reply = json.loads(self.connection.recv())
                if reply.get("id") == number:
                    return reply.get("result", {})
        except Exception as error:  # noqa: BLE001 - converted to SourceError where it is Chrome's
            converted = self._converted(error)
            if converted is error:
                raise
            raise converted from error

    def evaluate(self, expression: str) -> dict:
        return self.call("Runtime.evaluate", {"expression": expression, "awaitPromise": True, "returnByValue": True})

    def wait_for(self, expression: str):
        """Value of a JavaScript expression once it is no longer null; tried again while the page navigates."""
        while (value := self.evaluate(expression).get("result", {}).get("value")) is None:
            time.sleep(min(0.5, self.left()))
        return value

    def close(self) -> None:
        if self.connection:
            self.connection.close()
            self.connection = None
        if self.process:
            self.process.terminate()
            try:
                self.process.wait(timeout=10)
            except subprocess.TimeoutExpired:
                self.process.kill()
                self.process.wait()
            self.process = None
        self.profile.cleanup()

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        self.close()


def run_in_browser(url: str, script: str, *, timeout: float = 180):
    """Load a page in headless Chrome, run a JavaScript expression in it (a promise is awaited) and return its
    value. For data a page only loads on request."""
    with Chrome(url, timeout=timeout, doing="running a script on") as chrome:
        title = chrome.wait_for("document.readyState === 'complete' && location.href !== 'about:blank' "
                                "? document.title : null")
        if re.match(r"\s*Access Denied", title, re.I):
            raise SourceError(f"Access Denied (HTTP 403) for {_short(url)} even in Chrome - "
                              "the site blocks this runner")
        answer = chrome.evaluate(script)
        if "result" not in answer or "exceptionDetails" in answer:
            detail = answer.get("exceptionDetails", {})
            detail = detail.get("exception", {}).get("description") or detail.get("text") or "no result"
            raise SourceError(f"Script failed on {_short(url)}: {detail[:300]}")
        return answer["result"].get("value")


BOT_CHALLENGE_TEXT = "enable JavaScript to view the page content"  # F5's challenge page (GASTAT's website)
_IN_PAGE_GET = """(async () => {
  const r = await fetch(%s, {credentials: 'include'});
  const bytes = new Uint8Array(await r.arrayBuffer());
  let text = '';
  for (let i = 0; i < bytes.length; i += 32768) text += String.fromCharCode.apply(null, bytes.subarray(i, i + 32768));
  return {status: r.status, type: r.headers.get('content-type') || '', body: btoa(text)};
})()"""


class SiteBrowser:
    """Chrome kept open on a site whose bot check refuses plain HTTP clients: the check (F5's challenge page runs
    its JavaScript, sets cookies and reloads itself) is passed once, then pages and files are fetched from inside the
    page, as the site's own scripts fetch them."""

    def __init__(self, home: str, *, timeout: float = 120):
        self.chrome = Chrome(home, timeout=timeout, doing="passing the bot check of")
        try:
            title = self.chrome.wait_for(
                "document.readyState === 'complete' && location.href !== 'about:blank' && "
                f"!document.documentElement.outerHTML.includes({json.dumps(BOT_CHALLENGE_TEXT)}) ? document.title : null")
            if re.match(r"\s*Request Rejected", title, re.I):
                raise Rejected(f"{_short(home)} rejected Chrome (bot protection)")
        except BaseException:
            self.chrome.close()
            raise

    def get(self, url: str, *, timeout: float) -> tuple[int, str, bytes]:
        """(HTTP status, content type, body) of a GET made by the page."""
        import base64
        self.chrome.limit(timeout, "downloading", url)
        answer = self.chrome.evaluate(_IN_PAGE_GET % json.dumps(url))
        value = answer.get("result", {}).get("value")
        if "exceptionDetails" in answer or not isinstance(value, dict):
            detail = answer.get("exceptionDetails", {})
            detail = detail.get("exception", {}).get("description") or detail.get("text") or "no result"
            raise SourceError(f"Network error for {_short(url)} in Chrome: {detail[:300]}")
        return value["status"], value["type"], base64.b64decode(value["body"])

    def close(self) -> None:
        self.chrome.close()


def open_site_browser(home: str, *, timeout: float = 120) -> SiteBrowser:
    return SiteBrowser(home, timeout=timeout)


def fetch_json(url: str, **kwargs):
    r = fetch(url, **kwargs)
    try:
        return r.json()
    except ValueError as error:
        raise SourceError(f"Response is not JSON: {_short(url)}") from error


# --------------------------------------------------------------------------------------
# Parsing helpers
# --------------------------------------------------------------------------------------
_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹٫٬", "01234567890123456789.,")
MONTHS_EN = {name: i for i, name in enumerate(
    ["", "january", "february", "march", "april", "may", "june", "july", "august",
     "september", "october", "november", "december"]) if name}
MONTHS_EN.update({name[:3]: i for name, i in list(MONTHS_EN.items())})
MONTHS_EN["sept"] = 9
MONTHS_AR = {"يناير": 1, "فبراير": 2, "مارس": 3, "ابريل": 4, "أبريل": 4, "إبريل": 4, "مايو": 5,
             "يونيو": 6, "يونيه": 6, "يوليو": 7, "يوليه": 7, "اغسطس": 8, "أغسطس": 8, "سبتمبر": 9,
             "اكتوبر": 10, "أكتوبر": 10, "نوفمبر": 11, "ديسمبر": 12}
FILE_MONTH = re.compile(r"(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*[\s_+\-.]*(20\d{2})", re.I)
FILE_QUARTER = re.compile(r"Q\s*([1-4])[\s_+\-.]*(20\d{2})|(20\d{2})[\s_+\-.]*Q\s*([1-4])", re.I)
QUARTER_WORDS = {"first": 1, "second": 2, "third": 3, "fourth": 4,
                 "الأول": 1, "الاول": 1, "الثاني": 2, "الثالث": 3, "الرابع": 4}


def num(value):
    """Number from a cell/text: handles commas, '*' (preliminary), Arabic digits, (negatives)."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value) if math.isfinite(float(value)) else None
    text = str(value).translate(_DIGITS).replace("\xa0", "").replace(" ", "").replace(",", "").replace("*", "")
    text = text.strip()
    if text.lower() in ("", "-", "–", "—", "..", "...", "n.a.", "na", "n/a", "x"):
        return None
    negative = text.startswith("(") and text.endswith(")")
    text = text.strip("()%")
    try:
        number = float(text)
    except ValueError:
        return None
    return -number if negative else number


def prelim(value) -> str:
    return "Preliminary" if isinstance(value, str) and "*" in value else "Reported"


def at(row, index: int):
    return row[index] if index < len(row) else None


def norm(value) -> str:
    return " ".join(str(value if value is not None else "").replace("\xa0", " ").split()).casefold()


def month_in_name(name: str):
    m = FILE_MONTH.search(name)
    if not m:
        return None
    return int(m.group(2)), MONTHS_EN[m.group(1).lower()[:3]]


def quarter_in_text(text: str):
    m = FILE_QUARTER.search(text)
    if not m:
        return None
    if m.group(1):
        return int(m.group(2)), int(m.group(1))
    return int(m.group(3)), int(m.group(4))


def clean_name(name: str) -> str:
    return unquote(name.replace("+", " ")).replace(chr(0x200F), "").replace(chr(0x200E), "").strip()


def load_xlsx(content: bytes):
    from openpyxl import load_workbook
    try:
        return load_workbook(io.BytesIO(content), read_only=True, data_only=True)
    except Exception as error:  # noqa: BLE001 - any parser error means "not a workbook"
        raise SourceError(f"Not a readable .xlsx workbook ({type(error).__name__}: {error})") from error


def sheet_rows(workbook, name) -> list[list]:
    return [list(row) for row in workbook[name].iter_rows(values_only=True)]


def find_sheet(workbook, *candidates: str):
    lowered = {s.strip().casefold(): s for s in workbook.sheetnames}
    for candidate in candidates:
        if candidate.casefold() in lowered:
            return lowered[candidate.casefold()]
    return None


def pdf_text_pages(content: bytes, max_pages: int | None = None) -> list[str]:
    import pdfplumber
    pages = []
    with pdfplumber.open(io.BytesIO(content)) as pdf:
        for index, page in enumerate(pdf.pages):
            if max_pages is not None and index >= max_pages:
                break
            pages.append(page.extract_text() or "")
    return pages


# --------------------------------------------------------------------------------------
# GASTAT database (flexmonster) - K-001 (quarterly; yearly by sector and country), K-005, K-007, K-012
# --------------------------------------------------------------------------------------
def gastat_report_index(report_id: int, fallback: str) -> str:
    """Resolve the data source (index) behind a saved GASTAT database report."""
    try:
        payload = fetch_json(f"{GASTAT_DB}/reportapi/reports/{report_id}?fetchSavedSlice=true",
                             headers={"Accept": "application/json"})
        return ((payload or {}).get("data") or {}).get("dataSource") or fallback
    except SourceError:
        return fallback


def gastat_select(index: str, by: dict) -> list[dict]:
    body = {"type": "select", "index": index, "page": 0,
            "query": {"aggs": {"by": by, "values": [{"func": "sum", "field": {"uniqueName": "OBS_VALUE"}}]}}}
    payload = fetch_json(f"{GASTAT_DB}/flexmonster/select", method="POST", json_body=body,
                         headers={"Accept": "application/json"}, timeout=(20, 240))
    if payload.get("pageTotal", 1) != 1:
        raise SourceError(f"GASTAT {index} response is paged ({payload.get('pageTotal')} pages)")
    aggs = payload.get("aggs")
    if not isinstance(aggs, list) or not aggs:
        raise SourceError(f"GASTAT {index} returned no aggregates")
    return aggs


def _agg_sum(item: dict):
    return ((item.get("values") or {}).get("OBS_VALUE") or {}).get("sum")


def _year_month(value):
    m = re.fullmatch(r"\s*(\d{4})\s*/\s*(\d{1,2})\s*", str(value))
    return (int(m.group(1)), int(m.group(2))) if m else None


def gastat_monthly(aggs: list[dict], row_field: str | None = None, keep: Callable[[str], bool] | None = None):
    """Sum OBS_VALUE per YEAR_MONTH (only rows of row_field accepted by keep)."""
    totals: dict[tuple[int, int], float] = {}
    for item in aggs:
        keys = item.get("keys") or {}
        ym = _year_month(keys.get("YEAR_MONTH")) if keys.get("YEAR_MONTH") else None
        if ym is None:
            continue
        if row_field:
            label = keys.get(row_field)
            if not label or (keep and not keep(str(label))):
                continue  # sub-totals have no row label
        value = _agg_sum(item)
        if value is None:
            raise SourceError(f"GASTAT observation without a value: {keys}")
        totals[ym] = totals.get(ym, 0.0) + float(value)
    if not totals:
        raise SourceError("GASTAT response had no monthly observations")
    return totals


def job_gastat_fdi():
    url = GS_DB.format(9514900)
    index = gastat_report_index(9514900, "DSD_FDI_Q_BIIT_V_MV")
    aggs = gastat_select(index, {"rows": [{"uniqueName": "CL_INDICATORS_BIIT_EN"}],
                                 "cols": [{"uniqueName": "PERIOD"}, {"uniqueName": "CL_QUARTER_GEN_EN"}]})
    names = {"INFLOW": "Inflow", "OUTFLOW": "Outflow", "NETINFLOW": "Net inflow"}
    out = []
    for item in aggs:
        keys = item.get("keys") or {}
        indicator, year, quarter_label = keys.get("CL_INDICATORS_BIIT_EN"), keys.get("PERIOD"), keys.get("CL_QUARTER_GEN_EN")
        if not (indicator and year and quarter_label):
            continue
        series = names.get(str(indicator).strip().upper())
        quarter = QUARTER_WORDS.get(str(quarter_label).strip().split()[0].casefold())
        if series is None:
            continue
        if quarter is None:
            raise SourceError(f"Unknown quarter label {quarter_label!r}")
        value = _agg_sum(item)
        out.append(obs_quarter("K-001", series, int(year), quarter, float(value) / 1e6, SAR_MN, url,
                               note=f"GASTAT {index}; source unit SAR, converted to SAR million."))
    found = {o.series for o in out}
    if found != set(names.values()):
        raise SourceError(f"FDI series missing: expected {sorted(names.values())}, got {sorted(found)}")
    return {"K-001": out}, {"index": index}


FDI_YEARLY_REPORTS = {  # flow: (indicator, report by sector, report by country)
    "Inflow": ("INFLOW_Y", 9514898, 9514899),
    "Outflow": ("OUTFLOW_Y", 9514901, 9514902),
    "Net inflow": ("NETINFLOW_Y", 9514904, 9514905),
}
FDI_NAME_REPAIRS = {"C?te d'Ivoire": "C\u00f4te d'Ivoire"}  # the database lost the accent


def fdi_yearly(index: str, dim: str) -> dict[str, dict[str, dict[int, float]]]:
    """Flow -> member name -> year -> SAR million, from a yearly FDI dataset (member 'TOT' is named 'Total')."""
    aggs = gastat_select(index, {"rows": [{"uniqueName": "CL_INDICATORS_BIIT_EN"}, {"uniqueName": dim},
                                          {"uniqueName": dim + "_EN"}], "cols": [{"uniqueName": "PERIOD"}]})
    flows = {indicator: flow for flow, (indicator, *_) in FDI_YEARLY_REPORTS.items()}
    out: dict[str, dict[str, dict[int, float]]] = {}
    codes: dict[str, str] = {}
    for item in aggs:
        keys = item.get("keys") or {}
        flow = flows.get(str(keys.get("CL_INDICATORS_BIIT_EN")).strip().upper())
        code, name, year = keys.get(dim), keys.get(dim + "_EN"), keys.get("PERIOD")
        if flow is None or code is None or name is None or year is None:
            continue  # stock, and sub-totals without a member or year
        name = "Total" if str(code) == "TOT" else " ".join(str(name).split())
        name = FDI_NAME_REPAIRS.get(name, name)
        if codes.setdefault(name, str(code)) != str(code):
            raise SourceError(f"GASTAT {index}: two members named {name!r}")
        value = _agg_sum(item)
        if value is None:
            raise SourceError(f"GASTAT {index}: observation without a value: {keys}")
        out.setdefault(flow, {}).setdefault(name, {})[int(year)] = float(value) / 1e6
    return out


def _fdi_adds_up(table: dict[str, dict[int, float]], label: str) -> None:
    total = table.get("Total")
    if not total:
        raise SourceError(f"FDI {label}: no total")
    for year, value in total.items():
        parts = sum(years.get(year, 0.0) for name, years in table.items() if name != "Total")
        if abs(parts - value) > 0.01 * abs(value) + 1:  # SAR million
            raise SourceError(f"{label} does not add up to the total for {year}")


def job_gastat_fdi_breakdown():
    """Yearly FDI flows: totals and by sector as published; by country, net inflow = inflow minus outflow, because
    the database's net inflow by country is 0 for most countries before 2024 (GASTAT's own tables have the values)."""
    sector_index = gastat_report_index(9514898, "DSD_FDI_Y_ISIC_BIIT_V_MV")
    country_index = gastat_report_index(9514899, "DSD_FDI_Y_COUNTRY_BIIT_V_MV")
    sectors = fdi_yearly(sector_index, "CL_ISIC_FT")
    countries = fdi_yearly(country_index, "CL_COUNTRY_ENR")
    for table, what, flows in ((sectors, "sector", ("Inflow", "Outflow", "Net inflow")),
                               (countries, "country", ("Inflow", "Outflow"))):
        for flow in flows:
            if flow not in table:
                raise SourceError(f"{flow} by {what} missing in the GASTAT database")
            _fdi_adds_up(table[flow], f"{flow} by {what}")
    countries["Net inflow"] = {name: {y: v - countries["Outflow"][name][y] for y, v in years.items()
                                      if y in countries["Outflow"].get(name, {})}
                               for name, years in countries["Inflow"].items()}
    out = []
    for flow, (_, by_sector, by_country) in FDI_YEARLY_REPORTS.items():
        note = "GASTAT database {}; SAR converted to SAR million."
        for name, years in sectors[flow].items():
            series = f"{flow} (yearly)" if name == "Total" else f"{flow} by sector: {name}"
            out += [obs_year("K-001", series, y, v, SAR_MN, GS_DB.format(by_sector), note=note.format(sector_index))
                    for y, v in sorted(years.items())]
        country_note = (f"Calculated: inflow minus outflow (GASTAT database {country_index}, reports "
                        f"{FDI_YEARLY_REPORTS['Inflow'][2]} and {FDI_YEARLY_REPORTS['Outflow'][2]}); SAR converted to "
                        "SAR million." if flow == "Net inflow" else note.format(country_index))
        for name, years in countries[flow].items():
            if name != "Total":
                out += [obs_year("K-001", f"{flow} by country: {name}", y, v, SAR_MN, GS_DB.format(by_country),
                                 note=country_note) for y, v in sorted(years.items())]
    return {"K-001": out}, {"sector_index": sector_index, "country_index": country_index}


def job_gastat_imports_total():
    url = GS_DB.format(9516309)
    index = gastat_report_index(9516309, "DPV_IMP_CP21_EFFT020101")
    totals = gastat_monthly(gastat_select(index, {"cols": [{"uniqueName": "YEAR_MONTH"}]}))
    out = [obs_month("K-005", "Total imports", y, m, v / 1e6, SAR_MN, url,
                     note="Sum of all CPC 2.1 sections; SAR converted to SAR million.")
           for (y, m), v in sorted(totals.items())]
    return {"K-005": out}, {"index": index}


def job_gastat_imports_gfcf():
    url = GS_DB.format(9516308)
    index = gastat_report_index(9516308, "DPV_IMP_ENDU_EFFT020101")
    aggs = gastat_select(index, {"rows": [{"uniqueName": "ENDU_EN"}], "cols": [{"uniqueName": "YEAR_MONTH"}]})
    totals = gastat_monthly(aggs, "ENDU_EN", lambda label: norm(label) == "gross fixed capital formation")
    out = [obs_month("K-007", "Capital goods imports (end use GFCF)", y, m, v / 1e6, SAR_MN, url,
                     note="Imports by end use = Gross Fixed Capital Formation; SAR converted to SAR million.")
           for (y, m), v in sorted(totals.items())]
    return {"K-007": out}, {"index": index}


def job_gastat_exports():
    url = GS_DB.format(9516298)
    index = gastat_report_index(9516298, "DPV_EXP_ENDU_EFFT010101")
    aggs = gastat_select(index, {"rows": [{"uniqueName": "ENDU_EN"}], "cols": [{"uniqueName": "YEAR_MONTH"}]})
    totals = gastat_monthly(aggs, "ENDU_EN")
    out = [obs_month("K-012", "Total exports", y, m, v / 1e6, SAR_MN, url,
                     note="Sum of all end-use categories; SAR converted to SAR million.")
           for (y, m), v in sorted(totals.items())]
    return {"K-012": out}, {"index": index}


# --------------------------------------------------------------------------------------
# DataSaudi API - K-004, K-009, K-016 (DataSaudi), K-017, K-027
# --------------------------------------------------------------------------------------
def datasaudi(cube: str, drilldowns: str, measures: str, locale: str | None = "en") -> list[dict]:
    params = {"cube": cube, "drilldowns": drilldowns, "measures": measures}
    if locale:
        params["locale"] = locale
    payload = fetch_json(DATASAUDI_API, params=params, headers={"Accept": "application/json"})
    data = payload.get("data")
    total = (payload.get("page") or {}).get("total")
    if not isinstance(data, list) or not data:
        raise SourceError(f"DataSaudi cube {cube} returned no rows")
    if isinstance(total, int) and total != len(data):
        raise SourceError(f"DataSaudi cube {cube} is incomplete ({len(data)} of {total} rows)")
    return data


def _ym(text):
    m = re.fullmatch(r"(\d{4})-(\d{2})", str(text))
    if not m:
        raise SourceError(f"Unexpected month {text!r}")
    return int(m.group(1)), int(m.group(2))


def job_datasaudi_pmi():
    page = "https://datasaudi.sa/en/#purchasing-manager-index"
    rows = datasaudi("pmi", "Month", "Purchasing Manager Index", locale=None)
    out = []
    for row in rows:
        value = row.get("Purchasing Manager Index")
        if not isinstance(value, (int, float)) or not 0 < value < 100:
            raise SourceError(f"PMI value out of range: {row}")
        y, m = _ym(row.get("Month"))
        out.append(obs_month("K-017", "PMI", y, m, value, "index points", page,
                             note="DataSaudi (Riyad Bank / S&P Global PMI)."))
    return {"K-017": sorted(out, key=lambda o: o.period)}, {}


def job_datasaudi_lending():
    page = "https://datasaudi.sa/ar/#lending-to-the-private-sector"
    rows = datasaudi("lending_private_sector", "Lending Type,Month", "Million SAR")
    out4, out27 = [], []
    for row in rows:
        if row.get("Lending Type") != "Grand Total":
            continue
        value = row.get("Million SAR")
        if not isinstance(value, (int, float)) or value <= 0:
            raise SourceError(f"Invalid lending total: {row}")
        y, m = _ym(row.get("Month"))
        note = "Banks' claims on the private sector, Grand Total (DataSaudi, source SAMA)."
        out4.append(obs_month("K-004", "Grand total", y, m, value, SAR_MN, page, note=note))
        out27.append(obs_month("K-027", "Grand total", y, m, value, SAR_MN, page, note=note))
    if not out4:
        raise SourceError("No 'Grand Total' rows in DataSaudi lending cube")
    return {"K-004": out4, "K-027": out27}, {}


def job_datasaudi_saibor():
    page = "https://datasaudi.sa/ar#lending-rates"
    rows = datasaudi("sama_interest_rates_month", "Month", "Saudi Interbank Offered Rates")
    out = []
    for row in rows:
        value = row.get("Saudi Interbank Offered Rates")
        if not isinstance(value, (int, float)) or not 0 <= value < 50:
            raise SourceError(f"Invalid SAIBOR value: {row}")
        y, m = _ym(row.get("Month"))
        out.append(obs_month("K-009", "SAIBOR monthly average", y, m, value, "percent", page,
                             note="DataSaudi 'Interest Rate - Monthly' (source SAMA); tenor not stated by source."))
    return {"K-009": out}, {}


def job_datasaudi_capex():
    page = "https://datasaudi.sa/ar/#public-finances"
    rows = datasaudi("mof_government_revenues_expenditures_quarter", "Type,Quarter", "SAR Billions")
    out = []
    for row in rows:
        if row.get("Type") != "Capital Expenditures":
            continue
        m = re.fullmatch(r"(\d{4})-Q([1-4])", str(row.get("Quarter")))
        value = row.get("SAR Billions")
        if not m or not isinstance(value, (int, float)) or value <= 0:
            raise SourceError(f"Invalid DataSaudi capex row: {row}")
        out.append(obs_quarter("K-016", "DataSaudi (MoF)", int(m.group(1)), int(m.group(2)), value * 1000,
                               SAR_MN, page, note="DataSaudi public finances; SAR billions converted to SAR million."))
    if not out:
        raise SourceError("No 'Capital Expenditures' rows in DataSaudi public finances")
    return {"K-016": out}, {}


# --------------------------------------------------------------------------------------
# GASTAT publications (statistics-tabs pages) - K-002, K-008, K-011, K-013, K-021, K-025, K-039
# --------------------------------------------------------------------------------------
DOC_HREF = re.compile(r"""["'](?:https://www\.stats\.gov\.sa)?(/documents/\d+/\d+/[^"'<>\s]+)["']""")


_PAGES: dict[str, str] = {}


def gastat_documents(category: int, lang: str = "en"):
    page = GS_TAB.format(lang, category)
    if page not in _PAGES:  # the same page serves several KPIs
        _PAGES[page] = unescape(fetch(page, timeout=(20, 60), max_seconds=150).text)
    html = _PAGES[page]
    docs, seen = [], set()
    for match in DOC_HREF.finditer(html):
        path = match.group(1)
        parts = path.split("/")
        if len(parts) < 5:
            continue
        url = urljoin(GASTAT, path)
        if url in seen:
            continue
        seen.add(url)
        docs.append((clean_name(parts[4]), url, match.start()))
    if not docs:
        raise SourceError(f"No documents found on GASTAT category {category}")
    return page, docs, html


def newest_doc(docs, *, include: str, exclude: str | None, ext: str, period: Callable[[str], tuple | None]):
    candidates = []
    for name, url, *_ in docs:
        if ext not in name.lower() or not re.search(include, name, re.I):
            continue
        if exclude and re.search(exclude, name, re.I):
            continue
        p = period(name)
        if p:
            candidates.append((p, name, url))
    if not candidates:
        raise SourceError(f"No {ext} file matching /{include}/ found")
    return max(candidates)


def _monthly_rows(rows, year_col: int, month_col: int):
    for row in rows:
        if len(row) <= max(year_col, month_col):
            continue
        month = MONTHS_EN.get(norm(row[month_col])[:3]) if row[month_col] else None
        year = num(row[year_col])
        if month and year and 1990 < year < 2100:
            yield int(year), month, row


def _itr_columns(rows: list[list]) -> dict[str, int]:
    """Columns of ITR table 1.2 found by their header text (three header rows above the data):
    group (National exports / Re-exports / Total exports), sub-group (Non-oil / Oil) and 'Value'."""
    header = rows[:12]
    width = max((len(r) for r in header), default=0)

    def plain(row):
        return [" ".join(str(row[i]).split()) if i < len(row) and row[i] is not None else "" for i in range(width)]

    def filled(row):
        out, last = [], ""
        for text in plain(row):
            last = text or last
            out.append(last)
        return out

    value_row = next((k for k, r in enumerate(header)
                      if k >= 2 and sum(bool(re.search(r"\bvalue\b", t, re.I)) for t in plain(r)) >= 3), None)
    if value_row is None:
        raise SourceError("ITR table 1.2: header rows not found")
    top, mid, low = filled(header[value_row - 2]), filled(header[value_row - 1]), plain(header[value_row])
    cols: dict[str, int] = {}
    for i in range(width):
        if not re.search(r"\bvalue\b", low[i], re.I):
            continue
        if re.search(r"re-?\s*export", top[i], re.I):
            cols.setdefault("reexp", i)
        elif re.search(r"total\s+exports", top[i], re.I):
            cols.setdefault("total", i)
        elif re.search(r"national\s+export", top[i], re.I):
            if re.search(r"non-?\s*oil", mid[i], re.I):
                cols.setdefault("nonoil", i)
            elif re.search(r"\boil", mid[i], re.I):
                cols.setdefault("oil", i)
    names = plain(header[value_row - 2])
    cols["year"] = next((i for i, t in enumerate(names) if re.search(r"\byear\b|السنة", t, re.I)), 0)
    month = next((i for i, t in enumerate(names) if re.fullmatch(r"month", t, re.I)), None)
    missing = sorted({"nonoil", "oil", "reexp", "total"} - set(cols)) + ([] if month is not None else ["month"])
    if missing:
        raise SourceError(f"ITR table 1.2: columns not found by header ({missing})")
    cols["month"] = month
    return cols


def job_gastat_itr():
    _, docs, _ = gastat_documents(123481, "ar")
    period, name, url = newest_doc(docs, include=r"^ITR", exclude=r"non", ext=".xlsx", period=month_in_name)
    wb = load_xlsx(fetch(url).content)
    try:
        sheet = find_sheet(wb, "1.2")
        if not sheet:
            raise SourceError(f"{name}: sheet 1.2 not found ({wb.sheetnames})")
        rows = sheet_rows(wb, sheet)
    finally:
        wb.close()
    cols = _itr_columns(rows)
    k8, k11, mismatches = [], [], []
    for y, m, row in _monthly_rows(rows, cols["year"], cols["month"]):
        status = prelim(row[cols["year"]])
        national, oil, reexp, total = (num(at(row, cols[k])) for k in ("nonoil", "oil", "reexp", "total"))
        if None in (national, oil, reexp, total):
            continue
        if national <= 0 or oil <= 0 or reexp < 0 or abs(national + oil + reexp - total) > max(1.0, 0.005 * total):
            mismatches.append(f"{y}-{m:02d}")  # parts must be positive and add up to total exports
            continue
        note = f"GASTAT {name}, table 1.2"
        k11.append(obs_month("K-011", "Oil exports", y, m, oil, SAR_MN, url, status, note))
        k8.append(obs_month("K-008", "National non-oil exports", y, m, national, SAR_MN, url, status, note))
        k8.append(obs_month("K-008", "Re-exports", y, m, reexp, SAR_MN, url, status, note))
        k8.append(obs_month("K-008", "Non-oil exports incl. re-exports", y, m, national + reexp, SAR_MN, url,
                            status, "Calculated: national non-oil exports + re-exports."))
    if mismatches:
        raise SourceError(f"{name}: table 1.2 parts do not add up to total exports in {len(mismatches)} months "
                          f"({', '.join(mismatches[:4])}) - layout changed?")
    if not k8 or not k11:
        raise SourceError(f"{name}: no monthly rows in table 1.2")
    return {"K-008": k8, "K-011": k11}, {"file": name, "file_url": url}


def job_gastat_sts():
    _, docs, _ = gastat_documents(123342, "ar")
    period, name, url = newest_doc(docs, include=r"^STS", exclude=None, ext=".xlsx", period=month_in_name)
    wb = load_xlsx(fetch(url).content)
    try:
        sheet = find_sheet(wb, "7")
        if not sheet:
            raise SourceError(f"{name}: sheet 7 not found ({wb.sheetnames})")
        rows = sheet_rows(wb, sheet)
    finally:
        wb.close()

    def month_of(cell):
        return MONTHS_EN.get(norm(cell)[:3]) if isinstance(cell, str) and norm(cell)[:3].isalpha() else None

    header = next((k for k, r in enumerate(rows[:25]) if sum(month_of(c) is not None for c in r) >= 12), None)
    if header is None:
        raise SourceError(f"{name}: table 7 month header (Jan..Dec) not found")
    months = {i: month_of(c) for i, c in enumerate(rows[header]) if month_of(c)}
    year_col = next((i for i, c in enumerate(rows[header]) if isinstance(c, str) and re.search(r"السنة|year", c, re.I)),
                    0)
    out = []
    for row in rows[header + 1:]:
        year = num(at(row, year_col))
        if not year or not 1990 < year < 2100:
            continue
        for i, month in months.items():
            cell = at(row, i)
            value = num(cell)
            if value is None:
                continue
            if not (0 <= value < 200_000 and float(value).is_integer()):
                raise SourceError(f"{name}: table 7 value {value!r} for {int(year)}-{month:02d} is not a permit count")
            out.append(obs_month("K-013", "Building permits issued", int(year), month, value, "permits", url,
                                 prelim(cell), f"GASTAT {name}, table 7"))
    if not out:
        raise SourceError(f"{name}: table 7 had no values")
    return {"K-013": out}, {"file": name, "file_url": url}


def _bci_workbook_url(html: str, docs) -> tuple[str, str]:
    candidates = []
    for block in re.split(r"<!--\s*PUBLICATION ACCORDION ITEM\s*-->", html, flags=re.I):
        text = re.sub(r"<[^>]+>", " ", block)
        if not re.search(r"Business\s+Confidence\s+Index|ثقة\s+الأعمال", text, re.I):
            continue
        period = month_in_name(text)
        if not period:
            continue
        for match in DOC_HREF.finditer(block):
            name = clean_name(match.group(1).split("/")[4])
            if ".xlsx" in name.lower():
                candidates.append((period, name, urljoin(GASTAT, match.group(1))))
    if not candidates:  # fall back to file names
        for name, url, *_ in docs:
            if ".xlsx" in name.lower() and re.search(r"BCI|confidence", name, re.I) and month_in_name(name):
                candidates.append((month_in_name(name), name, url))
    if not candidates:
        raise SourceError("No Business Confidence Index workbook found")
    _, name, url = max(candidates)
    return name, url


def job_gastat_bci():
    _, docs, html = gastat_documents(1340144, "en")
    name, url = _bci_workbook_url(html, docs)
    wb = load_xlsx(fetch(url).content)
    out = []
    try:
        for sheet_name, measure, unit, factor in (("2", "Index", "index points", 1.0),
                                                   ("3", "Monthly change", "percent", 100.0)):
            if sheet_name not in wb.sheetnames:
                raise SourceError(f"{name}: sheet {sheet_name} missing")
            rows = sheet_rows(wb, sheet_name)
            header_index = next((i for i, r in enumerate(rows[:20])
                                 if sum(isinstance(c, (date, datetime)) for c in r) >= 3), None)
            if header_index is None:
                raise SourceError(f"{name}: no date header in sheet {sheet_name}")
            periods = {i: c for i, c in enumerate(rows[header_index]) if isinstance(c, (date, datetime))}
            for row in rows[header_index + 1:]:
                label = next((" ".join(c.split()) for c in row[:4]
                              if isinstance(c, str) and re.search(r"confidence", c, re.I)), None)
                if not label:
                    continue  # bilingual workbook: the English label is not always in the first column
                for i, period in periods.items():
                    value = num(row[i]) if i < len(row) else None
                    if value is None:
                        continue
                    if not (0 < value < 200 if sheet_name == "2" else -1 <= value <= 1):  # index / change as fraction
                        raise SourceError(f"{name}: sheet {sheet_name} value {value} for {period:%Y-%m} is out of "
                                          "range (layout or unit changed?)")
                    out.append(obs_month("K-021", f"{label} - {measure}", period.year, period.month,
                                         value * factor, unit, url, prelim(row[i]), f"GASTAT {name}, table {sheet_name}"))
    finally:
        wb.close()
    if not any("overall" in o.series.lower() for o in out):
        raise SourceError(f"{name}: overall BCI series not found")
    return {"K-021": out}, {"file": name, "file_url": url}


def sbs_surplus_by_year(rows: list[list]) -> dict[int, float]:
    """Total operating surplus per year from the workbook's time-series sheet. A header row has the years, each
    over three columns (small and medium, large, total) named below it in Arabic, then in English."""
    def years_in(row):
        return [(i, int(c)) for i, c in enumerate(row) if isinstance(c, (int, float)) and 2000 < c < 2100]

    head = next((k for k, row in enumerate(rows) if len(years_in(row)) >= 2), None)
    total = next((row for row in rows if any(norm(c) == "total" for c in row)
                  and any(isinstance(c, (int, float)) for c in row)), None)
    sizes = next((row for row in rows[head + 1:head + 4] if sum(norm(c) == "total" for c in row) >= 2),
                 None) if head is not None else None
    if sizes is None or total is None:
        raise SourceError("SBS time series: years, size headings or Total row not found")
    years, out = years_in(rows[head]), {}
    for (start, year), (end, _) in zip(years, years[1:] + [(len(sizes), None)]):
        column = next((i for i in range(start, end) if norm(at(sizes, i)) == "total"), None)
        value = num(at(total, column)) if column is not None else None
        if value is None:
            raise SourceError(f"SBS time series: no total for {year}")
        out[year] = value
    return out


def job_gastat_sbs():
    """The summary sheet has the workbook's own year; the time-series sheet (since the 2025 workbook) has every
    year from 2019. Both must agree on the newest year."""
    _, docs, _ = gastat_documents(123038, "en")
    year_of = lambda n: (int(m.group(1)),) if (m := re.search(r"(20\d{2})", n)) else None  # noqa: E731
    _, name, url = newest_doc(docs, include=r"Structural\s+Business\s+Statistics", exclude=None, ext=".xlsx",
                              period=year_of)
    wb = load_xlsx(fetch(url).content)
    try:
        sheet = find_sheet(wb, "1") or wb.sheetnames[0]
        rows = sheet_rows(wb, sheet)
        series = next((r for r in (sheet_rows(wb, n) for n in wb.sheetnames)  # found by title, not sheet number
                       if any(re.search(r"^\s*Time Series of Operating Surplus", str(c), re.I)
                              for row in r[:5] for c in row)), None)
    finally:
        wb.close()
    text = " ".join(str(c) for r in rows for c in r if isinstance(c, str))
    ym = re.search(r"Structural Business Statistics\s+(20\d{2})", text, re.I)
    year = int(ym.group(1)) if ym else year_of(name)[0]
    hits = []
    for row in rows:
        for i, cell in enumerate(row):
            if isinstance(cell, str) and norm(cell) == "total operating surplus":
                if i == 4 and isinstance(at(row, 2), (int, float)):  # known layout: label E, value C
                    hits.append(float(row[2]))
                else:
                    numbers = [float(c) for c in row if isinstance(c, (int, float)) and not isinstance(c, bool)]
                    if numbers:
                        hits.append(numbers[0])
    if len(hits) != 1:
        raise SourceError(f"{name}: expected one 'Total operating surplus' row, found {len(hits)}")
    if "thousands of riyals" not in text.lower() and "thousand" not in text.lower():
        raise SourceError(f"{name}: unit (thousand riyals) not stated")
    totals = sbs_surplus_by_year(series) if series else {year: hits[0]}
    if abs(totals.get(year, 0) - hits[0]) > 1:  # thousand SAR
        raise SourceError(f"{name}: time series says {totals.get(year)} for {year}, the summary {hits[0]}")
    out = [obs_year("K-025", "Total operating surplus", y, totals[y] / 1000, SAR_MN, url,
                    note=f"GASTAT {name}; thousand SAR converted to SAR million.") for y in sorted(totals)]
    return {"K-025": out}, {"file": name, "file_url": url}


def _period_columns(rows: list[list], max_header_rows: int = 15):
    """Map column -> (year, quarter|None) from the header rows of a statistical table."""
    best: dict[int, tuple[int, int | None]] = {}
    for h in range(min(max_header_rows, len(rows))):
        row = rows[h]
        cols: dict[int, tuple[int, int | None]] = {}
        for i, cell in enumerate(row):
            if cell is None:
                continue
            text = str(cell).translate(_DIGITS)
            q = quarter_in_text(text)
            if q:
                cols[i] = q
                continue
            words = re.search(r"(first|second|third|fourth|الأول|الاول|الثاني|الثالث|الرابع)\D{0,20}(20\d{2})",
                              text, re.I)
            if words:
                cols[i] = (int(words.group(2)), QUARTER_WORDS[words.group(1).casefold()])
        if len(cols) > len(best):
            best = cols
    if best:
        return best
    # two-row header: years (forward filled across merged cells) + Q1..Q4 labels
    for h in range(min(max_header_rows, len(rows)) - 1):
        years_row, quarters_row = rows[h], rows[h + 1]
        cols, current_year, last = {}, None, None
        for i in range(max(len(years_row), len(quarters_row))):
            y = num(years_row[i]) if i < len(years_row) else None
            new_year = bool(y and 1990 < y < 2100 and float(y).is_integer())
            if new_year:
                current_year = int(y)
            label = str(quarters_row[i]) if i < len(quarters_row) and quarters_row[i] is not None else ""
            mq = re.fullmatch(r"\s*Q\s*([1-4])\s*\*?\s*", label, re.I)
            if mq and current_year:
                cols[i] = (current_year, int(mq.group(1)))
                last = i
            elif (not label.strip() and not new_year and last == i - 1 and cols[last][1] < 4
                  and any(isinstance(at(r, i), (int, float)) for r in rows[h + 2:h + 8])):
                cols[i] = (cols[last][0], cols[last][1] + 1)  # newest quarter published without its label
                last = i
        if len(cols) >= 4:
            return cols
    # annual header: plain years
    for h in range(min(max_header_rows, len(rows))):
        cols = {}
        for i, cell in enumerate(rows[h]):
            y = num(cell)
            if y and 1990 < y < 2100 and float(y).is_integer() and (isinstance(cell, (int, float)) or re.fullmatch(r"\s*20\d{2}\s*\*?\s*", str(cell))):
                cols[i] = (int(y), None)
        if len(cols) >= 3:
            return cols
    return {}


def _sheet_title(rows: list[list], n: int = 6) -> str:
    return " ".join(str(c) for r in rows[:n] for c in r if isinstance(c, str))


def _row_label(row, width: int = 4) -> str:
    """All text cells at the start of a row (tables put item numbers like '2.1-' before the label)."""
    return " ".join(" ".join(str(c).split()) for c in row[:width] if isinstance(c, str) and c.strip())


def _starred_columns(rows: list[list], max_header_rows: int = 15) -> set[int]:
    """Columns under a year header marked with '*' (GASTAT's preliminary figures), years carried right."""
    for row in rows[:max_header_rows]:
        years = [i for i, c in enumerate(row) if re.fullmatch(r"\s*(19|20)\d{2}\s*\*?\s*", str(c))]
        if len(years) >= 3:
            starred, current = set(), ""
            for i, cell in enumerate(row):
                if i in years:
                    current = str(cell)
                if current and "*" in current:
                    starred.add(i)
            return starred
    return set()


def job_gastat_gdp_quarterly():
    _, docs, _ = gastat_documents(120038, "en")
    _, name, url = newest_doc(docs, include=r"GDP", exclude=r"flash", ext=".xlsx", period=quarter_in_text)
    wb = load_xlsx(fetch(url).content)
    found: dict[str, tuple[str, dict, set, str]] = {}
    try:
        for sheet in wb.sheetnames:
            rows = sheet_rows(wb, sheet)
            title = _sheet_title(rows, 3).lower()
            if "expenditure" not in title or "million" not in title or re.search(r"growth|index|deflator", title):
                continue  # GDP by expenditure in SAR million: nominal (1.7) and real chain-linked (2.17)
            kind = "real" if re.search(r"\breal\b|chain", title) else "nominal"
            base = re.search(r"chain[\s-]*linked\D{0,5}((?:19|20)\d{2})", title)
            cols = _period_columns(rows)
            if kind in found or not cols or any(q is None for _, q in cols.values()):
                continue
            for row in rows:
                if re.search(r"gross\s+fixed\s+capital\s+formation", _row_label(row), re.I):
                    values = {cols[i]: num(row[i]) for i in cols if i < len(row) and num(row[i]) is not None}
                    if values:
                        found[kind] = (sheet, values, {cols[i] for i in _starred_columns(rows) if i in cols},
                                       f"GFCF (real, chain-linked {base.group(1)} prices)" if kind == "real" and base
                                       else "GFCF (real, chain-linked prices)" if kind == "real"
                                       else "GFCF (current prices)")
                    break
    finally:
        wb.close()
    if "nominal" not in found:
        raise SourceError(f"{name}: GFCF row not found in the GDP-by-expenditure (SAR million) table (see debug/)")
    out = [obs_quarter("K-002", label, y, q, v, SAR_MN, url,
                       "Preliminary" if (y, q) in preliminary else "Reported", f"GASTAT {name}, table {sheet}")
           for sheet, values, preliminary, label in found.values() for (y, q), v in sorted(values.items())]
    return {"K-002": out}, {"file": name, "file_url": url, "tables": {k: v[0] for k, v in found.items()}}


def job_gastat_national_accounts():
    """Savings rates calculated from the national-accounts aggregates table (GDP, final consumption, gross saving)."""
    _, docs, _ = gastat_documents(120038, "en")
    year_of = lambda n: (int(m.group(1)),) if (m := re.search(r"(20\d{2})", n)) else None  # noqa: E731
    _, name, url = newest_doc(docs, include=r"Annual[\s_]*National[\s_]*Accounts", exclude=None, ext=".xlsx",
                              period=year_of)
    wb = load_xlsx(fetch(url).content)
    patterns = (("gdp", r"gross domestic product"), ("fce", r"final consumption( expenditure)?"),
                ("gs", r"gross saving"))
    try:
        for sheet in wb.sheetnames:
            rows = sheet_rows(wb, sheet)
            lines: dict[str, list] = {}
            for row in rows:
                label = norm(re.sub(r"^\W*\d+\s*-\s*", "", _row_label(row)))
                for key, pattern in patterns:
                    if key not in lines and re.fullmatch(pattern, label):
                        lines[key] = row
            header = next((r for r in rows[:12]
                           if sum(bool(re.fullmatch(r"\s*(19|20)\d{2}\s*\*?\s*", str(c))) for c in r) >= 3), None)
            if len(lines) < 3 or header is None:
                continue
            out = []
            for i, cell in enumerate(header):
                m = re.fullmatch(r"\s*((?:19|20)\d{2})\s*(\*?)\s*", str(cell))
                gdp = num(at(lines["gdp"], i)) if m else None
                if not gdp:
                    continue
                fce, gs = num(at(lines["fce"], i)), num(at(lines["gs"], i))
                year, status = int(m.group(1)), "Preliminary" if m.group(2) else "Reported"
                if fce is not None:
                    out.append(obs_year("K-039", "Gross domestic savings rate (GDP minus final consumption, % of GDP)",
                                        year, (gdp - fce) / gdp * 100, "percent", url, status,
                                        f"Calculated from GASTAT {name}, table {sheet}: (GDP - final consumption) / GDP."))
                if gs is not None:
                    out.append(obs_year("K-039", "Gross saving rate (gross saving, % of GDP)", year, gs / gdp * 100,
                                        "percent", url, status,
                                        f"Calculated from GASTAT {name}, table {sheet}: gross saving / GDP."))
            if out:
                return {"K-039": out}, {"file": name, "file_url": url, "sheet": sheet}
    finally:
        wb.close()
    raise SourceError(f"{name}: no table with GDP, final consumption and gross saving (see debug/)")


FDI_CATEGORY = 123583
ISIC_SECTIONS = {  # the database's sector names (K-001's series) by ISIC letter; the workbooks word some differently
    "A": "Agriculture, forestry and fishing", "B": "Mining and quarrying", "C": "Manufacturing",
    "D": "Electricity, gas, steam and air conditioning supply",
    "E": "Water supply sewerage, waste management and remediation activities", "F": "Construction",
    "G": "Wholesale and retail trade repair of motor vehicles and motorcycles", "H": "Transportation and storage",
    "I": "Accommodation and food service activities", "J": "Information and communication",
    "K": "Financial and insurance activities", "L": "Real estate activities",
    "M": "Professional, scientific and technical activities", "N": "Administrative and support service activities",
    "O": "Public administration and defence compulsory social security", "P": "Education",
    "Q": "Human health and social work activities", "R": "Arts, entertainment and recreation",
    "S": "Other service activities"}
FDI_COUNTRY_NAMES = {  # workbook name -> the database's name (K-001's series); pairs checked on their 2016-2024 values
    "(N/A)": "Not Defined", "British Virgin Islands": "Virgin Islands (British)",
    "Congo, Republic of": "Congo (the Democratic Republic of )",  # same figures; GASTAT's two labels disagree
    "Czech Republic": "Czechia", "Korea, Republic of": "Korea (the Republic of)",
    "North Macedonia, Republic of": "Macedonia (the former Yugoslav Republic of)", "Palestine": "Palestine, State of",
    "Serbia, Republic of": "Serbia", "Slovak Republic": "Slovakia", "Tanzania": "Tanzania, United Republic of",
    "Taiwan Province of China": "Taiwan (Province of China)", "US Virgin Islands": "Virgin Islands (U.S.)",
    "United Kingdom": "United Kingdom of Great Britain and Northern Ireland",
    "United States": "United States of America", "Venezuela (Bolivarian Rep. of)": "Venezuela (Bolivarian Republic of)",
    "Vietnam": "VietNam", "Yemen, Republic of": "Yemen"}
FDI_FLOW_ROWS = {"Inflows": "Inflow", "Outflows": "Outflow", "Net flows": "Net inflow"}
FDI_TABLE_TITLE = re.compile(r"\bFDI\s+(Net\s+inflow|Inflow|Outflow)\s+by\s+(Main\s+Economic\s+Activities|Countries)",
                             re.I)


def fdi_file_period(name: str):
    """('quarterly', year, quarter) or ('annual', year) from the name of a GASTAT FDI workbook, else None."""
    if ".xlsx" not in name.lower() or not re.search(r"foreign[\s_]+direct[\s_]+investment", name, re.I):
        return None
    base = re.sub(r"\.xlsx.*", "", name, flags=re.I)
    m = re.search(r"(?:\bQ|quarter)[\s_,-]*([1-4])(?:[\s_,-]+of)?[\s_,-]+(20\d\d)(?!\d)", base, re.I)
    if m:
        return "quarterly", int(m.group(2)), int(m.group(1))
    years = re.findall(r"(?<!\d)(20\d\d)(?!\d)", base)
    if years and not re.search(r"quarter|\bQ[1-4]", base, re.I):
        return "annual", int(years[-1])
    return None


def _fdi_cells(row) -> list[str]:
    return [" ".join(str(c).split()) if isinstance(c, str) else "" for c in row]


def parse_fdi_quarters(rows: list[list], url: str, name: str) -> list[Obs]:
    """GASTAT's quarterly FDI table (SAR million): quarter labels ('Q2*': preliminary; 'Q1**': updated) in one row,
    the years in a row below, then rows Inflows, Outflows and Net flows (English label in the last column)."""
    head = next((k for k, r in enumerate(rows[:20]) if sum(bool(re.search(r"\bQ[1-4]\b", c)) for c in _fdi_cells(r)) >= 2),
                None)
    if head is None:
        raise SourceError(f"{name}: quarter header not found")
    labels = {i: c for i, c in enumerate(_fdi_cells(rows[head])) if re.search(r"\bQ[1-4]\b", c)}
    year_row = next((r for r in rows[head + 1:head + 4] if all(isinstance(at(r, i), int) for i in labels)), None)
    if year_row is None:
        raise SourceError(f"{name}: the years under the quarter header were not found")
    flows: dict[str, list] = {}
    for r in rows[head + 1:]:
        texts = [c for c in _fdi_cells(r) if c]
        if texts and texts[-1] in FDI_FLOW_ROWS:
            flows[FDI_FLOW_ROWS[texts[-1]]] = r
    for label, series in FDI_FLOW_ROWS.items():
        if series not in flows:
            raise SourceError(f"{name}: {label} row not found")
    out = []
    for i, label in labels.items():
        year, quarter = year_row[i], int(re.search(r"\bQ([1-4])\b", label).group(1))
        values = {series: num(at(row, i)) for series, row in flows.items()}
        if None in values.values():
            raise SourceError(f"{name}: {year}-Q{quarter} without a value")
        if abs(values["Inflow"] - values["Outflow"] - values["Net inflow"]) > 1:
            raise SourceError(f"{name}: net flows are not inflows minus outflows in {year}-Q{quarter}")
        status = "Preliminary" if re.search(r"(?<!\*)\*(?!\*)", label) else "Reported"
        out += [obs_quarter("K-001", series, year, quarter, value, SAR_MN, url, status, f"GASTAT {name}")
                for series, value in values.items()]
    return out


def _fdi_year_table(rows: list[list], label: str, name: str, sectors: bool) -> dict[str, dict[int, float]]:
    """A yearly FDI table: member -> year -> SAR million, with 'Total'. Sectors are named by their ISIC letter
    (last column), countries by their English name (the column after the years), both as the database names them."""
    head = next((k for k, r in enumerate(rows[:15]) if sum(isinstance(c, int) and 2000 < c < 2100 for c in r) >= 2),
                None)
    if head is None:
        raise SourceError(f"{name}: {label}: no row of years")
    years = {i: c for i, c in enumerate(rows[head]) if isinstance(c, int) and 2000 < c < 2100}
    name_col = max(years) + 1
    table: dict[str, dict[int, float]] = {}
    for r in rows[head + 1:]:
        english = " ".join(str(at(r, name_col) or "").split())
        if not english:
            continue
        if english.casefold() == "total":
            member = "Total"
        elif sectors:
            letter = str(at(r, name_col + 1) or "").strip().upper()
            if letter not in ISIC_SECTIONS:
                raise SourceError(f"{name}: {label}: unknown ISIC section {letter!r} ({english})")
            member = ISIC_SECTIONS[letter]
        else:
            member = FDI_COUNTRY_NAMES.get(english, english)
        if member in table:
            raise SourceError(f"{name}: {label}: two rows named {member!r}")
        values = {}
        for i, year in years.items():
            value = num(at(r, i))
            if value is None:
                raise SourceError(f"{name}: {label}: {english} {year} without a value")
            values[year] = value
        table[member] = values
        if member == "Total":
            break
    _fdi_adds_up(table, label)
    return table


def parse_fdi_annual(workbook, url: str, name: str) -> list[Obs]:
    """Yearly totals, by sector and by country (inflow, outflow and net inflow as published, SAR million) from the
    annual FDI workbook; its tables are found by their English titles (the stock tables are not used)."""
    found: dict[tuple[str, str], str] = {}
    for sheet in workbook.sheetnames:
        rows = sheet_rows(workbook, sheet)
        titles = {(m.group(1), m.group(2)) for r in rows[:8] for c in _fdi_cells(r) if (m := FDI_TABLE_TITLE.search(c))}
        if len(titles) == 1 and any(sum(isinstance(c, int) and 2000 < c < 2100 for c in r) >= 2 for r in rows[:15]):
            flow, what = titles.pop()
            key = ("Net inflow" if flow.lower().startswith("net") else flow.capitalize(),
                   "sector" if what.lower().startswith("main") else "country")
            if key in found:
                raise SourceError(f"{name}: two sheets with the {key[0]} by {key[1]} table")
            found[key] = sheet
    out = []
    for flow in FDI_FLOW_ROWS.values():
        for what in ("sector", "country"):
            label = f"{flow} by {what}"
            if (flow, what) not in found:
                raise SourceError(f"{name}: {label}: table not found (sheets {workbook.sheetnames})")
            table = _fdi_year_table(sheet_rows(workbook, found[flow, what]), label, name, what == "sector")
            note = f"GASTAT {name}, sheet {found[flow, what].strip()}"
            for member, years in table.items():
                if member == "Total" and what == "country":
                    continue  # the same totals as the sector table
                series = f"{flow} (yearly)" if member == "Total" else f"{flow} by {what}: {member}"
                out += [obs_year("K-001", series, y, v, SAR_MN, url, note=note) for y, v in sorted(years.items())]
    return out


def job_gastat_fdi_workbooks():
    """GASTAT's FDI publications (Excel): quarters from the newest quarterly workbook, and yearly totals, by sector and
    by country from the newest annual one. The GASTAT database stays K-001's source for every period it has (its jobs
    run later and win a period both give); the workbooks add the periods it does not have yet."""
    _, docs, _ = gastat_documents(FDI_CATEGORY, "en")
    files: dict[str, list] = {"quarterly": [], "annual": []}
    for doc_name, url, *_ in docs:
        period = fdi_file_period(doc_name)
        if period:
            files[period[0]].append((period[1:], doc_name, url))
    for kind in files:
        if not files[kind]:
            raise SourceError(f"No FDI {kind} workbook on GASTAT category {FDI_CATEGORY}")
    _, q_name, q_url = max(files["quarterly"])
    _, a_name, a_url = max(files["annual"])
    wb = load_xlsx(fetch(q_url).content)
    try:
        sheet = next((s for s in wb.sheetnames
                      if any(re.search(r"\bQ[1-4]\b", c) for r in sheet_rows(wb, s)[:20] for c in _fdi_cells(r))), None)
        if not sheet:
            raise SourceError(f"{q_name}: no sheet with quarters ({wb.sheetnames})")
        quarters = parse_fdi_quarters(sheet_rows(wb, sheet), q_url, q_name)
    finally:
        wb.close()
    wb = load_xlsx(fetch(a_url).content)
    try:
        years = parse_fdi_annual(wb, a_url, a_name)
    finally:
        wb.close()
    from_database = {o.key() for o in stored_observations("K-001") if o.source_url.startswith(GASTAT_DB)}
    out = [o for o in quarters + years if o.key() not in from_database]
    return {"K-001": out}, {"quarterly_file": q_name, "annual_file": a_name,
                            "left_to_database": len(quarters) + len(years) - len(out)}


# --------------------------------------------------------------------------------------
# SAMA - K-006 (bulletin), K-018 (POS PDFs), K-026 (MSME credit report)
# --------------------------------------------------------------------------------------
def sama_bulletin_url() -> str:
    for page in SAMA_MONTHLY_PAGES:
        try:
            html = unescape(fetch(page).text).replace(ESCAPED_SLASH, "/")
        except SourceError:
            continue
        candidates = []
        for path in set(re.findall(r'"FileRef"\s*:\s*"([^"]+\.xlsx)"', html, flags=re.I)):
            if "monthly_statistical_bulletin" not in path.lower():
                continue
            period = month_in_name(unquote(path).rsplit("/", 1)[-1])
            if period:
                candidates.append((period, urljoin(page, path)))
        if candidates:
            return max(candidates)[1]
    raise SourceError("No Monthly Statistical Bulletin workbook link found on SAMA pages")


_BULLETIN: dict = {}


def sama_bulletin() -> tuple[str, bytes]:
    """Newest Monthly Statistical Bulletin workbook, downloaded once per run (tables 14, 20, 21)."""
    if "url" not in _BULLETIN:
        url = sama_bulletin_url()
        _BULLETIN.update(url=url, content=fetch(url).content)
    return _BULLETIN["url"], _BULLETIN["content"]


def job_sama_bulletin():
    url, content = sama_bulletin()
    wb = load_xlsx(content)
    tables = {"20": "LCs settled and bills received", "21": "New LCs opened"}
    out = []
    try:
        for sheet_name, series in tables.items():
            if sheet_name not in wb.sheetnames:
                raise SourceError(f"SAMA bulletin has no sheet {sheet_name}")
            rows = sheet_rows(wb, sheet_name)
            total_col = None
            for row in rows[:15]:
                for i, cell in enumerate(row):
                    if isinstance(cell, str) and norm(cell) in ("grand", "grand total"):
                        total_col = i
            if total_col is None:
                raise SourceError(f"SAMA bulletin sheet {sheet_name}: no Grand Total column")
            monthly = False
            for row in rows:
                label = row[0] if row else None
                if isinstance(label, str) and re.fullmatch(r"\s*Q[1-4]\s*", label):
                    monthly = True
                    continue
                if monthly and isinstance(label, datetime):
                    value = num(row[total_col]) if total_col < len(row) else None
                    if value is not None:
                        out.append(obs_month("K-006", series, label.year, label.month, value, SAR_MN, url,
                                             note=f"SAMA Monthly Statistical Bulletin, table {sheet_name}, Grand Total."))
    finally:
        wb.close()
    if not out:
        raise SourceError("SAMA bulletin tables 20/21 had no monthly values")
    return {"K-006": out}, {"file_url": url}


POS_REREAD_NEWEST = 10  # read every run (SAMA revises recent weeks); older reports are read once


def sama_pos_report_urls(known: set[str] = frozenset()) -> list[str]:
    """Every weekly POS report, newest first. The page is a SharePoint list view of 10 reports a page whose
    "NextHref" links to the next 10 (weekly reports since June 2020). Listing stops at a page past the first
    whose reports are all stored (known): the older ones were read before."""
    urls: list[str] = []
    page, listed = SAMA_POS_PAGE, set()
    while page not in listed and len(listed) < 100:
        listed.add(page)
        html = fetch(page).text.replace(ESCAPED_SLASH, "/")
        paths = [p for p in re.findall(r'"FileRef"\s*:\s*"([^"]+\.pdf)"', html, flags=re.I)
                 if "/statistics/indices/pos_en/" in p.lower()]
        found = list(dict.fromkeys(urljoin(SAMA_POS_PAGE, requests.utils.quote(p, safe="/%")) for p in paths))
        if not found and not urls:
            title = re.search(r"<title[^>]*>(.*?)</title>", html, flags=re.I | re.S)
            raise SourceError(f"No weekly POS PDF links on SAMA page (title={title.group(1).strip() if title else '?'!r})")
        urls += [url for url in found if url not in urls]
        more = re.search(r'"NextHref"\s*:\s*"([^"]+)"', html)
        if not more or (len(listed) > 1 and set(found) <= known):
            break
        page = urljoin(SAMA_POS_PAGE, json.loads(f'"{more.group(1)}"'))
    return urls


def parse_pos_text(text: str, source_url: str) -> list[Obs]:
    """Four weekly periods + the 'Total' row (count, value pairs) from page 1 of a SAMA POS report."""
    text = re.sub("[" + chr(0x2010) + "-" + chr(0x2015) + chr(0x2212) + "]", "-", text.replace("\xa0", " "))
    token = r"\d{1,2}(?:\s+[A-Za-z]{3})?(?:,\s*\d{2}|\s+\d{4})?"
    period_re = rf"({token})\s*-\s*({token})"
    report_date = None
    m = re.search(r"(\d{1,2})(?:st|nd|rd|th)?[\s_-]*([A-Za-z]{3,9})[,\s_-]*(20\d{2})", unquote(source_url), re.I)
    if m and m.group(2).lower()[:3] in MONTHS_EN:
        report_date = date(int(m.group(3)), MONTHS_EN[m.group(2).lower()[:3]], int(m.group(1)))
    ytd = re.findall(r"\bYear to Date\s+(\d{4})\b", text, re.I)
    if report_date is None:
        note = re.search(r"\bNote:\s*Until\s+([A-Za-z]{3,9})\s+(\d{1,2})(?:st|nd|rd|th)?(?:,\s*(20\d{2}))?", text, re.I)
        year = int(note.group(3)) if note and note.group(3) else (int(ytd[-1]) if ytd else None)
        if note and year and note.group(1).lower()[:3] in MONTHS_EN:
            report_date = date(year, MONTHS_EN[note.group(1).lower()[:3]], int(note.group(2)))
    reference_year = report_date.year if report_date else (int(ytd[-1]) if ytd else None)

    def parts(value: str):
        mm = re.fullmatch(r"(\d{1,2})(?:\s+([A-Za-z]{3}))?(?:(?:,\s*(\d{2}))|(?:\s+(\d{4})))?", value)
        if not mm:
            raise SourceError(f"POS: invalid date {value!r}")
        month = MONTHS_EN.get(mm.group(2).lower()) if mm.group(2) else None
        year_text = mm.group(3) or mm.group(4)
        year = (2000 + int(year_text) if year_text and len(year_text) == 2 else int(year_text) if year_text else None)
        return int(mm.group(1)), month, year

    def span(period: tuple[str, str]):
        sd, sm, sy = parts(period[0])
        ed, em, ey = parts(period[1])
        if sm is None and em is None:
            if not report_date:
                raise SourceError("POS: dates without month and no report date")
            em = report_date.month
            sm = (em - 2) % 12 + 1 if ed < sd else em
        elif sm is None:
            sm = em - int(sd > ed) or 12
        elif em is None:
            em = sm + int(ed < sd)
            em = 1 if em == 13 else em
        if ey is None:
            if report_date:
                ey = report_date.year - int((em, ed) > (report_date.month, report_date.day))
            elif reference_year:
                ey = reference_year
            else:
                raise SourceError("POS: dates without year and no year reference")
        if sy is None:
            sy = ey - int((sm, sd) > (em, ed))
        return date(sy, sm, sd), date(ey, em, ed)

    matches = [tuple(" ".join(v.split()) for v in p) for line in text.splitlines()
               for p in re.findall(period_re, line) if any(re.search(r"[A-Za-z]{3}", v) for v in p)]
    # The Total row runs oldest week first in every report (all 322 from June 2020 on were checked), whatever
    # order the text layer repeats the week headers in: some reports repeat them newest first on one line.
    weeks = sorted({span(p) for p in matches})
    total = re.search(r"(?m)^\s*Total[ \t]*(?:\r?\n[ \t]*)?([^\r\n]+)", text)
    if len(weeks) != 4 or not total:
        raise SourceError("POS: four weekly periods or the Total row not found")
    row = re.sub(r"(?<=\d)-(?=\d)", " -", re.sub(r"(?<=\d),\s+(?=\d)", ",", total.group(1)))  # "-2.1-1.1"
    numbers = re.findall(r"(?<![\w.])-?\d[\d,]*(?:\.\d+)?", row)
    if len(numbers) < 8:
        raise SourceError("POS: Total row has fewer than four count/value pairs")
    figures = [float(n.replace(",", "")) for n in numbers[:10]]
    if len(figures) == 10 and any(figures[4 + i] and abs((figures[6 + i] / figures[4 + i] - 1) * 100 - figures[8 + i])
                                  > 0.1 for i in (0, 1)):
        raise SourceError("POS: the Total row's weekly change does not match its last two weeks (column order?)")
    out = []
    for (start, end), i in zip(weeks, range(0, 8, 2)):
        count, value = float(numbers[i].replace(",", "")), float(numbers[i + 1].replace(",", ""))
        if end < start or count < 0 or value < 0:
            raise SourceError("POS: invalid weekly period or total")
        out.append(obs_range("K-018", "Transactions (count)", start, end, count, "thousand transactions", source_url,
                             note="SAMA weekly POS report, total of all sectors."))
        out.append(obs_range("K-018", "Transactions (value)", start, end, value / 1000, SAR_MN, source_url,
                             note="SAMA weekly POS report, total of all sectors; SAR thousand converted to SAR million."))
    return out


def _pos_report(url: str) -> list[Obs]:
    from pypdf import PdfReader
    content = fetch(url, timeout=(20, 90)).content
    return parse_pos_text(PdfReader(io.BytesIO(content)).pages[0].extract_text() or "", url)


def job_sama_pos(known: set[str] | None = None):
    """The newest reports every run, plus every older report none of the stored weeks came from (all of them on
    the first run or with --reset). Each report has four weeks; the newest report wins a week, and a week that
    overlaps a newer report's week is dropped (the 30 Jun 2020 report prints "20 - 27 Jun" for 21 - 27 Jun)."""
    from concurrent.futures import ThreadPoolExecutor
    known = known or set()
    listed = sama_pos_report_urls(known)
    urls = listed[:POS_REREAD_NEWEST] + [url for url in listed[POS_REREAD_NEWEST:] if url not in known]
    out, weeks, errors = {}, {}, []
    with ThreadPoolExecutor(max_workers=4) as pool:
        futures = {pool.submit(_pos_report, url): url for url in urls}
        for future, url in futures.items():  # newest report first
            try:
                for o in future.result():
                    taken = weeks.setdefault(o.series, [])
                    if any(start <= o.period_end and o.period_start <= end for start, end in taken):
                        continue
                    taken.append((o.period_start, o.period_end))
                    out[o.key()] = o
            except Exception as error:  # noqa: BLE001 - keep going, report below
                errors.append(f"{unquote(url.rsplit('/', 1)[-1])}: {error}")
    if not out:
        raise SourceError("No POS report could be read. " + "; ".join(errors[:3]))
    meta = {"reports": len(urls), "listed": len(listed), "report_errors": errors}
    return {"K-018": sorted(out.values(), key=lambda o: (o.series, o.period_start))}, meta


def _latin(text: str) -> str:
    """The English part of a bilingual header cell ('' when it has no Latin letters)."""
    latin = " ".join(re.sub(r"[^\x20-\x7E]+", " ", text).split())
    return latin if re.search(r"[A-Za-z]", latin) else ""


def parse_sama_msme(rows: list[list], url: str) -> list[Obs]:
    """Bulletin table 14: credit facilities to micro, small and medium enterprises from banks, from finance
    companies and in total (SAR million), each with its share of that sector's total credit (a fraction in
    the file, stored as percent). Layout: a group header row over merged cells, Arabic and English column
    headers, an annual block (end-of-year values, equal to Q4) and then quarterly rows ('Q1' | 2018 | ...)."""
    def is_value(cell) -> bool:
        return isinstance(cell, (int, float)) and not isinstance(cell, bool)

    def quarter_of(row, year):
        cells = [row[i] if i < len(row) else None for i in range(2)]
        for cell in cells:
            if isinstance(cell, (datetime, date)):
                return (cell.year, (cell.month - 1) // 3 + 1), cell.year
        text = " ".join(str(c).strip() for c in cells if c is not None and str(c).strip()).translate(_DIGITS)
        q = quarter_in_text(text)
        if q:
            return q, q[0]
        ym = re.search(r"\b((?:19|20)\d{2})\b", text)
        year = int(ym.group(1)) if ym else year
        qm = re.search(r"\bQ\s*([1-4])\b|(first|second|third|fourth|الأول|الاول|الثاني|الثالث|الرابع)", text, re.I)
        if qm and year:
            return (year, int(qm.group(1)) if qm.group(1) else QUARTER_WORDS[qm.group(2).casefold()]), year
        return None, year

    data_start = next((i for i, r in enumerate(rows) if sum(is_value(c) for c in r[1:]) >= 3), None)
    if data_start is None:
        raise SourceError("SAMA table 14: no data rows found")
    body = rows[data_start:]
    width = max(len(r) for r in body[:80])

    def numbers_in(col: int) -> list[float]:
        return [float(r[col]) for r in body[:80] if col < len(r) and is_value(r[col])]

    value_cols = [i for i in range(1, width) if len(numbers_in(i)) >= 3
                  and not all(v.is_integer() and 1990 <= v <= 2100 for v in numbers_in(i))]  # not the year column
    if not value_cols:
        raise SourceError("SAMA table 14: no value columns found")

    def text_at(row, col: int) -> str:
        cell = row[col] if col < len(row) else None
        return "" if cell is None or is_value(cell) else " ".join(str(cell).split())

    header_rows = []
    for row in rows[max(0, data_start - 12):data_start]:
        cols = {i: text_at(row, i) for i in value_cols if text_at(row, i)}
        if not cols or set(cols) == {value_cols[-1]}:  # empty, or a title/unit mirrored in the last column
            continue
        if len(cols) <= 2 and any(re.search(r"table\s*\d|جدول|million|مليون", t, re.I) for t in cols.values()):
            continue
        header_rows.append(cols)
    dense = next((k for k, cols in enumerate(header_rows) if len(cols) >= 0.6 * len(value_cols)), None)
    if dense is None:
        raise SourceError("SAMA table 14: column headers not found")
    group_rows, column_rows = header_rows[:dense], header_rows[dense:]

    labels: dict[int, str] = {}
    for i in value_cols:
        groups = []
        for cols in group_rows:  # group names span merged cells: the nearest name to the left
            current = ""
            for j in value_cols:
                if j > i:
                    break
                current = cols.get(j, current)
            groups.append(current)
        names = [cols.get(i, "") for cols in column_rows]  # continuation lines of one header
        group = next((g for g in map(_latin, groups) if g), "") or next((g for g in groups if g), "")
        name = " ".join(filter(None, map(_latin, names))) or " ".join(filter(None, names))
        labels[i] = f"{group} | {name}" if group and name else (name or group)

    share_cols = {i for i in value_cols if re.search(r"percent|%|نسبة", labels[i], re.I)}
    fractions = {i for i in share_cols if all(abs(v) <= 1.5 for v in numbers_in(i))}
    out, year = [], None
    for row in body:
        p, year = quarter_of(row, year)
        if not p:
            continue  # annual (end-of-year) rows repeat Q4; notes
        status = "Preliminary" if any("*" in str(c) for c in row[:2] if c is not None) else "Reported"
        for i in value_cols:
            cell = row[i] if i < len(row) else None
            if not is_value(cell) or not labels[i]:
                continue
            if i in share_cols:
                value, unit = float(cell) * (100 if i in fractions else 1), "percent"
            else:
                value, unit = float(cell), SAR_MN
            out.append(obs_quarter("K-026", labels[i], p[0], p[1], value, unit, url, status,
                                   "SAMA Monthly Statistical Bulletin, table 14 (credit facilities to MSMEs)."))
    return out


def job_sama_msme():
    url, content = sama_bulletin()
    wb = load_xlsx(content)
    try:
        sheet = find_sheet(wb, "14")
        if not sheet:
            raise SourceError(f"SAMA bulletin has no sheet 14 ({wb.sheetnames[:20]})")
        out = parse_sama_msme(sheet_rows(wb, sheet), url)
    finally:
        wb.close()
    shares = [o for o in out if o.unit == "percent"]
    if not shares:
        raise SourceError("SAMA table 14: no percentage-share series found (see debug/)")
    if not all(0 <= o.value <= 100 for o in shares):
        raise SourceError("SAMA table 14: a share is outside 0-100% (layout changed? see debug/)")
    return {"K-026": out}, {"file_url": url}


# --------------------------------------------------------------------------------------
# MoF - K-016 (actual CAPEX), K-036 (actual, estimated and budgeted CAPEX)
# --------------------------------------------------------------------------------------
MOF_FALLBACK_PAGES = {
    2022: "https://www.mof.gov.sa/ar/w/budget-performance-report-2022-1",
    2023: "https://www.mof.gov.sa/ar/w/budget-performance-report-2023-1",
    2024: "https://www.mof.gov.sa/ar/w/budget-performance-report-2024-1",
    2025: "https://www.mof.gov.sa/ar/w/budget-performance-report-2025-1",
    2026: "https://www.mof.gov.sa/ar/w/budget-performance-report-2026",
}
CAPEX_LABELS = ("non-financial assets (capex)", "الأصول غير المالية (رأسمالي)")


def mof_year_pages(first_year: int = 2022) -> dict[int, str]:
    pages: dict[int, str] = {}
    try:
        html = unescape(fetch(MOF_LIST).text)
        for m in re.finditer(r'href="([^"]*?/w/budget-performance-report-(20\d{2})[^"]*)"', html):
            pages.setdefault(int(m.group(2)), urljoin(MOF_LIST, m.group(1)))
    except SourceError:
        pass
    if not pages:
        pages = dict(MOF_FALLBACK_PAGES)
        for year in range(max(pages) + 1, datetime.now(RIYADH).year + 1):
            pages[year] = f"https://www.mof.gov.sa/ar/w/budget-performance-report-{year}"
    return {y: u for y, u in sorted(pages.items()) if y >= first_year}


def mof_latest_workbook(year: int, page_url: str):
    html = unescape(fetch(page_url).text)
    candidates = []
    for href in re.findall(r"""href=["']([^"']+\.xlsx[^"']*)["']""", html, flags=re.I):
        segment = next((s for s in href.split("?")[0].split("/") if ".xlsx" in s.lower()), "")
        name = clean_name(segment)
        q = quarter_in_text(name)
        if q and q[0] == year:
            candidates.append((q[1], name, urljoin(page_url, href.split("?")[0]) + "?download=true"))
    if not candidates:
        raise SourceError(f"MoF {year}: no quarterly Excel report on {page_url}")
    return max(candidates)


def _capex_tables(content: bytes):
    """Yield (row, rows, row_index) for the CAPEX line of every 'Expenditures' sheet."""
    wb = load_xlsx(content)
    try:
        for sheet in wb.worksheets:
            if sheet.title.strip().casefold() != "expenditures":
                continue
            rows = [list(r) for r in sheet.iter_rows(values_only=True)]
            for index, row in enumerate(rows):
                if any(norm(c) in CAPEX_LABELS for c in row):
                    yield row, rows, index
    finally:
        wb.close()


def parse_mof_capex(content: bytes, url: str) -> list[Obs]:
    """CAPEX by quarter from the sheet for the newest year (workbooks also keep stale template sheets)."""
    blocks: list[list[Obs]] = []
    for row, rows, index in _capex_tables(content):
        for h in range(index - 1, max(-1, index - 16), -1):
            header = rows[h]
            quarter_cols = {int(m.group(1)): i for i, c in enumerate(header)
                            if isinstance(c, str) and (m := re.fullmatch(r"\s*Q([1-4])\s*", c, re.I))}
            if not quarter_cols:
                continue
            year_row = rows[h + 1] if h + 1 < len(rows) else []
            block = []
            for quarter, col in quarter_cols.items():
                raw_year = year_row[col] if col < len(year_row) else None
                ym = re.search(r"(19|20)\d{2}", str(raw_year)) if raw_year is not None else None
                value = num(row[col]) if col < len(row) else None
                if ym and value is not None and value >= 0:
                    block.append(obs_quarter("K-016", "MoF actual", int(ym.group()), quarter, value, SAR_MN, url,
                                             note="MoF quarterly budget performance report, Non-financial assets (CAPEX)."))
            if block:
                blocks.append(block)
            break
    if not blocks:
        return []
    best = max(blocks, key=lambda b: (max(int(o.period[:4]) for o in b), len(b)))
    latest_year = max(int(o.period[:4]) for o in best)
    return [o for o in best if int(o.period[:4]) == latest_year]


def job_mof():
    pages = mof_year_pages()
    k16, files, errors = [], [], []
    for year, page_url in pages.items():
        try:
            quarter, name, url = mof_latest_workbook(year, page_url)
            content = fetch(url, timeout=(20, 240)).content
            facts = parse_mof_capex(content, url)
            if not facts:
                raise SourceError(f"MoF {name}: CAPEX row not found in sheet 'Expenditures'")
            k16.extend(facts)
            files.append(name)
        except SourceError as error:
            errors.append(f"{year}: {error}")
    if not k16:
        raise SourceError("MoF: no workbook could be read. " + "; ".join(errors[:3]))
    return {"K-016": k16}, {"files": files, "errors": errors}


def job_mof_capex_types():
    """Yearly CAPEX by type. The source gives each year one type (past years Actual, the current one Estimated, the
    next one Budget), so every type is a series of its own: a budget stays stored after its year becomes actual."""
    payload = fetch_json(MOF_CAPEX_TYPES)
    values = payload.get("values") if isinstance(payload, dict) else None
    rows = [r for r in values or [] if norm(r.get("Category")) in CAPEX_LABELS]
    if not rows:
        raise SourceError("MoF CAPEX by type: no CAPEX rows")
    out: dict[tuple[str, int], Obs] = {}
    for row in rows:
        kind, year, value = str(row.get("Type")).strip(), row.get("Year"), row.get("Value")
        if norm(row.get("Unit")) != "billion riyals":
            raise SourceError(f"MoF CAPEX by type: unit is {row.get('Unit')!r}, expected 'Billion Riyals'")
        if kind not in ("Actual", "Estimated", "Budget"):
            raise SourceError(f"MoF CAPEX by type: unknown type {kind!r}")
        if not isinstance(year, int) or not 2000 < year < 2100:
            raise SourceError(f"MoF CAPEX by type: invalid year {year!r}")
        if not isinstance(value, (int, float)) or not 10 <= value <= 1000:
            raise SourceError(f"MoF CAPEX by type: implausible value {value} for {kind} {year}")
        if (kind, year) in out:
            raise SourceError(f"MoF CAPEX by type: {kind} {year} appears twice")
        out[kind, year] = obs_year("K-036", kind, year, round(value * 1000, 4), SAR_MN, MOF_CAPEX_TYPES,
                                   note="MoF non-financial assets (CAPEX); SAR billion converted to SAR million.")
    return {"K-036": list(out.values())}, {}


# --------------------------------------------------------------------------------------
# Ministry of Commerce - K-035 (quarterly business-sector bulletin, PDF)
# --------------------------------------------------------------------------------------
def mc_bulletins() -> list[tuple[tuple[int, int], str, str]]:
    """Every quarterly bulletin PDF on the MC page as ((year, quarter), file name, url), oldest first."""
    html = unescape(fetch(MC_BULLETINS).text)
    found = {}
    for href in sorted(set(re.findall(r"""href=["']([^"']+\.pdf)(?:\?[^"']*)?["']""", html, flags=re.I))):
        name = unquote(href.rsplit("/", 1)[-1])
        q = quarter_in_text(name)
        if q and "mediacenter" in href.lower():
            found.setdefault(q, (q, name, urljoin(MC_BULLETINS, href)))
    if not found:
        raise SourceError("No quarterly bulletin PDF found on the MC page")
    return [found[q] for q in sorted(found)]


def mc_latest_bulletin():
    return mc_bulletins()[-1]


def _ar(text: str) -> str:
    text = re.sub("[" + chr(0x64B) + "-" + chr(0x652) + chr(0x640) + "]", "", text)  # diacritics + tatweel
    return text.replace("أ", "ا").replace("إ", "ا").replace("آ", "ا").replace("ة", "ه").replace("ى", "ي")


ARABIC_COMMA = chr(0x60C)  # the bulletin writes decimals with it: 1،9 = 1.9


def ar_lines(page: str) -> list[tuple[str, list[float]]]:
    """pdfplumber returns Arabic in visual order with presentation forms: reverse, then NFKC.
    Digits are already in reading order, so numbers are taken from the original line."""
    import unicodedata
    out = []
    for line in page.splitlines():
        words = _ar(unicodedata.normalize("NFKC", line[::-1]))
        digits = re.sub(r"(?<=\d)" + ARABIC_COMMA + r"(?=\d)", ".", line.translate(_DIGITS))
        numbers = [num(n) for n in re.findall(r"\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?", digits)]
        out.append((words, [n for n in numbers if n is not None]))
    return out


ALL_REGIONS_CRS = "سجل تجاري قائم في جميع مناطق"  # "registrations active in all regions" (normalised by _ar)


def parse_mc_total_crs(pages: list[str]) -> float:
    """Total active commercial registrations, exact, from the bulletin's statistics page: it prints the
    establishments and the companies on one line and their total further down (the total is also the sum of
    the 13 regions). A figure of a million or more counts only when two numbers on one line of the same page
    add up to it, or when it is labelled as the registrations in all regions (Q1 2023, whose parts do not add
    up). Stray big numbers (doubled glyphs, amounts) are ignored. The overview page's rounded total
    ('1.9 million') is not used: it is not the count."""
    found = set()
    for page in pages:
        lines = ar_lines(page)
        pair_sums = {numbers[0] + numbers[1] for _, numbers in lines if len(numbers) == 2}
        for words, numbers in lines:
            for n in numbers:
                if 1_000_000 <= n < 10_000_000 and n == int(n) and (n in pair_sums or ALL_REGIONS_CRS in words):
                    found.add(n)
    if len(found) == 1:
        return found.pop()
    raise SourceError("K-035: total active registrations not identified unambiguously on the statistics page "
                      f"(confirmed totals: {sorted(found)[:6]})")


def _mc_bulletin_total(bulletin) -> Obs:
    (year, quarter), name, url = bulletin
    value = parse_mc_total_crs(pdf_text_pages(fetch(url, timeout=(20, 240)).content))
    return obs_quarter("K-035", "Total active commercial registrations", year, quarter, value, "registrations",
                       url, note=f"Ministry of Commerce quarterly bulletin {name}, statistics page (exact count)")


def job_mc():
    """Every bulletin on the page (one per quarter since Q1 2023). An older bulletin that cannot be read is
    reported as a warning; the newest must be read."""
    from concurrent.futures import ThreadPoolExecutor
    bulletins = mc_bulletins()
    out, errors = [], []
    with ThreadPoolExecutor(max_workers=4) as pool:
        futures = [(bulletin, pool.submit(_mc_bulletin_total, bulletin)) for bulletin in bulletins]
        for bulletin, future in futures:
            try:
                out.append(future.result())
            except Exception as error:  # noqa: BLE001 - keep going, report below
                if bulletin is bulletins[-1]:
                    raise SourceError(f"Newest bulletin {bulletin[1]}: {error}") from error
                errors.append(f"{bulletin[1]}: {error}")
    return {"K-035": out}, {"bulletins": len(bulletins), "report_errors": errors}


# --------------------------------------------------------------------------------------
# Yamama Cement - K-003
# --------------------------------------------------------------------------------------
def _table_cells(table_html: str) -> list[list[str]]:
    rows = re.findall(r"<tr\b[^>]*>(.*?)</tr>", table_html, flags=re.I | re.S)
    return [[" ".join(unescape(re.sub(r"<[^>]+>", " ", c)).split())
             for c in re.findall(r"<(?:th|td)\b[^>]*>(.*?)</(?:th|td)>", r, flags=re.I | re.S)] for r in rows]


def parse_yamama(html: str, url: str) -> list[Obs]:
    m = re.search(r'<table\b[^>]*id=["\']monthlySalesOfCementTable["\'][^>]*>.*?</table>', html, flags=re.I | re.S)
    if not m:
        raise SourceError("Yamama: monthly sales table not found")
    table = _table_cells(m.group())
    if len(table) < 11:
        raise SourceError("Yamama: table is incomplete")
    periods = []
    for label in table[0][1:]:
        mm = re.fullmatch(r"(\d{4})-(.+)", label)
        month = MONTHS_AR.get(mm.group(2).strip()) if mm else None
        if not month:
            raise SourceError(f"Yamama: unknown month label {label!r}")
        periods.append((int(mm.group(1)), month))
    totals, companies = [0.0] * len(periods), 0
    for row in table[1:]:
        if len(row) != len(periods) + 1:
            raise SourceError("Yamama: malformed company row")
        if not any(v.strip() for v in row[1:]):
            continue
        companies += 1
        for i, cell in enumerate(row[1:]):
            value = num(cell)
            if value is not None:
                if value < 0:
                    raise SourceError("Yamama: negative sales")
                totals[i] += value
    if companies < 10:
        raise SourceError(f"Yamama: only {companies} companies in table")
    return sorted((obs_month("K-003", "Cement sales (all companies)", y, mth, v, "thousand tonnes", url,
                             note=f"Sum of {companies} Saudi cement companies (Yamama Cement report).")
                   for (y, mth), v in zip(periods, totals) if v > 0), key=lambda o: o.period)


def job_yamama():
    now = datetime.now(RIYADH)
    params = {"IsRequested": "true", "FirstYear": 2000, "FirstMonth": 1, "SecondYear": now.year,
              "SecondMonth": now.month, "ReportType": 4}
    r = fetch(YAMAMA, params=params)
    return {"K-003": parse_yamama(r.text, YAMAMA)}, {}


# --------------------------------------------------------------------------------------
# Saudi Exchange - K-015
# --------------------------------------------------------------------------------------
def parse_tasi_page(html: str) -> list[Obs]:
    if not re.search(r"<option\b(?=[^>]*value\s*=\s*['\"]M:TASI['\"])(?=[^>]*\bselected)", html, re.I):
        raise SourceError("Saudi Exchange page does not show TASI as the selected index")
    m = re.search(r"populateDataTable\s*\(\s*JSON\.stringify\s*\(\s*(\[.*?\])\s*\)\s*,\s*['\"]perfSummary['\"]",
                  html, flags=re.I | re.S)
    if not m:
        raise SourceError("Saudi Exchange page has no TASI performance rows")
    out = _tasi_closes(json.loads(m.group(1)))
    if not out:
        raise SourceError("Saudi Exchange page had no TASI closes")
    return out


def _tasi_closes(rows: list[dict]) -> list[Obs]:
    """Rows of the performance table, oldest first. "previousClosePrice" is that day's own close."""
    out = {}
    for row in rows:
        day = datetime.strptime(row.get("transactionDate") or row.get("transactionDateStr"), "%Y/%m/%d").date()
        close = num(row.get("previousClosePrice"))
        if close and close > 0:
            out[day] = obs_day("K-015", "TASI close", day, close, "index points", TADAWUL_HIST,
                               note="Saudi Exchange historical reports, TASI daily performance summary.")
    return [out[d] for d in sorted(out)]


TASI_FIRST_DAY = date(2007, 1, 6)  # the date filter has nothing older

# What the page's own date filter sends; the server returns at most 100 rows a request, newest first.
TASI_HISTORY_JS = """(async () => {
  const link = document.documentElement.innerHTML.match(/'(p0\\/[^']*NJpopulateCompanyDetails=\\/)'/);
  if (!link) throw new Error('date filter request not found on the page');
  const rows = [];
  let total = null;
  while (total === null || rows.length < total) {
    const form = new URLSearchParams({draw: 1, start: rows.length, length: 100, startIndex: rows.length,
      endIndex: rows.length + 100, selectedMarket: 'INDICES', selectedSector: '', selectedEntity: 'M:TASI',
      tableTabId: 0, startDate: START, endDate: END});
    const reply = await fetch(link[1], {method: 'POST', body: form, headers: {'X-Requested-With': 'XMLHttpRequest'}});
    if (!reply.ok) throw new Error('HTTP ' + reply.status);
    const page = await reply.json();
    total = page.recordsTotal;
    if (!page.data.length) break;
    for (const r of page.data)
      rows.push({transactionDate: r.transactionDate, previousClosePrice: r.previousClosePrice});
  }
  return {total, rows};
})()"""


def fetch_tasi_history(start: date) -> list[Obs]:
    """TASI closes from a day until today, through the page's date filter (all of 2007 on: 50 requests, ~20 s)."""
    end = datetime.now(RIYADH).date()
    script = (TASI_HISTORY_JS.replace("START", json.dumps(f"{start:%d-%m-%Y}"))
              .replace("END", json.dumps(f"{end:%d-%m-%Y}")))
    found = run_in_browser(TADAWUL_HIST + "?locale=en", script)
    if len(found["rows"]) != found["total"]:  # a partial history must not be stored: it could pass for complete
        raise SourceError(f"Saudi Exchange date filter returned {len(found['rows'])} of {found['total']} rows")
    return _tasi_closes(found["rows"])


def tasi_missing_since(stored: list[Obs], page: list[Obs]) -> date | None:
    """First day to read through the date filter, or None when the stored closes and the page's month are enough."""
    days = [o.period_start for o in stored]
    if not days or min(days) > TASI_FIRST_DAY.isoformat():
        return TASI_FIRST_DAY
    return date.fromisoformat(max(days)) if max(days) < page[0].period_start else None


def job_tadawul(stored: list[Obs]):
    """The page embeds the last ~22 trading days: enough for a normal run. Older closes are read only when they
    are not stored yet (first run, --reset, or an outage longer than the page's month).
    Loaded in Chrome: the site's CDN answers 403 to requests (see fetch_with_browser)."""
    page = parse_tasi_page(fetch_with_browser(TADAWUL_HIST + "?locale=en"))
    closes, errors = {o.period: o for o in page}, []
    since = tasi_missing_since(stored, page)
    if since:
        try:
            closes = {o.period: o for o in fetch_tasi_history(since)} | closes
        except SourceError as error:
            errors.append(f"Closes since {since} not read, the next run tries again: {error}")
    return {"K-015": [closes[day] for day in sorted(closes)]}, {"report_errors": errors}


# --------------------------------------------------------------------------------------
# Jobs
# --------------------------------------------------------------------------------------
@dataclass(frozen=True)
class Job:
    name: str
    kpis: tuple[str, ...]
    run: Callable[[], tuple[dict[str, list[Obs]], dict]]


JOBS: list[Job] = [
    Job("GASTAT - FDI workbooks", ("K-001",), job_gastat_fdi_workbooks),  # before the database: it wins a period
    Job("GASTAT DB - FDI", ("K-001",), job_gastat_fdi),
    Job("GASTAT DB - FDI by sector and country", ("K-001",), job_gastat_fdi_breakdown),
    Job("GASTAT DB - total imports", ("K-005",), job_gastat_imports_total),
    Job("GASTAT DB - capital goods imports", ("K-007",), job_gastat_imports_gfcf),
    Job("GASTAT DB - exports", ("K-012",), job_gastat_exports),
    Job("DataSaudi - PMI", ("K-017",), job_datasaudi_pmi),
    Job("DataSaudi - private-sector lending", ("K-004", "K-027"), job_datasaudi_lending),
    Job("DataSaudi - SAIBOR", ("K-009",), job_datasaudi_saibor),
    Job("DataSaudi - capital expenditures", ("K-016",), job_datasaudi_capex),
    Job("MoF - budget performance workbooks", ("K-016",), job_mof),
    Job("MoF - CAPEX by type", ("K-036",), job_mof_capex_types),
    Job("GASTAT - ITR workbook", ("K-008", "K-011"), job_gastat_itr),
    Job("GASTAT - STS workbook", ("K-013",), job_gastat_sts),
    Job("GASTAT - BCI workbook", ("K-021",), job_gastat_bci),
    Job("GASTAT - SBS workbook", ("K-025",), job_gastat_sbs),
    Job("GASTAT - quarterly GDP workbook", ("K-002",), job_gastat_gdp_quarterly),
    Job("GASTAT - annual national accounts", ("K-039",), job_gastat_national_accounts),
    Job("SAMA - monthly bulletin", ("K-006",), job_sama_bulletin),
    Job("SAMA - weekly POS PDFs", ("K-018",), lambda: job_sama_pos(stored_sources("K-018"))),
    Job("SAMA - bulletin table 14 (MSME credit)", ("K-026",), job_sama_msme),
    Job("MC - quarterly bulletin PDF", ("K-035",), job_mc),
    Job("Yamama - cement sales", ("K-003",), job_yamama),
    Job("Saudi Exchange - TASI", ("K-015",), lambda: job_tadawul(stored_observations("K-015"))),
]


# --------------------------------------------------------------------------------------
# Storage
# --------------------------------------------------------------------------------------
OBS_FIELDS = [f.name for f in fields(Obs)]


def load_history() -> list[Obs]:
    path = DATA_DIR / "observations.json"
    if not path.exists():
        return []
    payload = json.loads(path.read_text(encoding="utf-8"))
    rows = payload.get("observations", []) if isinstance(payload, dict) else payload
    return [Obs(**{k: r.get(k) for k in OBS_FIELDS}) for r in rows]


def previous_year_period(o: Obs) -> str | None:
    if o.frequency == "Monthly":
        return f"{int(o.period[:4]) - 1:04d}{o.period[4:]}"
    if o.frequency == "Quarterly":
        return f"{int(o.period[:4]) - 1:04d}{o.period[4:]}"
    if o.frequency == "Yearly":
        return f"{int(o.period) - 1:04d}"
    return None


def build_latest(observations: list[Obs]) -> list[dict]:
    groups: dict[tuple[str, str], list[Obs]] = {}
    for o in observations:
        groups.setdefault((o.kpi_id, o.series), []).append(o)
    latest = []
    for (kpi_id, series), items in sorted(groups.items()):
        items.sort(key=lambda o: (o.period_start, o.period))
        last = items[-1]
        by_period = {o.period: o for o in items}
        prev = None
        if last.frequency == "Daily":
            target = (date.fromisoformat(last.period_start) - timedelta(days=365)).isoformat()
            older = [o for o in items if o.period_start <= target]
            prev = older[-1] if older else None
        elif previous_year_period(last):
            prev = by_period.get(previous_year_period(last))
        yoy = None
        if prev and prev.value not in (0, None) and last.unit != "percent":
            yoy = round((last.value / prev.value - 1) * 100, 4)
        latest.append({
            "kpi_id": kpi_id, "kpi_name": CATALOG_BY_ID[kpi_id].name if kpi_id in CATALOG_BY_ID else "",
            "series": series, "frequency": last.frequency, "period": last.period, "value": last.value,
            "unit": last.unit, "status": last.status,
            "previous_year_period": prev.period if prev else None,
            "previous_year_value": prev.value if prev else None,
            "yoy_growth_pct": yoy, "observations": len(items), "source_url": last.source_url,
        })
    return latest


def write_outputs(observations: list[Obs], report: dict) -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    (DATA_DIR / "kpi").mkdir(exist_ok=True)
    rows = [asdict(o) for o in observations]
    (DATA_DIR / "observations.json").write_text(
        json.dumps({"count": len(rows), "observations": rows}, ensure_ascii=False, indent=1), encoding="utf-8")
    with open(DATA_DIR / "observations.csv", "w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=["kpi_name"] + OBS_FIELDS)
        writer.writeheader()
        for row in rows:
            writer.writerow({"kpi_name": CATALOG_BY_ID.get(row["kpi_id"], Kpi("", "", "", "", "", "", "", "")).name, **row})
    latest = build_latest(observations)
    (DATA_DIR / "latest.json").write_text(json.dumps({"latest": latest}, ensure_ascii=False, indent=1), encoding="utf-8")
    for kpi in CATALOG:
        kpi_rows = [r for r in rows if r["kpi_id"] == kpi.id]
        if kpi_rows:
            (DATA_DIR / "kpi" / f"{kpi.id}.json").write_text(json.dumps(
                {"kpi": asdict(kpi), "observations": kpi_rows}, ensure_ascii=False, indent=1), encoding="utf-8")
    with open(DATA_DIR / "kpi_catalog.csv", "w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=[f.name for f in fields(Kpi)])
        writer.writeheader()
        for kpi in CATALOG:
            writer.writerow(asdict(kpi))
    (DATA_DIR / "run_report.json").write_text(json.dumps(report, ensure_ascii=False, indent=1), encoding="utf-8")


# --------------------------------------------------------------------------------------
# Run
# --------------------------------------------------------------------------------------
RETRY_PAUSE_SECONDS = 120
TRANSIENT_ERROR = re.compile(r"Network error|timed out|HTTP 5\d\d|Download exceeded|Skipped: ", re.I)
# Newest period older than this (days after the period ends) => status "stale": the source stopped updating.
MAX_AGE_DAYS = {"Daily": 14, "Weekly": 45, "Monthly": 200, "Quarterly": 300, "Yearly": 760}


def consistency_problems(produced: dict[str, list[Obs]], stored: dict[tuple, Obs]) -> list[str]:
    """Compare fresh values with the stored ones for the same periods. Revisions touch a few recent periods;
    when most stored periods of a series change a lot (or the unit changes), the source layout or unit has
    changed and the fresh numbers must not be written."""
    problems = []
    for kpi_id, items in produced.items():
        by_series: dict[str, list[Obs]] = {}
        for o in items:
            by_series.setdefault(o.series, []).append(o)
        for series, observations in by_series.items():
            pairs = [(stored[o.key()], o) for o in observations if o.key() in stored]
            units = {old.unit for old, _ in pairs} - {new.unit for _, new in pairs}
            if units:
                problems.append(f"{kpi_id} '{series}': unit changed from {sorted(units)}")
                continue
            if len(pairs) < 6:
                continue
            scale = sorted(abs(old.value) for old, _ in pairs)[len(pairs) // 2] or 1.0
            changed = sum(1 for old, new in pairs
                          if abs(new.value - old.value) > max(0.2 * abs(old.value), 0.05 * scale))
            if changed > len(pairs) / 2:
                problems.append(f"{kpi_id} '{series}': {changed} of {len(pairs)} stored periods changed by more "
                                "than 20%")
    return problems


_STORED: dict[str, list[Obs]] = {}  # KPI -> its stored observations, filled by run()


def stored_observations(kpi_id: str) -> list[Obs]:
    """Stored history of a KPI (empty for a KPI being reset): lets a job read only what is missing."""
    return _STORED.get(kpi_id, [])


def stored_sources(kpi_id: str) -> set[str]:
    """Files the stored history of a KPI came from: lets a job skip old files."""
    return {o.source_url for o in stored_observations(kpi_id)}


def run(only: set[str] | None, reset: set[str]) -> dict:
    """Run every job, retry the ones that failed on a network problem once after a pause,
    merge with the stored history and write all outputs."""
    started = time.time()
    history = load_history()
    stored = {o.key(): o for o in history}
    _STORED.clear()
    for o in history:
        if o.kpi_id not in reset:
            _STORED.setdefault(o.kpi_id, []).append(o)
    selected = [job for job in JOBS if not only or set(job.kpis) & only]
    outcomes: dict[str, dict[str, dict]] = {}  # kpi -> job name -> outcome of the job's latest attempt
    produced_by: dict[str, dict] = {}  # job name -> {kpi: [Obs]} of its successful attempt

    def wanted(kpi_id: str) -> bool:
        return not only or kpi_id in only

    def execute(job: Job, attempt: int) -> bool:
        """Run one job; returns True when it failed on a transient network problem."""
        t0 = time.time()
        label = " (second attempt)" if attempt > 1 else ""
        print(f"[{datetime.now(RIYADH):%H:%M:%S}] {job.name}{label} ...", flush=True)
        try:
            produced, meta = job.run()
        except Exception as error:  # noqa: BLE001 - one source must not stop the others
            message = f"{type(error).__name__}: {error}"
            print(f"    FAILED in {time.time() - t0:.1f}s: {message}", flush=True)
            if not isinstance(error, SourceError):
                traceback.print_exc()
            for kpi_id in filter(wanted, job.kpis):
                outcomes.setdefault(kpi_id, {})[job.name] = {"status": "failed", "message": message,
                                                             "attempts": attempt}
            return isinstance(error, SourceError) and bool(TRANSIENT_ERROR.search(message))
        produced = {k: v for k, v in produced.items() if wanted(k) and v}
        problems = consistency_problems({k: v for k, v in produced.items() if k not in reset}, stored)
        if problems:
            message = ("Consistency check failed, nothing written (layout or unit change? If the change is "
                       "genuine, run with --reset): " + "; ".join(problems[:3]))
            print(f"    FAILED in {time.time() - t0:.1f}s: {message}", flush=True)
            for kpi_id in filter(wanted, job.kpis):
                outcomes.setdefault(kpi_id, {})[job.name] = {"status": "failed", "message": message}
            return False
        produced_by[job.name] = produced
        warnings = [str(e) for key in ("errors", "report_errors") for e in (meta.get(key) or [])]
        for kpi_id in filter(wanted, job.kpis):
            items = produced.get(kpi_id)
            if not items:
                outcomes.setdefault(kpi_id, {})[job.name] = {
                    "status": "pending", "message": "Source read, but this KPI's figure was not found (see debug/)."}
                continue
            latest = max(items, key=lambda o: (o.period_start, o.period))
            outcomes.setdefault(kpi_id, {})[job.name] = {
                "status": "ok", "observations": len(items), "series": sorted({o.series for o in items}),
                "latest_period": latest.period_start, "meta": meta, "attempts": attempt,
                "warnings": [f"{job.name}: {w}" for w in warnings]}
        print(f"    ok in {time.time() - t0:.1f}s: " + ", ".join(f"{k}={len(v)}" for k, v in produced.items()),
              flush=True)
        return False

    try:
        retry = [job for job in selected if execute(job, 1)]
        if retry:
            print(f"Network problems with {len(retry)} job(s); second attempt in {RETRY_PAUSE_SECONDS} s ...",
                  flush=True)
            time.sleep(RETRY_PAUSE_SECONDS)
            _HOST_FAILURES.clear()
            _PAGES.clear()
            for job in retry:
                execute(job, 2)
    finally:
        close_site_browsers()

    fresh: dict[str, list[Obs]] = {}
    for job in selected:
        for kpi_id, items in produced_by.get(job.name, {}).items():
            fresh.setdefault(kpi_id, []).extend(items)

    results: dict[str, dict] = {}
    for kpi_id, by_job in outcomes.items():
        ok = {name: o for name, o in by_job.items() if o["status"] == "ok"}
        problems = [f"{name}: {o['message']}" for name, o in by_job.items() if o["status"] != "ok"]
        if ok:
            entry = {"status": "ok", "jobs": list(ok), "observations": sum(o["observations"] for o in ok.values()),
                     "series": sorted({s for o in ok.values() for s in o["series"]}),
                     "latest_period": max(o["latest_period"] for o in ok.values()), "meta": {}}
            for o in ok.values():
                entry["meta"].update(o["meta"])
            if any(o.get("attempts", 1) > 1 for o in ok.values()):
                entry["attempts"] = 2
            problems += [w for o in ok.values() for w in o.get("warnings", [])]
            if problems:
                entry["warnings"] = problems
        else:
            last_name, last = list(by_job.items())[-1]
            status = "pending" if any(o["status"] == "pending" for o in by_job.values()) else "failed"
            entry = {"status": status, "jobs": list(by_job), "message": last["message"]}
            if last.get("attempts", 1) > 1:
                entry["attempts"] = last["attempts"]
        results[kpi_id] = entry

    # History is never dropped by a normal run: fresh observations replace stored ones with the same key and
    # stored periods a source no longer shows are kept. --reset drops a KPI's stored series, but only when fresh
    # data arrived, and only the fresh series unless every job of the KPI succeeded.
    dropped: set[tuple[str, str]] = set()
    for kpi_id in reset & set(fresh):
        if all(o["status"] == "ok" for o in outcomes.get(kpi_id, {}).values()):
            dropped |= {(o.kpi_id, o.series) for o in history if o.kpi_id == kpi_id}
        else:
            dropped |= {(o.kpi_id, o.series) for o in fresh[kpi_id]}
    by_key = {o.key(): o for o in history if (o.kpi_id, o.series) not in dropped}
    for kpi_id, items in fresh.items():
        for o in items:
            by_key[o.key()] = o
    observations = sorted(by_key.values(), key=lambda o: (o.kpi_id, o.series, o.period_start, o.period))

    today = datetime.now(RIYADH).date()
    newest: dict[str, Obs] = {}
    for o in observations:
        if o.kpi_id not in newest or o.period_end > newest[o.kpi_id].period_end:
            newest[o.kpi_id] = o
    for kpi_id, entry in results.items():
        last = newest.get(kpi_id)
        limit = MAX_AGE_DAYS.get(last.frequency) if last else None
        if entry["status"] == "ok" and limit:
            age = (today - date.fromisoformat(last.period_end)).days
            if age > limit:
                entry["status"] = "stale"
                entry["message"] = (f"Newest period {last.period} ended {age} days ago (limit {limit} days for "
                                    f"{last.frequency.lower()} data): the source has not published newer data.")

    report_rows = []
    for kpi in CATALOG:
        if only and kpi.id not in only:
            continue
        entry = results.get(kpi.id) or {"status": kpi.status if kpi.status != "automated" else "not_run"}
        kept = sum(1 for o in observations if o.kpi_id == kpi.id)
        report_rows.append({"kpi_id": kpi.id, "kpi_name": kpi.name, "catalog_status": kpi.status,
                            "data_format": kpi.data_format, **entry, "stored_observations": kept})
    report = {
        "run_started_at": datetime.fromtimestamp(started, RIYADH).isoformat(timespec="seconds"),
        "duration_seconds": round(time.time() - started, 1),
        "summary": {s: sum(1 for r in report_rows if r["status"] == s)
                    for s in sorted({r["status"] for r in report_rows})},
        "results": report_rows,
    }
    write_outputs(observations, report)
    return report


def markdown_summary(report: dict) -> str:
    icons = {"ok": "✅", "stale": "⚠️", "failed": "❌", "pending": "🟡", "manual": "📝", "no_source": "⛔",
             "on_hold": "⏸", "excluded": "🚫", "not_run": "▫"}
    lines = ["## PULSE KPI extraction", "",
             f"Run at {report['run_started_at']} - {report['duration_seconds']} s - " +
             ", ".join(f"{k}: {v}" for k, v in report["summary"].items()), "",
             "| KPI | Name | Status | Latest | Obs | Message |", "|---|---|---|---|---|---|"]
    for r in report["results"]:
        message = (r.get("message") or "; ".join(r.get("warnings", [])) or "").replace("|", "/")[:160]
        lines.append(f"| {r['kpi_id']} | {r['kpi_name'][:45]} | {icons.get(r['status'], '')} {r['status']} | "
                     f"{r.get('latest_period', '')} | {r.get('stored_observations', 0)} | {message} |")
    return "\n".join(lines) + "\n"


# --------------------------------------------------------------------------------------
# Inspect mode: dump source structures to ./debug (used to build/repair parsers)
# --------------------------------------------------------------------------------------
def _dump_rows(rows: list[list], max_rows: int = 45, max_cols: int = 16) -> str:
    lines = []
    for i, row in enumerate(rows[:max_rows]):
        cells = ["" if c is None else " ".join(str(c).split())[:38] for c in row[:max_cols]]
        if any(cells):
            lines.append(f"{i:>3}| " + " | ".join(cells))
    return "\n".join(lines)


def _dump_workbook(content: bytes, sheets: list[str] | None = None, max_rows: int = 45) -> str:
    wb = load_xlsx(content)
    try:
        parts = [f"sheets ({len(wb.sheetnames)}): {wb.sheetnames}"]
        for name in (sheets or wb.sheetnames)[:40]:
            if name in wb.sheetnames:
                parts.append(f"\n===== sheet {name!r} =====\n" + _dump_rows(sheet_rows(wb, name), max_rows))
        return "\n".join(parts)
    finally:
        wb.close()


def inspect() -> None:
    DEBUG_DIR.mkdir(exist_ok=True)

    def save(name: str, producer: Callable[[], str]) -> None:
        try:
            text = producer()
        except Exception as error:  # noqa: BLE001
            text = f"ERROR {type(error).__name__}: {error}\n{traceback.format_exc()}"
        (DEBUG_DIR / f"{name}.txt").write_text(text, encoding="utf-8")
        print(f"debug/{name}.txt ({len(text)} chars)", flush=True)

    def gdp_quarterly():
        _, docs, _ = gastat_documents(120038, "en")
        _, name, url = newest_doc(docs, include=r"GDP", exclude=r"flash", ext=".xlsx", period=quarter_in_text)
        return f"FILE {name}\n" + _dump_workbook(fetch(url).content, sheets=["1.7", "2.17"], max_rows=12)

    def national_accounts():
        _, docs, _ = gastat_documents(120038, "en")
        year_of = lambda n: (int(m.group(1)),) if (m := re.search(r"(20\d{2})", n)) else None  # noqa: E731
        _, name, url = newest_doc(docs, include=r"Annual[\s_]*National[\s_]*Accounts", exclude=None, ext=".xlsx",
                                  period=year_of)
        return f"FILE {name}\n" + _dump_workbook(fetch(url).content, sheets=["8"], max_rows=20)

    def bci():
        _, docs, html = gastat_documents(1340144, "en")
        name, url = _bci_workbook_url(html, docs)
        return f"FILE {name}\n" + _dump_workbook(fetch(url).content, sheets=["2", "3"], max_rows=16)

    def msme():
        url, content = sama_bulletin()
        wb = load_xlsx(content)
        try:
            rows = sheet_rows(wb, find_sheet(wb, "14"))
        finally:
            wb.close()
        try:
            parsed = parse_sama_msme(rows, url)
            sample = "\n".join(f"{o.series} | {o.period} | {o.value} {o.unit}" for o in parsed[-24:])
        except SourceError as error:
            sample = f"PARSE ERROR: {error}"
        return "sheet 14\n" + _dump_rows(rows, 60, 22) + "\n--- parsed (last 24) ---\n" + sample

    def mc():
        (year, quarter), name, url = mc_latest_bulletin()
        pages = pdf_text_pages(fetch(url, timeout=(20, 240)).content)
        body = []
        for number, page in enumerate(pages, start=1):
            body.append(f"\n===== page {number} =====")
            body.extend(f"{words[:90]}  ||  {' '.join(f'{n:g}' for n in nums)}" for words, nums in ar_lines(page)
                        if words.strip() or nums)
        return f"FILE {name} ({year} Q{quarter}) pages={len(pages)}\n" + "\n".join(body)

    save("k002_gastat_gdp_quarterly", gdp_quarterly)
    save("k039_gastat_national_accounts", national_accounts)
    save("k021_gastat_bci", bci)
    save("k026_sama_bulletin_table14", msme)
    save("k035_mc_bulletin_pdf", mc)



# --------------------------------------------------------------------------------------
# Raw mode: save the source files themselves (parser development and regression tests)
# --------------------------------------------------------------------------------------
def save_raw(target: Path, only: str | None = None) -> int:
    """Download the newest source file of every file-based job into `target` (log in log.txt).
    `only`: a regular expression on the file names to limit the download."""
    target.mkdir(parents=True, exist_ok=True)
    log: list[str] = []

    def gastat_xlsx(category, lang, include, exclude, period):
        _, docs, _ = gastat_documents(category, lang)
        _, name, url = newest_doc(docs, include=include, exclude=exclude, ext=".xlsx", period=period)
        return fetch(url).content

    year_of = lambda n: (int(m.group(1)),) if (m := re.search(r"(20\d{2})", n)) else None  # noqa: E731

    def bci():
        _, docs, html = gastat_documents(1340144, "en")
        return fetch(_bci_workbook_url(html, docs)[1]).content

    this_year = datetime.now(RIYADH).year

    def mof_latest_page():
        pages = mof_year_pages(this_year - 1)
        return pages[max(pages)]

    def mof_pdf():
        page = mof_latest_page()
        html = unescape(fetch(page).text)
        pdfs = [h for h in re.findall(r"""href=["']([^"']+\.pdf)[^"']*["']""", html, flags=re.I)
                if "info" not in h.lower()]
        if not pdfs:
            raise SourceError("no PDF link on the newest MoF budget-performance page")
        return fetch(urljoin(page, pdfs[-1]), timeout=(20, 240)).content

    producers: dict[str, Callable[[], bytes]] = {
        "gastat_tab_120038_en.html": lambda: gastat_documents(120038, "en")[2].encode("utf-8"),
        "gastat_gdp_quarterly.xlsx": lambda: gastat_xlsx(120038, "en", r"GDP", r"flash", quarter_in_text),
        "gastat_national_accounts.xlsx": lambda: gastat_xlsx(120038, "en", r"Annual[\s_]*National[\s_]*Accounts",
                                                             None, year_of),
        "gastat_bci.xlsx": bci,
        "gastat_itr.xlsx": lambda: gastat_xlsx(123481, "ar", r"^ITR", r"non", month_in_name),
        "gastat_sts.xlsx": lambda: gastat_xlsx(123342, "ar", r"^STS", None, month_in_name),
        "gastat_sbs.xlsx": lambda: gastat_xlsx(123038, "en", r"Structural\s+Business\s+Statistics", None, year_of),
        "sama_bulletin.xlsx": lambda: sama_bulletin()[1],
        "mc_bulletin.pdf": lambda: fetch(mc_latest_bulletin()[2], timeout=(20, 240)).content,
        "mof_budget_ar.html": lambda: fetch("https://www.mof.gov.sa/ar/budget").content,
        "mof_budget_en.html": lambda: fetch("https://www.mof.gov.sa/en/budget").content,
        "mof_bpr_latest_ar.html": lambda: fetch(mof_latest_page()).content,
        "mof_quarterly_latest.xlsx": lambda: fetch(mof_latest_workbook(max(mof_year_pages(this_year - 1)),
                                                                        mof_latest_page())[2], timeout=(20, 240)).content,
        "mof_quarterly_latest_ar.pdf": mof_pdf,
    }
    if only:
        producers = {k: v for k, v in producers.items() if re.search(only, k)}

    def grab(name: str) -> bool:
        try:
            content = producers[name]()
        except Exception as error:  # noqa: BLE001
            log.append(f"ERROR {name}: {type(error).__name__}: {error}")
            print(log[-1], flush=True)
            return False
        (target / name).write_bytes(content)
        log.append(f"OK {name} ({len(content):,} bytes)")
        print(log[-1], flush=True)
        return True

    failed = [name for name in producers if not grab(name)]
    if failed:
        print(f"Second attempt for {len(failed)} file(s) in 60 s ...", flush=True)
        time.sleep(60)
        _HOST_FAILURES.clear()
        _PAGES.clear()
        failed = [name for name in failed if not grab(name)]
    (target / "log.txt").write_text("\n".join(log) + "\n", encoding="utf-8")
    return len(failed)

def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--only", help="comma-separated KPI ids (e.g. K-005,K-017)")
    parser.add_argument("--reset", default="", help="KPI ids whose stored history is dropped and re-read")
    parser.add_argument("--inspect", action="store_true", help="dump source structures to ./debug and exit")
    parser.add_argument("--summary", help="write a Markdown summary to this file (e.g. $GITHUB_STEP_SUMMARY)")
    parser.add_argument("--strict", action="store_true", help="exit 1 if an automated KPI failed")
    parser.add_argument("--save-raw", metavar="DIR", help="download the newest source files into DIR and exit")
    parser.add_argument("--raw-only", metavar="REGEX", help="with --save-raw: only files whose name matches")
    args = parser.parse_args(argv)
    if args.inspect or args.save_raw:
        try:
            if args.inspect:
                inspect()
            else:
                save_raw(Path(args.save_raw), args.raw_only)
        finally:
            close_site_browsers()
        return 0
    only = {k.strip().upper() for k in args.only.split(",")} if args.only else None
    reset = {k.strip().upper() for k in args.reset.split(",") if k.strip()}
    report = run(only, reset)
    summary = markdown_summary(report)
    print(summary)
    if args.summary:
        with open(args.summary, "a", encoding="utf-8") as handle:
            handle.write(summary)
    failed = [r["kpi_id"] for r in report["results"]
              if r["status"] in ("failed", "pending") and r["kpi_id"] not in EXPECTED_BLOCKED]
    if failed:
        print("Failed or pending: " + ", ".join(failed))
    return 1 if (args.strict and failed) else 0


if __name__ == "__main__":
    sys.exit(main())
