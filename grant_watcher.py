#!/usr/bin/env python3
"""
Grant Watcher - daily check for new grant opportunities.

What it does each run:
  1. Reads every program link from your tracking spreadsheet (plus any extra
     URLs in config.json).
  2. Searches Grants.gov (official public API) for federal opportunities that
     match your keywords and agencies, and reports ones it hasn't seen before.
  3. Visits every other page, saves its text, and reports what changed since
     the last run - flagging changes that mention deadlines, RFPs, new fiscal
     years, etc.
  4. Writes a digest to reports/digest_YYYY-MM-DD.html (and reports/latest.html).

Uses only the Python standard library - no installs needed.
Run:  python grant_watcher.py            (add --open to open the digest,
                                          --email to email it)
"""
import argparse
import concurrent.futures as cf
import datetime as dt
import difflib
import gzip
import hashlib
import html
import json
import os
import re
import smtplib
import ssl
import sys
import time
import traceback
import urllib.error
import urllib.parse
import urllib.request
import webbrowser
import xml.etree.ElementTree as ET
import zipfile
import zlib
from email.message import EmailMessage
from http.cookiejar import CookieJar
from html.parser import HTMLParser
from pathlib import Path
from urllib.parse import urlparse, urlunparse

HERE = Path(__file__).resolve().parent
STATE = HERE / "state"
PAGES = STATE / "pages"
REPORTS = HERE / "reports"
USER_AGENT = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
              "(KHTML, like Gecko) Chrome/130.0 Safari/537.36 GrantWatcher/1.0")
GRANTS_GOV_API = "https://api.grants.gov/v1/api/search2"


# --------------------------------------------------------------------------
# Config
# --------------------------------------------------------------------------
def load_config():
    path = HERE / "config.json"
    if not path.exists():
        sys.exit(f"config.json not found next to the script ({path})")
    with open(path, encoding="utf-8") as f:
        return json.load(f)


# --------------------------------------------------------------------------
# Spreadsheet reading (plain zip/xml so no openpyxl is needed)
# --------------------------------------------------------------------------
NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
      "pr": "http://schemas.openxmlformats.org/package/2006/relationships"}


def _col_index(ref):
    letters = re.match(r"[A-Z]+", ref).group(0)
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def read_sheet(xlsx_path, sheet_name):
    """Return (rows, hyperlinks) where rows is a list of lists of strings and
    hyperlinks maps (row_idx, col_idx) -> url."""
    with zipfile.ZipFile(xlsx_path) as z:
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rel_map = {r.get("Id"): r.get("Target") for r in rels.findall("pr:Relationship", NS)}
        target = None
        names = []
        for s in wb.find("m:sheets", NS):
            names.append(s.get("name"))
            if s.get("name") == sheet_name:
                target = rel_map[s.get(f"{{{NS['r']}}}id")]
        if target is None:
            raise SystemExit(f"Sheet '{sheet_name}' not found. Sheets: {names}")
        target = target.lstrip("/")
        sheet_path = target if target.startswith("xl/") else "xl/" + target

        shared = []
        if "xl/sharedStrings.xml" in z.namelist():
            sst = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in sst.findall("m:si", NS):
                shared.append("".join(t.text or "" for t in si.iter(f"{{{NS['m']}}}t")))

        sheet = ET.fromstring(z.read(sheet_path))
        rows = []
        for row in sheet.iter(f"{{{NS['m']}}}row"):
            r_idx = int(row.get("r")) - 1
            while len(rows) <= r_idx:
                rows.append([])
            vals = rows[r_idx]
            for c in row.findall("m:c", NS):
                ci = _col_index(c.get("r"))
                t = c.get("t")
                v = c.find("m:v", NS)
                if t == "s" and v is not None:
                    text = shared[int(v.text)]
                elif t == "inlineStr":
                    text = "".join(x.text or "" for x in c.iter(f"{{{NS['m']}}}t"))
                else:
                    text = v.text if v is not None else ""
                while len(vals) <= ci:
                    vals.append("")
                vals[ci] = text or ""

        links = {}
        rels_path = sheet_path.replace("worksheets/", "worksheets/_rels/") + ".rels"
        if rels_path in z.namelist():
            srels = ET.fromstring(z.read(rels_path))
            smap = {r.get("Id"): r.get("Target") for r in srels.findall("pr:Relationship", NS)}
            hl = sheet.find("m:hyperlinks", NS)
            if hl is not None:
                for h in hl.findall("m:hyperlink", NS):
                    rid = h.get(f"{{{NS['r']}}}id")
                    ref = h.get("ref").split(":")[0]
                    m = re.match(r"([A-Z]+)(\d+)", ref)
                    if rid in smap and m:
                        links[(int(m.group(2)) - 1, _col_index(ref))] = smap[rid]
    return rows, links


URL_RE = re.compile(r"https?://[^\s;,<>\"')]+", re.I)


def normalize_url(u):
    u = u.strip().rstrip(".")
    p = urlparse(u)
    path = p.path or "/"
    if path != "/" and path.endswith("/"):
        path = path[:-1]
    return urlunparse((p.scheme.lower(), p.netloc.lower(), path, "", p.query, ""))


def is_homepage(u):
    p = urlparse(u)
    return p.path in ("", "/") and not p.query


def collect_sources(cfg):
    """Build {url: {"programs": set, "clients": set}} plus a list of programs
    that have no link."""
    xlsx = HERE / cfg["spreadsheet"]
    rows, links = read_sheet(xlsx, cfg.get("sheet", "Master All Opportunities"))
    header = [h.strip() for h in rows[0]]

    def col(name):
        try:
            return header.index(name)
        except ValueError:
            raise SystemExit(f"Column '{name}' not found in sheet. Columns: {header}")

    c_link = col(cfg.get("link_column", "Program Details / Link"))
    c_prog = col(cfg.get("program_column", "Agency and Program"))
    c_client = col(cfg.get("client_column", "Client"))

    replacements = {normalize_url(k): v for k, v in cfg.get("url_replacements", {}).items()}
    skip = {normalize_url(u) for u in cfg.get("skip_urls", [])}
    for w in cfg.get("program_watch", []):
        r = w.get("replaces_url") or []
        skip |= {normalize_url(u) for u in ([r] if isinstance(r, str) else r)}

    sources, no_link = {}, []

    def add(url, program, client):
        n = normalize_url(url)
        if n in replacements:
            n = normalize_url(replacements[n])
        if n in skip:
            return
        # Treat www.example.org and example.org as the same page.
        alt = n.replace("://www.", "://", 1) if "://www." in n else n.replace("://", "://www.", 1)
        if n not in sources and alt in sources:
            n = alt
        s = sources.setdefault(n, {"programs": set(), "clients": set()})
        if program:
            s["programs"].add(program)
        if client:
            s["clients"].add(client)

    for i, row in enumerate(rows[1:], start=1):
        if not any(row):
            continue
        get = lambda c: row[c].strip() if c < len(row) else ""
        program, client = get(c_prog), get(c_client)
        text = get(c_link) + " " + links.get((i, c_link), "")
        urls = set(URL_RE.findall(text))
        if not urls:
            if program:
                no_link.append((program, client))
            continue
        for u in urls:
            add(u, program, client)

    for extra in cfg.get("extra_urls", []):
        add(extra["url"], extra.get("label", ""), extra.get("client", ""))

    # If a site has both its homepage and a deeper page listed, drop the
    # homepage - the deeper page is where grant news appears and the homepage
    # just generates noise.
    if cfg.get("drop_homepage_when_deeper_page_exists", True):
        by_host = {}
        for u in sources:
            by_host.setdefault(urlparse(u).netloc.removeprefix("www."), []).append(u)
        for host, urls in by_host.items():
            homes = [u for u in urls if is_homepage(u)]
            deeper = [u for u in urls if not is_homepage(u)]
            if homes and deeper:
                for h in homes:
                    info = sources.pop(h)
                    for d in deeper:
                        sources[d]["programs"] |= info["programs"]
                        sources[d]["clients"] |= info["clients"]
    return sources, no_link


# --------------------------------------------------------------------------
# HTTP
# --------------------------------------------------------------------------
_ctx = ssl.create_default_context()


def http(url, data=None, timeout=30, headers=None):
    h = {"User-Agent": USER_AGENT,
         "Accept": "text/html,application/xhtml+xml,application/json;q=0.9,*/*;q=0.8",
         "Accept-Language": "en-US,en;q=0.9",
         "Accept-Encoding": "gzip, deflate"}
    if headers:
        h.update(headers)
    req = urllib.request.Request(url, data=data, headers=h)
    with urllib.request.urlopen(req, timeout=timeout, context=_ctx) as resp:
        raw = resp.read()
        enc = (resp.headers.get("Content-Encoding") or "").lower()
        if enc == "gzip":
            raw = gzip.decompress(raw)
        elif enc == "deflate":
            raw = zlib.decompress(raw)
        charset = resp.headers.get_content_charset() or "utf-8"
        ctype = resp.headers.get("Content-Type", "")
        return raw.decode(charset, errors="replace"), ctype, resp.geturl()


# --------------------------------------------------------------------------
# Grants.gov
# --------------------------------------------------------------------------
def check_grants_gov(cfg, state):
    g = cfg.get("grants_gov", {})
    if not g.get("enabled", True):
        return None
    allowed = {a.upper() for a in g.get("agency_prefixes", [])}
    statuses = g.get("statuses", "forecasted|posted")
    found, errors = {}, []
    for kw in g.get("keywords", []):
        body = json.dumps({"rows": g.get("rows_per_keyword", 100), "keyword": kw,
                           "oppStatuses": statuses, "agencies": "",
                           "eligibilities": g.get("eligibilities", ""),
                           "fundingCategories": "", "aln": "", "oppNum": ""}).encode()
        try:
            text, _, _ = http(GRANTS_GOV_API, data=body,
                              headers={"Content-Type": "application/json",
                                       "Accept": "application/json"})
            payload = json.loads(text)
        except Exception as e:  # noqa: BLE001
            errors.append(f"Keyword '{kw}': {e}")
            continue
        data = payload.get("data", payload)
        for hit in data.get("oppHits", []) or []:
            code = (hit.get("agencyCode") or "").upper()
            if allowed and code.split("-")[0] not in allowed:
                continue
            oid = str(hit.get("id"))
            item = found.setdefault(oid, {
                "id": oid,
                "number": hit.get("number", ""),
                "title": hit.get("title", ""),
                "agency": hit.get("agency") or hit.get("agencyName") or code,
                "agencyCode": code,
                "openDate": hit.get("openDate", ""),
                "closeDate": hit.get("closeDate", ""),
                "status": hit.get("oppStatus", ""),
                "url": f"https://www.grants.gov/search-results-detail/{oid}",
                "keywords": [],
            })
            item["keywords"].append(kw)
        time.sleep(0.3)

    seen = set(state.get("grants_gov_seen", []))
    first_run = not seen
    new = [v for k, v in found.items() if k not in seen]
    if first_run:
        # First run: everything is "new". Only show what opened recently so the
        # first digest is useful rather than overwhelming.
        days = g.get("first_run_recent_days", 21)
        cutoff = dt.date.today() - dt.timedelta(days=days)
        new = [v for v in new if (_parse_date(v["openDate"]) or dt.date.min) >= cutoff
               or v["status"].lower() == "forecasted"]
    state["grants_gov_seen"] = sorted(seen | set(found))
    new.sort(key=lambda v: _parse_date(v["openDate"]) or dt.date.min, reverse=True)
    return {"new": new, "total_matches": len(found), "errors": errors,
            "first_run": first_run}


def check_program_watch(cfg, state):
    """Track specific programs by Assistance Listing (ALN/CFDA) number through the
    Grants.gov API. Used for agency pages that block automated visits (HTTP 403):
    every federal notice for a program carries its ALN, so this catches each new
    forecast or posting no matter what the agency page does.

    Grants.gov's search accepts an "aln" field but ignores it, so this downloads every
    currently forecasted or posted notice (about 1,400, one quick request) and filters
    on each notice's own cfdaList."""
    watch = cfg.get("program_watch", [])
    if not watch:
        return None
    live, offset, total = [], 0, None
    try:
        while total is None or offset < total:
            body = json.dumps({"rows": 5000, "startRecordNum": offset,
                               "oppStatuses": "forecasted|posted"}).encode()
            text, _, _ = http(GRANTS_GOV_API, data=body, timeout=60,
                              headers={"Content-Type": "application/json",
                                       "Accept": "application/json"})
            data = json.loads(text).get("data", {}) or {}
            hits = data.get("oppHits", []) or []
            total = data.get("hitCount", 0) or 0
            live += hits
            offset += len(hits)
            if not hits:
                break
    except Exception as e:  # noqa: BLE001
        return [{"aln": w.get("aln", ""), "label": w.get("label", ""), "client": w.get("client", ""),
                 "notices": [], "alerts": [], "error": str(e)[:200]} for w in watch]

    prev_all = state.setdefault("program_watch_v2", {})
    first_run = not prev_all
    results = []
    for i, w in enumerate(watch):
        aln = str(w.get("aln", "")).strip()
        key = f"{aln}|{w.get('match', '')}"
        match = re.compile(w["match"], re.I) if w.get("match") else None
        item = {"aln": aln, "label": w.get("label", aln), "client": w.get("client", ""),
                "notices": [], "alerts": [], "error": None}
        prev = prev_all.get(key, {})
        cur = {}
        for h in live:
            if aln not in [str(a).strip() for a in (h.get("cfdaList") or [])]:
                continue
            if match and not match.search(f"{h.get('title', '')} {h.get('number', '')}"):
                continue
            oid = str(h.get("id"))
            n = {"id": oid, "number": h.get("number", ""), "title": h.get("title", ""),
                 "status": (h.get("oppStatus") or "").lower(),
                 "openDate": h.get("openDate", ""), "closeDate": h.get("closeDate", ""),
                 "url": f"https://www.grants.gov/search-results-detail/{oid}"}
            cur[oid] = {"number": n["number"], "status": n["status"], "closeDate": n["closeDate"]}
            item["notices"].append(n)
            old = prev.get(oid)
            if old is None:
                if first_run or key not in prev_all:
                    item["alerts"].append(f"{n['number']} is currently {n['status']}")
                else:
                    item["alerts"].append(f"New notice {n['number']} ({n['status']})")
            elif old.get("status") != n["status"]:
                item["alerts"].append(f"{n['number']} changed from {old.get('status')} to {n['status']}")
            elif old.get("closeDate") != n["closeDate"] and n["closeDate"]:
                item["alerts"].append(f"{n['number']} close date changed to {n['closeDate']}")
        for oid, old in prev.items():
            if oid not in cur:
                item["alerts"].append(f"{old.get('number', oid)} is no longer open (closed or archived)")
        item["notices"].sort(key=lambda v: _parse_date(v["openDate"]) or dt.date.min, reverse=True)
        prev_all[key] = cur
        results.append(item)
    state.pop("program_watch", None)  # state from the earlier (non-working) ALN search
    return results


# --------------------------------------------------------------------------
# State grant listings (statewide portals with many agencies' grants)
# --------------------------------------------------------------------------
ESBD_API = ("https://www.txsmartbuy.gov/app/extensions/CPA/CPAMain/1.0.0/services/"
            "ESBD.Service.ss?c=852252&n=2")


def _esbd_items(src, cfg):
    """Texas Electronic State Business Daily - grant opportunities. The page is a
    JavaScript app; its data comes from this JSON service (24 records per page)."""
    items, page, total = [], 1, None
    while total is None or len(items) < total:
        body = json.dumps({"urlRoot": "esbd-grants", "page": page}).encode()
        text, _, _ = http(ESBD_API, data=body, timeout=cfg.get("timeout_seconds", 30),
                          headers={"Content-Type": "application/json", "Accept": "application/json"})
        data = json.loads(text)
        lines = data.get("lines") or []
        total = int(data.get("totalRecordsFound") or 0)
        for g in lines:
            num = g.get("grantNumber") or g.get("internalid")
            items.append({"id": str(g.get("internalid") or num), "number": num,
                          "title": g.get("grantTitle", ""), "agency": g.get("agencyName", ""),
                          "status": g.get("statusText", ""), "posted": g.get("postDate", ""),
                          "due": g.get("applicationDeadline", ""),
                          "url": f"https://www.txsmartbuy.gov/esbd-grants/{urllib.parse.quote(str(num))}"})
        if not lines or page > 40:
            break
        page += 1
        time.sleep(0.3)
    return items


NYSFS_PUBLIC = "https://esupplier.sfs.ny.gov/psp/fscm/SUPPLIER/ERP/c/NY_SUPPUB_FL.AUC_RESP_INQ_AUC.GBL"
NYSFS_GRID = "https://esupplier.sfs.ny.gov/psc/fscm/SUPPLIER/ERP/c/NY_SUPPUB_FL.AUC_RESP_INQ_AUC.GBL"
NYSFS_FIELDS = {"id": "AUC_ID_COL$span$", "agency": "NY_AUC_INQ1_WRK_BUSINESS_UNIT$",
                "title": "AUC_NAME_LNK$", "status": "NY_AUC_INQ1_WRK_NY_GG_PORT_STATUS$",
                "eligibility": "NY_AUC_INQ1_WRK_FIELDLIST$", "posted": "RESP_INQA1_WK_AUC_DTTM_PREVIEW$",
                "due": "RESP_INQA1_WK_AUC_DTTM_FINISH$"}


def _nysfs_items(src, cfg):
    """New York SFS Vendor Portal - Search for Grant Opportunities. A public
    PeopleSoft page; it only needs the session cookies a browser gets on its
    first visit (no sign-in)."""
    jar = CookieJar()
    opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(jar))
    hdrs = {"User-Agent": USER_AGENT, "Accept": "text/html,application/xhtml+xml",
            "Accept-Language": "en-US,en;q=0.9"}
    page = ""
    for url in (NYSFS_PUBLIC, NYSFS_GRID, NYSFS_GRID):
        with opener.open(urllib.request.Request(url, headers=hdrs),
                         timeout=cfg.get("timeout_seconds", 30)) as r:
            page = r.read().decode("utf-8", "replace")
        if "AUC_ID_COL$span$0" in page:
            break
    if "AUC_ID_COL$span$0" not in page:
        raise RuntimeError("New York SFS returned no grant table (session or layout changed)")

    def field(prefix, n):
        m = re.search(r"id=['\"]" + re.escape(prefix + str(n)) + r"['\"][^>]*>(.*?)</(?:span|a)>", page, re.S)
        return re.sub(r"\s+", " ", html.unescape(re.sub(r"<[^>]+>", " ", m.group(1)))).strip() if m else ""

    items, n = [], 0
    while f"AUC_ID_COL$span${n}" in page:
        it = {k: field(v, n) for k, v in NYSFS_FIELDS.items()}
        for k in ("posted", "due"):
            m = re.search(r"\d{1,2}/\d{1,2}/\d{2,4}", it[k])
            it[k] = m.group(0) if m else ""
        it["number"] = it["id"]
        it["url"] = src.get("url") or NYSFS_PUBLIC
        items.append(it)
        n += 1
    return items


LISTING_TYPES = {"esbd": _esbd_items, "nysfs": _nysfs_items}
LISTING_LIVE = re.compile(r"posted|available|anticipated|open|advertised", re.I)
LISTING_DONE = re.compile(r"expired|closed|cancel|award|archiv", re.I)  # not news when a posting ends


def check_state_listings(cfg, state):
    """New and changed postings on statewide grant portals (config: state_listings)."""
    srcs = cfg.get("state_listings", [])
    if not srcs:
        return None
    seen_all = state.setdefault("state_listings", {})
    recent = cfg.get("grants_gov", {}).get("first_run_recent_days", 21)
    cutoff = dt.date.today() - dt.timedelta(days=recent)
    results = []
    for src in srcs:
        key = src.get("type", "") + "|" + src.get("url", "")
        res = {"label": src.get("label", key), "client": src.get("client", ""), "url": src.get("url", ""),
               "new": [], "changed": [], "total": 0, "error": None, "first_run": key not in seen_all}
        fn = LISTING_TYPES.get(src.get("type"))
        try:
            if not fn:
                raise ValueError(f"unknown listing type {src.get('type')!r}")
            items = fn(src, cfg)
        except Exception as e:  # noqa: BLE001
            res["error"] = str(e)[:200]
            results.append(res)
            continue
        prev = seen_all.get(key, {})
        cur = {}
        for it in items:
            cur[it["id"]] = {"status": it["status"], "due": it["due"], "title": it["title"]}
            old = prev.get(it["id"])
            if res["first_run"]:
                d = _parse_date(it["posted"]) or _parse_date_short(it["posted"])
                if LISTING_LIVE.search(it["status"]) and d and d >= cutoff:
                    res["new"].append(it)
            elif old is None:
                res["new"].append(it)
            elif old.get("status") != it["status"] and not LISTING_DONE.search(it["status"]):
                res["changed"].append(dict(it, change=f"{old.get('status')} → {it['status']}"))
            elif old.get("due") != it["due"] and it["due"]:
                res["changed"].append(dict(it, change=f"deadline {old.get('due') or '?'} → {it['due']}"))
        # Keep IDs that dropped out of the listing, so a re-post isn't reported as new.
        for oid, old in prev.items():
            cur.setdefault(oid, old)
        seen_all[key] = cur
        res["total"] = len(items)
        sort_key = lambda v: _parse_date(v["posted"]) or _parse_date_short(v["posted"]) or dt.date.min  # noqa: E731
        res["new"].sort(key=sort_key, reverse=True)
        results.append(res)
    return results


def _parse_date_short(s):
    """m/d/yy, as New York SFS writes dates."""
    try:
        return dt.datetime.strptime((s or "").strip(), "%m/%d/%y").date()
    except ValueError:
        return None


def _parse_date(s):
    for fmt in ("%m/%d/%Y", "%Y-%m-%d", "%b %d, %Y"):
        try:
            return dt.datetime.strptime((s or "").strip(), fmt).date()
        except ValueError:
            pass
    return None


# --------------------------------------------------------------------------
# Page monitoring
# --------------------------------------------------------------------------
SKIP_TAGS = {"script", "style", "noscript", "svg", "nav", "header", "footer",
             "form", "iframe", "template", "button", "select"}
BLOCK_TAGS = {"p", "div", "li", "tr", "td", "th", "h1", "h2", "h3", "h4", "h5",
              "h6", "br", "section", "article", "dd", "dt", "table", "ul", "ol",
              "main", "aside", "blockquote", "dl", "figcaption"}


VOID_TAGS = {"br", "img", "meta", "link", "input", "hr", "source", "wbr",
             "area", "base", "col", "embed", "param", "track"}
SKIP_CLASS_RE = re.compile(r"(^|[\s_-])(cookie|breadcrumbs?|skip-link|site-footer|"
                           r"site-header|megamenu|nav-menu|main-menu|menu|alert-banner)($|[\s_-])", re.I)


class TextExtractor(HTMLParser):
    """Pulls readable text out of a page, skipping navigation, headers,
    footers, scripts and menus. Prefers the <main> region when present."""

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.stack = []          # list of (tag, is_skip, is_main)
        self.skip = 0
        self.main = 0
        self.all_parts, self.main_parts = [], []

    def handle_starttag(self, tag, attrs):
        if tag in VOID_TAGS:
            if tag == "br":
                self._newline()
            return
        a = dict(attrs)
        role = (a.get("role") or "").lower()
        cls = f"{a.get('class') or ''} {a.get('id') or ''}"
        is_skip = (tag in SKIP_TAGS or role in ("navigation", "banner", "contentinfo", "search")
                   or bool(SKIP_CLASS_RE.search(cls)))
        is_main = tag == "main" or role == "main"
        self.stack.append((tag, is_skip, is_main))
        self.skip += is_skip
        self.main += is_main
        if tag in BLOCK_TAGS:
            self._newline()

    def handle_startendtag(self, tag, attrs):
        if tag == "br":
            self._newline()

    def handle_endtag(self, tag):
        # Pop back to the matching open tag (tolerates unclosed tags).
        if not any(t == tag for t, _, _ in self.stack):
            return
        while self.stack:
            t, s, m = self.stack.pop()
            self.skip -= s
            self.main -= m
            if t == tag:
                break
        if tag in BLOCK_TAGS:
            self._newline()

    def handle_data(self, data):
        if self.skip:
            return
        self.all_parts.append(data)
        if self.main:
            self.main_parts.append(data)

    def _newline(self):
        self.all_parts.append("\n")
        if self.main:
            self.main_parts.append("\n")


def page_lines(html_text, ignore_patterns):
    p = TextExtractor()
    try:
        p.feed(html_text)
    except Exception:  # noqa: BLE001 - malformed HTML; use what we got
        pass
    main = "".join(p.main_parts)
    text = main if len(main.strip()) > 300 else "".join(p.all_parts)
    out, seen = [], set()
    for line in text.splitlines():
        line = re.sub(r"\s+", " ", line).strip()
        if len(line) < 4 or line in seen:
            continue
        if any(re.search(pat, line, re.I) for pat in ignore_patterns):
            continue
        seen.add(line)
        out.append(line)
    return out


def _flatten(obj, prefix=""):
    """Turn nested JSON into 'path: value' lines (used for Grants.gov records)."""
    out = []
    if isinstance(obj, dict):
        for k, v in obj.items():
            out += _flatten(v, f"{prefix}{k}.")
    elif isinstance(obj, list):
        for i, v in enumerate(obj):
            out += _flatten(v, f"{prefix}{i}.")
    elif obj not in (None, ""):
        val = re.sub(r"<[^>]+>", " ", str(obj))
        val = re.sub(r"\s+", " ", html.unescape(val)).strip()
        out.append(f"{prefix.rstrip('.')}: {val[:400]}")
    return out


GG_INDEX_RE = re.compile(r"\.\d+\.")  # list positions, e.g. applicantTypes.3.desc
GG_DETAIL_RE = re.compile(r"grants\.gov/(?:search-results-detail|view-opportunity\.html\?oppId=)/?(\d+)", re.I)


def fetch_lines(url, cfg):
    """Return (lines, final_url) for a URL."""
    m = GG_DETAIL_RE.search(url)
    if m:
        # Grants.gov detail pages are built with JavaScript, so ask the API instead.
        body = json.dumps({"opportunityId": int(m.group(1))}).encode()
        text, _, _ = http("https://api.grants.gov/v1/api/fetchOpportunity", data=body,
                          headers={"Content-Type": "application/json", "Accept": "application/json"})
        data = json.loads(text).get("data", {})
        noisy = re.compile(r"(\.id|Id|\.modDate|lastUpdated|\.createdDate|userId|attachment)", re.I)
        lines = [GG_INDEX_RE.sub(".", l) for l in _flatten(data) if not noisy.search(l.split(":")[0])]
        return sorted(set(lines)), url
    text, ctype, final_url = http(url, timeout=cfg.get("timeout_seconds", 30))
    if "pdf" in ctype.lower():
        return [f"[PDF] fingerprint {hashlib.sha1(text.encode('utf-8', 'replace')).hexdigest()}"], final_url
    return page_lines(text, cfg.get("ignore_line_patterns", [])), final_url


def check_page(url, cfg):
    key = hashlib.sha1(url.encode()).hexdigest()[:16]
    snap = PAGES / f"{key}.json"
    try:
        lines, final_url = fetch_lines(url, cfg)
    except urllib.error.HTTPError as e:
        return {"url": url, "status": "error", "error": f"HTTP {e.code} {e.reason}"}
    except Exception as e:  # noqa: BLE001
        return {"url": url, "status": "error", "error": str(e)[:200]}
    if len(lines) < cfg.get("min_lines_for_valid_page", 5):
        return {"url": url, "status": "error",
                "error": f"Page returned almost no text ({len(lines)} lines) - it may need "
                         "JavaScript or be blocking automated visits"}
    old = None
    if snap.exists():
        try:
            old = json.loads(snap.read_text(encoding="utf-8"))
        except Exception:  # noqa: BLE001
            old = None
    snap.write_text(json.dumps({"url": url, "final_url": final_url,
                                "checked": dt.datetime.now().isoformat(timespec="seconds"),
                                "lines": lines}, ensure_ascii=False), encoding="utf-8")
    if old is None:
        return {"url": url, "status": "baseline", "line_count": len(lines)}
    old_lines = old.get("lines", [])
    if GG_DETAIL_RE.search(url):  # snapshots saved before list order was ignored
        old_lines = sorted({GG_INDEX_RE.sub(".", l) for l in old_lines})
    old_set, new_set = set(old_lines), set(lines)
    added = [l for l in lines if l not in old_set]
    removed = [l for l in old_lines if l not in new_set]
    if not added and not removed:
        return {"url": url, "status": "unchanged"}
    kw = cfg.get("alert_keywords", [])
    kw_re = re.compile("|".join(re.escape(k) for k in kw), re.I) if kw else None
    hits = [l for l in added if kw_re and kw_re.search(l)]
    opened = [l for l in added if OPENED_RE.search(l) and not CLOSED_RE.search(l)]
    ratio = difflib.SequenceMatcher(None, old_lines, lines).ratio()
    return {"url": url, "status": "changed", "added": added, "removed": removed,
            "keyword_hits": hits, "opened": opened, "similarity": round(ratio, 3)}


# Added lines like "TexTreasures Grant - APPLICATIONS OPEN" or "Now accepting applications".
OPENED_RE = re.compile(r"\b(applications?\s+(?:are\s+)?(?:now\s+)?open|now\s+open|open\s+for\s+applications|"
                       r"now\s+accepting|accepting\s+(?:applications|proposals)|application\s+(?:period|window)\s+"
                       r"(?:is\s+)?(?:now\s+)?open|(?:rfp|rfa|nofo|solicitation)\s+(?:is\s+)?(?:now\s+)?(?:open|released|available))\b", re.I)
CLOSED_RE = re.compile(r"\b(closed|not\s+(?:currently\s+)?accepting|no\s+longer)\b", re.I)


# --------------------------------------------------------------------------
# Report
# --------------------------------------------------------------------------
CSS = """
body{font-family:Segoe UI,Arial,sans-serif;max-width:1000px;margin:24px auto;padding:0 16px;color:#1d1d1f;line-height:1.45}
h1{font-size:24px;margin-bottom:4px} h2{font-size:19px;margin-top:32px;border-bottom:2px solid #e5e5ea;padding-bottom:4px}
.meta{color:#6e6e73;font-size:13px} .card{border:1px solid #e5e5ea;border-radius:8px;padding:12px 14px;margin:10px 0}
.card.hot{border-left:5px solid #d70015} .card.warm{border-left:5px solid #ff9f0a} .card.new{border-left:5px solid #0a84ff}
.tag{display:inline-block;background:#f2f2f7;border-radius:10px;padding:1px 8px;font-size:12px;margin:2px 4px 2px 0}
.hit{background:#fff4d6} ul.diff{margin:6px 0 0 0;padding-left:18px;font-size:13px} ul.diff li{margin:2px 0}
.rem{color:#86868b;text-decoration:line-through} table{border-collapse:collapse;width:100%;font-size:13px}
td,th{border-bottom:1px solid #e5e5ea;padding:6px;text-align:left;vertical-align:top} a{color:#0060df}
.summary span{display:inline-block;margin-right:18px;font-weight:600}
table.sortable th{cursor:pointer;user-select:none;white-space:nowrap} table.sortable th:hover{background:#f2f2f7}
table.sortable th::after{content:" \\2195";color:#c7c7cc;font-size:11px}
table.sortable th.asc::after{content:" \\25B2";color:#0060df} table.sortable th.desc::after{content:" \\25BC";color:#0060df}
"""

# Click a column header to sort. Dates sort newest first on the first click,
# text sorts A-Z; clicking the same header again reverses it. Blank cells
# always go to the bottom.
SORT_JS = """
<script>
document.querySelectorAll('table.sortable').forEach(function (table) {
  var headers = table.querySelectorAll('thead th');
  function sortBy(th, col, dir) {
    headers.forEach(function (h) { h.classList.remove('asc', 'desc'); });
    th.classList.add(dir);
    var body = table.tBodies[0];
    var rows = Array.prototype.slice.call(body.rows);
    function key(row) {
      var cell = row.cells[col];
      var v = cell.dataset.sort !== undefined ? cell.dataset.sort : cell.textContent;
      return v.trim().toLowerCase();
    }
    rows.sort(function (a, b) {
      var x = key(a), y = key(b);
      if (!x && !y) return 0;
      if (!x) return 1;
      if (!y) return -1;
      var c = x.localeCompare(y, undefined, {numeric: true});
      return dir === 'asc' ? c : -c;
    });
    rows.forEach(function (r) { body.appendChild(r); });
  }
  headers.forEach(function (th, col) {
    th.title = 'Click to sort';
    th.addEventListener('click', function () {
      var type = th.dataset.type || 'text';
      var firstDir = type === 'date' ? 'desc' : 'asc';
      var dir = th.classList.contains(firstDir) ? (firstDir === 'asc' ? 'desc' : 'asc') : firstDir;
      sortBy(th, col, dir);
    });
    // A column marked data-default-sort is sorted that way when the page opens.
    if (th.dataset.defaultSort) sortBy(th, col, th.dataset.defaultSort);
  });
});
</script>
"""


def esc(s):
    return html.escape(str(s or ""))


def _iso(s):
    d = _parse_date(s)
    return d.isoformat() if d else ""


def _kw_summary(kws, n=4):
    kws = sorted(set(kws))
    return ", ".join(kws[:n]) + (f" +{len(kws) - n} more" if len(kws) > n else "")


def build_report(gg, pages, sources, no_link, cfg, run_started, pw=None, sl=None):
    today = dt.date.today()
    changed = [p for p in pages if p["status"] == "changed"]
    hot = [p for p in changed if p["keyword_hits"]]
    warm = [p for p in changed if not p["keyword_hits"]]
    errors = [p for p in pages if p["status"] == "error"]
    baseline = [p for p in pages if p["status"] == "baseline"]
    max_lines = cfg.get("max_diff_lines_shown", 12)
    opened = [p for p in changed if p.get("opened")]
    n_state = sum(len(r["new"]) + len(r["changed"]) for r in (sl or []))

    def tags(url):
        s = sources.get(url, {})
        t = "".join(f'<span class="tag">{esc(c)}</span>' for c in sorted(s.get("clients", [])))
        progs = "; ".join(sorted(s.get("programs", [])))
        return t, progs

    out = [f"<!DOCTYPE html><html><head><meta charset='utf-8'><title>Grant digest {today}</title>"
           f"<style>{CSS}</style></head><body>",
           f"<h1>Grant opportunity digest &mdash; {today:%A, %B %d, %Y}</h1>",
           f"<div class='meta'>Run took {int(time.time() - run_started)}s &middot; "
           f"{len(pages)} pages checked &middot; source: {esc(cfg['spreadsheet'])}</div>"]
    out.append("<p class='summary'>"
               f"<span>Applications just opened: {len(opened)}</span>"
               f"<span>New on Grants.gov: {len(gg['new']) if gg else 0}</span>"
               f"<span>New state postings: {n_state}</span>"
               f"<span>Watched programs with news: {sum(1 for w in (pw or []) if w['alerts'])}</span>"
               f"<span>Likely new opportunities: {len(hot)}</span>"
               f"<span>Other page changes: {len(warm)}</span>"
               f"<span>Couldn't check: {len(errors)}</span></p>")

    # Applications that just opened on a watched page - the most actionable news
    if opened:
        out.append("<h2>Applications just opened</h2>"
                   "<p class='meta'>Watched pages that now say applications are open.</p>")
        for p in opened:
            t, progs = tags(p["url"])
            items = "".join(f"<li class='hit'>{esc(l)}</li>" for l in p["opened"][:max_lines])
            out.append(f"<div class='card hot'><b>{esc(progs or p['url'])}</b> {t}<br>"
                       f"<a href='{esc(p['url'])}'>{esc(p['url'])}</a><ul class='diff'>{items}</ul></div>")

    # Grants.gov
    if gg is not None:
        out.append("<h2>New federal opportunities on Grants.gov</h2>")
        if gg["first_run"]:
            out.append("<p class='meta'>First run: showing forecasts and notices opened in the last "
                       f"{cfg.get('grants_gov', {}).get('first_run_recent_days', 21)} days. "
                       f"{gg['total_matches']} current matches are now on file; future runs "
                       "show only notices that weren't there before.</p>")
        if not gg["new"]:
            out.append("<p>Nothing new since the last run.</p>")
        else:
            out.append("<p class='meta'>Click a column heading to sort.</p>"
                       "<table class='sortable'><thead><tr><th>Opportunity</th><th>Agency</th>"
                       "<th>Status</th><th data-type='date' data-default-sort='desc' class='desc'>Posted</th>"
                       "<th data-type='date'>Closes</th><th>Matched</th></tr></thead><tbody>")
            for o in gg["new"]:
                out.append(f"<tr><td data-sort='{esc(o['title'])}'>"
                           f"<a href='{esc(o['url'])}'>{esc(o['title'])}</a><br>"
                           f"<span class='meta'>{esc(o['number'])}</span></td>"
                           f"<td>{esc(o['agency'])}</td><td>{esc(o['status'])}</td>"
                           f"<td data-sort='{_iso(o['openDate'])}'>{esc(o['openDate'])}</td>"
                           f"<td data-sort='{_iso(o['closeDate'])}'>{esc(o['closeDate'] or '—')}</td>"
                           f"<td>{esc(_kw_summary(o['keywords']))}</td></tr>")
            out.append("</tbody></table>")
        for e in gg["errors"]:
            out.append(f"<p class='meta'>Grants.gov error: {esc(e)}</p>")

    # Programs watched by Assistance Listing number
    if pw:
        out.append("<h2>Programs watched through Grants.gov</h2>"
                   "<p class='meta'>These agency pages block automated visits, so the program is "
                   "tracked by its Assistance Listing number on Grants.gov instead.</p>")
        for w in pw:
            client = f" <span class='tag'>{esc(w['client'])}</span>" if w["client"] else ""
            head = f"<b>{esc(w['label'])}</b>{client} <span class='meta'>ALN {esc(w['aln'])}</span>"
            if w["error"]:
                out.append(f"<div class='card warm'>{head}<p>Grants.gov error: {esc(w['error'])}</p></div>")
                continue
            live = [n for n in w["notices"] if n["status"] in ("forecasted", "posted")]
            lines = []
            for a in w["alerts"]:
                lines.append(f"<li class='hit'>{esc(a)}</li>")
            for n in live:
                lines.append(f"<li><a href='{esc(n['url'])}'>{esc(n['number'])}</a> {esc(n['title'])} "
                             f"&mdash; {esc(n['status'])}, posted {esc(n['openDate'] or '?')}, "
                             f"closes {esc(n['closeDate'] or '—')}</li>")
            if not live:
                lines.append("<li class='meta'>No forecasted or open notice right now.</li>")
            cls = "hot" if w["alerts"] else "warm"
            out.append(f"<div class='card {cls}'>{head}<ul class='diff'>{''.join(lines)}</ul></div>")

    # Statewide grant portals
    if sl:
        out.append("<h2>New state grant postings</h2>")
        for r in sl:
            client = f" <span class='tag'>{esc(r['client'])}</span>" if r["client"] else ""
            head = (f"<h3 style='font-size:15px;margin:18px 0 4px'>{esc(r['label'])}{client}</h3>"
                    f"<div class='meta'><a href='{esc(r['url'])}'>{esc(r['url'])}</a>")
            if r["error"]:
                out.append(head + f" &middot; couldn't check: {esc(r['error'])}</div>")
                continue
            note = (f" &middot; first run: showing postings from the last "
                    f"{cfg.get('grants_gov', {}).get('first_run_recent_days', 21)} days; "
                    f"{r['total']} on file" if r["first_run"] else f" &middot; {r['total']} listed")
            out.append(head + note + "</div>")
            rows = [(it, "New") for it in r["new"]] + [(it, it["change"]) for it in r["changed"]]
            if not rows:
                out.append("<p>Nothing new since the last run.</p>")
                continue
            out.append("<table class='sortable'><thead><tr><th>Opportunity</th><th>Agency</th>"
                       "<th>Status</th><th data-type='date' data-default-sort='desc' class='desc'>Posted</th>"
                       "<th data-type='date'>Deadline</th><th>What's new</th></tr></thead><tbody>")
            for it, what in rows:
                pd = _parse_date(it["posted"]) or _parse_date_short(it["posted"])
                dd = _parse_date(it["due"]) or _parse_date_short(it["due"])
                out.append(f"<tr><td data-sort='{esc(it['title'])}'><a href='{esc(it['url'])}'>{esc(it['title'])}</a>"
                           f"<br><span class='meta'>{esc(it['number'])}</span></td><td>{esc(it['agency'])}</td>"
                           f"<td>{esc(it['status'])}</td><td data-sort='{pd or ''}'>{esc(it['posted'])}</td>"
                           f"<td data-sort='{dd or ''}'>{esc(it['due'] or '—')}</td><td>{esc(what)}</td></tr>")
            out.append("</tbody></table>")

    def card(p, cls):
        t, progs = tags(p["url"])
        hits = set(p["keyword_hits"])
        items = []
        for l in p["added"][:max_lines]:
            items.append(f"<li class='{'hit' if l in hits else ''}'>+ {esc(l[:300])}</li>")
        if len(p["added"]) > max_lines:
            items.append(f"<li class='meta'>…and {len(p['added']) - max_lines} more new lines</li>")
        for l in p["removed"][:4]:
            items.append(f"<li class='rem'>− {esc(l[:200])}</li>")
        if len(p["removed"]) > 4:
            items.append(f"<li class='meta'>…and {len(p['removed']) - 4} more removed lines</li>")
        return (f"<div class='card {cls}'><a href='{esc(p['url'])}'><b>{esc(progs or p['url'])}</b></a> {t}"
                f"<div class='meta'>{esc(p['url'])}</div><ul class='diff'>{''.join(items)}</ul></div>")

    out.append("<h2>Pages that changed and mention deadlines, RFPs or new cycles</h2>")
    out.append("".join(card(p, "hot") for p in hot) or "<p>None today.</p>")
    out.append("<h2>Other page changes</h2>")
    out.append("<p class='meta'>Changes with none of the alert keywords. Usually minor edits, "
               "but worth a glance.</p>")
    out.append("".join(card(p, "warm") for p in sorted(warm, key=lambda x: x['similarity']))
               or "<p>None today.</p>")

    if errors:
        out.append("<h2>Pages that couldn't be checked</h2><p class='meta'>Check these by hand. "
                   "If one fails every day, the site may block automated visits or the link "
                   "may have moved - update it in the spreadsheet or config.json.</p>"
                   "<table class='sortable'><thead><tr><th>Program / page</th><th>Problem</th>"
                   "</tr></thead><tbody>")
        for p in errors:
            _, progs = tags(p["url"])
            out.append(f"<tr><td><a href='{esc(p['url'])}'>{esc(progs or p['url'])}</a></td>"
                       f"<td>{esc(p['error'])}</td></tr>")
        out.append("</tbody></table>")
    if baseline:
        out.append(f"<h2>Newly added pages</h2><p class='meta'>{len(baseline)} pages were saved "
                   "for the first time. Changes will be reported from the next run.</p>")

    homes = [u for u in sources if is_homepage(u)]
    if homes or no_link:
        out.append("<h2>Housekeeping</h2>")
    if homes:
        out.append("<p>These links point at a homepage, which changes often for reasons "
                   "unrelated to grants. Swapping them for the site's grants or apply page "
                   "(in the spreadsheet, or under url_replacements in config.json) will cut "
                   "down on noise:</p><ul>")
        for u in sorted(homes):
            _, progs = tags(u)
            out.append(f"<li><a href='{esc(u)}'>{esc(u)}</a> &mdash; {esc(progs)}</li>")
        out.append("</ul>")
    if no_link:
        out.append("<p>These rows have no link, so they aren't being monitored:</p><ul>")
        for prog, client in no_link:
            out.append(f"<li>{esc(prog)} <span class='tag'>{esc(client)}</span></li>")
        out.append("</ul>")
    out.append(SORT_JS + "</body></html>")
    return "\n".join(out)


# --------------------------------------------------------------------------
# Email
# --------------------------------------------------------------------------
PASSWORD_ENV = "GRANT_WATCHER_EMAIL_PASSWORD"


def send_email(cfg, subject, html_body, attachment=None, text_body=None):
    """Send the digest through Gmail (or any SMTP server). The password is read
    from the GRANT_WATCHER_EMAIL_PASSWORD environment variable, which
    set_email_password.bat stores in your Windows user account."""
    e = dict(cfg.get("email", {}))
    # Addresses can also come from environment variables (e.g. GitHub secrets), so
    # they don't have to be written in a public config file.
    e["to"] = os.environ.get("GRANT_WATCHER_EMAIL_TO") or e.get("to")
    e["from"] = os.environ.get("GRANT_WATCHER_EMAIL_FROM") or e.get("from")
    password = os.environ.get(PASSWORD_ENV) or _windows_user_env(PASSWORD_ENV)
    if not password:
        raise RuntimeError("No email password found. Run set_email_password.bat first.")
    to = e.get("to")
    sender = e.get("from") or to
    if isinstance(to, str):
        to = [t.strip() for t in to.split(",") if t.strip()]
    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = sender
    msg["To"] = ", ".join(to)
    msg.set_content(text_body or "Your grant digest is attached. Open it in a browser to sort the tables.")
    msg.add_alternative(html_body, subtype="html")
    if attachment:
        msg.add_attachment(Path(attachment).read_bytes(), maintype="text", subtype="html",
                           filename=Path(attachment).name)
    host, port = e.get("smtp_host", "smtp.gmail.com"), int(e.get("smtp_port", 465))
    if port == 465:
        with smtplib.SMTP_SSL(host, port, context=ssl.create_default_context(), timeout=60) as s:
            s.login(sender, password)
            s.send_message(msg)
    else:
        with smtplib.SMTP(host, port, timeout=60) as s:
            s.starttls(context=ssl.create_default_context())
            s.login(sender, password)
            s.send_message(msg)


def _windows_user_env(name):
    """Read a user environment variable straight from the registry, so a
    password saved with set_email_password.bat works without a restart."""
    if os.name != "nt":
        return None
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, "Environment") as k:
            return winreg.QueryValueEx(k, name)[0]
    except OSError:
        return None


def email_safe(report_html):
    """Email apps strip scripts, so drop the sorting script and its hints."""
    report_html = report_html.replace(SORT_JS, "")
    return report_html.replace("<p class='meta'>Click a column heading to sort.</p>",
                               "<p class='meta'>Open the attached file in a browser to sort this table.</p>")


# --------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--open", action="store_true", help="open the digest in your browser when done")
    ap.add_argument("--skip-grants-gov", action="store_true")
    ap.add_argument("--skip-pages", action="store_true")
    ap.add_argument("--list", action="store_true", help="just list the URLs that would be checked")
    ap.add_argument("--email", action="store_true", help="email the digest (settings in config.json)")
    ap.add_argument("--test-email", action="store_true", help="send a short test email and stop")
    args = ap.parse_args()

    if args.test_email:
        cfg = load_config()
        send_email(cfg, "Grant Watcher test email",
                   "<p>Email is set up. Your daily grant digest will arrive like this.</p>",
                   text_body="Email is set up. Your daily grant digest will arrive like this.")
        print("Test email sent")
        return
    try:
        run(args)
    except Exception:
        # On a scheduled run nobody is watching the window, so email the error.
        err = traceback.format_exc()
        print(err)
        if args.email:
            try:
                send_email(load_config(), "Grant Watcher failed - check needed",
                           f"<p>The grant watcher hit an error and no digest was produced:</p>"
                           f"<pre>{esc(err)}</pre>", text_body=err)
            except Exception:  # noqa: BLE001
                print("Could not send the error email either:\n" + traceback.format_exc())
        sys.exit(1)


def run(args):
    started = time.time()
    cfg = load_config()
    PAGES.mkdir(parents=True, exist_ok=True)
    REPORTS.mkdir(parents=True, exist_ok=True)
    state_file = STATE / "state.json"
    state = json.loads(state_file.read_text(encoding="utf-8")) if state_file.exists() else {}

    sources, no_link = collect_sources(cfg)
    if args.list:
        for u in sorted(sources):
            print(u, "|", "; ".join(sorted(sources[u]["programs"]))[:90])
        print(f"\n{len(sources)} URLs, {len(no_link)} rows without links")
        return

    print(f"Loaded {len(sources)} URLs from {cfg['spreadsheet']}")

    gg = None
    if not args.skip_grants_gov:
        print("Searching Grants.gov ...")
        gg = check_grants_gov(cfg, state)
        if gg:
            print(f"  {len(gg['new'])} new, {gg['total_matches']} current matches")

    pw = None
    if not args.skip_grants_gov:
        pw = check_program_watch(cfg, state)
        if pw:
            print(f"  {sum(1 for w in pw if w['alerts'])} watched program(s) with news")

    sl = None
    if not args.skip_grants_gov:
        print("Checking state grant portals ...")
        sl = check_state_listings(cfg, state)
        for r in sl or []:
            print(f"  {r['label']}: " + (f"error {r['error']}" if r["error"] else
                                         f"{len(r['new'])} new, {len(r['changed'])} changed, {r['total']} listed"))

    pages = []
    if not args.skip_pages:
        print(f"Checking {len(sources)} pages ...")
        with cf.ThreadPoolExecutor(max_workers=cfg.get("parallel_requests", 6)) as ex:
            futs = {ex.submit(check_page, u, cfg): u for u in sources}
            for i, f in enumerate(cf.as_completed(futs), 1):
                r = f.result()
                pages.append(r)
                print(f"  [{i}/{len(sources)}] {r['status']:9s} {r['url']}")

    state["last_run"] = dt.datetime.now().isoformat(timespec="seconds")
    state_file.write_text(json.dumps(state, indent=1), encoding="utf-8")

    report = build_report(gg, pages, sources, no_link, cfg, started, pw, sl)
    out = REPORTS / f"digest_{dt.date.today():%Y-%m-%d}.html"
    out.write_text(report, encoding="utf-8")
    (REPORTS / "latest.html").write_text(report, encoding="utf-8")
    print(f"\nDigest written to {out}")
    if args.email:
        n_new = len(gg["new"]) if gg else 0
        changed = [p for p in pages if p["status"] == "changed"]
        n_hot = sum(1 for p in changed if p["keyword_hits"])
        n_err = sum(1 for p in pages if p["status"] == "error")
        n_pw = sum(1 for w in (pw or []) if w["alerts"])
        n_open = sum(1 for p in changed if p.get("opened"))
        n_sl = sum(len(r["new"]) + len(r["changed"]) for r in (sl or []))
        bits = ([f"{n_open} just opened"] if n_open else []) + [f"{n_new} new on Grants.gov", f"{n_sl} new state posting{'' if n_sl == 1 else 's'}", f"{n_pw} watched program(s) with news", f"{n_hot} likely new opportunit{'y' if n_hot == 1 else 'ies'}",
                f"{len(changed) - n_hot} other change{'' if len(changed) - n_hot == 1 else 's'}"]
        subject = f"Grant digest {dt.date.today():%b %d}: " + ", ".join(bits)
        text = (f"Grant digest for {dt.date.today():%A, %B %d, %Y}\n" + "\n".join(bits) +
                f"\n{n_err} page(s) couldn't be checked.\n\nOpen the attached file in a browser "
                "for the full report with sortable tables.")
        send_email(cfg, subject, email_safe(report), attachment=out, text_body=text)
        print("Digest emailed")
    if args.open:
        webbrowser.open(out.as_uri())


if __name__ == "__main__":
    main()
