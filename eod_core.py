"""
eod_core.py - merge agent EOD workbooks into the master report.

Design notes
------------
* The master workbook contains charts, drawings and comments. openpyxl DROPS
  charts when it loads and saves a workbook, so this module never saves the
  master through openpyxl. Instead it appends <row> elements directly to the
  worksheet XML inside the .xlsx zip and leaves every other part untouched.
  openpyxl is used READ-ONLY (to detect duplicates).
* All summary tabs (Dec'2026, Daily, Weekly, ...) are COUNTIFS formulas over the
  four data tabs, so appending rows is all that is needed. The workbook is
  flagged fullCalcOnLoad so Excel recalculates when the file is opened.
"""
from __future__ import annotations

import datetime as dt
import html
import os
import re
import tempfile
import zipfile
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from xml.sax.saxutils import escape

from openpyxl import load_workbook

# =============================================================================
# CONFIG  - edit here if the master layout or team changes
# =============================================================================

# EOD name (lower case) -> spelling used in the master's Agent column
AGENTS = {
    "jomari sarmiento": "JOMARI SARMIENTO",   # master stores him in capitals
    "stephanie zamora": "Stephanie Zamora",
    "ailyn mahinay": "Ailyn Mahinay",
    "martin raj": "Martin Raj",
}

# Month label used in the master's "Month" column (matches 2026 data: April'26, June'26 ...)
MONTH_ABBR = {1: "Jan", 2: "Feb", 3: "Mar", 4: "April", 5: "May", 6: "June",
              7: "July", 8: "Aug", 9: "Sep", 10: "Oct", 11: "Nov", 12: "Dec"}
MONTH_FULL = ["", "January", "February", "March", "April", "May", "June", "July",
              "August", "September", "October", "November", "December"]

# master tab -> layout.  "fields" maps a field name to the master COLUMN LETTER.
# NOTE: the header text in the master is stale for C&D Orders / HCROT - the real
# layout (verified against the 2026 rows) has Status merged over J:K / L:M.
TARGETS = {
    "C&D Orders": {
        "fixed_task": None,  # taken from the EOD ("Purchase Order")
        "fields": dict(year="A", month="B", date="C", week="D", agent="E", task="F",
                       email="G", order="H", cust="I", status="J",
                       holds="L", reason="M", comment="N"),
        "merge": ("J", "K"),
        "key": ["date", "agent", "email", "order", "cust", "status", "holds", "reason", "comment"],
        "statuses": {"C&D Orders Entered PO", "C&D Orders Followup", "C&D Orders Revised",
                     "C&D Orders Canceled", "C&D Orders Duplicate", "C&D Orders Transfer",
                     "C&D Orders Inquiry", "C&D Orders Tracking", "C&D Orders Invoice",
                     "C&D Orders Misclassified A/B = C/D Customer",
                     "C&D Orders Misclassified C/D = A/B Customer"},
    },
    "Sourcing Open Order": {
        "fixed_task": "Sourcing Open Order",   # EOD says "Inventory Allocation"; report counts this label
        "fields": dict(year="A", month="B", date="C", week="D", agent="E", task="F",
                       order="G", related="H", comment="J"),
        "merge": None,
        "key": ["date", "agent", "order", "related", "comment"],
        "statuses": None,
    },
    "HCROT": {
        "fixed_task": "HCROT",
        "fields": dict(year="A", month="B", date="C", week="D", agent="E", task="F",
                       email="G", order="H", related="I", cust="J", promised="K",
                       status="L", comment="N"),
        "merge": ("L", "M"),
        "key": ["date", "agent", "email", "order", "related", "cust", "promised", "status", "comment"],
        "statuses": {"HCROT Past due Revised", "HCROT Past due Inquiry",
                     "HCROT Past Due Issue", "HCROT Follow up"},
    },
    "Hisco-Shopify": {   # ASSUMPTION: no Shopify EOD sample was available - confirm headers
        "fixed_task": None,
        "fields": dict(year="A", month="B", date="C", week="D", agent="E", task="F",
                       email="G", shop_order="H", order="I", terms="J", notes="K",
                       comments="L", extra="M", qty="N", item="O", amount="P"),
        "merge": None,
        "key": ["date", "agent", "task", "email", "shop_order", "order", "terms", "notes",
                "comments", "extra", "qty", "item", "amount"],
        "statuses": {"Shopify Entered", "Shopify Refund", "Shopify Canceled", "Shopify Follow-up"},
        "task_is_status": True,
    },
}

# EOD header text (normalised) -> field name.   Section type decides which table is used.
COMMON_HEADERS = {"date": "date", "name": "agent", "agent name": "agent", "agent": "agent",
                  "task": "task", "email address": "email"}
KIND_HEADERS = {
    "C&D Orders": {"sx order #": "order", "customer type": "cust", "status": "status",
                   "holds": "holds", "reason": "reason", "comment": "comment"},
    "Sourcing Open Order": {"oe number": "order", "related number": "related",
                            "lines and comments": "comment", "comment": "comment"},
    "HCROT": {"order #": "order", "podo / wtdo #": "related", "customer type": "cust",
              "promised date": "promised", "status": "status", "comment": "comment"},
    "Hisco-Shopify": {"shopify order #": "shop_order", "sx order #": "order", "terms": "terms",
                      "notes": "notes", "comments": "comments", "additional note": "extra",
                      "quantity": "qty", "item": "item", "order amount": "amount"},
}

# Status spellings agents use -> spelling the report formulas count
STATUS_FIXES = {"cancelled": "Canceled"}          # "C&D Orders Cancelled" -> "C&D Orders Canceled"
STATUS_CASE = {"c&d orders followup": "C&D Orders Followup",
               "hcrot follow up": "HCROT Follow up",
               "hcrot past due issue": "HCROT Past Due Issue"}

# Summary tab whose B4 ("Daily" date selector) is moved to the newest EOD date
UPDATE_SUMMARY_DATE = True

# =============================================================================
# small helpers
# =============================================================================
_ILLEGAL_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def _hdr(v) -> str:
    return re.sub(r"\s+", " ", str(v or "").replace("\xa0", " ")).strip().lower()


def _clean(v):
    """Value to store: strip stray spaces / nbsp, empty -> None, keep numbers."""
    if v is None:
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, str):
        v = _ILLEGAL_XML.sub("", v.replace("\xa0", " ")).strip()
        return v or None
    if isinstance(v, float) and v.is_integer():
        return int(v)
    return v


def _norm(v) -> str:
    """Comparison form used for duplicate detection."""
    v = _clean(v)
    if v is None:
        return ""
    if isinstance(v, dt.date):
        return v.isoformat()
    return re.sub(r"\s+", " ", str(v)).strip().lower()


def col_idx(letter: str) -> int:
    n = 0
    for ch in letter:
        n = n * 26 + ord(ch) - 64
    return n


def col_letter(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def month_label(d: dt.date) -> str:
    return f"{MONTH_ABBR[d.month]}'{d:%y}"


def week_label(d: dt.date) -> str:
    """Master's week rule: Mon-Sun weeks; Week 1 holds the 1st of the month, and when the
    1st is a Sat/Sun, Week 1 starts on the following Monday (verified on all 2026 rows)."""
    first = d.replace(day=1)
    if first.weekday() >= 5:
        first += dt.timedelta(days=7 - first.weekday())
    monday = lambda x: x - dt.timedelta(days=x.weekday())
    return f"Week {max(1, (monday(d) - monday(first)).days // 7 + 1)}"


def excel_serial(d: dt.date) -> int:
    return (d - dt.date(1899, 12, 30)).days


def fix_status(s):
    if not isinstance(s, str):
        return s
    for bad, good in STATUS_FIXES.items():
        s = re.sub(bad, good, s, flags=re.I)
    return STATUS_CASE.get(s.lower(), s)


# =============================================================================
# 1. read the agents' EOD workbooks
# =============================================================================
def _detect_kind(headers: set[str]):
    if "oe number" in headers:
        return "Sourcing Open Order"
    if "shopify order #" in headers:
        return "Hisco-Shopify"
    if "podo / wtdo #" in headers or "promised date" in headers:
        return "HCROT"
    if "sx order #" in headers and "status" in headers:
        return "C&D Orders"
    return None


def parse_eod(path, label: str | None = None):
    """Return ({target: [row dict]}, [warnings]).  A file may hold several sections
    (e.g. Stephanie: C&D + HCROT, Ailyn: Sourcing + C&D). Sections are found by their
    header row (first cell = 'Date'), so a missing/merged title row does not matter."""
    label = label or os.path.basename(str(path))
    wb = load_workbook(path, data_only=True)
    out, warns = defaultdict(list), []
    for ws in wb.worksheets:
        rows = list(ws.iter_rows(values_only=True))
        header_rows = [i for i, r in enumerate(rows) if r and _hdr(r[0]) == "date"]
        for n, h in enumerate(header_rows):
            end = header_rows[n + 1] if n + 1 < len(header_rows) else len(rows)
            heads = {j: _hdr(v) for j, v in enumerate(rows[h]) if _hdr(v)}
            kind = _detect_kind(set(heads.values()))
            if not kind:
                warns.append(f"{label}/{ws.title}: header row {h + 1} not recognised - skipped")
                continue
            amap = {**COMMON_HEADERS, **KIND_HEADERS[kind]}
            colmap = {j: amap[t] for j, t in heads.items() if t in amap}
            for i in range(h + 1, end):
                r = rows[i]
                rec = {f: _clean(r[j]) for j, f in colmap.items() if j < len(r)}
                if sum(1 for v in r if v not in (None, "")) <= 1:
                    continue                      # blank row or a section-title row (e.g. "HCROT")
                if not any(v is not None for k, v in rec.items() if k not in ("agent", "task")):
                    continue
                if not isinstance(rec.get("date"), dt.date):
                    warns.append(f"{label}/{ws.title} row {i + 1}: missing/invalid Date - skipped")
                    continue
                rec["_src"] = f"{label}!{ws.title}:{i + 1}"
                out[kind].append(rec)
    return out, warns


# =============================================================================
# 2. normalise to the master's conventions + validate
# =============================================================================
def finalize(kind: str, rec: dict, warns: list):
    spec = TARGETS[kind]
    d = rec["date"]
    rec["year"], rec["month"], rec["week"] = d.year, month_label(d), week_label(d)
    name = rec.get("agent")
    if name and _hdr(name) in AGENTS:
        rec["agent"] = AGENTS[_hdr(name)]
    else:
        warns.append(f"{rec['_src']}: unknown agent {name!r} (written as typed)")
    if spec["fixed_task"]:
        rec["task"] = spec["fixed_task"]
    if "status" in rec:
        rec["status"] = fix_status(rec["status"])
    if "cust" in rec and isinstance(rec["cust"], str):
        rec["cust"] = rec["cust"].upper()
    if "holds" in rec and isinstance(rec["holds"], str):
        rec["holds"] = rec["holds"].lower()
    st = rec.get("status") if not spec.get("task_is_status") else rec.get("task")
    if spec["statuses"] and st not in spec["statuses"]:
        warns.append(f"{rec['_src']}: status {st!r} is not one the report counts")
    if isinstance(rec.get("email"), str) and rec["email"].count("@") > 1:
        warns.append(f"{rec['_src']}: email looks malformed ({rec['email']!r})")
    if kind != "Sourcing Open Order" and not rec.get("order"):
        warns.append(f"{rec['_src']}: no order number")
    return rec


def row_key(kind: str, rec: dict):
    return tuple(_norm(rec.get(f)) for f in TARGETS[kind]["key"])


# =============================================================================
# 3. compare with the master (read-only)
# =============================================================================
def existing_keys(master_path, kind: str, dates: set):
    """Counter of key -> occurrences already in the master for the given dates."""
    spec = TARGETS[kind]
    idx = {f: col_idx(c) - 1 for f, c in spec["fields"].items()}
    wb = load_workbook(master_path, read_only=True, data_only=True)
    ws = wb[kind]
    keys, per_agent_day = Counter(), Counter()
    for r in ws.iter_rows(min_row=2, values_only=True):
        d = r[2] if len(r) > 2 else None
        if not isinstance(d, dt.datetime) or d.date() not in dates:
            continue
        rec = {f: (r[i] if i < len(r) else None) for f, i in idx.items()}
        if kind == "Sourcing Open Order" and not rec.get("comment") and len(r) > 8:
            rec["comment"] = r[8]               # older rows kept the line text in column I
        rec["status"] = fix_status(_clean(rec.get("status"))) if "status" in rec else None
        keys[row_key(kind, rec)] += 1
        per_agent_day[(_norm(rec.get("agent")), d.date())] += 1
    wb.close()
    return keys, per_agent_day


@dataclass
class Plan:
    new_rows: dict = field(default_factory=dict)       # kind -> [rec]
    stats: dict = field(default_factory=dict)          # kind -> dict(eod, new, duplicate)
    warnings: list = field(default_factory=list)
    dates: set = field(default_factory=set)

    @property
    def total_new(self):
        return sum(len(v) for v in self.new_rows.values())


def build_plan(master_path, eod_paths) -> Plan:
    """eod_paths: list of paths or (path, display_name) tuples."""
    plan, parsed = Plan(), defaultdict(list)
    for p in eod_paths:
        path, name = p if isinstance(p, tuple) else (p, None)
        sections, w = parse_eod(path, name)
        plan.warnings += w
        for kind, rows in sections.items():
            parsed[kind] += [finalize(kind, r, plan.warnings) for r in rows]
    for kind, rows in parsed.items():
        dates = {r["date"] for r in rows}
        plan.dates |= dates
        have, per_day = existing_keys(master_path, kind, dates)
        seen, new, dup = Counter(), [], 0
        for r in rows:
            k = row_key(kind, r)
            seen[k] += 1
            if seen[k] <= have[k]:
                dup += 1                       # already in the master (supports legit repeats)
            else:
                new.append(r)
        plan.new_rows[kind] = new
        plan.stats[kind] = dict(eod=len(rows), new=len(new), duplicate=dup)
        # heads-up: master already has rows for that agent+day but this file adds more
        add = Counter((_norm(r["agent"]), r["date"]) for r in new)
        for (ag, d), n in add.items():
            if per_day.get((ag, d)):
                plan.warnings.append(
                    f"{kind}: master already has {per_day[(ag, d)]} row(s) for {ag} on {d}; "
                    f"{n} different row(s) from the EOD would be ADDED - check this is not a corrected resubmission")
        for r in new:
            if r["date"] < dt.date.today() - dt.timedelta(days=14) or r["date"] > dt.date.today() + dt.timedelta(days=1):
                plan.warnings.append(f"{r['_src']}: date {r['date']} looks unusual")
                break
    return plan


# =============================================================================
# 4. write into the xlsx (raw XML append - charts and everything else untouched)
# =============================================================================
_ROW_RE = re.compile(r"<row\b[^>]*?/>|<row\b[^>]*>.*?</row>", re.S)


def _sheet_parts(z: zipfile.ZipFile) -> dict:
    wb = z.read("xl/workbook.xml").decode("utf8")
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf8")
    rid = {}
    for m in re.finditer(r"<Relationship\b[^>]*>", rels):
        tag = m.group(0)
        i, t = re.search(r'\bId="([^"]+)"', tag), re.search(r'\bTarget="([^"]+)"', tag)
        if i and t:
            rid[i.group(1)] = t.group(1).lstrip("/")
    out = {}
    for m in re.finditer(r"<sheet\b[^>]*>", wb):
        tag = m.group(0)
        n, r = re.search(r'\bname="([^"]*)"', tag), re.search(r'\br:id="([^"]+)"', tag)
        if n and r:
            t = rid[r.group(1)]
            out[html.unescape(n.group(1))] = t if t.startswith("xl/") else "xl/" + t
    return out


def _cell(ref, style, value):
    s = f' s="{style}"' if style else ""
    if value is None:
        return f'<c r="{ref}"{s}/>'
    if isinstance(value, dt.date):
        return f'<c r="{ref}"{s}><v>{excel_serial(value)}</v></c>'
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return f'<c r="{ref}"{s}><v>{value}</v></c>'
    return f'<c r="{ref}"{s} t="inlineStr"><is><t xml:space="preserve">{escape(str(value))}</t></is></c>'


def append_rows_xml(xml: str, kind: str, recs: list):
    spec = TARGETS[kind]
    end = xml.rfind("</sheetData>")
    win = max(0, end - 250_000)
    rows = [(m.start() + win, m.end() + win, m.group(0)) for m in _ROW_RE.finditer(xml[win:end])]
    last = next((r for r in reversed(rows) if re.search(r'<c r="C\d+"[^>]*>\s*<v>', r[2])), None)
    if not last:
        raise RuntimeError(f"{kind}: could not locate last data row")
    last_no = int(re.search(r'\br="(\d+)"', last[2]).group(1))
    tail = [r[2] for r in rows if re.search(r'<c r="C\d+"[^>]*>\s*<v>', r[2])][-60:]

    styles, heights, dy = defaultdict(Counter), Counter(), Counter()
    for r in tail:
        for m in re.finditer(r'<c r="([A-Z]+)\d+"(?: s="(\d+)")?', r):
            styles[m.group(1)][m.group(2)] += 1
        m = re.match(r"<row\b[^>]*>", r).group(0)
        heights[(re.search(r'\bht="([\d.]+)"', m) or [None, None])[1]] += 1
        dy[(re.search(r'x14ac:dyDescent="([\d.]+)"', m) or [None, None])[1]] += 1
    letters = sorted(styles, key=col_idx)
    ht, dyd = heights.most_common(1)[0][0], dy.most_common(1)[0][0]
    use_dy = dyd and "xmlns:x14ac" in xml[:3000]

    out = []
    for n, rec in enumerate(recs, start=last_no + 1):
        cells = []
        for L in letters:
            fld = next((f for f, c in spec["fields"].items() if c == L), None)
            cells.append(_cell(f"{L}{n}", styles[L].most_common(1)[0][0], rec.get(fld) if fld else None))
        attrs = f'r="{n}" spans="1:{col_idx(letters[-1])}"'
        if ht:
            attrs += f' ht="{ht}" customHeight="1"'
        if use_dy:
            attrs += f' x14ac:dyDescent="{dyd}"'
        out.append(f"<row {attrs}>{''.join(cells)}</row>")
    new_last = last_no + len(recs)

    xml = xml[: last[1]] + "".join(out) + xml[end:]          # also drops trailing empty rows
    xml = re.sub(r'(<dimension ref="[A-Z]+\d+:[A-Z]+)\d+(")', lambda m: f"{m.group(1)}{max(new_last, 1)}{m.group(2)}", xml, 1)
    if spec["merge"]:
        a, b = spec["merge"]
        merges = "".join(f'<mergeCell ref="{a}{n}:{b}{n}"/>' for n in range(last_no + 1, new_last + 1))
        m = re.search(r'<mergeCells count="(\d+)">', xml)
        if m:
            xml = xml.replace(m.group(0), f'<mergeCells count="{int(m.group(1)) + len(recs)}">', 1)
            xml = xml.replace("</mergeCells>", merges + "</mergeCells>", 1)
        else:
            xml = xml.replace("</sheetData>", f'</sheetData><mergeCells count="{len(recs)}">{merges}</mergeCells>', 1)
    return xml, last_no + 1, new_last


def _summary_sheet_name(names, d: dt.date):
    cands = [f"{MONTH_ABBR[d.month]}'{d.year}", f"{MONTH_FULL[d.month]}'{d.year}",
             f"{MONTH_FULL[d.month][:3]}'{d.year}", f"{MONTH_ABBR[d.month]}'{d:%y}"]
    return next((c for c in cands if c in names), None)


def apply_plan(master_path, output_path, plan: Plan) -> dict:
    """Write master + new rows to output_path (may equal master_path)."""
    info = {}
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx", dir=os.path.dirname(os.path.abspath(output_path)))
    tmp.close()
    with zipfile.ZipFile(master_path) as zin, zipfile.ZipFile(tmp.name, "w", zipfile.ZIP_DEFLATED) as zout:
        parts = _sheet_parts(zin)
        patched = {}
        for kind, recs in plan.new_rows.items():
            if recs:
                part = parts[kind]
                patched[part], first, last = append_rows_xml(zin.read(part).decode("utf8"), kind, recs)
                info[kind] = f"rows {first}-{last}"
        if UPDATE_SUMMARY_DATE and plan.dates and plan.total_new:
            newest = max(plan.dates)
            nm = _summary_sheet_name(parts, newest)
            if nm:
                part = parts[nm]
                x = zin.read(part).decode("utf8")
                m = re.search(r'(<c r="B4"[^>]*>)<v>(\d+)</v>', x)
                if m and int(m.group(2)) < excel_serial(newest):
                    patched[part] = x.replace(m.group(0), f"{m.group(1)}<v>{excel_serial(newest)}</v>", 1)
                    info["summary_date"] = f"{nm}!B4 -> {newest}"
        wbx = zin.read("xl/workbook.xml").decode("utf8")
        m = re.search(r"<calcPr\b([^>]*?)(/?)>", wbx)
        if m and "fullCalcOnLoad" not in m.group(1):
            patched["xl/workbook.xml"] = wbx.replace(m.group(0), f'<calcPr{m.group(1)} fullCalcOnLoad="1"{m.group(2)}>', 1)
        for item in zin.infolist():
            data = patched[item.filename].encode("utf8") if item.filename in patched else zin.read(item.filename)
            zout.writestr(item, data, compress_type=zipfile.ZIP_DEFLATED)
    with zipfile.ZipFile(tmp.name) as z:
        assert z.testzip() is None
    os.replace(tmp.name, output_path)
    return info


# =============================================================================
# convenience wrappers
# =============================================================================
def format_report(plan: Plan, info: dict | None = None, applied=False) -> str:
    lines = ["EOD -> master " + ("(APPLIED)" if applied else "(preview only - nothing written)")]
    for kind, s in plan.stats.items():
        lines.append(f"  {kind:22s} EOD rows {s['eod']:4d} | new {s['new']:4d} | already in master {s['duplicate']:4d}"
                     + (f" | written to {info[kind]}" if info and kind in info else ""))
    if info and "summary_date" in info:
        lines.append(f"  summary date: {info['summary_date']}")
    for w in plan.warnings:
        lines.append("  WARNING: " + w)
    return "\n".join(lines)
