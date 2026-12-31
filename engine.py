"""Read agency digest emails, apply the tracking rules, write the tracker."""
import copy
import datetime as dt
import io
import re

import compressed_rtf
import extract_msg
import openpyxl
import requests
from bs4 import BeautifulSoup
from pypdf import PdfReader

COLUMNS = ["Date", "Rating Agency", "Rating Category", "Issuer Name/Entity", "Promoter/Promoter Group",
           "Industry/Sector", "Group Name", "Instrument Type", "Amount (Rs in Cr)", "Rating Action",
           "Rating", "Remarks"]
ADD, CHECK, DONE, OUT = "Add", "Check", "Already in tracker", "Excluded"

LONG = ["AAA", "AA+", "AA", "AA-", "A+", "A", "A-", "BBB+", "BBB", "BBB-", "BB+", "BB", "BB-",
        "B+", "B", "B-", "C", "D"]
SHORT = ["A1+", "A1", "A2+", "A2", "A3+", "A3", "A4+", "A4", "D"]

DEBT = re.compile(r"non[- ]?convertible debenture|\bNCDs?\b|debenture|\bbonds?\b|commercial paper|\bCP\b|"
                  r"subordinated|perpetual|tier[- ]?(1|2|I|II)\b|\bMLDs?\b|market[- ]linked|\bCCDs?\b", re.I)


def clean(s):
    return re.sub(r"\s+", " ", (s or "").replace("\xa0", " ").replace("\u200b", "")).strip()


def norm_name(s):
    s = re.sub(r"\(erstwhile.*?\)|\s\d$", "", clean(s).lower())
    s = re.sub(r"\b(private|pvt|limited|ltd|llp|the)\b|[^a-z0-9 ]", " ", s)
    return " ".join(s.split())


# ---------------------------------------------------------------- ratings
def split_ratings(text):
    """Return (long-term rank, short-term rank); None where absent. Higher rank = weaker."""
    t = re.sub(r"\[ICRA\]|CRISIL|Crisil|CARE|IND|PP-?MLD|Provisional", " ", text or "")
    long_r = short_r = None
    for tok in re.findall(r"(?<![A-Za-z])(AAA|AA[+-]?|A[1-4][+]?|A[+-]?|BBB[+-]?|BB[+-]?|B[+-]?|C|D)(?![A-Za-z0-9])", t):
        if re.fullmatch(r"A[1-4]\+?", tok):
            short_r = SHORT.index(tok) if short_r is None else short_r
        elif long_r is None and tok in LONG:
            long_r = LONG.index(tok)
    return long_r, short_r


def downgrade_test(prev, new):
    """(is_downgrade, eligible, reason). Eligible only if the old rating was investment grade."""
    pl, ps = split_ratings(prev)
    nl, ns = split_ratings(new)
    lt = pl is not None and nl is not None and nl > pl
    st = ps is not None and ns is not None and ns > ps
    if not (lt or st):
        return False, False, "No downgrade between previous and new rating"
    if (lt and pl <= LONG.index("BBB-")) or (st and ps <= SHORT.index("A3")):
        return True, True, "Downgrade from investment grade"
    return True, False, "Downgrade starts below BBB-/A3"


# ---------------------------------------------------------------- email reading
TOKEN = re.compile(rb"\\([a-z]+)(-?\d+)? ?|\\'([0-9a-fA-F]{2})|\\(.)|([{}])|[\r\n]+|([^\\{}\r\n]+)", re.S)
SKIP = {b"fonttbl", b"colortbl", b"stylesheet", b"info", b"pict", b"object"}


def _rtf_to_html(rtf):
    """Pull the original HTML out of Outlook's RTF. Fast; the library's own method takes many seconds."""
    out, stack = [], []
    skip = hidden = star = False
    uc, pending = 1, 0
    for word, num, hexa, symbol, brace, text in (m.groups() for m in TOKEN.finditer(rtf)):
        if brace == b"{":
            stack.append((skip, hidden, uc))
            star = False
        elif brace == b"}":
            if stack:
                skip, hidden, uc = stack.pop()
        elif symbol == b"*":
            star = True
        elif word:
            if star:
                star = False
                if word != b"htmltag":
                    skip = True
            elif word in SKIP:
                skip = True
            elif word == b"htmlrtf":
                hidden = num != b"0"
            elif word == b"uc":
                uc = int(num or 1)
            elif not (skip or hidden):
                if word == b"u" and num:
                    out.append(chr(int(num) % 65536))
                    pending = uc
                elif word in (b"par", b"line"):
                    out.append("\n")
                elif word == b"tab":
                    out.append("\t")
        elif not (skip or hidden):
            if hexa:
                if pending:
                    pending -= 1
                else:
                    out.append(bytes([int(hexa, 16)]).decode("cp1252", "replace"))
            elif symbol in (b"{", b"}", b"\\"):
                out.append(symbol.decode())
            elif symbol == b"~":
                out.append("\xa0")
            elif text:
                cut = min(pending, len(text))
                pending -= cut
                out.append(text[cut:].decode("cp1252", "replace"))
    return "".join(out)


def _html(msg):
    stored = msg.getStream("__substg1.0_10130102")
    if stored:
        return stored.decode("utf-8", "replace")
    if msg.compressedRtf:
        html = _rtf_to_html(compressed_rtf.decompress(msg.compressedRtf))
        if "<" in html:
            return html
    h = msg.htmlBody
    return h.decode("utf-8", "replace") if isinstance(h, bytes) else (h or "")


def _leaf_rows(soup):
    for tr in soup.find_all("tr"):
        if tr.find("tr"):
            continue
        cells = [clean(c.get_text(" ")) for c in tr.find_all(["td", "th"], recursive=False)]
        a = tr.find("a", href=True)
        if any(cells):
            yield cells, (a["href"] if a else "")


def _email_date(msg, body):
    for pat, fmt in ((r"([A-Z][a-z]+ \d{1,2}, \d{4})", "%B %d, %Y"),
                     (r"\((\d{1,2} [A-Z][a-z]+ \d{4})\)", "%d %B %Y"),
                     (r"Sent:\s*(\d{1,2} [A-Z][a-z]+ \d{4})", "%d %B %Y")):
        for source in (msg.subject or "", body):
            m = re.search(pat, source)
            if m:
                try:
                    return dt.datetime.strptime(m.group(1), fmt).date()
                except ValueError:
                    pass
    return msg.date.date() if msg.date else dt.date.today()


def _entry(agency, date, name, **kw):
    e = dict(agency=agency, date=date, name=name, instrument="", prev="", new="", amount="",
             section="", heading="", link="")
    e.update(kw)
    return e


def _icra(soup, date):
    sections = ["New Ratings", "Enhancements In Limits", "Reaffirmations", "Upgrade", "Downgrade",
                "Withdrawn", "Finalization Of Provisional Rating", "Update On Material Event",
                "Issuer Not Cooperating"]
    out, section, name, link = [], "", "", ""
    for cells, href in _leaf_rows(soup):
        joined = " ".join(c for c in cells if c)
        hit = next((s for s in sections if joined.lower() == s.lower()), None)
        if hit:
            section, name = hit, ""
            continue
        if not section or cells[0] == "Entity" or "Amount" in joined[:10]:
            continue
        cells = [c for c in cells]
        if len(cells) >= 5:
            name, link = re.sub(r"\s+\d$", "", cells[0]), href
            inst, prev, new, amt = cells[1:5]
        elif len(cells) == 4 and name and re.search(r"ICRA", cells[1] + cells[2]):
            inst, prev, new, amt = cells
        else:
            continue
        out.append(_entry("ICRA", date, name, instrument=inst, prev=prev, new=new, amount=amt,
                          section=section, link=link))
    return out


def _crisil(soup, date):
    return [_entry("CRISIL", date, c[1], heading=c[2], section="CRISIL list", link=href)
            for c, href in _leaf_rows(soup) if len(c) >= 3 and c[0].isdigit()]


def _care(soup, date):
    sections = ["New Ratings", "Ratings Reaffirmation", "Ratings Revision", "Issuer Not Cooperating",
                "Ratings Withdrawn", "Credit Update"]
    out, section = [], ""
    for cells, href in _leaf_rows(soup):
        first = cells[0].rstrip("*").strip()
        hit = next((s for s in sections if first.startswith(s)), None)
        if hit:
            section = hit
            continue
        if section and len(cells) >= 3 and href:
            out.append(_entry("Care Edge", date, re.split(r"\s+Originator:", cells[0])[0],
                              instrument=cells[1], new=cells[2], section=section, link=href))
    return out


def _indra(soup, date):
    out, section = [], ""
    for el in soup.find_all(string=True):
        t = clean(el)
        if t in ("Assignments", "Affirmations", "Withdrawals", "Downgrades", "Upgrades"):
            section = t
            continue
        a = el.find_parent("a", href=True)
        if not (section and a):
            continue
        title = clean(a.get_text(" "))
        if not title.startswith("India Ratings") or any(x["heading"] == title for x in out):
            continue
        body = re.sub(r"^India Ratings (Assigns|Affirms|Rates|Withdraws|Downgrades|Upgrades|Revises Outlook on)\s+", "", title)
        name = re.split(r"\s+(?:and (?:its|Its)|Provisional|\u2018|'IND|\u2019s\s|'s\s)|[\u2019']s?\s+(?=Bank|PTCs|Additional|NCD)", body)[0]
        out.append(_entry("India Ratings", date, clean(name), heading=title, section=section, link=a["href"]))
    return out


def read_email(data, filename=""):
    msg = extract_msg.openMsg(data)
    html, body = _html(msg), msg.body or ""
    soup = BeautifulSoup(html, "lxml")
    key = (str(msg.subject) + " " + filename + " " + body[:600]).lower()
    date = _email_date(msg, body)
    if "icra" in key:
        return "ICRA", _icra(soup, date)
    if "crisil" in key:
        return "CRISIL", _crisil(soup, date)
    if "careedge" in key or "care ratings" in key:
        return "Care Edge", _care(soup, date)
    if "indiaratings" in key or "india ratings" in key:
        return "India Ratings", _indra(soup, date)
    return "Unrecognised", []


# ---------------------------------------------------------------- rules
def classify(e):
    """Return (status, category, reason)."""
    sec, head, inst = e["section"], e["heading"], e["instrument"]
    inc = "issuer not coop" in (head + e["new"] + sec).lower() or "(INC)" in e["new"]

    if e["agency"] == "ICRA":
        if e["prev"] and e["new"]:
            down, ok, why = downgrade_test(e["prev"], e["new"])
            if down:
                return (ADD, "Downgrade", why) if ok else (OUT, "", why)
        if sec in ("New Ratings", "Enhancements In Limits"):
            if DEBT.search(inst):
                return ADD, "Assignment", "New or enhanced debt instrument"
            return OUT, "", f"{inst}: not a debt-market instrument"
        return OUT, "", f"{sec}: no downgrade or new debt assignment"

    if e["agency"] == "CRISIL":
        h = head.lower()
        if "downgrad" in h:
            quoted = re.search(r"[\u2018'](Crisil[^\u2019']+)", head)
            lt, st = split_ratings(quoted.group(1) if quoted else "")
            if lt is not None and lt <= LONG.index("BBB-"):
                return ADD, "Downgrade", "Downgraded and still investment grade"
            return CHECK, "Downgrade", "Previous rating needed to apply the BBB- rule"
        if "upgrad" in h:
            return OUT, "", "Upgrade"
        if "issuer not cooperating" in h:
            return OUT, "", "Issuer not cooperating, no downgrade stated"
        if "migrated" in h:
            return CHECK, "Downgrade", "Rating migrated: compare with previous rating"
        for clause in re.split(r"[,;]", head):
            c = clause.lower()
            if "assigned" in c and DEBT.search(clause):
                return ADD, "Assignment", "New debt instrument"
            if "enhanced" in c and DEBT.search(clause):
                return CHECK, "Assignment", "Additional debt amount: confirm the enhanced figure"
        if "assigned" in h:
            return OUT, "", "Bank debt, PTC or issuer rating"
        return OUT, "", "No downgrade or new debt assignment"

    if e["agency"] == "Care Edge":
        if sec == "New Ratings":
            if DEBT.search(inst):
                return ADD, "Assignment", "New debt instrument"
            return OUT, "", f"{inst}: not a debt-market instrument"
        if sec == "Ratings Revision":
            return CHECK, "Downgrade", "CareEdge 'revision': confirm whether it is a downgrade"
        if inc:
            return OUT, "", "Issuer not cooperating; email shows no downgrade"
        return OUT, "", sec

    if sec == "Withdrawals":
        return OUT, "", "Withdrawal"
    if sec == "Downgrades" or "Downgrades" in head:
        return CHECK, "Downgrade", "Previous rating needed to apply the BBB- rule"
    if DEBT.search(head) and (sec == "Assignments" or "additional" in head.lower()):
        return CHECK, "Assignment", "Debt instrument named: confirm it is new and its amount"
    if re.search(r"bank loan|PTC|Originated by", head, re.I):
        return OUT, "", "Bank loans or PTCs only"
    if sec == "Assignments":
        return CHECK, "Assignment", "Email does not name the instrument"
    return OUT, "", "Affirmation or outlook change only"


# ---------------------------------------------------------------- rationale
RATING = r"(?:\[ICRA\]|Crisil |CRISIL |CARE |IND )\s?(?:PP-MLD )?(?:AAA|AA|A[1-4]|A|BBB|BB|B|C|D)[+-]?(?:\s?\((?:CE|SO)\))?(?:\s?[/;(]\s?(?:Stable|Negative|Positive)\)?)?"


def fetch_text(url):
    """Follow the email link; return (text, problem)."""
    ua = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/131 Safari/537.36"}
    try:
        r = requests.get(url, headers=ua, timeout=8)
        r.raise_for_status()
        if r.content[:4] != b"%PDF":
            soup = BeautifulSoup(r.text, "lxml")
            for a in soup.find_all(["a", "iframe"]):
                target = a.get("href") or a.get("src") or ""
                if ".pdf" in target.lower() and re.search("download|press|rationale|upload|CompanyFiles", target + a.get_text(), re.I):
                    r = requests.get(requests.compat.urljoin(r.url, target), headers=ua, timeout=8)
                    r.raise_for_status()
                    break
        text = document_text(r.content, r.url)
        return (text, "") if len(text) > 800 else ("", "Page returned no readable rationale")
    except Exception as exc:  # network and parser failures are shown to the user
        return "", f"Could not open link ({type(exc).__name__})"


def document_text(data, name=""):
    if data[:4] == b"%PDF":
        return "\n".join((p.extract_text() or "") for p in PdfReader(io.BytesIO(data)).pages)
    soup = BeautifulSoup(data, "lxml")
    for tag in soup(["script", "style", "noscript"]):
        tag.decompose()
    return soup.get_text("\n")


def read_rationale(text, row):
    """Fill what the rationale states. Returns a list of notes on anything left open."""
    flat = clean(text)
    notes = []
    head = flat[:6000]
    if row["Rating Category"] == "Downgrade":
        m = re.search(rf"(?:downgraded|revised).{{0,250}}?to\s+[\u2018']?({RATING})[\u2019']?.{{0,60}}?from\s+[\u2018']?({RATING})", head, re.I)
        n = m or re.search(rf"(?:downgraded|revised) from\s+[\u2018']?({RATING})", head, re.I)
        if m:
            row["Rating"], prev = m.group(1).strip(), m.group(2).strip()
        else:
            prev = n.group(1).strip() if n else ""
        if prev:
            row["Rating Action"] = f"Downgraded from {prev}"
        else:
            notes.append("previous rating not found")
    elif not row["Rating"]:
        m = re.search(RATING, head)
        if m:
            row["Rating"] = m.group(0).strip()

    if not row["Amount (Rs in Cr)"]:
        amounts = []
        for m in re.finditer(r"(?:Rs\.?|INR|\u20b9)\s?([\d,]+(?:\.\d+)?)\s?(crore|million|mn)\b\s*([^.|]{0,70})", head, re.I):
            if DEBT.search(m.group(3)) or (row["Rating Category"] == "Downgrade" and re.search("bank", m.group(3), re.I)):
                value = float(m.group(1).replace(",", ""))
                amounts.append(value if m.group(2).lower() == "crore" else value / 10)
        if len(set(amounts)) == 1:
            row["Amount (Rs in Cr)"] = amounts[0]
        elif amounts:
            notes.append("several amounts found: " + ", ".join(f"{a:g}" for a in sorted(set(amounts))))

    why = [s for s in re.split(r"(?<=[a-z\)]\.)\s+(?=[A-Z])", flat)
           if re.search(r"ratings? (?:continues? to )?(?:reflects?|factors?|derives?|is supported|are supported|takes into)|downgrade (?:reflects|factors|is)|offset by|constrained by", s, re.I)
           and 40 < len(s) < 450]
    if why:
        row["Remarks"] = clean(row["Remarks"] + " " + " ".join(why[:2]))
    else:
        notes.append("rating drivers not found")
    return notes


# ---------------------------------------------------------------- tracker
class Tracker:
    def __init__(self, data):
        self.data = data
        ws = openpyxl.load_workbook(io.BytesIO(data), data_only=True).worksheets[0]
        header = [clean(str(c.value or "")) for c in ws[2]][1:13]
        if header != COLUMNS:
            raise ValueError("Row 2, columns B:M, do not match the 12 tracker headings")
        self.rows = [list(r[1:13]) for r in ws.iter_rows(min_row=3, values_only=True) if any(r[1:13])]
        self.by_name = {}
        for r in self.rows:
            self.by_name.setdefault(norm_name(str(r[3])), []).append(r)

    def profile(self, name):
        key = norm_name(name)
        for r in reversed(self.by_name.get(key) or self.by_name.get(key + " india", [])):
            if any(r[4:7]):
                return r[4:7]
        return ["", "", ""]

    def history(self, name, agency, date):
        """Latest earlier row for this issuer from the same agency."""
        first = agency.split()[0].lower()[:4]
        rows = [r for r in self.by_name.get(norm_name(name), [])
                if isinstance(r[0], dt.datetime) and r[0].date() < date and str(r[1]).lower().startswith(first)]
        return max(rows, key=lambda r: r[0]) if rows else None

    def match(self, name, date, category):
        return [r for r in self.by_name.get(norm_name(name), [])
                if isinstance(r[0], dt.datetime) and r[0].date() == date and r[2] == category]

    def append(self, rows):
        wb = openpyxl.load_workbook(io.BytesIO(self.data))
        ws = wb.worksheets[0]
        last = max(i for i in range(1, ws.max_row + 1) if any(ws.cell(i, c).value for c in range(2, 14)))
        for n, row in enumerate(rows, start=last + 1):
            for c, col in enumerate(COLUMNS, start=2):
                value = row.get(col, "")
                if col == "Date":
                    value = dt.datetime.combine(value, dt.time()) if type(value) is dt.date else value
                if col == "Amount (Rs in Cr)":
                    try:
                        value = float(str(value).replace(",", ""))
                    except ValueError:
                        pass
                cell = ws.cell(n, c, value if value != "" else None)
                cell._style = copy.copy(ws.cell(last, c)._style)
                if isinstance(value, str) and value.startswith(("=", "+", "-", "@")):
                    cell.data_type = "s"
            ws.row_dimensions[n].height = 60
        if rows and ws.auto_filter.ref:
            ws.auto_filter.ref = re.sub(r"\d+$", str(last + len(rows)), ws.auto_filter.ref)
        out = io.BytesIO()
        wb.save(out)
        return out.getvalue()


def screen(entries, tracker=None):
    """One record per email entry, nothing dropped."""
    results = []
    for e in entries:
        status, category, reason = classify(e)
        row = dict.fromkeys(COLUMNS, "")
        promoter, sector, group = tracker.profile(e["name"]) if tracker else ("", "", "")
        inst = e["instrument"]
        if not inst:
            found = DEBT.search(e["heading"])
            inst = found.group(0) if found else ""
        cp = re.search(r"CP at [\u2018'](IND A[1-4]\+?)", e["heading"])
        action = "Assignment" if category == "Assignment" else (f"Downgraded from {e['prev']}" if e["prev"] and category else "")
        amount = "" if e["amount"] in ("-", "") else e["amount"]
        rating = e["new"]
        if not rating:
            q = re.search(r"[\u2018'](\s*(?:Provisional )?(?:Crisil|IND)[^\u2019']+)", e["heading"])
            rating = clean(q.group(1)) if q else ""
        if cp and inst == "CP":
            rating = cp.group(1)
        row.update({"Date": e["date"], "Rating Agency": e["agency"], "Rating Category": category,
                    "Issuer Name/Entity": e["name"], "Promoter/Promoter Group": promoter or "",
                    "Industry/Sector": sector or "", "Group Name": group or "", "Instrument Type": inst,
                    "Amount (Rs in Cr)": amount, "Rating Action": action, "Rating": rating})
        notes = []
        old = tracker.history(e["name"], e["agency"], e["date"]) if tracker else None
        if old and category == "Downgrade" and not row["Rating Action"] and old[10]:
            prev = clean(str(old[10]))
            down, ok, why = downgrade_test(prev, rating)
            if down:
                row["Rating Action"] = f"Downgraded from {prev}"
                status, reason = (ADD if ok else OUT), why
                notes.append(f"previous rating from your {old[0]:%d-%b-%y} row")
                if not row["Instrument Type"]:
                    row["Instrument Type"] = old[7] or ""
                    row["Amount (Rs in Cr)"] = old[8] if old[8] is not None else ""
                    notes.append("instrument and amount from that row too: confirm")
        if row["Rating Action"].startswith("Downgraded from"):
            row["Remarks"] = f"Rating downgraded to {rating} from {row['Rating Action'][16:]}."
        elif category == "Assignment" and status == ADD and rating:
            row["Remarks"] = f"{rating} assigned to {row['Instrument Type']}."
        if notes:
            reason += " | " + "; ".join(notes)
        if tracker and tracker.match(e["name"], e["date"], category or "Downgrade"):
            status, reason = DONE, "Same issuer, date and category already in your tracker"
            if classify(e)[0] == OUT:
                reason = f"In your tracker, but the rule says: {classify(e)[2]}"
        results.append({"status": status, "reason": reason, "row": row, "link": e["link"],
                        "email_section": e["section"], "email_text": e["heading"] or f"{e['instrument']} {e['prev']} -> {e['new']}"})
    return results


def enrich(result, text):
    row = result["row"]
    if not row["Rating Category"]:
        return
    if row["Rating Category"] == "Downgrade" and not row["Remarks"]:
        row["Remarks"] = ""
    notes = read_rationale(text, row)
    if result["status"] == CHECK and row["Rating Category"] == "Downgrade" and row["Rating Action"].startswith("Downgraded from"):
        down, ok, why = downgrade_test(row["Rating Action"][16:], row["Rating"])
        result["status"], result["reason"] = (ADD if ok else OUT), why
    if notes:
        result["reason"] += " | Fill by hand: " + "; ".join(notes)
