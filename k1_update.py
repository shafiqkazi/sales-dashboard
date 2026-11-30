"""K1 dashboard updater.
Takes today's three SalesOne report mails, validates them strictly and updates
data.xlsx (current month section only) and Sales_trend.xlsx.
Without the --apply option it only previews and writes nothing.
Logs are public, so it prints only counts, totals and times.
"""
import imaplib, io, json, math, os, re, sys, zipfile
import xml.etree.ElementTree as ET
from datetime import date, datetime, timedelta
from pathlib import Path
from xml.sax.saxutils import escape

import k1_check as k
from k1_check import HEADS, NS, Problem

# The reports carry no month. Updating is locked to this month until the
# month rollover is added.
LOCKED_MONTH = "NOV-26"
LAST_DAY = date(2026, 11, 30)

SECTIONS = {  # kind: (sheet name, number of text columns)
    "MPE": ("territory-wise-MPE-sales-achiev", 5),
    "ASE": ("territory-wise-ASE-sales-achiev", 4),
}
R_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"


def sheet_paths(z):
    rels = {r.get("Id"): r.get("Target") for r in ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
    paths = {}
    for s in ET.fromstring(z.read("xl/workbook.xml")).iter(NS + "sheet"):
        target = rels[s.get(R_ID)]
        paths[s.get("name")] = target.lstrip("/") if target.startswith("/") else "xl/" + target
    return paths


def shared_strings(z):
    if "xl/sharedStrings.xml" not in z.namelist():
        return []
    result = []
    for si in ET.fromstring(z.read("xl/sharedStrings.xml")).findall(NS + "si"):
        parts = si.findall(NS + "t") + si.findall(f"{NS}r/{NS}t")
        result.append("".join(t.text or "" for t in parts))
    return result


def grid(xml, shared):
    """{row number: {column number: value}} for non-empty cells."""
    rows = {}
    for row in ET.fromstring(xml).iter(NS + "row"):
        values = {}
        for c in row.findall(NS + "c"):
            col = column_number(c.get("r"))
            kind, v, value = c.get("t"), c.findtext(NS + "v"), None
            if kind == "inlineStr":
                value = "".join(t.text or "" for t in c.iter(NS + "t"))
            elif v not in (None, ""):
                value = shared[int(v)] if kind == "s" else v if kind in ("str", "e") else float(v)
            if value not in (None, ""):
                values[col] = value
        if values:
            rows[int(row.get("r"))] = values
    return rows


def column_number(ref):
    n = 0
    for ch in re.match(r"[A-Z]+", ref).group():
        n = n * 26 + ord(ch) - 64
    return n


def norm(value):
    return " ".join(str(value or "").split()).lower()


def section_info(kind, cells, xml):
    """Finds the current-month block and refuses anything unexpected."""
    head = HEADS[kind]
    if [norm(cells.get(1, {}).get(i)) for i in range(1, len(head) + 1)] != [norm(h) for h in head]:
        raise Problem(f"data.xlsx {kind}: headers changed")
    marks = [r for r, c in cells.items() if norm(c.get(1)) == "previous months sales record"]
    if len(marks) != 1:
        raise Problem(f"data.xlsx {kind}: history label not found exactly once")
    mark = marks[0]
    end = mark - 4  # three blank rows always stay before the history label
    if any(r in cells for r in range(end + 1, mark)):
        raise Problem(f"data.xlsx {kind}: the blank rows before history are not blank")
    if any(r in cells and cells[r].get(1) != "K1" for r in range(2, end + 1)):
        raise Problem(f"data.xlsx {kind}: unexpected text in the current section")
    for merged in ET.fromstring(xml).iter(NS + "mergeCell"):
        if int(re.search(r"\d+", merged.get("ref")).group()) <= end:
            raise Problem(f"data.xlsx {kind}: merged cell inside the current section")
    if re.search(r"<f[ >/]", xml):
        raise Problem(f"data.xlsx {kind}: formulas found")
    return mark, end


def current_month(cells, mark):
    """Latest month label in the history area, plus one month."""
    labels = [v for r, c in cells.items() if r > mark and len(c) == 1
              for v in c.values() if isinstance(v, float) and 45000 < v < 60000 and v == int(v)]
    if not labels:
        raise Problem("data.xlsx: month labels not found")
    last = date(1899, 12, 30) + timedelta(days=int(max(labels)))
    following = (last.replace(day=1) + timedelta(days=32)).replace(day=1)
    return following.strftime("%b-%y").upper()


def current_rows(kind, cells, end):
    width = len(HEADS[kind])
    return [[cells[r].get(i) for i in range(1, width + 1)] for r in range(2, end + 1) if r in cells]


def cell_xml(ref, style, value):
    style_part = f' s="{style}"' if style is not None else ""
    if value is None:
        return f'<c r="{ref}"{style_part}/>'
    if isinstance(value, str):
        return f'<c r="{ref}"{style_part} t="inlineStr"><is><t xml:space="preserve">{escape(value)}</t></is></c>'
    number = str(int(value)) if value == int(value) else repr(value)
    return f'<c r="{ref}"{style_part}><v>{number}</v></c>'


def write_section(xml, end, rows, width):
    """Rewrites only the cells of rows 2..end, columns 1..width. All other text stays as it is."""
    cell_pattern = re.compile(r'<c r="([A-Z]+)(\d+)"[^>]*?(?:/>|>.*?</c>)', re.S)
    for r in range(2, end + 1):
        found = list(re.finditer(rf'<row r="{r}"[^>]*?(?:/>|>.*?</row>)', xml, re.S))
        if len(found) != 1:
            raise Problem(f"data.xlsx: row {r} cannot be edited safely")
        old = found[0].group()
        if old.endswith("/>"):
            start, body = old[:-2] + ">", ""
        else:
            start, body = old[:old.index(">") + 1], old[old.index(">") + 1:-len("</row>")]
        cells = {column_number(m.group(1)): m.group() for m in cell_pattern.finditer(body)}
        if cell_pattern.sub("", body).strip():
            raise Problem(f"data.xlsx: row {r} has unknown content")
        values = rows[r - 2] if r - 2 < len(rows) else [None] * width
        for col in range(1, width + 1):
            ref = chr(64 + col) + str(r)
            style = re.search(r'^<c [^>]*?\bs="(\d+)"', cells.get(col, ""))
            cells[col] = cell_xml(ref, style.group(1) if style else None, values[col - 1])
        start = re.sub(r'\s+spans="[^"]*"', "", start)
        new = start + "".join(cells[c] for c in sorted(cells)) + "</row>"
        xml = xml[:found[0].start()] + new + xml[found[0].end():]
    return xml


def build_data(master, reports):
    """Returns (new workbook bytes or None if nothing changed, notes)."""
    notes, changed = [], {}
    with zipfile.ZipFile(io.BytesIO(master)) as z:
        paths, shared = sheet_paths(z), shared_strings(z)
        for name in ("rx share", "value share"):
            if name not in paths:
                raise Problem(f"data.xlsx: sheet '{name}' is missing")
        for kind, (sheet, _) in SECTIONS.items():
            if sheet not in paths:
                raise Problem(f"data.xlsx: {kind} sheet is missing")
            xml = z.read(paths[sheet]).decode("utf-8")
            cells = grid(xml, shared)
            mark, end = section_info(kind, cells, xml)
            if kind == "MPE" and current_month(cells, mark) != LOCKED_MONTH:
                raise Problem(f"data.xlsx current month is not {LOCKED_MONTH}")
            rows = reports[kind][1:]
            if len(rows) > end - 1:
                raise Problem(f"{kind}: more rows than the current section can hold")
            old = current_rows(kind, cells, end)
            if len(rows) != len(old):
                raise Problem(f"{kind}: row count changed from {len(old)} to {len(rows)}. Check by hand")
            # same people/areas expected; a change is reported, not hidden
            ids = (lambda x: (x[2], x[3], x[4])) if kind == "MPE" else (lambda x: (x[1], x[2]))
            moved = len({ids(x) for x in rows} - {ids(x) for x in old})
            if moved:
                notes.append(f"{kind}: {moved} new employee/area rows compared with the old file")
            if rows == old:
                continue
            new_xml = write_section(xml, end, rows, len(HEADS[kind]))
            # verify: current section equals the report, every other cell is unchanged
            new_cells = grid(new_xml, shared)
            if current_rows(kind, new_cells, end) != rows:
                raise Problem(f"{kind}: verification of the new section failed")
            width = len(HEADS[kind])
            outside = lambda g: {(r, c): v for r, row in g.items() for c, v in row.items()
                                 if not (2 <= r <= end and c <= width)}
            if outside(cells) != outside(new_cells):
                raise Problem(f"{kind}: verification found a change outside the current section")
            ET.fromstring(new_xml)
            changed[paths[sheet]] = new_xml.encode("utf-8")
        if not changed:
            return None, notes
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as target:
            for item in z.infolist():
                target.writestr(item, changed.get(item.filename, z.read(item.filename)),
                                compress_type=zipfile.ZIP_DEFLATED)
        return out.getvalue(), notes


def collect(mail, now):
    """Newest report of each kind from today's mails that pass Gmail's DMARC check."""
    found = {}
    for received, message in k.fetch_messages(mail, now):
        # only the first header counts: it is the one Gmail itself added
        auth = " ".join(str(message.get("Authentication-Results", "")).split())
        trusted = auth.startswith("mx.google.com;") and re.search(r"\bdmarc=pass\b", auth)
        for part in message.walk():
            if not (part.get_filename() or "").lower().endswith(".xlsx"):
                continue
            if not trusted:
                print("Skipped a mail that did not pass the sender check")
                break
            data = part.get_payload(decode=True)
            rows = k.read_xlsx(data)
            kind = k.kind_of(rows[0])
            if kind and kind not in found:
                found[kind] = (rows, received, data)
    missing = [x for x in HEADS if x not in found]
    if missing:
        raise Problem("today's report not found: " + ", ".join(missing))
    return found


def run(mail, now, folder, apply):
    if now.date() > LAST_DAY:
        raise Problem(f"updating is locked after {LAST_DAY:%d-%m-%Y}. Month rollover is needed first")
    found = collect(mail, now)
    for kind in HEADS:
        print(f"{kind}: received {found[kind][1]:%d-%m-%Y %I:%M %p}")
    mpe = k.check_team("MPE", found["MPE"][0], 5, 51)
    ase = k.check_team("ASE", found["ASE"][0], 4, 8)
    trend = k.check_trend(found["SalesTrend"][0])
    print(f"MPE: {mpe[0]} rows, total {mpe[1]:.2f}")
    print(f"ASE: {ase[0]} rows, total {ase[1]:.2f}")
    print(f"Sales Trend: {trend[0]} rows, total {trend[1]:.2f}")

    times = [found[x][1] for x in HEADS]
    if (max(times) - min(times)).total_seconds() > k.MAX_GAP_MINUTES * 60:
        raise Problem("the three reports are too far apart in time")
    totals = (mpe[1], ase[1], trend[1])
    if not all(map(math.isfinite, totals)) or max(totals) - min(totals) > 1:
        raise Problem(f"the three totals do not match (difference {max(totals) - min(totals):.2f})")

    state_file = folder / "k1_state.json"
    oldest = min(times)
    if state_file.exists():
        applied = datetime.fromisoformat(json.loads(state_file.read_text())["oldest_report"])
        if oldest <= applied:
            print("RESULT: NO CHANGE - these reports are not newer than the last update")
            return

    new_data, notes = build_data((folder / "data.xlsx").read_bytes(),
                                 {x: found[x][0] for x in SECTIONS})
    trend_file = folder / "Sales_trend.xlsx"
    old_trend = k.read_xlsx(trend_file.read_bytes())
    new_trend = None if old_trend == found["SalesTrend"][0] else found["SalesTrend"][2]
    if old_trend[0] != HEADS["SalesTrend"]:
        raise Problem("Sales_trend.xlsx in the repository has unexpected headers")
    for note in notes:
        print("NOTE:", note)
    print("data.xlsx:", "will change" if new_data else "same data")
    print("Sales_trend.xlsx:", "will change" if new_trend else "same data")
    if not (new_data or new_trend):
        print("RESULT: NO CHANGE - the dashboard already has this data")
        return
    if not apply:
        print("RESULT: PREVIEW PASSED - nothing was written")
        return
    if new_data:
        (folder / "data.xlsx").write_bytes(new_data)
    if new_trend:
        trend_file.write_bytes(new_trend)
    state_file.write_text(json.dumps({"month": LOCKED_MONTH, "oldest_report": oldest.isoformat()}) + "\n")
    print("RESULT: FILES UPDATED - the next step saves them to GitHub")


def main():
    user = os.environ.get("GMAIL_ADDRESS", "").strip()
    password = os.environ.get("GMAIL_APP_PASSWORD", "").replace(" ", "")
    if not user or not password:
        sys.exit("RESULT: FAILED - GitHub secrets are missing")
    try:
        mail = imaplib.IMAP4_SSL("imap.gmail.com", timeout=60)
        try:
            mail.login(user, password)
        except imaplib.IMAP4.error:
            raise Problem("Gmail login failed. Check the address and App Password")
        try:
            run(mail, datetime.now(k.DHAKA), Path("."), "--apply" in sys.argv)
        finally:
            mail.logout()
    except Problem as e:
        sys.exit(f"RESULT: FAILED - {e}")
    except Exception as e:  # never print details into a public log
        sys.exit(f"RESULT: FAILED - unexpected error ({type(e).__name__})")


if __name__ == "__main__":
    main()
