"""K1 report checker - TEST VERSION.
Reads today's SalesOne report mails through Gmail IMAP (read-only) and validates them.
It changes nothing. Logs are public, so it prints only counts, totals and times.
"""
import email, imaplib, io, os, re, sys, zipfile
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta, timezone
from email.utils import parseaddr

SENDER = "sales-notification@bpl.net"
DHAKA = timezone(timedelta(hours=6))
MAX_GAP_MINUTES = 60
NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"

HEADS = {
    "MPE": ["Region","Area","Territory Code","Territory Employee","Team","Target Value","Sold Value","Transit Value","Total Value","Ach (%)","Variance (+/-)","Return Perc","Return Value"],
    "ASE": ["Region","Area","Ase Employee","Division","Target Value","Sold Value","Transit Value","Total Value","Ach (%)","Variance (+/-)","Return Value","Return Perc"],
    "SalesTrend": ["Division","Zone","RSE","ASE","MPE","Team","TG","Brand","Pcode","Product Name","Tp","Target Qty","Sold Qty","Transit Qty","Sold + Transit Qty","Target Value","Sold Value","Sold Value Ach%","Transit Value","Sold+transit Value","Sold+transit Value Achv%","Proj Sales","Proj Achv%"],
}


class Problem(Exception):
    """A message that is safe to show in a public log."""


def read_xlsx(data):
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        if sum(i.file_size for i in z.infolist()) > 60_000_000:
            raise Problem("file too large")
        sheets = [n for n in z.namelist() if re.fullmatch(r"xl/worksheets/[^/]+\.xml", n)]
        if len(sheets) != 1:
            raise Problem("expected exactly one sheet")
        shared = []
        if "xl/sharedStrings.xml" in z.namelist():
            for si in ET.fromstring(z.read("xl/sharedStrings.xml")).findall(NS + "si"):
                parts = si.findall(NS + "t") + si.findall(f"{NS}r/{NS}t")
                shared.append("".join(t.text or "" for t in parts))
        rows = {}
        for row in ET.fromstring(z.read(sheets[0])).iter(NS + "row"):
            values = {}
            for c in row.findall(NS + "c"):
                col = 0
                for ch in re.match(r"[A-Z]+", c.get("r")).group():
                    col = col * 26 + ord(ch) - 64
                kind, v, value = c.get("t"), c.findtext(NS + "v"), None
                if kind == "inlineStr":
                    value = "".join(t.text or "" for t in c.iter(NS + "t"))
                elif kind == "e":
                    raise Problem("a cell contains an Excel error")
                elif v not in (None, ""):
                    value = shared[int(v)] if kind == "s" else v if kind == "str" else float(v)
                if value not in (None, ""):
                    values[col - 1] = value
            if values:
                rows[int(row.get("r"))] = values
    if not rows or sorted(rows) != list(range(1, len(rows) + 1)):
        raise Problem("empty file or blank row inside data")
    return [[rows[r].get(i) for i in range(max(rows[r]) + 1)] for r in range(1, len(rows) + 1)]


def kind_of(head):
    return next((k for k, h in HEADS.items() if h == head), None)


def check_team(name, rows, text_columns, max_rows):
    head, data, seen, total = rows[0], rows[1:], set(), 0.0
    if not 1 <= len(data) <= max_rows:
        raise Problem(f"{name}: {len(data)} rows (allowed 1 to {max_rows})")
    for n, row in enumerate(data, start=2):
        if len(row) != len(head):
            raise Problem(f"{name}: row {n} is incomplete")
        for c, value in enumerate(row):
            if not isinstance(value, str if c < text_columns else float):
                raise Problem(f"{name}: row {n}, column '{head[c]}' is blank or wrong")
        if row[0] != "K1":
            raise Problem(f"{name}: row {n} is not K1")
        key = tuple(row[:text_columns])
        if key in seen:
            raise Problem(f"{name}: duplicate row {n}")
        seen.add(key)
        total += row[head.index("Total Value")]
    return len(data), total


def check_trend(rows):
    column, total = HEADS["SalesTrend"].index("Sold+transit Value"), 0.0
    if len(rows) < 2:
        raise Problem("Sales Trend: no data")
    for n, row in enumerate(rows[1:], start=2):
        if len(row) < 3 or row[2] != "K1":
            raise Problem(f"Sales Trend: row {n} is not K1")
        value = row[column] if len(row) > column else None
        if value is not None:
            if not isinstance(value, float):
                raise Problem(f"Sales Trend: row {n} value is not a number")
            total += value
    return len(rows) - 1, total


def fetch_messages(mail, now):
    """Yields (received_time, message) for today's mails from SalesOne, newest first."""
    if mail.select("INBOX", readonly=True)[0] != "OK":
        raise Problem("cannot open the inbox")
    since = (now - timedelta(days=2)).strftime("%d-%b-%Y")
    status, found = mail.search(None, "FROM", f'"{SENDER}"', "SINCE", since)
    if status != "OK":
        raise Problem("mail search failed")
    result = []
    for number in found[0].split():
        status, parts = mail.fetch(number, "(INTERNALDATE BODY.PEEK[])")
        if status != "OK":
            raise Problem("could not read a mail")
        info, raw = parts[0]
        stamp = re.search(rb'INTERNALDATE "([^"]+)"', info).group(1).decode().strip()
        received = datetime.strptime(stamp, "%d-%b-%Y %H:%M:%S %z").astimezone(DHAKA)
        message = email.message_from_bytes(raw)
        if parseaddr(str(message.get("From", "")))[1].lower() == SENDER and received.date() == now.date():
            result.append((received, message))
    return sorted(result, key=lambda item: item[0], reverse=True)


def run(mail, now):
    reports = {}
    messages = fetch_messages(mail, now)
    print(f"Today's SalesOne mails in inbox: {len(messages)}")
    for received, message in messages:
        for part in message.walk():
            if not (part.get_filename() or "").lower().endswith(".xlsx"):
                continue
            rows = read_xlsx(part.get_payload(decode=True))
            kind = kind_of(rows[0])
            if kind and kind not in reports:
                # Gmail's own sender check, shown for information only
                auth = str(message.get("Authentication-Results", ""))
                checks = ", ".join(re.findall(r"\b(?:dkim|spf|dmarc)=\w+", auth)) or "none shown"
                reports[kind] = (rows, received, checks)
    missing = [k for k in HEADS if k not in reports]
    if missing:
        raise Problem("today's report not found: " + ", ".join(missing))
    for kind in HEADS:
        _, received, checks = reports[kind]
        print(f"{kind}: received {received:%d-%m-%Y %I:%M %p} | sender check: {checks}")

    mpe = check_team("MPE", reports["MPE"][0], 5, 51)
    ase = check_team("ASE", reports["ASE"][0], 4, 8)
    trend = check_trend(reports["SalesTrend"][0])
    print(f"MPE: {mpe[0]} rows, total {mpe[1]:.2f}")
    print(f"ASE: {ase[0]} rows, total {ase[1]:.2f}")
    print(f"Sales Trend: {trend[0]} rows, total {trend[1]:.2f}")

    times = [r[1] for r in reports.values()]
    gap = (max(times) - min(times)).total_seconds() / 60
    if gap > MAX_GAP_MINUTES:
        raise Problem(f"reports are {gap:.0f} minutes apart")
    if abs(mpe[1] - ase[1]) > 1:
        raise Problem(f"MPE and ASE totals differ by {abs(mpe[1] - ase[1]):.2f}")
    if abs(trend[1] - mpe[1]) > 1:
        print(f"WARNING: Sales Trend differs from MPE by {trend[1] - mpe[1]:.2f}")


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
            run(mail, datetime.now(DHAKA))
        finally:
            mail.logout()
    except Problem as e:
        sys.exit(f"RESULT: FAILED - {e}")
    except Exception as e:  # never print details into a public log
        sys.exit(f"RESULT: FAILED - unexpected error ({type(e).__name__})")
    print("RESULT: PASSED (test only, nothing was changed. Report month was not checked)")


if __name__ == "__main__":
    main()
