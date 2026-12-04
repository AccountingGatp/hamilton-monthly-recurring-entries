"""Generate draft monthly journals from the selected schedule and GL list."""
import calendar
import re
from collections import Counter
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles.colors import COLOR_INDEX

from font_colors import has_red_text, theme_colors

CENT = Decimal("0.01")
DO_NOT_ENTER = re.compile(r"\bdo[\W_]+not[\W_]+enter\b", re.I)
PROPERTY_LABELS = {
    "pinn rd 2226": "PR2226", "oval meadows": "OM7902", "putters cv": "PC4807",
    "alsacetrail": "AT5712", "windsoroaks/7575": "WO7575",
}


def clean(value):
    return str(value).strip() if value is not None else ""


def account(value):
    match = re.match(r"^(?:GL\s*-?\s*)?(\d{5})(?:\b|$)", clean(value), re.I)
    return match[1] if match else ""


def money(value):
    raw = clean(value).replace(",", "").replace("$", "")
    if not raw:
        return None
    if raw.startswith("(") and raw.endswith(")"):
        raw = "-" + raw[1:-1]
    try:
        amount = Decimal(raw)
        return amount.quantize(CENT, rounding=ROUND_HALF_UP) if amount.is_finite() else None
    except InvalidOperation:
        return None


def as_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    for pattern in ("%m/%d/%Y", "%Y-%m-%d", "%m/%d/%y", "%b %d, %Y", "%B %d, %Y"):
        try:
            return datetime.strptime(clean(value), pattern).date()
        except ValueError:
            pass
    return None


def month_start(day):
    return day.replace(day=1)


def month_name(value):
    name = value.lower().rstrip(".")
    lookup = {calendar.month_name[m].lower(): m for m in range(1, 13)}
    lookup.update({calendar.month_abbr[m].lower(): m for m in range(1, 13)})
    lookup["sept"] = 9
    return lookup.get(name)


def tab_month(title):
    value = title.strip().replace("’", "'")
    numeric = re.fullmatch(r"(\d{4})[-_ /.](\d{1,2})", value)
    if numeric:
        year, month = map(int, numeric.groups())
    else:
        named = re.fullmatch(r"([a-z]+)\.?[\s_'/-]*(\d{2}|\d{4})", value, re.I)
        if not named:
            return None
        name, number = named.groups()
        month = month_name(name)
        year = int(number) + (2000 if len(number) == 2 else 0)
    return date(year, month, 1) if year and month and 1 <= month <= 12 else None


def normalized(value):
    return " ".join(re.sub(r"[\W_]+", " ", clean(value).casefold()).split())


def get(row, column):
    return row[column] if column is not None and column < len(row) else None


def headings(row):
    return {normalized(value): index for index, value in enumerate(row) if clean(value)}


def column(columns, *names):
    return next((columns[name] for name in names if name in columns), None)


def read_chart(path):
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        candidates = []
        for sheet in book:
            rows = sheet.values
            for row in rows:
                columns = headings(row)
                number = column(columns, "account number", "account code", "gl code", "gl account code")
                name = column(columns, "account", "gl account", "account name", "gl account name")
                if name is None or column(columns, "type", "account type", "gl account type") is None:
                    continue
                summary = column(columns, "summary", "is summary", "summary account")
                accounts = {}
                for values in rows:
                    name_value = clean(get(values, name))
                    code = account(get(values, number)) or account(name_value)
                    if code and normalized(get(values, summary)) not in {"yes", "true", "1"}:
                        label = name_value if account(name_value) else f"{code} - {name_value}".rstrip(" -")
                        if code in accounts and accounts[code] != label:
                            raise ValueError(f"Conflicting GL account labels for {code} in {sheet.title}.")
                        accounts[code] = label
                if accounts:
                    candidates.append(accounts)
                break
        if len(candidates) != 1:
            raise ValueError("The GL Summary needs one account list with Account and Type columns.")
        return candidates[0]
    finally:
        book.close()


@dataclass
class Expected:
    row: int
    property: str
    account: str
    date: date
    memo: str
    note: str
    amount: Decimal
    county: bool
    red: bool = False
    debit_account: str = ""
    credit_account: str = ""


class ScheduleMonthAmbiguous(ValueError):
    pass


def schedule_columns(row):
    fields = headings(row)
    code = column(fields, "gl", "gl account", "gl code", "account", "account code", "account number")
    amount = column(fields, "amount", "expected amount", "monthly amount", "recurring amount")
    debit = column(fields, "debit account", "debit account number", "debit gl", "debit gl account")
    credit = column(fields, "credit account", "credit account number", "credit gl", "credit gl account")
    if amount is None or (code is None and (debit is None or credit is None)):
        return None
    return (code, column(fields, "date", "posting date", "expected date"),
            column(fields, "description", "memo"), amount,
            column(fields, "notes", "note", "comments", "support"),
            column(fields, "property", "property code", "property name"), debit, credit)


def schedule_rows(sheet, theme=None, palette=COLOR_INDEX):
    prop = ""
    county = False
    default_columns = (0, 1, 2, 3, 4, None, None, None)
    columns = default_columns
    for i, cells in enumerate(sheet.iter_rows(), 1):
        row = tuple(cell.value for cell in cells)
        heading = clean(get(row, 0))
        key = normalized(heading)
        if key.startswith("accrued county tax disbursement"):
            county = True
            prop = ""
            columns = (0, 1, 2, 5, None, None, None, None)
            continue
        if key.startswith("insurance details for"):
            prop = ""
            columns = default_columns
            continue
        header = schedule_columns(row)
        if header:
            columns = header
            continue

        first, when, memo, amount, note, property_value, debit, credit = (
            get(row, value) for value in columns)
        code = account(first) or account(debit) or account(credit)
        if not code:
            if (not county and heading and not heading.startswith("*")
                and all(not clean(get(row, c)) for c in (1, 2, 3))
                and re.fullmatch(r"[\w][\w ./&-]{1,100}", heading)
                and key not in {"gl", "date", "property", "description", "notes", "amount"}):
                prop = heading
            continue
        memo = clean(memo)
        label = clean(property_value) or prop
        if county or not label:
            label = re.split(r"\s*-\s*", memo)[-1].strip()
            if not county and label == memo:
                label = ""
            if county and label == memo:
                match = re.search(r"(?:WO|OC|PC|OM|AT|BPT)\d{4}|AlsaceTrail|WindsorOaks/7575", memo, re.I)
                label = match[0] if match else ""
        value = money(amount)
        red = any(has_red_text(cells[index], theme or {}, palette)
                  for index in columns[:4] + columns[5:]
                  if index is not None and index < len(cells))
        if value == 0:
            continue
        yield Expected(i, label.upper(), "63010" if county and code == "29030" else code,
                       as_date(when), memo, "" if county else str(note) if note is not None else "",
                       value, county, red, clean(debit), clean(credit))


def schedule_for_month(tabs, month):
    candidates = [title for title in tabs if tab_month(title) == month]
    if not candidates:
        candidates = [
            title for title, rows in tabs.items()
            if not tab_month(title)
            and month_name(title.strip()) in (None, month.month)
            and any(row.date and month_start(row.date) == month for row in rows)
        ]
    if len(candidates) > 1:
        raise ScheduleMonthAmbiguous("Multiple schedule tabs match this month. Use one dated tab for the selected month.")
    if not candidates:
        return "", []
    title = candidates[0]
    return title, [row for row in tabs[title] if not row.date or month_start(row.date) == month]


def earlier_schedule(tabs, posting_month):
    periods = set()
    for title, rows in tabs.items():
        named_period = tab_month(title)
        named_month = month_name(title.strip())
        for row in rows:
            if row.date:
                period = month_start(row.date)
                if (period < posting_month and named_period in (None, period)
                        and named_month in (None, period.month)):
                    periods.add(period)
    if not periods:
        return "", [], None
    source_month = max(periods)
    title, rows = schedule_for_month(tabs, source_month)
    return title, [row for row in rows if row.date], source_month


def roll_posting_date(source, target):
    source_last = calendar.monthrange(source.year, source.month)[1]
    target_last = calendar.monthrange(target.year, target.month)[1]
    day = target_last if source.day == source_last else min(source.day, target_last)
    return target.replace(day=day)


def property_code(value):
    return "JMBGROUP" if value == "JMB" else PROPERTY_LABELS.get(value.lower(), value)


def excluded(row):
    return DO_NOT_ENTER.search(f"{row.memo} {row.note}") is not None


def account_labels(books):
    return {code: normalized(re.sub(r"^\d{5}\s*-?\s*", "", name)) for code, name in books.items()}


def find_offset(row, labels, property_name):
    if row.debit_account or row.credit_account:
        debit, credit = account(row.debit_account), account(row.credit_account)
        return (debit, credit) if debit and credit and debit != credit else (None, None)
    label = labels.get(row.account)
    if label == "property insurance":
        offset_label = "prepaid insurance"
        prop = normalized(property_name)
        dedicated = [code for code, name in labels.items()
                     if name in {f"{prop} {offset_label}", f"{offset_label} {prop}"}]
        if dedicated:
            return (row.account, dedicated[0]) if len(dedicated) == 1 else (None, None)
    elif label in {"property taxes", "property tax"}:
        offset_label = "accrued property taxes"
    else:
        return None, None
    offsets = [code for code, name in labels.items() if name == offset_label]
    return (row.account, offsets[0]) if len(offsets) == 1 else (None, None)


def run_month(schedule, chart, month, reuse_latest=False):
    workbook = load_workbook(schedule, data_only=True, rich_text=True)
    source_month = None
    try:
        theme = theme_colors(workbook)
        tabs = {sheet.title: list(schedule_rows(sheet, theme, workbook._colors))
                for sheet in workbook if tab_month(sheet.title) in (None, month)}
        title, expected = schedule_for_month(tabs, month)
        if not title and reuse_latest:
            tabs.update({
                sheet.title: list(schedule_rows(sheet, theme, workbook._colors))
                for sheet in workbook
                if sheet.title not in tabs and tab_month(sheet.title) < month
            })
            title, expected, source_month = earlier_schedule(tabs, month)
    finally:
        workbook.close()
    books = read_chart(chart)
    labels = account_labels(books)
    active = [row for row in expected if not row.red and not excluded(row)]
    def posting_date_for(row):
        return roll_posting_date(row.date, month) if source_month else row.date

    def duplicate_key(row):
        return (property_code(row.property), posting_date_for(row), row.account,
                row.debit_account, row.credit_account, row.amount)

    duplicates = Counter(map(duplicate_key, active))
    report, drafts = [], []
    for row in active:
        property_name = property_code(row.property)
        posting_date = posting_date_for(row)
        debit, credit = find_offset(row, labels, property_name)
        if row.date is None:
            status = "Review missing posting date"
        elif not property_name:
            status = "Review missing property"
        elif row.amount is None or row.amount <= 0:
            status = "Review scheduled amount"
        elif duplicates[duplicate_key(row)] > 1:
            status = "Review duplicate schedule rows"
        elif not debit or not credit:
            status = "Review debit and credit mapping"
        elif debit not in books or credit not in books:
            status = "Review account missing from GL list"
        else:
            status = "Draft generated"
            memo = f"{calendar.month_name[month.month]} {month.year} - {books[debit]}"
            journal_id = f"{month:%Y%m}-{row.row}"
            for code, amount_dr, amount_cr in ((debit, row.amount, ""), (credit, "", row.amount)):
                drafts.append([journal_id, posting_date, property_name, code, books[code], memo,
                               amount_dr, amount_cr, "", "Default", title, row.row])

        report.append([status, property_name, posting_date, row.account, row.amount, debit,
                       credit, row.memo, row.note, title, row.row, row.date])

    details = {
        "Selected month": f"{month:%Y-%m}",
        "Schedule tab": title,
        "Schedule month reused": f"{source_month:%Y-%m}" if source_month else "",
        "Schedule rows excluded by red font": sum(row.red for row in expected),
        "Schedule rows marked DO NOT ENTER": sum(not row.red and excluded(row) for row in expected),
        "Draft entries": len(drafts) // 2,
        "Rows requiring review": len(report) - len(drafts) // 2,
        "Sources": " | ".join(Path(getattr(p, "name", p)).name for p in (schedule, chart)),
        "Posting check": "Compare drafts with existing ResMan postings before import.",
    }
    return details, report, drafts
