"""Read-only processing for the recurring schedule and ResMan exports."""
import calendar
import re
from collections import Counter, defaultdict
from dataclasses import dataclass, field, replace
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


def month_end(day):
    return day.replace(day=calendar.monthrange(day.year, day.month)[1])


def preceding(day):
    return date(day.year - (day.month == 1), day.month - 1 or 12, 1)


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
    return " ".join(re.sub(r"[^\w]+", " ", clean(value).casefold()).split())


def get(row, column):
    return row[column] if column is not None and column < len(row) else None


def headings(row):
    return {normalized(value): index for index, value in enumerate(row) if clean(value)}


def column(columns, *names):
    return next((columns[name] for name in names if name in columns), None)


def workbook_sheets(path):
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        return book.sheetnames
    finally:
        book.close()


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


@dataclass(frozen=True)
class Line:
    row: int
    property: str
    account: str
    debit: Decimal
    credit: Decimal
    memo: str

    @property
    def net(self):
        return self.debit - self.credit


@dataclass
class Entry:
    id: str
    date: date = None
    memo: str = ""
    basis: str = ""
    book: str = ""
    lines: list = field(default_factory=list)


REGISTER_DATE = r"(?:\d{1,2}/\d{1,2}/\d{2,4}|\d{4}-\d{2}-\d{2})"
REGISTER_PERIOD = re.compile(
    rf"({REGISTER_DATE})\s*(?:-|–|—|to)\s*({REGISTER_DATE})\s*[-–—]\s*"
    r"Accrual\s*[-–—]\s*Accounting Book\s*:\s*(.+)", re.I,
)


def cell_after(row, position):
    return next((value for value in row[position + 1:] if clean(value)), None)


def read_register(path):
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        candidates = []
        for sheet in book:
            header = list(sheet.iter_rows(max_row=30, values_only=True))
            text = [clean(value) for row in header for value in row if clean(value)]
            if not any(normalized(value) == "journal entry register" for value in text):
                continue
            period = next((match for value in text if (match := REGISTER_PERIOD.search(value))), None)
            if period:
                candidates.append((sheet, text, period))
        if len(candidates) != 1:
            raise ValueError("Provide one accrual-basis Journal Entry Register with its date range and accounting book.")
        sheet, header, period = candidates[0]
        start, end = (as_date(value) for value in period.groups()[:2])
        book_name = period[3].strip()
        printed_match = next((match for value in header if
                              (match := re.match(rf"Printed\s*:?\s*({REGISTER_DATE})", value, re.I))), None)
        printed = as_date(printed_match[1]) if printed_match else None
        preamble = header[:header.index(period.string)]
        all_scope = {"all", "all properties", "properties all", "property all"}
        scope = "ALL" if any(normalized(value) in all_scope for value in preamble) else "Unverified"

        entries = []
        entry = None
        line_columns = None
        metadata_column = None
        labels = {"date": "date", "description": "memo", "accounting basis": "basis", "accounting book": "book"}
        for row_number, row in enumerate(sheet.values, 1):
            fields = headings(row)
            id_column = column(fields, "id number", "journal id", "journal entry id")
            user_column = column(fields, "user")
            if id_column is not None and user_column is not None:
                entry = Entry(clean(cell_after(row, id_column)))
                entries.append(entry)
                metadata_column = user_column
                line_columns = None
                continue
            if entry is None:
                continue
            label = normalized(get(row, metadata_column))
            if line_columns is None and label in labels:
                value = cell_after(row, metadata_column)
                setattr(entry, labels[label], as_date(value) if label == "date" else clean(value))
                continue

            property_column = column(fields, "property", "property code", "property name")
            account_column = column(fields, "gl account", "account", "account number", "gl code")
            debit_column = column(fields, "debit", "debits")
            credit_column = column(fields, "credit", "credits")
            if None not in (property_column, account_column, debit_column, credit_column):
                line_columns = (property_column, account_column, debit_column, credit_column,
                                column(fields, "description", "memo", "line description"))
                continue
            if line_columns is None:
                continue
            prop, raw_account, raw_debit, raw_credit, memo = (get(row, value) for value in line_columns)
            code = account(raw_account)
            if not clean(prop) and not clean(raw_account):
                if clean(raw_debit) or clean(raw_credit):
                    line_columns = None
                continue
            if clean(prop).startswith("©") and not clean(raw_account):
                continue
            if not code or not clean(prop):
                raise ValueError(f"Missing property or GL account on register row {row_number}.")
            debit, credit = money(raw_debit), money(raw_credit)
            if (clean(raw_debit) and debit is None) or (clean(raw_credit) and credit is None):
                raise ValueError(f"Invalid debit or credit on register row {row_number}.")
            entry.lines.append(Line(row_number, clean(prop).upper(), code,
                                    debit or Decimal(0), credit or Decimal(0), clean(memo)))
        if not start or not end or end < start or any(
            not e.date or not e.id or not e.lines or not e.basis or not e.book
            or not start <= e.date <= end for e in entries
        ) or len({e.id for e in entries}) != len(entries):
            raise ValueError("The register contains incomplete, duplicate or out-of-period journal entries.")
        return entries, start, end, printed, book_name, scope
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


class ScheduleMonthMissing(ValueError):
    pass


class ScheduleMonthAmbiguous(ValueError):
    pass


def schedule_columns(row):
    fields = headings(row)
    code = column(fields, "gl", "gl account", "gl code", "account", "account code", "account number")
    amount = column(fields, "amount", "expected amount", "monthly amount", "recurring amount")
    if code is None or amount is None:
        return None
    return (code, column(fields, "date", "posting date", "expected date"),
            column(fields, "description", "memo"), amount,
            column(fields, "notes", "note", "comments", "support"),
            column(fields, "property", "property code", "property name"))


def schedule_rows(sheet, theme=None, palette=COLOR_INDEX):
    prop = ""
    county = False
    default_columns = (0, 1, 2, 3, 4, None)
    columns = default_columns
    for i, cells in enumerate(sheet.iter_rows(), 1):
        row = tuple(cell.value for cell in cells)
        heading = clean(get(row, 0))
        key = normalized(heading)
        if key.startswith("accrued county tax disbursement"):
            county = True
            prop = ""
            columns = (0, 1, 2, 5, None, None)
            continue
        if key.startswith("insurance details for"):
            prop = ""
            columns = default_columns
            continue
        header = schedule_columns(row)
        if header:
            columns = header
            continue

        first, when, memo, amount, note, property_value = (get(row, value) for value in columns)
        code = account(first)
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
                       as_date(when), memo, "" if county else clean(note), value, county, red)


def schedule_for_month(tabs, month, tab_name=None, single_month=False):
    candidates = [tab_name] if tab_name else [title for title in tabs if tab_month(title) == month]
    if not candidates:
        candidates = [
            title for title, rows in tabs.items()
            if not tab_month(title)
            and month_name(title.strip()) in (None, month.month)
            and any(row.date and month_start(row.date) == month for row in rows)
        ]
    if len(candidates) > 1:
        raise ScheduleMonthAmbiguous("Multiple schedule tabs match; select a tab to resolve the ambiguity.")
    if not candidates:
        raise ScheduleMonthMissing("No schedule tab or dated schedule rows found for this month.")

    title = candidates[0]
    rows = tabs[title]
    dated_title = tab_month(title)
    named_month = month_name(title.strip())
    dated_months = {month_start(row.date) for row in rows if row.date}
    matching = [row for row in rows if row.date and month_start(row.date) == month]
    named_years = {period.year for period in dated_months if period.month == month.month}
    if dated_title == month or (named_month == month.month and named_years == {month.year}):
        selected = rows
    elif dated_title or (named_month and named_month != month.month):
        selected = []
    elif tab_name and single_month and (not dated_months or matching):
        selected = rows if len(dated_months) <= 1 else matching
    else:
        selected = matching
    if not selected:
        raise ScheduleMonthMissing("The selected schedule has no eligible rows for this month.")
    return title, selected


def property_key(value):
    return re.sub(r"[^\w]", "", clean(value).casefold()).replace("_", "")


def resolve_property(value, known_properties, normalized_properties):
    if value in known_properties:
        return value
    options = normalized_properties.get(property_key(value), set())
    if len(options) == 1:
        return next(iter(options))
    alias = "JMBGROUP" if value == "JMB" else PROPERTY_LABELS.get(value.lower())
    return alias if not options and alias in known_properties else value


def excluded(row):
    return DO_NOT_ENTER.search(f"{row.memo} {row.note}") is not None


def counterpart(entry, line, books):
    peers = [peer for peer in entry.lines if peer.row != line.row]
    if len(peers) != 1:
        return None
    peer = peers[0]
    if (line.property == peer.property and line.account != peer.account
            and peer.account in books and line.net != 0 and line.net + peer.net == 0
            and min(line.debit, line.credit, peer.debit, peer.credit) >= 0
            and not (line.debit and line.credit) and not (peer.debit and peer.credit)):
        return peer
    return None


def run_range(schedule, chart, register, first_date, last_date, allow_rollforward, tab_name=None):
    if first_date > last_date:
        raise ValueError("The end date must be on or after the start date.")
    if first_date.year == 1 and first_date.month == 1:
        raise ValueError("Choose a start date with a preceding calendar month.")
    workbook = load_workbook(schedule, data_only=True, rich_text=True)
    try:
        if tab_name and tab_name not in workbook.sheetnames:
            raise ValueError(f"Schedule tab {tab_name!r} was not found.")
        theme = theme_colors(workbook)
        tabs = {sheet.title: list(schedule_rows(sheet, theme, workbook._colors)) for sheet in workbook}
    finally:
        workbook.close()

    books = read_chart(chart)
    entries, start, end, printed, book_name, properties_scope = read_register(register)
    index = defaultdict(list)
    history = defaultdict(lambda: defaultdict(list))
    known_properties = set()
    for entry in entries:
        if entry.basis.lower() not in {"accrual", "both"} or entry.book.lower() != book_name.lower():
            continue
        for line in entry.lines:
            period = month_start(entry.date)
            key = line.property, line.account
            index[period, *key].append((entry, line))
            history[key][period].append((entry, line))
            known_properties.add(line.property)

    normalized_properties = defaultdict(set)
    for prop in known_properties:
        normalized_properties[property_key(prop)].add(prop)
    def property_code(value):
        return resolve_property(value, known_properties, normalized_properties)

    red_postings = {
        (row.date, property_code(row.property), row.account, row.amount)
        for title, rows in tabs.items() for row in rows
        if row.red and row.date and row.amount is not None
        and tab_month(title) in (None, month_start(row.date))
    }
    red_journal_ids = {
        entry.id for entry in entries for line in entry.lines
        if (entry.date, line.property, line.account, line.net) in red_postings
    }
    scheduled_postings = {
        (row.date, property_code(row.property), row.account, row.amount)
        for title, rows in tabs.items() for row in rows
        if row.date and row.amount is not None and not row.red and not excluded(row)
        and tab_month(title) in (None, month_start(row.date))
    }
    report, drafts, activity, months, posted = [], [], [], [], []
    skipped = 0
    red_skipped = 0
    first_month, last_month = month_start(first_date), month_start(last_date)
    for year_month in range(first_month.year * 12 + first_month.month - 1,
                            last_month.year * 12 + last_month.month):
        year, month_index = divmod(year_month, 12)
        target = date(year, month_index + 1, 1)
        lower, upper = max(first_date, target), min(last_date, month_end(target))
        full_month = lower == target and upper == month_end(target)
        date_coverage = start <= lower and end >= upper and printed is not None and printed > upper
        coverage = ("Complete" if date_coverage and properties_scope == "ALL" else
                    "Properties confirmed by register activity" if date_coverage and known_properties else
                    "Partial or unverified")
        single_month = first_month == last_month
        issue = ""
        carried = False
        try:
            if tab_name and allow_rollforward and single_month:
                tab, expected = schedule_for_month(tabs, preceding(target), tab_name, True)
                carried = True
            else:
                try:
                    tab, expected = schedule_for_month(tabs, target, tab_name, single_month)
                except ScheduleMonthMissing:
                    if not allow_rollforward:
                        raise
                    tab, expected = schedule_for_month(tabs, preceding(target), tab_name, single_month)
                    carried = True
        except (ScheduleMonthMissing, ScheduleMonthAmbiguous) as error:
            issue = str(error)
            tab, expected = "", []

        source_month = preceding(target) if carried else target
        applicable = [row for row in expected if row.date is None or month_start(row.date) == source_month]
        red_skipped += sum(row.red for row in applicable)
        skipped += sum(not row.red and excluded(row) for row in applicable)
        active = [replace(row, property=property_code(row.property)) for row in applicable
                  if not row.red and not excluded(row)]
        window_rows, window_drafts, window_activity, window_posted = review_month(
            active, books, index, history, scheduled_postings, known_properties,
            target, lower, upper, tab, carried, full_month and date_coverage, red_journal_ids)
        posted.extend(window_posted)
        report.extend(window_rows)
        drafts.extend(window_drafts)
        activity.extend(window_activity)
        matched = sum(row[0] == "Matched journal entry" for row in window_rows)
        prior = preceding(target)
        months.append([
            f"{target:%Y-%m}", lower, upper, tab,
            issue or ("No eligible schedule entries" if not window_rows else
                      "Prior month carried forward" if carried else "Current month"),
            coverage, "Yes" if start <= prior and end >= month_end(prior) else "No",
            matched, len(window_rows) - matched, len(window_drafts) // 2,
        ])

    details = {
        "Review start": first_date, "Review end": last_date,
        "Register coverage": f"{start} to {end}, printed {printed or 'unknown'}, scope {properties_scope}",
        "Journal entries read": len(entries),
        "Schedule rows reviewed": len(report),
        "Months without a schedule": sum(not item[3] for item in months),
        "Draft entries": len(drafts) // 2,
        "Schedule rows marked DO NOT ENTER": skipped,
        "Schedule rows excluded by red font": red_skipped,
        "Scope": "Current journal activity is limited to the selected dates; prior activity is the preceding calendar month.",
        "Mortgage": "Verify against the current loan statement and invoice or GL Detail export.",
        "Drafts": "Drafts require a complete calendar month in the review and a register printed after month-end.",
        "Sources": " | ".join(Path(getattr(p, "name", p)).name for p in (schedule, chart, register)),
    }
    return details, report, drafts, activity, months, posted


def review_month(expected, books, index, history, scheduled_postings, known_properties,
                 target, lower, upper, tab, carried, draft_coverage, red_journal_ids=frozenset()):
    prior = preceding(target)
    full_month = lower == target and upper == month_end(target)

    def review_date(row):
        if not row.date or month_start(row.date) != (prior if carried else target):
            return None
        if not carried:
            return row.date
        last_day = month_end(target).day
        day = last_day if row.date == month_end(prior) else min(row.date.day, last_day)
        return target.replace(day=day)

    watched = {row.account for row in expected}
    expected = [row for row in expected if review_date(row) is None or lower <= review_date(row) <= upper]
    counts = Counter((row.property, row.account) for row in expected)
    amount_counts = Counter((row.property, row.account, row.amount) for row in expected)
    report = []
    drafts = []
    referenced_rows = set()
    posted = []
    posted_ids = set()
    for row in expected:
        key = (row.property, row.account)
        current = [(entry, line) for entry, line in index.get((target, *key), ())
                   if lower <= entry.date <= upper]
        previous = index.get((prior, *key), ())
        proposed_date = review_date(row)

        match = [(entry, line) for entry, line in current if line.net == row.amount]
        past = history.get(key, {})
        last_period = max((period for period in past if period < target), default=None)
        precedent = past.get(last_period, ())
        template = None
        if len(precedent) == 1 and row.amount and precedent[0][0].id not in red_journal_ids:
            entry, line = precedent[0]
            offset = counterpart(entry, line, books)
            if offset and line.net * row.amount > 0 and (
                (last_period == prior and line.net == row.amount)
                or (entry.date, row.property, row.account, line.net) in scheduled_postings
            ):
                template = entry, line, offset

        if row.amount is None:
            status = "Review schedule amount"
        elif row.property not in known_properties:
            status = "Verify property code or register scope"
        elif row.account not in books:
            status = "Verify account in chart"
        elif amount_counts[*key, row.amount] > 1 or len(match) > 1:
            status = "Review possible duplicate"
        elif not full_month and not proposed_date:
            status = "Verify schedule date for selected range"
        elif match:
            entry, line = match[0]
            referenced_rows.add(line.row)
            if entry.id in red_journal_ids:
                status = "Review other journal activity"
            elif sum(other.net for other in entry.lines) != 0:
                status = "Amount found - verify journal balance"
            elif not counterpart(entry, line, books):
                status = "Amount found - verify offset or split"
            elif proposed_date and entry.date != proposed_date:
                status = "Amount found - verify posting date"
            elif not proposed_date:
                status = "Amount found - verify schedule date"
            elif len(current) > counts[key]:
                status = "Amount found - review additional activity"
            else:
                status = "Matched journal entry"
                if entry.id not in posted_ids:
                    posted_ids.add(entry.id)
                    posted.extend([
                        [entry.id, entry.date, posted_line.property, posted_line.account,
                         books[posted_line.account], posted_line.memo or entry.memo,
                         posted_line.debit or "", posted_line.credit or "", entry.basis,
                         entry.book, tab, row.row]
                        for posted_line in entry.lines
                    ])
        elif current:
            status = "Review current journal activity"
        elif not full_month:
            status = "Partial month - review without a draft"
        elif not draft_coverage:
            status = "Incomplete register coverage - verify"
        elif not proposed_date:
            status = "Verify schedule date"
        elif counts[key] > 1 or not template:
            status = "Verify historical journal and offset account"
        else:
            status = "Draft available - verify source support"
            entry, primary, offset = template
            memo = f"{calendar.month_name[target.month]} {target.year} - {books[row.account]}"
            amount = abs(row.amount)
            for line in (primary, offset):
                drafts.append([f"{target:%Y%m}-{row.row}", proposed_date, row.property, line.account,
                               books[line.account], memo, amount if line.debit else "",
                               amount if line.credit else "", entry.basis, entry.book, entry.id, tab, row.row])

        visible_current = [(entry, line) for entry, line in current if entry.id not in red_journal_ids]
        visible_prior = [(entry, line) for entry, line in previous if entry.id not in red_journal_ids]
        report.append([status, row.property, row.account, books.get(row.account, ""), row.amount,
                       proposed_date, row.date, row.memo, row.note, tab, row.row,
                       len(visible_current), ", ".join(dict.fromkeys(e.id for e, _ in visible_current)),
                       ", ".join(dict.fromkeys(e.id for e, _ in visible_prior)),
                       sum((line.net for _, line in visible_current), Decimal(0)),
                       sum((line.net for _, line in visible_prior), Decimal(0)), f"{target:%Y-%m}"])

    activity = [[e.id, e.date, l.property, l.account, l.debit, l.credit, l.memo or e.memo,
                 l.row, "Schedule amount found" if l.row in referenced_rows else "Review against schedule"]
                for (period, _, code), values in index.items() if period == target and (not expected and not tab or code in watched)
                for e, l in values if lower <= e.date <= upper and e.id not in red_journal_ids]
    return report, drafts, activity, posted
