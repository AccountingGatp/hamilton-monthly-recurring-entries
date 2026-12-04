import csv
from io import StringIO
from zipfile import ZIP_DEFLATED, ZipFile

from import_workbook import write_import_files

REVIEW_FIELDS = [
    "Status", "Property", "Posting Date", "Schedule GL Account", "Amount", "Debit Account",
    "Credit Account", "Schedule Description", "Schedule Notes", "Schedule Tab", "Schedule Row", "Original Schedule Date",
]


def to_csv(headers, rows):
    output = StringIO(newline="")
    writer = csv.writer(output)
    writer.writerow(headers)
    for row in rows:
        writer.writerow(
            "'" + value if isinstance(value, str) and value.lstrip().startswith(("=", "+", "-", "@"))
            else value for value in row
        )
    return output.getvalue().encode("utf-8-sig")


def save_result(path, result, template):
    details, rows, drafts = result
    with ZipFile(path, "w", compression=ZIP_DEFLATED) as archive:
        archive.writestr("Summary.csv", to_csv(["Check", "Result"], details.items()))
        archive.writestr("Recurring_Review.csv", to_csv(REVIEW_FIELDS, rows))
        if drafts:
            write_import_files(archive, drafts, template)
