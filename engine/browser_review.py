import json
import re
from datetime import date
from io import BytesIO
from zipfile import BadZipFile

from openpyxl.utils.exceptions import InvalidFileException

from exports import save_result
from import_workbook import ImportTemplate
from review import run_month


def workbook(data, name):
    source = BytesIO(data.to_py())
    source.name = name
    return source


def review(schedule, chart, file_names, selected_month, reuse_latest=False):
    if not re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", selected_month):
        raise ValueError("Select a month.")
    month = date.fromisoformat(selected_month + "-01")
    sources = (
        workbook(data, name)
        for data, name in zip((schedule, chart), json.loads(file_names))
    )
    try:
        result = run_month(*sources, month, reuse_latest)
    except (BadZipFile, InvalidFileException, KeyError) as error:
        raise ValueError("One of the selected files is not a readable .xlsx workbook.") from error
    output = BytesIO()
    save_result(output, result, ImportTemplate("resman-journal-entries.xlsx"))
    details, rows, _ = result
    display_rows = [[row[i] for i in (1, 2, 4, 5, 6, 0)] for row in rows]
    return json.dumps({"details": details, "rows": display_rows}, default=str), output.getvalue()
