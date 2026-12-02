import json
from io import BytesIO
from zipfile import BadZipFile
from xml.parsers.expat import ExpatError

from openpyxl.utils.exceptions import InvalidFileException

from exports import review_date, save_result
from import_workbook import ImportTemplate
from review import run_range, workbook_sheets


def workbook(data, name):
    source = BytesIO(data.to_py())
    source.name = name
    return source


def tabs(data):
    try:
        return json.dumps(workbook_sheets(workbook(data, "schedule.xlsx")))
    except (BadZipFile, InvalidFileException, KeyError) as error:
        raise ValueError("The schedule is not a readable .xlsx workbook.") from error


def review(schedule, chart, register, file_names, start, end, tab, prior, template_data=None):
    sources = (
        workbook(data, name)
        for data, name in zip((schedule, chart, register), json.loads(file_names))
    )
    try:
        result = run_range(*sources, review_date(start), review_date(end), prior, tab_name=tab or None)
    except (BadZipFile, InvalidFileException, KeyError) as error:
        raise ValueError("One of the selected files is not a readable .xlsx workbook.") from error
    template = None
    if template_data is not None:
        try:
            template = ImportTemplate(workbook(template_data, "template.xlsx"))
        except (BadZipFile, KeyError, ExpatError, StopIteration, IndexError) as error:
            raise ValueError("The import template is not a readable blank ResMan Journal Entries workbook.") from error
    output = BytesIO()
    save_result(output, result, template)
    details, rows, drafts, _, months, _ = result
    details["Import workbook generated"] = bool(template and drafts)
    display_rows = [[row[i] for i in (16, 1, 2, 4, 14, 15, 0, 12)] for row in rows]
    return json.dumps({"details": details, "rows": display_rows, "months": months}, default=str), output.getvalue()
