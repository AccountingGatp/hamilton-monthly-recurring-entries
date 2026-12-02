"""Populate the ResMan template while retaining its Excel-specific validation and styles."""
import re
from collections import defaultdict
from io import BytesIO
from pathlib import PurePosixPath
from xml.dom import minidom
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH, to_excel

HEADERS = (
    "Date", "GL Account Number", "Description", "Debit (Enter as positive)",
    "Credit (Enter as positive)", "Accounting Basis", "Accounting Book", "Department",
)
MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"
XML = "http://www.w3.org/XML/1998/namespace"
REVISION = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision"


def child(node, name):
    return next(item for item in node.childNodes if item.localName == name)


def append(parent, name, attributes=None, value=None, namespace=MAIN):
    doc = parent.ownerDocument
    element = doc.createElementNS(namespace, name)
    for key, attribute in (attributes or {}).items():
        element.setAttribute(key, str(attribute))
    if value is not None:
        element.appendChild(doc.createTextNode(str(value)))
    parent.appendChild(element)
    return element


def node_text(node):
    return "".join(item.data for item in node.childNodes if item.nodeType == item.TEXT_NODE)


def safe_name(text):
    return re.sub(r'[<>:"/\\|?*\[\]\x00-\x1f]+', "-", text).strip(" .'") or "Property"


class ImportTemplate:
    def __init__(self, source):
        with ZipFile(source) as archive:
            self.parts = {path: archive.read(path) for path in archive.namelist()}
        workbook = self.document("xl/workbook.xml")
        sheets = workbook.getElementsByTagNameNS(MAIN, "sheet")
        data = [sheet for sheet in sheets if sheet.getAttribute("name") == "Data"]
        visible = [sheet for sheet in sheets if sheet.getAttribute("state") not in ("hidden", "veryHidden")]
        if len(data) != 1 or visible != data or sheets[0] != data[0]:
            raise ValueError("Use the blank ResMan Journal Entries template with Data as its first and only visible tab.")
        self.data_id = data[0].getAttributeNS(REL, "id")
        rels = self.document("xl/_rels/workbook.xml.rels").documentElement
        target = next(item.getAttribute("Target") for item in rels.getElementsByTagName("Relationship")
                      if item.getAttribute("Id") == self.data_id)
        self.data_path = target.lstrip("/") if target.startswith("/") else f"xl/{target}"
        path = PurePosixPath(self.data_path)
        self.sheet_rels = str(path.parent / "_rels" / (path.name + ".rels"))
        self.epoch = WINDOWS_EPOCH
        properties = workbook.getElementsByTagNameNS(MAIN, "workbookPr")
        if properties and properties[0].getAttribute("date1904") in ("1", "true"):
            self.epoch = MAC_EPOCH

        sheet = self.document(self.data_path)
        rows = child(sheet.documentElement, "sheetData").getElementsByTagNameNS(MAIN, "row")
        strings = []
        if "xl/sharedStrings.xml" in self.parts:
            for item in self.document("xl/sharedStrings.xml").getElementsByTagNameNS(MAIN, "si"):
                strings.append("".join(node_text(t) for t in item.getElementsByTagNameNS(MAIN, "t")))
        found = {}
        for row in rows:
            for cell in row.getElementsByTagNameNS(MAIN, "c"):
                if cell.getElementsByTagNameNS(MAIN, "f"):
                    raise ValueError("Use an empty Journal Entries import template.")
                values = cell.getElementsByTagNameNS(MAIN, "v")
                if cell.getAttribute("t") == "inlineStr":
                    value = "".join(node_text(t) for t in cell.getElementsByTagNameNS(MAIN, "t"))
                elif values and values[0].firstChild:
                    value = node_text(values[0])
                    if cell.getAttribute("t") == "s":
                        value = strings[int(value)]
                else:
                    continue
                if value:
                    found[cell.getAttribute("r")] = value
        if len(found) != len(HEADERS) or tuple(found.get(f"{column}1") for column in "ABCDEFGH") != HEADERS:
            raise ValueError("Use the blank ResMan Journal Entries template with the original eight column headers.")

    def document(self, path):
        return minidom.parseString(self.parts[path])

    def filled_sheet(self, lines, date_style, selected, clone=False):
        sheet = self.document(self.data_path)
        root = sheet.documentElement
        data = child(root, "sheetData")
        for row in list(data.getElementsByTagNameNS(MAIN, "row")):
            if row.getAttribute("r") != "1":
                data.removeChild(row)
        child(root, "dimension").setAttribute("ref", f"A1:H{len(lines) + 1}")
        for view in root.getElementsByTagNameNS(MAIN, "sheetView"):
            view.setAttribute("tabSelected", "1" if selected else "0")
        if clone:
            for node in [root, *root.getElementsByTagName("*")]:
                if node.hasAttributeNS(REVISION, "uid"):
                    node.removeAttributeNS(REVISION, "uid")
        for number, line in enumerate(lines, 2):
            _, posting_date, _, account, _, memo, debit, credit, _, book, *_ = line
            row = append(data, "row", {"r": number, "spans": "1:8"})
            for column, value in zip("ABCDEFGH", (to_excel(posting_date, self.epoch), account, memo,
                                                  debit, credit, "", book, "")):
                if value in ("", None):
                    continue
                position = {"r": f"{column}{number}"}
                if column in ("A", "D", "E"):
                    if column == "A":
                        position["s"] = date_style
                    append(append(row, "c", position), "v", value=value)
                else:
                    position["t"] = "inlineStr"
                    value = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(value))
                    text = append(append(append(row, "c", position), "is"), "t", value=value)
                    text.setAttributeNS(XML, "xml:space", "preserve")
        return sheet.toxml(encoding="UTF-8")

    def render(self, groups, master):
        parts = self.parts.copy()
        styles = self.document("xl/styles.xml")
        formats = child(styles.documentElement, "cellXfs")
        date_style = len(formats.getElementsByTagNameNS(MAIN, "xf"))
        xf = formats.getElementsByTagNameNS(MAIN, "xf")[0].cloneNode(True)
        xf.setAttribute("numFmtId", "14")
        xf.setAttribute("applyNumberFormat", "1")
        formats.appendChild(xf)
        formats.setAttribute("count", str(date_style + 1))
        parts["xl/styles.xml"] = styles.toxml(encoding="UTF-8")

        if not master:
            parts[self.data_path] = self.filled_sheet(groups[0][1], date_style, True)
        else:
            workbook = self.document("xl/workbook.xml")
            sheets = child(workbook.documentElement, "sheets")
            sheet_nodes = sheets.getElementsByTagNameNS(MAIN, "sheet")
            first_sheet = sheet_nodes[0]
            reserved = {item.getAttribute("name").casefold() for item in sheet_nodes[1:]}
            next_id = max(int(item.getAttribute("sheetId")) for item in sheet_nodes) + 1
            relationships = self.document("xl/_rels/workbook.xml.rels")
            content_types = self.document("[Content_Types].xml")
            for number, (name, lines) in enumerate(groups):
                name = safe_name(name)[:31]
                candidate, counter = name, 1
                while candidate.casefold() in reserved:
                    counter += 1
                    suffix = f" ({counter})"
                    candidate = name[:31 - len(suffix)] + suffix
                reserved.add(candidate.casefold())
                if number == 0:
                    first_sheet.setAttribute("name", candidate)
                    parts[self.data_path] = self.filled_sheet(lines, date_style, True)
                    continue
                part = f"xl/worksheets/resmanProperty{number}.xml"
                relationship_id = f"rIdResmanProperty{number}"
                item = workbook.createElementNS(MAIN, "sheet")
                item.setAttribute("name", candidate)
                item.setAttribute("sheetId", str(next_id))
                item.setAttributeNS(REL, "r:id", relationship_id)
                sheets.insertBefore(item, sheet_nodes[1] if len(sheet_nodes) > 1 else None)
                next_id += 1
                append(relationships.documentElement, "Relationship",
                       {"Id": relationship_id, "Type": REL + "/worksheet",
                        "Target": part.removeprefix("xl/")}, namespace=relationships.documentElement.namespaceURI)
                append(content_types.documentElement, "Override",
                       {"PartName": "/" + part, "ContentType":
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"},
                       namespace=TYPES)
                parts[part] = self.filled_sheet(lines, date_style, False, clone=True)
                if self.sheet_rels in self.parts:
                    parts[f"xl/worksheets/_rels/resmanProperty{number}.xml.rels"] = self.parts[self.sheet_rels]
            for item in workbook.getElementsByTagNameNS(MAIN, "definedName"):
                if item.getAttribute("name") == "_xlnm._FilterDatabase":
                    item.parentNode.removeChild(item)
            parts.update({
                "xl/workbook.xml": workbook.toxml(encoding="UTF-8"),
                "xl/_rels/workbook.xml.rels": relationships.toxml(encoding="UTF-8"),
                "[Content_Types].xml": content_types.toxml(encoding="UTF-8"),
            })
        output = BytesIO()
        with ZipFile(output, "w", compression=ZIP_DEFLATED) as archive:
            for path, payload in parts.items():
                archive.writestr(path, payload)
        return output.getvalue()


def write_import_files(archive, drafts, template):
    properties = defaultdict(list)
    uploads = defaultdict(list)
    for row in drafts:
        _, posting_date, property_name, *_ = row
        properties[property_name].append(row)
        uploads[property_name, posting_date].append(row)
    groups = sorted(properties.items())
    archive.writestr("Journal_Entries_By_Property.xlsx", template.render(groups, master=True))
    for index, ((property_name, posting_date), lines) in enumerate(sorted(uploads.items()), 1):
        label = safe_name(property_name)[:64]
        output_name = f"ResMan_Import/{label}_{posting_date}_{index}.xlsx"
        archive.writestr(output_name, template.render([(property_name, lines)], master=False))
