from dataclasses import dataclass, field, replace
from itertools import repeat
from pathlib import Path, PurePosixPath
import posixpath
import re
from xml.etree import ElementTree
from zipfile import ZipFile

from docx import Document as open_word
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.oxml.ns import qn
from docx.table import _Cell
from openpyxl.reader.excel import ExcelReader
from openpyxl.worksheet.worksheet import Worksheet


@dataclass(frozen=True)
class Cell:
    text: str = ""
    origin: object = None
    has_image: bool = False
    attachments: tuple[str, ...] = ()
    checked: bool | None = None
    number_label: str = ""


@dataclass
class Table:
    name: str
    rows: dict[int, dict[int, Cell]]
    warnings: list[str] = field(default_factory=list)
    merge_ranges: dict[tuple[int, int], tuple[int, int]] = field(default_factory=dict)
    merge_origins: dict[tuple[int, int], tuple[int, int]] = field(default_factory=dict)


_FILE_LABEL = re.compile(
    r"\bAttachment(?:[ \t]*:[ \t]*|[ \t]+)(?:#[\w-]+[ \t]*[:–-]?[ \t]*)?([^/\\<>:\r\n]+?\."
    r"(?:pdf|xlsx?|docx?|pptx?|png|jpe?g|zip|dwg|txt))\b",
    re.IGNORECASE,
)
_REL_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def _filenames(text: str) -> tuple[str, ...]:
    return tuple(dict.fromkeys(match.strip() for match in _FILE_LABEL.findall(text)))


def _relationship_path(part: str) -> str:
    parent, filename = posixpath.split(part)
    return f"{parent}/_rels/{filename}.rels"


def _relationships(archive: ZipFile, part: str) -> dict[str, ElementTree.Element]:
    try:
        return {entry.attrib["Id"]: entry for entry in ElementTree.fromstring(archive.read(_relationship_path(part)))}
    except KeyError:
        return {}


def _target(part: str, relation: ElementTree.Element | None) -> str:
    if relation is None or relation.get("TargetMode") == "External":
        return ""
    target = relation.get("Target", "")
    if not target:
        return ""
    return target.lstrip("/") if target.startswith("/") else posixpath.normpath(
        posixpath.join(posixpath.dirname(part), target)
    )


def _anchor(node: ElementTree.Element) -> tuple[int, int] | None:
    start = node.find(".//{*}from")
    if start is not None:
        row = next((child.text or "" for child in start if child.tag.rsplit("}", 1)[-1].lower() == "row"), "")
        column = next((child.text or "" for child in start if child.tag.rsplit("}", 1)[-1].lower() == "col"), "")
        if row.isdecimal() and column.isdecimal():
            return int(row), int(column)
    return None


def _checked(value: str | None) -> bool | None:
    if value is None:
        return None
    return {"1": True, "true": True, "checked": True,
            "0": False, "false": False, "unchecked": False}.get(value.strip().lower())


def _checkboxes(sheet: ElementTree.Element, relationships: dict[str, ElementTree.Element],
                archive: ZipFile, part: str, names: set[str]) -> dict[tuple[int, int], tuple[bool | None, str]]:
    controls = {}
    for control in sheet.findall(".//{*}control"):
        target = _target(part, relationships.get(control.get(_REL_NS + "id")))
        coordinate = _anchor(control)
        if target not in names or coordinate is None:
            continue
        properties = ElementTree.fromstring(archive.read(target))
        if properties.get("objectType", "").casefold() == "checkbox":
            controls[coordinate] = _checked(properties.get("checked")), properties.get("fmlaLink", "")
    for legacy in sheet.findall("./{*}legacyDrawing"):
        target = _target(part, relationships.get(legacy.get(_REL_NS + "id")))
        if target not in names:
            continue
        for data in ElementTree.fromstring(archive.read(target)).findall(".//{*}ClientData"):
            if data.get("ObjectType", "").casefold() != "checkbox":
                continue
            row, col = data.findtext("{*}Row", ""), data.findtext("{*}Column", "")
            if not (row.isdecimal() and col.isdecimal()):
                anchor = [value.strip() for value in data.findtext("{*}Anchor", "").split(",")]
                if len(anchor) == 8:
                    col, row = anchor[0], anchor[2]
            if row.isdecimal() and col.isdecimal():
                controls.setdefault((int(row), int(col)),
                                    (_checked(data.findtext("{*}Checked")), data.findtext("{*}FmlaLink", "")))
    return controls


def _sheet_objects(path: Path) -> dict:
    result = {}
    with ZipFile(path) as archive:
        names = set(archive.namelist())
        workbook_path = "xl/workbook.xml"
        workbook = ElementTree.fromstring(archive.read(workbook_path))
        workbook_rels = _relationships(archive, workbook_path)
        for entry in workbook.findall(".//{*}sheet"):
            name = entry.get("name")
            part = _target(workbook_path, workbook_rels.get(entry.get(_REL_NS + "id")))
            if name is None or part not in names:
                continue
            sheet = ElementTree.fromstring(archive.read(part))
            relationships = _relationships(archive, part)
            files: dict[tuple[int, int], list[str]] = {}
            images: dict[tuple[int, int], list[str]] = {}
            warnings = []
            for embedded in sheet.findall(".//{*}oleObject"):
                target = _target(part, relationships.get(embedded.get(_REL_NS + "id")))
                coordinate = _anchor(embedded)
                if target in names and coordinate is not None:
                    files.setdefault(coordinate, []).append(PurePosixPath(target).name)
            for reference in sheet.findall("./{*}drawing"):
                drawing = _target(part, relationships.get(reference.get(_REL_NS + "id")))
                if drawing not in names:
                    warnings.append(f"{name}: unresolved drawing reference")
                    continue
                drawing_rels = _relationships(archive, drawing)
                for anchor in ElementTree.fromstring(archive.read(drawing)):
                    points = anchor.findall(".//{*}blip")
                    if not points and anchor.find(".//{*}pic") is None:
                        continue
                    coordinate = _anchor(anchor)
                    if coordinate is None:
                        warnings.append(f"{name}: image has no cell anchor")
                        continue
                    refs = [point.get(_REL_NS + "embed") or point.get(_REL_NS + "link") for point in points]
                    for ref in refs or [None]:
                        relationship = drawing_rels.get(ref)
                        target = _target(drawing, relationship)
                        if target in names and relationship is not None and relationship.get("Type", "").endswith("/image"):
                            images.setdefault(coordinate, []).append(target)
                        else:
                            row, column = coordinate
                            warnings.append(f"{name}, row {row + 1}, column {column + 1}: unresolved image reference")
            result[name] = files, images, warnings, _checkboxes(sheet, relationships, archive, part, names)
    return result


def _excel_table(sheet: Worksheet, embeddings: dict[tuple[int, int], list[str]], images: dict[tuple[int, int], list[str]],
                 warnings: list[str], controls: dict[tuple[int, int], tuple[bool | None, str]]) -> Table:
    rows: dict[int, dict[int, Cell]] = {}
    # Visit stored cells so formatting an entire column cannot force a dense scan.
    for (row, column), cell in sheet._cells.items():
        if cell.value is None:
            continue
        if isinstance(cell.value, int) and re.fullmatch(r"0{2,}", cell.number_format):
            text = str(cell.value).zfill(len(cell.number_format))
        else:
            text = str(cell.value).strip()
        if text:
            origin = (row - 1, column - 1)
            rows.setdefault(origin[0], {})[origin[1]] = Cell(text, origin, attachments=_filenames(text),
                                                          checked=cell.value if isinstance(cell.value, bool) else None)

    merged_ranges = tuple(sheet.merged_cells.ranges)
    for (row, col), (checked, linked) in controls.items():
        match = re.fullmatch(r"(?:(?P<sheet>[^!]+)!)?\$?([A-Z]{1,3})\$?([1-9][0-9]*)", linked, re.I)
        if checked is None and match and (not match["sheet"] or match["sheet"].strip("'") == sheet.title):
            value = sheet[f"{match[2]}{match[3]}"].value
            if isinstance(value, (bool, int)) and value in (0, 1):
                checked = bool(value)
        row, col = next(((region.min_row - 1, region.min_col - 1) for region in merged_ranges
                         if region.min_row <= row + 1 <= region.max_row and region.min_col <= col + 1 <= region.max_col),
                        (row, col))
        cells = rows.setdefault(row, {})
        cell = cells.get(col, Cell(origin=(row, col)))
        cells[col] = replace(cell, checked=checked)

    for region in merged_ranges:
        row_start, column_start = region.min_row - 1, region.min_col - 1
        cell = rows.get(row_start, {}).get(column_start)
        if cell is None:
            continue
        for row in range(row_start, region.max_row):
            cells = rows.setdefault(row, {})
            columns = range(column_start, region.max_col)
            cells.update(zip(columns, repeat(cell)))

    for row, column in sorted(images.keys() | embeddings.keys()):
        region = next((region for region in merged_ranges
                       if region.min_row <= row + 1 <= region.max_row
                       and region.min_col <= column + 1 <= region.max_col), None)
        first_column = region.min_col - 1 if region else column
        end_column = region.max_col if region else column + 1
        origin = (row, first_column)
        cells = rows.setdefault(row, {})
        cell = cells.get(first_column, Cell(origin=origin))
        if cell.origin != origin:
            # A picture in a later row of a merge still belongs to its physical anchor row.
            cell = Cell(origin=origin)
        coordinate = (row, column)
        files = tuple(dict.fromkeys((*cell.attachments, *embeddings.get(coordinate, ()),
                                    *images.get(coordinate, ()))))
        cell = replace(cell, has_image=cell.has_image or (row, column) in images, attachments=files)
        cells.update(zip(range(first_column, end_column), repeat(cell)))
    return Table(sheet.title, rows, warnings)


def read_excel(path: Path) -> list[Table]:
    objects = _sheet_objects(path)
    with path.open("rb") as source:
        reader = ExcelReader(source, data_only=True, keep_links=False)
        read_part = reader.archive.read

        def read_without_drawings(name, *args):
            data = read_part(name, *args)
            if re.fullmatch(r"xl/worksheets/_rels/[^/]+\.xml\.rels", name):
                relationships = ElementTree.fromstring(data)
                for relation in list(relationships):
                    if relation.get("Type", "").endswith("/drawing"):
                        relationships.remove(relation)
                return ElementTree.tostring(relationships)
            return data

        # Image data is resolved from OOXML relationships. The cell reader need only load worksheet values.
        reader.archive.read = read_without_drawings
        try:
            reader.read()
            return [_excel_table(sheet, *objects.get(sheet.title, ({}, {}, [], {})))
                    for sheet in reader.wb.worksheets]
        finally:
            reader.archive.close()


def _word_numbering(document) -> dict:
    try:
        root = document.part.part_related_by(RELATIONSHIP_TYPE.NUMBERING).element
    except KeyError:
        return {}
    w = qn
    abstract = {node.get(w("w:abstractNumId")): node for node in root.findall(w("w:abstractNum"))}
    lists = {}
    for node in root.findall(w("w:num")):
        definition = None
        ref = node.find(w("w:abstractNumId"))
        if ref is not None:
            definition = abstract.get(ref.get(w("w:val")))
        if definition is None:
            continue
        levels = definition.findall(w("w:lvl"))
        if len(levels) != 1 or levels[0].get(w("w:ilvl")) != "0":
            continue
        override = next((item for item in node.findall(w("w:lvlOverride")) if item.get(w("w:ilvl")) == "0"), None)
        level = override.find(w("w:lvl")) if override is not None else None
        if level is None:
            level = levels[0]
        fmt, label = level.find(w("w:numFmt")), level.find(w("w:lvlText"))
        if fmt is None or label is None or fmt.get(w("w:val")) != "decimal":
            continue
        pattern = label.get(w("w:val"), "")
        if not re.fullmatch(r"%1[.)]?", pattern):
            continue
        start = override.find(w("w:startOverride")) if override is not None else None
        if start is None:
            start = level.find(w("w:start"))
        if start is not None and (value := start.get(w("w:val"), "")).isdecimal():
            lists[node.get(w("w:numId"))] = int(value), pattern
    style_numbers = {}
    if lists:
        styles = document.styles.element
        for style in styles.findall(w("w:style")):
            style_id = style.get(w("w:styleId"))
            derived = style.find(w("w:basedOn"))
            properties = style.find(f"{w('w:pPr')}/{w('w:numPr')}")
            style_numbers[style_id] = properties, derived.get(w("w:val")) if derived is not None else None
    numbers = {}
    for paragraph in document.element.body.xpath(".//w:p"):
        tc = next(iter(paragraph.iterancestors(w("w:tc"))), None)
        if tc is not None and tc.vMerge == "continue":
            continue
        number = paragraph.find(f"{w('w:pPr')}/{w('w:numPr')}")
        if number is None:
            style = paragraph.find(f"{w('w:pPr')}/{w('w:pStyle')}")
            style_id = style.get(w("w:val")) if style is not None else None
            visited = set()
            while style_id in style_numbers and style_id not in visited:
                visited.add(style_id)
                number, style_id = style_numbers[style_id]
                if number is not None:
                    break
        if number is None:
            continue
        level, num_id = number.find(w("w:ilvl")), number.find(w("w:numId"))
        if num_id is None or (level is not None and level.get(w("w:val")) != "0"):
            continue
        key = num_id.get(w("w:val"))
        if key in lists:
            value, pattern = lists[key]
            numbers[paragraph] = pattern.replace("%1", str(value))
            lists[key] = value + 1, pattern
    return numbers


def _word_number_label(node, numbers: dict) -> str:
    labels = []
    for paragraph in node.xpath("./w:p | ./w:sdt/w:sdtContent/w:p"):
        if paragraph in numbers:
            labels.append(numbers[paragraph])
        elif paragraph.xpath(".//w:fldSimple | .//w:fldChar"):
            # Read the last displayed result that Word saved, not the field instruction.
            result = "".join(run.text or "" for run in paragraph.xpath(".//w:t")).strip()
            if result:
                labels.append(result)
    return labels[0] if len(labels) == 1 else ""


def read_word(path: Path) -> list[Table]:
    document = open_word(path)
    numbers = _word_numbering(document)
    tables = []
    for index, table in enumerate(document.tables, start=1):
        result = Table(f"Table {index}", {})
        previous: dict[int, Cell] = {}
        for row_index, row in enumerate(table.rows):
            cells: dict[int, Cell] = {}
            merged: dict[int, Cell] = {}
            column = row.grid_cols_before
            for node in row._tr.tc_lst:
                word_cell = _Cell(node, table)
                text = word_cell.text.strip()
                embedded = tuple(
                    PurePosixPath(relation.target_ref).name
                    for item in node.xpath(".//*[local-name()='OLEObject']")
                    if (relation := word_cell.part.rels.get(item.get(_REL_NS + "id"))) is not None
                    and not relation.is_external
                )
                image_refs = []
                for drawing in node.xpath(".//w:drawing | .//w:pict"):
                    refs = [item.get(_REL_NS + key)
                            for item in drawing.xpath(".//*[local-name()='blip' or local-name()='imagedata']")
                            for key in ("embed", "link", "id") if item.get(_REL_NS + key)]
                    if not refs and not drawing.xpath(".//*[local-name()='blip' or local-name()='imagedata']"):
                        continue
                    resolved = [str(relation.target_part.partname).lstrip("/") for ref in refs
                                if (relation := word_cell.part.rels.get(ref)) is not None
                                and not relation.is_external and relation.reltype.endswith("/image")]
                    image_refs.extend(resolved)
                    if not refs or len(resolved) != len(refs):
                        result.warnings.append(f"{result.name}, row {row_index + 1}, column {column + 1}: "
                                               "unresolved image reference")
                files = tuple(dict.fromkeys((*_filenames(text), *embedded, *image_refs)))
                image = bool(image_refs)
                number_label = _word_number_label(node, numbers) if not text else ""
                cell = Cell(text, (row_index, column), image, files, number_label=number_label)
                start = previous.get(column) if node.vMerge == "continue" else None
                if start is not None and result.merge_ranges[start.origin][1] != column + node.grid_span - 1:
                    start = None
                if start is not None:
                    result.merge_ranges[start.origin] = (row_index, column + node.grid_span - 1)
                    if not (text or image or files or number_label):
                        cell = start
                elif node.vMerge == "restart":
                    result.merge_ranges[cell.origin] = (row_index, column + node.grid_span - 1)
                for offset in range(node.grid_span):
                    cells[column + offset] = cell
                merge_start = start
                if node.vMerge == "restart":
                    merge_start = cell
                if merge_start is not None:
                    merged[column] = merge_start
                    for offset in range(node.grid_span):
                        result.merge_origins[row_index, column + offset] = merge_start.origin
                column += node.grid_span
            result.rows[row_index] = cells
            previous = merged
        tables.append(result)
    return tables
