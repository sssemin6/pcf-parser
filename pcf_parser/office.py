from dataclasses import dataclass, field, replace
from itertools import repeat
from pathlib import Path, PurePosixPath
import posixpath
import re
from xml.etree import ElementTree
from zipfile import ZipFile

from docx import Document as open_word
from docx.table import _Cell
from openpyxl.reader.excel import ExcelReader
from openpyxl.worksheet.worksheet import Worksheet


@dataclass(frozen=True)
class Cell:
    text: str = ""
    origin: object = None
    has_image: bool = False
    attachments: tuple[str, ...] = ()


@dataclass
class Table:
    name: str
    rows: dict[int, dict[int, Cell]]
    warnings: list[str] = field(default_factory=list)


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
        row, column = start.findtext("{*}row", ""), start.findtext("{*}col", "")
        if row.isdecimal() and column.isdecimal():
            return int(row), int(column)
    return None


def _sheet_objects(path: Path) -> dict[str, tuple[dict[tuple[int, int], list[str]], set[tuple[int, int]], list[str]]]:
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
            images: set[tuple[int, int]] = set()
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
                            images.add(coordinate)
                        else:
                            row, column = coordinate
                            warnings.append(f"{name}, row {row + 1}, column {column + 1}: unresolved image reference")
            result[name] = files, images, warnings
    return result


def _excel_table(sheet: Worksheet, embeddings: dict[tuple[int, int], list[str]], images: set[tuple[int, int]],
                 warnings: list[str]) -> Table:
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
            rows.setdefault(origin[0], {})[origin[1]] = Cell(text, origin, attachments=_filenames(text))

    merged_ranges = tuple(sheet.merged_cells.ranges)
    for region in merged_ranges:
        row_start, column_start = region.min_row - 1, region.min_col - 1
        cell = rows.get(row_start, {}).get(column_start)
        if cell is None:
            continue
        for row in range(row_start, region.max_row):
            cells = rows.setdefault(row, {})
            columns = range(column_start, region.max_col)
            cells.update(zip(columns, repeat(cell)))

    for row, column in sorted(images | embeddings.keys()):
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
        files = tuple(dict.fromkeys(cell.attachments + tuple(embeddings.get((row, column), ()))))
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
            return [_excel_table(sheet, *objects.get(sheet.title, ({}, set(), [])))
                    for sheet in reader.wb.worksheets]
        finally:
            reader.archive.close()


def read_word(path: Path) -> list[Table]:
    document = open_word(path)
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
                image = False
                for drawing in node.xpath(".//w:drawing | .//w:pict"):
                    refs = [item.get(_REL_NS + key)
                            for item in drawing.xpath(".//*[local-name()='blip' or local-name()='imagedata']")
                            for key in ("embed", "link", "id") if item.get(_REL_NS + key)]
                    if not refs and not drawing.xpath(".//*[local-name()='blip' or local-name()='imagedata']"):
                        continue
                    resolved = [ref for ref in refs if (relation := word_cell.part.rels.get(ref)) is not None
                                and not relation.is_external and relation.reltype.endswith("/image")]
                    image |= bool(resolved)
                    if not refs or len(resolved) != len(refs):
                        result.warnings.append(f"{result.name}, row {row_index + 1}, column {column + 1}: "
                                               "unresolved image reference")
                files = tuple(dict.fromkeys(_filenames(text) + embedded))
                cell = Cell(text, (row_index, column), image, files)
                if node.vMerge == "continue" and not (text or image or files):
                    cell = previous.get(column, cell)
                for offset in range(node.grid_span):
                    cells[column + offset] = cell
                if node.vMerge is not None:
                    merged[column] = cell
                column += node.grid_span
            result.rows[row_index] = cells
            previous = merged
        tables.append(result)
    return tables
