from contextlib import closing, redirect_stderr, redirect_stdout
from io import BytesIO, StringIO
import json
import os
from pathlib import Path
import runpy
import sqlite3
import ssl
import sys
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch
from zipfile import ZipFile

from docx import Document as make_word
from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as ExcelImage
from PIL import Image

from pcf_parser import database
from pcf_parser.cli import main
from pcf_parser.ingest import ingest
from pcf_parser.llm import GatewayClient, GatewayError, completion_json
from pcf_parser.parser import parse_document, search_text
from pcf_parser.review import _review_prompt


_HEADERS = ("No.", "Buyer’s Comments", "Builder's Reply", "Status")
_SPLIT_HEADERS = ("No.", "BUYER'S COMMENTS", "", "BUILDER'S REPLY", "", "Initial", "Status")


def _picture() -> BytesIO:
    data = BytesIO()
    Image.new("RGB", (2, 2), "red").save(data, format="PNG")
    data.seek(0)
    return data


def _write_excel(path: Path) -> None:
    workbook = Workbook()
    cover = workbook.active
    cover.title = "Cover"
    cover.append(["Plan No.", "PL-0042"])
    sheet = workbook.create_sheet("PCF")
    sheet.append(["Hull No.", None, "H-101"])
    sheet.merge_cells("A1:B1")
    sheet.append(["Plan Title: Pump arrangement", None, "Approval Status", "Approved with comments", "✓"])
    sheet.append(["No.", "Round", "Buyer’s Comments", "Builder's Reply", "Status"])
    sheet.append(["1", "1st", "Verify pump capacity", "Measurement scheduled"])
    sheet.append([None, "2nd", "Check report\nAttachment #2: sheet.pdf", "Report provided"])
    sheet.merge_cells("A4:A5")
    sheet.add_image(ExcelImage(_picture()), "C5")
    sheet.append(["No.", "Round", "Buyer’s Comments", "Builder's Reply", "Status"])
    sheet.append([None, "3rd", None, "Builder looks forward to confirmation"])
    sheet.append([None, "4th", "Acknowledged", "Confirmed"])
    sheet.append([None, "5th", "Accepted", "Closed", "Closed"])
    sheet.append(["2", None, "Verify fan speed", "Confirmed"])
    second = workbook.create_sheet("Other title")
    second.append(_HEADERS)
    second.append(["1", "Confirm spare parts", "Confirmed"])
    workbook.save(path)
    workbook.close()


def _write_word(path: Path) -> None:
    document = make_word()
    metadata = document.add_table(rows=2, cols=3)
    metadata.cell(0, 0).merge(metadata.cell(0, 1)).text = "Hull No."
    metadata.cell(0, 2).text = "H-205"
    metadata.cell(1, 0).text = "Plan Title"
    metadata.cell(1, 1).merge(metadata.cell(1, 2)).text = "Fan arrangement"
    body = document.add_table(rows=0, cols=5)
    rows = (
        ("Comment No.", "Round", "Class Comments", "Yard Reply", "Remarks"),
        ("3", "a)", "Confirm airflow", "Verified", "Open"),
        ("", "b)", "Inspect fan", "Inspection complete", "Closed"),
        ("", "c)", "Accepted", "Confirmed", "Closed"),
    )
    for row in rows:
        for cell, value in zip(body.add_row().cells, row):
            cell.text = value
    body.cell(1, 0).merge(body.cell(3, 0))
    body.cell(2, 3).paragraphs[0].add_run().add_picture(_picture())
    document.save(path)


def _write_split_excel(path: Path) -> None:
    workbook = Workbook()
    sheet = workbook.active
    for row in (
        ["Hull No. 3395-3401"],
        ["174,000 CBM LNG CARRIER"],
        ["Plan No.: 6U-2853-303", "Plan Title: Pump arrangement"],
        ["Approved", "", "Approved with comments", "✓"],
        _SPLIT_HEADERS,
        ["1-a", "1st", "Check pump capacity", "1st", "Capacity is 500 m3/h", "Alex", "Open"],
        [None, "2nd", "Review diagram\nAttachment: sketch.pdf", "2nd", "Noted, thanks", None, "Closed"],
    ):
        sheet.append(row)
    sheet.merge_cells("B5:C5")
    sheet.merge_cells("D5:E5")
    sheet.add_image(ExcelImage(_picture()), "C7")
    workbook.save(path)
    workbook.close()


def _write_split_word(path: Path) -> None:
    document = make_word()
    table = document.add_table(rows=0, cols=7)
    for row in (
        ("Hull No. 3228/3229\n174,000 CBM LNG CARRIER", "Plan Title: Fan arrangement", "", "", "", "", ""),
        ("Not approved", "X", "", "", "", "", ""),
        _SPLIT_HEADERS,
        ("1", "a)", "Verify fan speed", "a)", "Speed confirmed", "QELNG/DK", "Open"),
        ("", "b)", "Check drawing", "b)", "", "", "Closed"),
    ):
        for cell, value in zip(table.add_row().cells, row):
            cell.text = value
    table.cell(2, 1).merge(table.cell(2, 2))
    table.cell(2, 3).merge(table.cell(2, 4))
    table.cell(3, 0).merge(table.cell(4, 0))
    table.cell(3, 5).merge(table.cell(4, 5))
    table.cell(4, 4).paragraphs[0].add_run().add_picture(_picture())
    document.save(path)


class ParserTest(unittest.TestCase):
    def setUp(self):
        windows_env = patch("pcf_parser.llm._WINDOWS_ENV", None)
        windows_env.start()
        self.addCleanup(windows_env.stop)
        temporary = TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        appdata = patch.dict(os.environ, {"LOCALAPPDATA": str(self.root / "localappdata")})
        appdata.start()
        self.addCleanup(appdata.stop)
        self.xlsx = self.root / "example.xlsx"
        self.docx = self.root / "example.docx"
        self.db_path = self.root / "index.sqlite3"

    def test_excel_merges_repeated_headers_and_multiple_sheets(self):
        _write_excel(self.xlsx)
        document = parse_document(self.xlsx)
        self.assertEqual(document.metadata, {
            "hull_no": "H-101", "plan_title": "Pump arrangement", "plan_no": "PL-0042",
            "comment_party": "Buyer", "approval_status": "Approved with comments",
        })
        self.assertEqual([(t.source, t.comment_no) for t in document.threads], [
            ("PCF", "1"), ("PCF", "2"), ("Other title", "1"),
        ])
        first = document.threads[0]
        self.assertEqual(first.raw_status, "Closed")
        self.assertEqual([t.round_label for t in first.turns], ["1st", "2nd", "3rd", "4th", "5th"])
        self.assertIn("[IMAGE_ATTACHED]", first.turns[1].buyer_comment)
        self.assertIn("[FILE_ATTACHED: sheet.pdf]", first.turns[1].buyer_comment)
        self.assertEqual(first.turns[1].attachments, ("sheet.pdf", "xl/media/image1.png"))

    def test_word_merges_and_pairs_replies_by_round_across_rows(self):
        _write_word(self.docx)
        document = parse_document(self.docx)
        self.assertEqual(document.metadata["hull_no"], "H-205")
        self.assertEqual(document.metadata["plan_title"], "Fan arrangement")
        self.assertEqual(document.metadata["comment_party"], "Class")
        thread, = document.threads
        self.assertEqual([t.round_label for t in thread.turns], ["a)", "b)", "c)"])
        self.assertEqual(thread.turns[1].buyer_comment, "Inspect fan")
        self.assertIn("Inspection complete", thread.turns[1].builder_reply)
        self.assertTrue(thread.turns[1].has_image)

    def test_excel_rejects_metadata_rows_as_comment_numbers(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(["REV", "ORG."])
        sheet.append(_HEADERS)
        for label in ("REV", "ORG.", "NO.", "ITEM", "TOTAL", "AB-CD"):
            sheet.append([label, "100"])
        for number in ("1", "1-a", "1.2", "A-1"):
            sheet.append([number, "Verify coating", "Verified"])
        workbook.save(self.xlsx)
        workbook.close()
        threads = parse_document(self.xlsx).threads
        self.assertEqual([thread.comment_no for thread in threads], ["1", "1-a", "1.2", "A-1"])
        self.assertTrue(all(thread.turns[0].buyer_comment == "Verify coating" for thread in threads))

    def test_excel_numeric_rounds_preserve_lettered_sublists(self):
        items = "a) item one\nb) item two"
        for split in (False, True):
            with self.subTest(split=split):
                workbook = Workbook()
                sheet = workbook.active
                if split:
                    sheet.append(_SPLIT_HEADERS)
                    sheet.merge_cells("B1:C1")
                    sheet.merge_cells("D1:E1")
                    sheet.append(["1", "1st", items, "1st", "Agreed"])
                    sheet.append([None, "2nd", items, "2nd", "Verified"])
                    sheet.append([None, None, "b)", None, "Retain the standalone subitem marker"])
                else:
                    sheet.append(_HEADERS)
                    sheet.append(["1", f"1st: {items}\n2nd: {items}", "1st: Agreed\n2nd: Verified"])
                    sheet.append([None, "b)", "Retain the standalone subitem marker"])
                workbook.save(self.xlsx)
                workbook.close()
                turns = parse_document(self.xlsx).threads[0].turns
                if split:
                    self.assertEqual([turn.round_label for turn in turns], ["1st", "2nd", ""])
                    self.assertEqual([turn.buyer_comment for turn in turns], [items, items, "b)"])
                else:
                    self.assertEqual([turn.round_label for turn in turns], ["", ""])
                    self.assertEqual(turns[0].buyer_comment, f"1st: {items}\n2nd: {items}")

    def test_word_first_lettered_round_preserves_numeric_coating_text(self):
        word = make_word()
        word.add_table(rows=1, cols=1).cell(0, 0).text = "Plan Title: Painting Spec"
        table = word.add_table(rows=2, cols=len(_HEADERS))
        coats = "1st coat: epoxy\n2nd: polyurethane"
        rows = (_HEADERS, ("1", f"a) {coats}\nb) Confirm finish", "a) Agreed\nb) Verified", "Closed"))
        for row, values in zip(table.rows, rows):
            for cell, value in zip(row.cells, values):
                cell.text = value
        word.save(self.docx)
        turns = parse_document(self.docx).threads[0].turns
        self.assertEqual([turn.round_label for turn in turns], [""])
        self.assertEqual(turns[0].buyer_comment, f"a) {coats}\nb) Confirm finish")

    def test_excel_embedded_attachment_is_tagged_at_its_anchor(self):
        source = self.root / "source.xlsx"
        workbook = Workbook()
        workbook.active.append(_HEADERS)
        workbook.active.append([1, "Review", "See attached\nAttachment: plan.pdf"])
        workbook.active.add_image(ExcelImage(_picture()), "C2")
        workbook.save(source)
        workbook.close()
        office_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        drawing = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
        ole_object = (
            f'<oleObjects><oleObject xmlns:r="{office_rel}" r:id="rIdOle">'
            f'<objectPr><anchor><from xmlns:xdr="{drawing}"><xdr:row>1</xdr:row><xdr:col>2</xdr:col>'
            '</from></anchor></objectPr></oleObject></oleObjects>'
        )
        relationships = (
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="rIdOle" Type="{office_rel}/oleObject" '
            'Target="../embeddings/oleObject1.bin"/></Relationships>'
        )
        from xml.etree import ElementTree

        with ZipFile(source) as original, ZipFile(self.xlsx, "w") as modified:
            for name in original.namelist():
                data = original.read(name)
                if name == "xl/worksheets/sheet1.xml":
                    data = data.replace(b"</worksheet>", (ole_object + "</worksheet>").encode())
                if name == "xl/worksheets/_rels/sheet1.xml.rels":
                    rels = ElementTree.fromstring(data)
                    rels.extend(ElementTree.fromstring(relationships))
                    data = ElementTree.tostring(rels)
                modified.writestr(name, data)
            modified.writestr("xl/embeddings/oleObject1.bin", b"synthetic")

        turn = parse_document(self.xlsx).threads[0].turns[0]
        self.assertEqual(turn.attachments, ("plan.pdf", "oleObject1.bin", "xl/media/image1.png"))
        self.assertIn("[FILE_ATTACHED: plan.pdf]", turn.builder_reply)
        self.assertIn("[FILE_ATTACHED: oleObject1.bin]", turn.builder_reply)
        self.assertTrue(turn.has_image)

    def test_excel_image_references_and_physical_anchors_survive_vertical_merge(self):
        source = self.root / "drawing.xlsx"
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(["No.", "Round", "Buyer Comment", "Builder Reply"])
        sheet.append(["1", "1st", "Merged buyer text", "First answer"])
        sheet.append([None, "2nd", None, "Second answer"])
        sheet.append([None, "3rd", "Third request", "Third answer"])
        sheet.merge_cells("A2:A4")
        sheet.merge_cells("C2:C3")
        sheet.add_image(ExcelImage(_picture()), "C3")
        sheet.add_image(ExcelImage(_picture()), "D4")
        workbook.save(source)
        workbook.close()
        with ZipFile(source) as original, ZipFile(self.xlsx, "w") as modified:
            for name in original.namelist():
                data = original.read(name)
                if name == "xl/drawings/drawing1.xml":
                    data = data.replace(b'r:embed="rId2"', b'r:embed="rIdMissing"')
                modified.writestr(name, data)
        document = parse_document(self.xlsx)
        first, second, third = document.threads[0].turns
        self.assertEqual(first.buyer_comment, "Merged buyer text")
        self.assertFalse(first.has_image)
        self.assertEqual(second.buyer_comment, "[IMAGE_ATTACHED]\n[FILE_ATTACHED: xl/media/image1.png]")
        self.assertTrue(second.has_image)
        self.assertFalse(third.has_image)
        self.assertIn(f"{sheet.title}, row 4, column 4: unresolved image reference", document.warnings)

    def test_merge_ranges_with_separate_round_and_content_columns(self):
        _write_split_excel(self.xlsx)
        _write_split_word(self.docx)
        for path, labels, initial in (
            (self.xlsx, ["1st", "2nd"], "Alex"),
            (self.docx, ["a)", "b)"], "QELNG/DK"),
        ):
            with self.subTest(path=path):
                result = parse_document(path, include_preview=True)
                thread, = result.threads
                self.assertEqual(thread.reviewer_initial, initial)
                self.assertEqual([turn.round_label for turn in thread.turns], labels)
                self.assertEqual(thread.raw_status, "Closed")
                self.assertNotEqual(thread.turns[0].buyer_comment, labels[0])
                self.assertTrue(thread.turns[1].has_image)
                cells = [cell for table in result.raw_preview for row in table["rows"] for cell in row["cells"]]
                self.assertIn({"columns": [2, 3], "text": "BUYER'S COMMENTS", "has_image": False,
                               "attachments": []}, cells)
        excel_thread = parse_document(self.xlsx).threads[0]
        self.assertEqual(excel_thread.turns[0].buyer_comment, "Check pump capacity")
        self.assertEqual(excel_thread.turns[0].builder_reply, "Capacity is 500 m3/h")
        self.assertEqual(excel_thread.turns[1].attachments, ("sketch.pdf", "xl/media/image1.png"))
        self.assertEqual(parse_document(self.docx).threads[0].turns[1].builder_reply,
                         "[IMAGE_ATTACHED]\n[FILE_ATTACHED: word/media/image1.png]")

    def test_inline_hull_capacity_description_and_checked_approval(self):
        _write_split_excel(self.xlsx)
        _write_split_word(self.docx)
        for path, hull, approval in (
            (self.xlsx, "3395-3401", "Approved with comments"),
            (self.docx, "3228/3229", "Not approved"),
        ):
            with self.subTest(path=path):
                values = parse_document(path).metadata
                self.assertEqual(values["hull_no"], hull)
                self.assertEqual(values["ship_type"], "174,000 CBM LNG CARRIER")
                self.assertEqual(values["approval_status"], approval)

    def test_painting_spec_prose_ordinals_are_not_rounds(self):
        _write_split_word(self.docx)
        word = make_word(self.docx)
        coats = "1st coat: epoxy\n2nd coat: polyurethane"
        word.tables[0].cell(3, 2).text = coats + "\n3rd: also literal in an explicitly labeled body"
        word.save(self.docx)
        turns = parse_document(self.docx).threads[0].turns
        self.assertEqual([turn.round_label for turn in turns], ["a)", "b)"])
        self.assertEqual(turns[0].buyer_comment, coats + "\n3rd: also literal in an explicitly labeled body")

        workbook = Workbook()
        sheet = workbook.active
        sheet.append(_HEADERS)
        sheet.append([1, "1st\n" + coats + "\n2nd – Confirm finish", "1st: Agreed\n2nd) Verified"])
        workbook.save(self.xlsx)
        workbook.close()
        turns = parse_document(self.xlsx).threads[0].turns
        self.assertEqual(turns[0].round_label, "")
        self.assertEqual(turns[0].buyer_comment, "1st\n" + coats + "\n2nd – Confirm finish")
        self.assertEqual(turns[0].builder_reply, "1st: Agreed\n2nd) Verified")

    def test_hull_ship_and_revision_are_extracted_and_saved_after_migration(self):
        _write_word(self.docx)
        for hull, below, ship in (
            ("hUlL\n nO. ：\n3228 / 3229\nVLCC", "", "VLCC"),
            ("Hull No. 3228/3229", "7,000 TEU CONTAINER", "7,000 TEU CONTAINER"),
        ):
            with self.subTest(hull=hull):
                word = make_word(self.docx)
                table = word.tables[0]
                table.cell(0, 0).text = hull
                table.cell(0, 2).text = ""
                table.cell(1, 0).text = below
                table.add_row().cells[0].text = "Rev. No. 100"
                word.save(self.docx)
                document = parse_document(self.docx)
                self.assertEqual(document.metadata["hull_no"], "3228 / 3229" if not below else "3228/3229")
                self.assertEqual(document.metadata["ship_type"], ship)
                self.assertEqual(document.metadata["rev_no"], "100")

        with closing(sqlite3.connect(self.db_path)) as old:
            old.executescript(database._SCHEMA.replace("    rev_no TEXT,\n", ""))
            with old:
                old.execute("INSERT INTO pcf_documents (file_path, file_hash, file_type) VALUES ('old', 'hash', 'docx')")
        with closing(database.connect(self.db_path)) as db:
            self.assertIsNone(db.execute("SELECT rev_no FROM pcf_documents WHERE file_path = 'old'").fetchone()[0])
            database.save(db, self.docx, "hash", "docx", document)
            row = db.execute("SELECT hull_no, ship_type, rev_no FROM pcf_documents WHERE file_path = ?",
                             (str(self.docx),)).fetchone()
            self.assertEqual(tuple(row), ("3228/3229", "7,000 TEU CONTAINER", "100"))
            for cover_rows in ((("Rev No. ORI",),), (("Rev No.: ORI",),), (("Rev No.", "ORI"),),
                               (("Rev No.", "Date"), ("ORI", "2026-11-30"))):
                with self.subTest(cover_rows=cover_rows):
                    workbook = Workbook()
                    sheet = workbook.active
                    for cover_row in cover_rows:
                        sheet.append(cover_row)
                    sheet.append(_HEADERS)
                    sheet.append(["1", "Check the first issue", "Verified"])
                    workbook.save(self.xlsx)
                    workbook.close()
                    excel = parse_document(self.xlsx)
                    self.assertEqual(excel.metadata["rev_no"], "ORI")
                    database.save(db, self.xlsx, "excel-hash", "xlsx", excel, force=True)
                    saved = db.execute("SELECT rev_no FROM pcf_documents WHERE file_path = ?",
                                       (str(self.xlsx),)).fetchone()
                    self.assertEqual(saved[0], "ORI")
        with closing(database.connect(self.db_path)) as db:
            self.assertEqual(db.execute("SELECT count(*) FROM pcf_documents").fetchone()[0], 3)

    def test_painting_spec_cover_metadata_with_mixed_cell_layouts(self):
        for cover, neighbor, below, revision, revision_value, ship in (
            ("HULL NO. 3380", "Ship Type: LNG", "", "Rev. No. 100", "", "LNG"),
            ("Hull No.: 3380", "", "174,000CBM", "Rev. No.", "100", "174,000CBM"),
            ("Project / Hull No. 3380 (newbuilding)\nAframax", "", "", "Rev. No. 100", "", "Aframax"),
            ("Project / Hull No.\n3380\nPCTC", "", "", "Rev. No. 100", "", "PCTC"),
            ("Project / Hull No.:", "3380\nRo-Ro", "", "Rev. No.", "100", "Ro-Ro"),
            ("Project / Hull No. 3380\nShip Type: FPSO", "", "", "Rev. No. 100", "", "FPSO"),
        ):
            with self.subTest(cover=cover, neighbor=neighbor):
                word = make_word()
                table = word.add_table(rows=3, cols=3)
                table.cell(0, 0).merge(table.cell(0, 1)).text = cover
                table.cell(0, 2).text = neighbor
                table.cell(1, 0).text = below
                table.cell(1, 1).text = "Plan Title: Painting Spec"
                table.cell(2, 0).merge(table.cell(2, 1)).text = revision
                table.cell(2, 2).text = revision_value
                body = word.add_table(rows=2, cols=len(_HEADERS))
                for row, values in zip(body.rows, (_HEADERS, ("1", "Confirm coating", "Verified", "Open"))):
                    for cell, value in zip(row.cells, values):
                        cell.text = value
                word.save(self.docx)
                metadata = parse_document(self.docx).metadata
                self.assertEqual({field: metadata.get(field) for field in ("hull_no", "ship_type", "rev_no")},
                                 {"hull_no": "3380", "ship_type": ship, "rev_no": "100"})

    def test_lettered_word_thread_keeps_numeric_ordinals_in_later_body_cells(self):
        word = make_word()
        word.add_table(rows=1, cols=1).cell(0, 0).text = "Plan Title: Painting Spec"
        body = word.add_table(rows=0, cols=5)
        long_text = "1st coat: epoxy\n2nd: " + "polyurethane " * 38 + "\n3rd\nFinish"
        rows = (
            ("No.", "Round", "Buyer Comment", "Builder Reply", "Status"),
            ("1", "a)", "Verify coating", "Verified", "Open"),
            ("", "b)", "Verify primer", "Verified", "Open"),
            ("", "", long_text, "1st. Coating description", "Open"),
            ("", "", "3rd", "Retain the ordinal in the original text", "Open"),
            ("", "c)", "Final check", "Complete", "Closed"),
            ("2", "1st", "New comment", "Reviewed", "Open"),
        )
        for values in rows:
            for cell, value in zip(body.add_row().cells, values):
                cell.text = value
        body.cell(1, 0).merge(body.cell(5, 0))
        word.save(self.docx)
        document = parse_document(self.docx)
        first, second = document.threads
        self.assertEqual([turn.round_label for turn in first.turns], ["a)", "b)", "", "", "c)"])
        self.assertEqual(first.turns[2].buyer_comment, long_text)
        self.assertEqual(first.turns[2].builder_reply, "1st. Coating description")
        self.assertEqual(first.turns[3].buyer_comment, "3rd")
        self.assertEqual(second.turns[0].round_label, "1st")
        self.assertEqual(document.warnings, ["Missing metadata: hull_no"])

    def test_word_number_merge_stops_at_next_anchor_and_orphans_are_preserved(self):
        word = make_word()
        cover = word.add_table(rows=4, cols=2)
        cover.cell(0, 0).text = "Hull No.: H44 / H45\nLNG carrier"
        cover.cell(1, 0).text = "Approved with comments"
        cover.cell(1, 1).text = "☑"
        cover.cell(2, 0).text = "Rev. No. 100"
        cover.cell(2, 1).text = "Number of Total comments: 2"
        cover.cell(3, 0).text = "Number of Open comments: 0"
        body = word.add_table(rows=0, cols=4)
        rows = [("REV.", "ORG.", "", ""), _HEADERS, ("", "", "Unassigned opening reply", ""),
                ("1", "First", "Acknowledged", "CLOSED"), ("", "Merged continuation", "", ""),
                ("", "", "Out of range", ""), ("2", "Second", "", ""),
                ("3", "Third", "", ""), ("4", "Fourth", "", ""), ("5", "Fifth", "", "")]
        for values in rows:
            for cell, value in zip(body.add_row().cells, values):
                cell.text = value
        body.cell(3, 0).merge(body.cell(4, 0))
        other = word.add_table(rows=3, cols=5)
        for row, values in zip(other.rows, (("REV. 100", "", "", "", ""), (*_HEADERS, "Initial"),
                                           ("1", "Other table", "", "", "AB/CD"))):
            for cell, value in zip(row.cells, values):
                cell.text = value
        word.save(self.docx)
        from pcf_parser.office import read_word

        source_table = read_word(self.docx)[1]
        self.assertEqual(source_table.merge_origins[(4, 0)], (3, 0))
        self.assertEqual(source_table.merge_ranges[(3, 0)], (4, 0))
        self.assertNotIn((5, 0), source_table.merge_origins)
        document = parse_document(self.docx)
        self.assertEqual([(t.source, t.comment_no) for t in document.threads],
                         [("Table 2", str(n)) for n in range(1, 6)] + [("Table 3", "1")])
        first = document.threads[0]
        self.assertEqual([t.buyer_comment for t in first.turns], ["First", "Merged continuation"])
        self.assertEqual(first.raw_status, "CLOSED")
        self.assertEqual([t.reviewer_initial for t in document.threads], [""] * 5 + ["AB/CD"])
        self.assertEqual([row["builder_reply"] for row in document.unassigned_rows],
                         ["Unassigned opening reply", "Out of range"])
        self.assertEqual([row["row"] for row in document.unassigned_rows], [3, 6])
        self.assertTrue(all(f"Table 2, row {row}: comment number missing" in document.warnings for row in (3, 6)))
        self.assertEqual(document.metadata, {"hull_no": "H44 / H45", "ship_type": "LNG carrier", "rev_no": "100",
                                           "approval_status": "Approved with comments", "total": 2,
                                           "open": 0, "comment_party": "Buyer", "comment_rev": "100"})
        assigned = [row for thread in document.threads if thread.source == "Table 2" for row in thread.source_rows]
        unassigned = [row["row"] for row in document.unassigned_rows]
        self.assertEqual(sorted(assigned + unassigned), list(range(3, 11)))
        self.assertTrue(set(assigned).isdisjoint(unassigned))
        self.assertEqual([row["reason"] for row in document.unassigned_rows], ["comment number missing"] * 2)
        cover.cell(2, 0).text = "Rev. No. 12"
        word.save(self.docx)
        metadata = parse_document(self.docx).metadata
        self.assertEqual((metadata["rev_no"], metadata["comment_rev"]), ("12", "100"))

    def test_word_merged_owner_preserves_adjacent_numberless_blocks_and_table_scope(self):
        from docx.oxml import OxmlElement

        word = make_word()
        cover = word.add_table(rows=1, cols=2)
        cover.cell(0, 0).text = "Number of Total comments"
        cover.cell(0, 1).text = "2"
        table = word.add_table(rows=0, cols=4)

        def append(target, values):
            for cell, value in zip(target.add_row().cells, values):
                cell.text = value

        append(table, _HEADERS)
        for _ in range(2):
            append(table, ("", "", "", ""))
        for block in range(4):
            start = len(table.rows)
            for offset in range(3):
                marker = f"{block}-{offset}"
                append(table, ("1." if block == offset == 0 else "",
                               f"Buyer {marker}", f"Builder {marker}\nAttachment: evidence-{marker}.pdf", ""))
            table.cell(start, 0).merge(table.cell(start + 2, 0))
        append(table, ("", "Buyer outside", "Builder outside\nAttachment: evidence-outside.pdf", ""))
        # A vMerge continuation's hidden text does not own a number.
        for index in (4, 7):
            paragraph = table.rows[index]._tr.tc_lst[0].find("{*}p")
            run, text = OxmlElement("w:r"), OxmlElement("w:t")
            text.text = "49."
            run.append(text)
            paragraph.append(run)
        another = word.add_table(rows=0, cols=4)
        append(another, _HEADERS)
        append(another, ("1", "Buyer other", "Builder other\nAttachment: evidence-other.pdf", ""))
        word.save(self.docx)

        document = parse_document(self.docx)
        self.assertEqual(document.metadata["total"], 2)
        self.assertEqual([(thread.source, thread.comment_no, thread.source_rows) for thread in document.threads],
                         [("Table 2", "1.", [4, 5, 6]), ("Table 3", "1", [2])])
        unidentified = document.unassigned_rows
        self.assertEqual([(row["source"], row["row"], row["block_start_row"], row["block_end_row"])
                          for row in unidentified],
                         [("Table 2", row, start, end) for start, end in ((7, 9), (10, 12), (13, 15), (16, 16))
                          for row in range(start, end + 1)])
        extracted = [turn for thread in document.threads for turn in thread.turns]
        expected = [f"{block}-{offset}" for block in range(4) for offset in range(3)] + ["outside", "other"]
        self.assertCountEqual([turn.buyer_comment for turn in extracted] +
                              [row["buyer_comment"] for row in unidentified], [f"Buyer {key}" for key in expected])
        self.assertCountEqual([turn.builder_reply.splitlines()[0] for turn in extracted] +
                              [row["builder_reply"].splitlines()[0] for row in unidentified],
                              [f"Builder {key}" for key in expected])
        self.assertCountEqual([name for turn in extracted for name in turn.attachments] +
                              [name for row in unidentified for name in row["attachments"]],
                              [f"evidence-{key}.pdf" for key in expected])

    def test_review_drops_preserved_block_claims_and_merge_advice_but_keeps_other_issues(self):
        from pcf_parser.review import _normalize_review

        parsed = {"unassigned_rows": [{"source": "Table 2", "row": 7, "block_start_row": 7, "block_end_row": 9}]}
        verified = {"pattern": "missing_comment_rows", "detail": "Different source table",
                    "evidence": {"source": "Table 3", "row": 7}}
        report = {
            "verdict": "WARN",
            "metadata_issues": [],
            "thread_issues": [
                {"pattern": "missing_comment_block", "detail": "Preserved block",
                 "evidence": {"source": "Table 2", "row": 7}},
                {"pattern": "merge_unnumbered_blocks", "detail": "Merge into previous numbered item"},
                {"pattern": "missing_unnumbered_rows", "detail": "No source location"},
                verified,
            ],
            "parser_fix_suggestions": ["무번호 블록을 1번에 합치세요", "Merge adjacent blocks into comment 1",
                                       "Retest the missing row in Table 3"],
        }
        normalized = _normalize_review(report, parsed)
        self.assertEqual(normalized["verdict"], "WARN")
        self.assertEqual(normalized["thread_issues"], [{"pattern": verified["pattern"], "detail": verified["detail"]}])
        self.assertEqual(normalized["source_checks"][0]["pattern"], "missing_unnumbered_rows")
        self.assertEqual(normalized["parser_fix_suggestions"], ["Retest the missing row in Table 3"])
        report["thread_issues"].remove(verified)
        self.assertEqual(_normalize_review(report, parsed)["verdict"], "PASS")

    def test_word_restores_cached_and_numbered_cells_and_keeps_unnumbered_merge_blocks(self):
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn

        word = make_word()
        table = word.add_table(rows=0, cols=4)
        rows = [_HEADERS, ("", "List anchor", "", ""), ("", "List continuation", "", ""),
                ("", "", "Unknown first block", ""), ("", "", "Attachment: evidence.pdf", ""),
                ("", "Unknown second block", "", ""), ("", "Unknown continuation", "", ""),
                ("", "", "Outside merge", ""), ("", "Field result", "", ""),
                ("", "Uncached field", "", "")]
        for values in rows:
            for cell, value in zip(table.add_row().cells, values):
                cell.text = value
        for start in (1, 3, 5):
            table.cell(start, 0).merge(table.cell(start + 1, 0))
        numbering = word.part.numbering_part.element
        definition = numbering.add_abstractNum() if hasattr(numbering, "add_abstractNum") else OxmlElement("w:abstractNum")
        definition.set(qn("w:abstractNumId"), "100")
        level = OxmlElement("w:lvl")
        level.set(qn("w:ilvl"), "0")
        for name, value in (("start", "2"), ("numFmt", "decimal"), ("lvlText", "%1.")):
            prop = OxmlElement(f"w:{name}")
            prop.set(qn("w:val"), value)
            level.append(prop)
        definition.append(level)
        if definition.getparent() is None:
            numbering.append(definition)
        num = numbering.add_num(100)
        props = table.cell(1, 0).paragraphs[0]._p.get_or_add_pPr().get_or_add_numPr()
        props.get_or_add_ilvl().val = 0
        props.get_or_add_numId().val = num.numId
        for row, result in ((8, "5"), (9, "")):
            field = OxmlElement("w:fldSimple")
            field.set(qn("w:instr"), "SEQ Comment")
            if result:
                run = OxmlElement("w:r")
                text = OxmlElement("w:t")
                text.text = result
                run.append(text)
                field.append(run)
            table.cell(row, 0).paragraphs[0]._p.append(field)
        word.save(self.docx)
        document = parse_document(self.docx)
        self.assertEqual([thread.comment_no for thread in document.threads], ["2.", "5"])
        self.assertEqual([thread.source_rows for thread in document.threads], [[2, 3], [9]])
        self.assertEqual([row["block_start_row"] for row in document.unassigned_rows], [4, 4, 6, 6, 8, 10])
        self.assertEqual(document.unassigned_rows[1]["attachments"], ["evidence.pdf"])
        all_rows = [row for thread in document.threads for row in thread.source_rows]
        all_rows.extend(row["row"] for row in document.unassigned_rows)
        self.assertEqual(sorted(all_rows), list(range(2, 11)))

    def test_review_separates_unverified_values_and_ignores_printed_thread_count_difference(self):
        from pcf_parser.review import _normalize_review

        parsed = {
            "metadata": {"approval_status": None, "total": 2, "open": None},
            "raw_preview": [{"source": "PCF", "rows": [
                {"row": 1, "cells": [{"columns": [1], "text": "Approved", "checked": False}]},
                {"row": 2, "cells": [{"columns": [1], "text": "Open: 0"}]},
            ]}],
        }
        issue = {"pattern": "missing_approval_status", "detail": "승인 추정",
                 "field": "approval_status", "evidence": {"source": "PCF", "row": 1}}
        count = {"pattern": "printed_total_vs_threads", "detail": "2와 스레드 수가 다름"}
        report = {"verdict": "WARN", "metadata_issues": [issue], "thread_issues": [count],
                  "parser_fix_suggestions": ["무근거 수정"]}
        normalized = _normalize_review(report, parsed)
        self.assertEqual(normalized["verdict"], "PASS")
        self.assertEqual(normalized["metadata_issues"], [])
        self.assertEqual(normalized["thread_issues"], [])
        self.assertEqual(normalized["parser_fix_suggestions"], [])
        self.assertEqual(normalized["source_checks"], [{"pattern": "missing_approval_status", "detail": "승인 추정"}])
        report["metadata_issues"].append({"pattern": "missing_open_count", "detail": "0이 누락됨",
                                          "field": "open", "evidence": {"source": "PCF", "row": 2}})
        normalized = _normalize_review(report, parsed)
        self.assertEqual(normalized["verdict"], "WARN")
        self.assertEqual(normalized["metadata_issues"][0]["pattern"], "missing_open_count")

    def test_excel_history_revision_quoted_reply_and_merged_initials(self):
        workbook = Workbook()
        sheet = workbook.active
        quoted = "QUOTE\n(A) keep this text\na) and this subitem\nUNQUOTE"
        rows = [
            ("Rev No.", "Date"), ("ORI", "2026-11-30"),
            ("Buyer Ref. No.", "Date", "Builder Ref. No.", "Date"),
            ("B-001", "2026-10-01", "Y-008", "2026-10-02"),
            ("B-002", "2026-10-03", "Y-009", "2026-10-04"),
            ("REV", 0), ("Approval Status", "Approved with comments"),
            ("No.", "Buyer Comment", None, "Builder Reply", None, "BUYER’S INITIALS", "Status"),
            ("1", "1st", "Request", "1st", quoted, "NYK/YN", "CLOSED"),
            (None, "2nd", "Follow-up", "2nd", "Confirmed"),
            (None, "3rd", None, "3rd"),
            ("2", "1st", "Second", None, None, "QELNG/DP"),
            ("3", "1st", "Third"), ("4", "1st", "Fourth"),
        ]
        for values in rows:
            sheet.append(values)
        for region in ("B8:C8", "D8:E8", "A9:A11", "F9:F11", "F12:F14"):
            sheet.merge_cells(region)
        sheet["B6"].number_format = "000"
        sheet.add_image(ExcelImage(_picture()), "E10")
        workbook.save(self.xlsx)
        workbook.close()
        document = parse_document(self.xlsx)
        self.assertEqual(document.metadata["rev_no"], "ORI")
        self.assertEqual(document.metadata["comment_rev"], "000")
        self.assertNotIn("approval_status", document.metadata)
        self.assertEqual([t.comment_no for t in document.threads], ["1", "2", "3", "4"])
        self.assertEqual([t.reviewer_initial for t in document.threads], ["NYK/YN"] + ["QELNG/DP"] * 3)
        self.assertEqual(document.threads[0].raw_status, "CLOSED")
        first, second = document.threads[0].turns
        self.assertEqual((first.round_label, first.builder_reply, first.has_image), ("1st", quoted, False))
        self.assertEqual((second.round_label, second.has_image, second.attachments), ("2nd", True, ("xl/media/image1.png",)))
        self.assertEqual(document.comment_history, [
            {"source": sheet.title, "row": 4, "buyer_ref_no": "B-001", "buyer_date": "2026-10-01",
             "builder_ref_no": "Y-008", "builder_date": "2026-10-02"},
            {"source": sheet.title, "row": 5, "buyer_ref_no": "B-002", "buyer_date": "2026-10-03",
             "builder_ref_no": "Y-009", "builder_date": "2026-10-04"},
        ])

    def test_excel_filters_empty_blocks_and_scopes_duplicate_numbers_by_revision(self):
        workbook = Workbook()
        sheet = workbook.active
        header = ("No.", "Buyer Comment", None, "Builder Reply", None, "Status")

        def start_block():
            sheet.append(header)
            row = sheet.max_row
            sheet.merge_cells(start_row=row, start_column=2, end_row=row, end_column=3)
            sheet.merge_cells(start_row=row, start_column=4, end_row=row, end_column=5)

        sheet.append(["REV", "000"])
        start_block()
        for number in range(1, 17):
            sheet.append([number, "1st", f"Request {number}", "1st", "Answer"])
        sheet.append([None, "2nd", None, "2nd"])
        sheet.add_image(ExcelImage(_picture()), f"E{sheet.max_row}")
        start_block()
        for number in range(1, 4):
            sheet.append([number, "1st", None, "2nd", None, "CLOSED"])
        sheet.append([None, "Round placeholder"])
        sheet.append([1, "2nd", "Real repeat", "2nd", "Answer"])
        sheet.append(["REV", "001"])
        start_block()
        sheet.append([1, "1st", "New revision", "1st", "Answer"])
        workbook.save(self.xlsx)
        workbook.close()
        document = parse_document(self.xlsx)
        self.assertEqual([thread.comment_no for thread in document.threads], [str(n) for n in range(1, 17)] + ["1", "1"])
        self.assertEqual([turn.round_label for turn in document.threads[15].turns], ["1st", "2nd"])
        self.assertTrue(document.threads[15].turns[1].has_image)
        duplicates = [warning for warning in document.warnings if "duplicate comment number" in warning]
        self.assertEqual(len(duplicates), 1)
        self.assertIn("duplicate comment number 1 in REV 000", duplicates[0])
        self.assertEqual(document.unassigned_rows, [])

    def test_pipeline_discards_template_threads_with_merged_round_labels(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "PCF form"

        def header():
            sheet.append(["No.", "Buyer Comment", None, None, "Builder Reply", None, None, "Status"])
            row = sheet.max_row
            for first, last in ((2, 4), (5, 7)):
                sheet.merge_cells(start_row=row, end_row=row, start_column=first, end_column=last)

        def add_turn(number, label, buyer=None, builder=None):
            sheet.append([number, label, None, buyer, label, None, builder, "Open"])
            row = sheet.max_row
            for first, last in ((2, 3), (5, 6)):
                sheet.merge_cells(start_row=row, end_row=row, start_column=first, end_column=last)

        header()
        originals = []
        for number in range(1, 17):
            buyer = "1st" if number == 1 else f"Buyer message {number}"
            builder = "(A) Quoted reply" if number == 1 else f"Builder message {number}\nAttachment: plan.pdf"
            add_turn(number, "1st", buyer, builder)
            originals.append((buyer, builder))
        add_turn(None, "2nd")
        sheet.add_image(ExcelImage(_picture()), f"G{sheet.max_row}")
        header()
        for number in range(1, 4):
            first_row = sheet.max_row + 1
            for offset, label in enumerate(("1st", "2nd", "3rd")):
                add_turn(number if offset == 0 else None, label)
            sheet.merge_cells(start_row=first_row, end_row=sheet.max_row, start_column=1, end_column=1)
        workbook.save(self.xlsx)
        workbook.close()

        output = self.root / "force-output"
        with patch("pcf_parser.review.GatewayClient.from_env") as gateway, redirect_stdout(StringIO()):
            gateway.return_value.model = "fixture"
            gateway.return_value.complete.return_value = {
                "verdict": "PASS", "metadata_issues": [], "thread_issues": [], "parser_fix_suggestions": []
            }
            self.assertEqual(main(["pipeline", str(self.root), "--out", str(output), "--force"]), 0)
        result = json.loads((output / "parsed" / "example.xlsx.json").read_text(encoding="utf-8"))
        threads = result["threads"]
        self.assertEqual(len(threads), 16)
        self.assertEqual([thread["comment_no"] for thread in threads], [str(n) for n in range(1, 17)])
        self.assertEqual(result["unassigned_rows"], [])
        self.assertFalse(any("duplicate comment number" in warning for warning in result["warnings"]))
        for thread, (buyer, builder) in zip(threads, originals):
            turn = thread["turns"][0]
            self.assertEqual(turn["round_label"], "1st")
            self.assertEqual(turn["buyer_comment"], buyer)
            if buyer == "1st":
                self.assertEqual(turn["builder_reply"], builder)
                self.assertEqual(turn["attachments"], [])
            else:
                self.assertEqual(turn["builder_reply"], builder + "\n[FILE_ATTACHED: plan.pdf]")
                self.assertEqual(turn["attachments"], ["plan.pdf"])
        image_turn = threads[-1]["turns"][1]
        self.assertEqual(image_turn["round_label"], "2nd")
        self.assertEqual(image_turn["attachments"], ["xl/media/image1.png"])
        self.assertTrue(image_turn["has_image"])

    def test_excel_drawing_status_controls_and_count_formula_cache(self):
        from xml.etree import ElementTree

        original = self.root / "control.xlsx"
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(["Drawing Status", "Approved", None, "Revised drawing required"])
        sheet.append(["Total", "Open"])
        sheet.append(["=0", "=0"])
        sheet.append(_HEADERS)
        sheet.append([1, "Comment", "Reply", "CLOSED"])
        workbook.save(original)
        workbook.close()
        sheet_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        pkg_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
        for checked in (True, False, None):
            with self.subTest(checked=checked):
                with ZipFile(original) as old, ZipFile(self.xlsx, "w") as new:
                    for path in old.namelist():
                        data = old.read(path)
                        if path == "xl/worksheets/sheet1.xml":
                            root = ElementTree.fromstring(data)
                            formula_cache = root.find(f".//{{{sheet_ns}}}c[@r='B3']/{{{sheet_ns}}}v")
                            formula_cache.text = "0"
                            ElementTree.SubElement(root, f"{{{sheet_ns}}}legacyDrawing", {f"{{{rel_ns}}}id": "box"})
                            data = ElementTree.tostring(root)
                        new.writestr(path, data)
                    new.writestr("xl/worksheets/_rels/sheet1.xml.rels",
                                 f'<Relationships xmlns="{pkg_ns}"><Relationship Id="box" '
                                 f'Type="{rel_ns}/vmlDrawing" Target="../drawings/status.vml"/></Relationships>')
                    state = "" if checked is None else f"<x:Checked>{int(checked)}</x:Checked>"
                    new.writestr("xl/drawings/status.vml",
                                 '<xml xmlns:x="urn:schemas-microsoft-com:office:excel">'
                                 f'<x:ClientData ObjectType="Checkbox"><x:Row>0</x:Row><x:Column>2</x:Column>'
                                 f'{state}</x:ClientData></xml>')
                with redirect_stdout(StringIO()):
                    self.assertEqual(main(["parse", str(self.root), "--out", str(self.root / "parsed"), "--force"]), 0)
                parsed = json.loads((self.root / "parsed" / "example.xlsx.json").read_text(encoding="utf-8"))
                self.assertEqual(parsed["metadata"]["approval_status"], "Approved" if checked else None)
                self.assertIsNone(parsed["metadata"]["total"])
                self.assertEqual(parsed["metadata"]["open"], 0)
                self.assertIsInstance(parsed["metadata"]["open"], int)
                self.assertEqual(parsed["threads"][0]["raw_status"], "CLOSED")

    def test_word_image_and_ole_are_attached_to_the_same_turn(self):
        from docx.opc.constants import RELATIONSHIP_TYPE
        from docx.opc.packuri import PackURI
        from docx.opc.part import Part
        from docx.oxml.ns import qn
        from lxml import etree

        _write_split_word(self.docx)
        word = make_word(self.docx)
        cell = word.tables[0].cell(4, 4)
        embedded = Part(PackURI("/word/embeddings/oleObject1.bin"),
                        "application/vnd.openxmlformats-officedocument.oleObject", b"fixture")
        relation = word.part.relate_to(embedded, RELATIONSHIP_TYPE.OLE_OBJECT)
        item = etree.Element("{urn:schemas-microsoft-com:office:office}OLEObject")
        item.set(qn("r:id"), relation)
        cell.paragraphs[0].add_run()._r.append(item)
        word.save(self.docx)
        first, second = parse_document(self.docx).threads[0].turns
        self.assertEqual(first.attachments, ())
        self.assertEqual(second.attachments, ("oleObject1.bin", "word/media/image1.png"))
        self.assertTrue(second.has_image)

    def test_excel_repeated_header_preserves_marker_shaped_body_cell(self):
        from dataclasses import replace

        from pcf_parser.office import read_excel

        workbook = Workbook()
        sheet = workbook.active
        header = ("No.", "Buyer Comment", None, "Builder Reply", None, "Status")
        sheet.append(header)
        sheet.merge_cells("B1:C1")
        sheet.merge_cells("D1:E1")
        sheet.append([1, "1st", "Question", "1st", "QUOTE\n(A) Keep this\nUNQUOTE"])
        sheet.append(header)
        sheet.merge_cells("B3:C3")
        sheet.merge_cells("D3:E3")
        sheet.append([2, "Next question", None, "(A)", None, "Open"])
        sheet.merge_cells("D4:E4")
        workbook.save(self.xlsx)
        workbook.close()
        tables = read_excel(self.xlsx)
        row = tables[0].rows[3]
        row[4] = replace(row[4])
        self.assertIsNot(row[3], row[4])
        with patch("pcf_parser.parser.read_excel", return_value=tables):
            document = parse_document(self.xlsx)
        self.assertEqual(document.threads[0].turns[0].builder_reply, "QUOTE\n(A) Keep this\nUNQUOTE")
        turn = document.threads[1].turns[0]
        self.assertEqual((turn.round_label, turn.builder_reply), ("", "(A)"))

    def test_word_unresolved_image_reference_warns_without_claiming_an_image(self):
        from docx.oxml.ns import qn

        _write_split_word(self.docx)
        word = make_word(self.docx)
        cell = word.tables[0].cell(4, 4)
        cell._tc.xpath(".//a:blip")[0].set(qn("r:embed"), "rIdMissing")
        word.save(self.docx)
        document = parse_document(self.docx)
        self.assertFalse(document.threads[0].turns[1].has_image)
        self.assertIn("Table 1, row 5, column 5: unresolved image reference", document.warnings)

    def test_word_initial_column_is_mapped_per_table(self):
        for header in ("BUYER'S INITIALS", "OWNER’S INITIAL", "CLASS INITIAL", "INITIAL"):
            with self.subTest(header=header):
                word = make_word()
                word.add_table(rows=1, cols=1).cell(0, 0).text = "Plan Title: Painting Spec"
                for headers, values in (
                    (_HEADERS, ("1", "Confirm coating", "Confirmed", "Open")),
                    ((*_HEADERS, header), ("1", "Confirm finish", "Verified", "Closed", "TBU / KOAS")),
                ):
                    table = word.add_table(rows=2, cols=len(headers))
                    for row, texts in zip(table.rows, (headers, values)):
                        for cell, value in zip(row.cells, texts):
                            cell.text = value
                word.save(self.docx)
                threads = parse_document(self.docx).threads
                self.assertEqual([thread.reviewer_initial for thread in threads], ["", "TBU / KOAS"])

    def test_search_text_filters_only_standalone_admin_lines(self):
        _write_split_excel(self.xlsx)
        thread = parse_document(self.xlsx).threads[0]
        text = ("Waiting for buyer's confirmation.\nCan Builder understand that the comment is closed?\n"
                "Noted, thanks\nThank you. Confirmed / Agreed\nWaiting for confirmation of pump pressure.")
        thread.turns[1].builder_reply = text
        indexed = search_text(thread)
        self.assertIn("Waiting for confirmation of pump pressure.", indexed)
        for phrase in text.splitlines()[:-1]:
            self.assertNotIn(phrase, indexed)
        self.assertEqual(thread.turns[1].builder_reply, text)

    def test_hyphen_search_and_separate_initial_columns(self):
        _write_split_excel(self.xlsx)
        with closing(database.connect(self.db_path)) as db:
            ingest(db, self.root)
            for query in ("6U-2853-303", "3395-3401", "1-a", '"6U-2853-303"'):
                with self.subTest(query=query):
                    found, = database.search(db, query, 5)
                    self.assertEqual(found["reviewer_initial"], "Alex")
                    self.assertEqual(found["initial_comment"], "Check pump capacity")
                    self.assertEqual(found["plan_no"], "6U-2853-303")
            self.assertEqual(database.search(db, 'pump:capacity', 5)[0]["comment_no"], "1-a")

    def test_legacy_database_initial_is_preserved_until_force_ingest(self):
        _write_split_excel(self.xlsx)
        with closing(sqlite3.connect(self.db_path)) as old:
            old.executescript(database._SCHEMA.replace("initial_comment TEXT,", "initial TEXT,")
                              .replace("    reviewer_initial TEXT,\n", "")
                              .replace("    rev_no TEXT,\n", ""))
            with old:
                old.execute("INSERT INTO pcf_documents (doc_id, file_path, file_hash, file_type, plan_title)"
                            " VALUES (1, ?, 'old', 'xlsx', 'Test')", (str(self.xlsx),))
                old.execute("INSERT INTO pcf_threads (doc_id, comment_no, source, initial, search_text)"
                            " VALUES (1, '1', 'PCF', 'Old initial', 'old initial')")
                old.execute("INSERT INTO pcf_turns (thread_id, turn_order, has_image, attachments)"
                            " VALUES (1, 1, 0, '[]')")
        with closing(database.connect(self.db_path, create=False)) as old:
            self.assertEqual(database.search(old, "old", 2)[0]["initial_comment"], "Old initial")
        with closing(database.connect(self.db_path)) as db:
            self.assertEqual(tuple(db.execute("SELECT initial_comment, reviewer_initial FROM pcf_threads").fetchone()),
                             ("Old initial", None))
            self.assertEqual(ingest(db, self.root).parsed, 1)
            self.assertEqual(ingest(db, self.root).unchanged, 1)
            self.assertEqual(ingest(db, self.root, force=True).parsed, 1)

    def test_cli_parse_review_and_pipeline_with_mock_gateway(self):
        _write_split_excel(self.xlsx)
        nested = self.root / "sub"
        nested.mkdir()
        _write_split_word(nested / self.docx.name)
        out = self.root / "work"
        parsed = out / "parsed"
        feedback = out / "feedback"
        env = {
            "MAILSEARCH_GATEWAY_URL": "https://review.example.test:8443/v1",
            "MAILSEARCH_GATEWAY_API_KEY": "test-key",
            "MAILSEARCH_GATEWAY_ANSWER_MODELS": " review-model,other-model",
        }
        result = {
            "verdict": "WARN",
            "metadata_issues": [],
            "thread_issues": [{"pattern": "병합 매칭", "detail": "라운드 위치 근거를 다시 확인"}],
            "parser_fix_suggestions": ["parser.py의 병합 범위 회귀 테스트 추가"],
        }
        fenced = "<think>Ignore internal reasoning {not the answer}.</think>\n"
        fenced += "\x60\x60\x60json\n" + json.dumps(result, ensure_ascii=False) + "\n\x60\x60\x60"
        response = json.dumps({"choices": [{"message": {"content": fenced}}]}).encode()
        with (patch.dict("os.environ", env, clear=True),
              patch("pcf_parser.llm.http.client.HTTPSConnection") as https,
              redirect_stdout(StringIO())):
            connection = https.return_value
            connection.getresponse.return_value.status = 200
            connection.getresponse.return_value.read.return_value = response
            self.assertEqual(main(["parse", str(self.root), "--out", str(parsed)]), 0)
            cached_path = parsed / "example.xlsx.json"
            legacy = json.loads(cached_path.read_text(encoding="utf-8"))
            legacy["schema_version"] = 9
            legacy["metadata"]["hull_no"] = None
            cached_path.write_text(json.dumps(legacy), encoding="utf-8")
            self.assertEqual(main(["parse", str(self.root), "--out", str(parsed)]), 0)
            refreshed = json.loads(cached_path.read_text(encoding="utf-8"))
            self.assertGreater(refreshed["schema_version"], legacy["schema_version"])
            self.assertEqual(refreshed["metadata"]["hull_no"], "3395-3401")
            self.assertEqual(main(["parse", str(self.root), "--out", str(parsed)]), 0)
            self.assertEqual(json.loads((parsed / "_parse_report.json").read_text(encoding="utf-8"))["unchanged"], 2)
            self.assertEqual(main(["review", str(parsed), "--out", str(feedback)]), 0)
            self.assertEqual(main(["pipeline", str(self.root), "--out", str(out), "--force"]), 0)
            connection.request.assert_called()
            request = connection.request.call_args
            self.assertEqual(request.args, ("POST", "/v1/chat/completions"))
            body = json.loads(request.kwargs["body"])
            self.assertEqual((body["model"], body["temperature"], body["stream"]), ("review-model", 0, False))
            self.assertEqual(body["max_tokens"], 4096)
            instructions = body["messages"][0]["content"]
            for rule in ("has_image: true", "[IMAGE_ATTACHED]", "attachments: []",
                         "image_attachment_mismatch", 'reviewer_initial: ""', "Initial cell is blank",
                         "metadata.approval_status", "null is valid", "every thread is CLOSED",
                         "Revised drawing required", "Comment History", "Buyer Ref. No.", "Builder Ref. No."):
                self.assertIn(rule, instructions)
            prompt = json.loads(body["messages"][1]["content"])
            self.assertEqual(set(prompt), {"metadata", "threads", "warnings", "raw_preview", "total_threads",
                                           "unassigned_rows", "comment_history"})
            self.assertEqual(prompt["total_threads"], len(prompt["threads"]))
            self.assertTrue(prompt["raw_preview"])
            self.assertEqual(connection.request.call_count, 4)
        data = json.loads((parsed / "example.xlsx.json").read_text(encoding="utf-8"))
        self.assertEqual((len(data["file_hash"]), data["file_type"]), (64, "xlsx"))
        self.assertTrue(data["parsed_at"])
        self.assertEqual(data["threads"][0]["reviewer_initial"], "Alex")
        self.assertEqual(data["threads"][0]["turns"][0]["turn_order"], 1)
        report = json.loads((feedback / "feedback_report.json").read_text(encoding="utf-8"))
        self.assertEqual(report["counts"]["WARN"], 2)
        summary = (feedback / "feedback_summary.md").read_text(encoding="utf-8")
        self.assertIn("병합 매칭 (2개 파일)", summary)
        self.assertIn("sub/example.docx.json", summary)
        self.assertIn("parser.py의 병합 범위 회귀 테스트 추가", summary)

    def test_windows_force_pipeline_refreshes_same_hash_json_and_db_before_review(self):
        _write_split_excel(self.xlsx)
        launcher = Path(__file__).resolve().parents[1] / "pcf-windows.py"
        output = self.root / "work"
        cached_path = output / "parsed" / "example.xlsx.json"
        index = self.root / "localappdata" / "PCF Parser" / "pcf.sqlite3"
        index.parent.mkdir(parents=True)
        with redirect_stdout(StringIO()):
            self.assertEqual(main(["parse", str(self.root), "--out", str(cached_path.parent)]), 0)
            self.assertEqual(main(["ingest", str(self.root), "--db", str(index)]), 0)
        cached = json.loads(cached_path.read_text(encoding="utf-8"))
        cached["threads"][0]["comment_no"] = "REV"
        cached_path.write_text(json.dumps(cached), encoding="utf-8")
        with closing(database.connect(index)) as db, db:
            db.execute("UPDATE pcf_threads SET comment_no = 'REV', search_text = 'stale marker'")

        def verify_before_review(_instructions, prompt):
            self.assertEqual(json.loads(prompt)["threads"][0]["comment_no"], "1-a")
            updated = json.loads(cached_path.read_text(encoding="utf-8"))
            self.assertEqual(updated["file_hash"], cached["file_hash"])
            self.assertEqual(updated["threads"][0]["comment_no"], "1-a")
            with closing(database.connect(index, create=False)) as db:
                self.assertEqual(database.search(db, "stale", 10), [])
                self.assertEqual(database.search(db, "pump", 10)[0]["comment_no"], "1-a")
            return {"verdict": "PASS", "metadata_issues": [], "thread_issues": [], "parser_fix_suggestions": []}

        with (patch("sys.argv", [str(launcher), "pipeline", str(self.root), "--out", str(output), "--force"]),
              patch("pcf_parser.review.GatewayClient.from_env") as gateway, redirect_stdout(StringIO()),
              self.assertRaises(SystemExit) as exited):
            gateway.return_value.model = "offline-test"
            gateway.return_value.complete.side_effect = verify_before_review
            runpy.run_path(str(launcher), run_name="__main__")
        self.assertEqual(exited.exception.code, 0)
        gateway.return_value.complete.assert_called_once()

    def test_pipeline_records_gateway_failure_and_keeps_unmapped_preview(self):
        workbook = Workbook()
        workbook.active.append(["Unrecognized", "Comments"])
        workbook.save(self.xlsx)
        workbook.close()
        output = self.root / "work"
        with patch.dict("os.environ", {}, clear=True), redirect_stdout(StringIO()):
            self.assertEqual(main(["pipeline", str(self.root), "--out", str(output)]), 1)
        parsed = json.loads((output / "parsed" / "example.xlsx.json").read_text(encoding="utf-8"))
        self.assertEqual(parsed["threads"], [])
        self.assertTrue(parsed["raw_preview"])
        self.assertTrue(parsed["warnings"])
        summary = (output / "feedback" / "feedback_summary.md").read_text(encoding="utf-8")
        self.assertIn("검토 실행 오류", summary)
        self.assertIn("PCF_LLM_URL", summary)

    def test_windows_launcher_runs_same_folder_pipeline_without_input(self):
        launcher = self.root / "pcf-windows.py"
        launcher.write_bytes(Path(__file__).resolve().parents[1].joinpath("pcf-windows.py").read_bytes())
        other_launcher = self.root / "pcf-parser-main" / "pcf-windows.py"
        other_launcher.parent.mkdir()
        other_launcher.write_bytes(launcher.read_bytes())
        source = self.root / "원본 문서 (공유)"
        source.mkdir()
        _write_split_excel(source / "sample.xlsx")
        launcher.with_name("pcf-source.txt").write_text(str(source) + "\n", encoding="utf-8-sig")
        output = StringIO()

        with (patch("builtins.input", side_effect=AssertionError("An input prompt was shown")) as ask,
              patch("pcf_parser.review.GatewayClient.from_env") as gateway,
              redirect_stdout(output)):
            gateway.return_value.model = "offline-test"
            gateway.return_value.complete.return_value = {
                "verdict": "PASS", "metadata_issues": [], "thread_issues": [], "parser_fix_suggestions": [],
            }
            for entry in (launcher, other_launcher):
                with patch("sys.argv", [str(entry)]), self.assertRaises(SystemExit) as exited:
                    runpy.run_path(str(entry), run_name="__main__")
                self.assertEqual(exited.exception.code, 0)

        ask.assert_not_called()
        self.assertEqual(gateway.return_value.complete.call_count, 2)
        self.assertFalse(other_launcher.with_name("pcf-source.txt").exists())
        self.assertEqual((self.root / "localappdata" / "PCF Parser" / "pcf-source.txt").read_text(encoding="utf-8").strip(),
                         str(source))
        self.assertTrue((source / "parsed" / "sample.xlsx.json").is_file())
        self.assertTrue((source / "parsed" / "_parse_report.json").is_file())
        feedback = source / "feedback"
        report = json.loads((feedback / "feedback_report.json").read_text(encoding="utf-8"))
        self.assertEqual(report["counts"]["PASS"], 1)
        self.assertTrue((feedback / "feedback_summary.md").is_file())
        self.assertIn(str(feedback / "feedback_summary.md"), output.getvalue())
        self.assertIn("PASS 1건 · WARN 0건 · FAIL 0건 · 오류 0건", output.getvalue())

    def test_windows_launcher_saves_initial_folder_and_reuses_it(self):
        launcher = self.root / "pcf-windows.py"
        launcher.write_bytes(Path(__file__).resolve().parents[1].joinpath("pcf-windows.py").read_bytes())
        source = self.root / "초기 입력 폴더"
        source.mkdir()
        config = self.root / "localappdata" / "PCF Parser" / "pcf-source.txt"
        config.parent.mkdir(parents=True)
        for empty_config in (False, True):
            with self.subTest(empty_config=empty_config):
                config.unlink(missing_ok=True)
                if empty_config:
                    config.write_text("\n", encoding="utf-8")
                with (patch("sys.argv", [str(launcher)]),
                      patch("builtins.input", return_value=f'"{source}"') as ask, redirect_stdout(StringIO())):
                    with self.assertRaises(SystemExit) as first:
                        runpy.run_path(str(launcher), run_name="__main__")
                    self.assertEqual(first.exception.code, 0)
                    ask.assert_called_once()
                    self.assertEqual(config.read_text(encoding="utf-8"), f"{source}\n")
                    ask.reset_mock(side_effect=True)
                    ask.side_effect = AssertionError("The saved path should be reused")
                    with self.assertRaises(SystemExit) as second:
                        runpy.run_path(str(launcher), run_name="__main__")
                    self.assertEqual(second.exception.code, 0)
                    ask.assert_not_called()

    def test_windows_launcher_does_not_prompt_when_saved_folder_is_unavailable(self):
        launcher = self.root / "pcf-windows.py"
        launcher.write_bytes(Path(__file__).resolve().parents[1].joinpath("pcf-windows.py").read_bytes())
        config = launcher.with_name("pcf-source.txt")
        config.write_text(str(self.root / "unavailable"), encoding="utf-8")
        error = StringIO()
        with (patch("sys.argv", [str(launcher)]),
              patch("builtins.input", side_effect=AssertionError("The saved path must not prompt")) as ask,
              redirect_stderr(error), self.assertRaises(SystemExit) as exited):
            runpy.run_path(str(launcher), run_name="__main__")
        ask.assert_not_called()
        self.assertEqual(exited.exception.code, 1)
        self.assertIn("입력 폴더에 접근할 수 없습니다", error.getvalue())

    def test_gateway_reads_project_config_from_another_working_directory(self):
        project = self.root / "project"
        work = self.root / "work"
        project.mkdir()
        work.mkdir()
        (project / "pcf-llm.env").write_text(
            '# Gateway configuration\n\nPCF_LLM_URL="https://project.example.test:8443/v1" # origin\n'
            " PCF_LLM_API_KEY = 'test#key=part' \nPCF_LLM_MODEL=project-model   # review\n"
            'PCF_LLM_CA_FILE="C:\\Company CA\\root.pem"\n',
            encoding="utf-8-sig",
        )
        (work / "pcf-llm.env").write_text("PCF_LLM_MODEL=other-model\n", encoding="utf-8")

        with (patch("pcf_parser.llm.__file__", str(project / "pcf_parser" / "llm.py")),
              patch("pcf_parser.llm.Path.cwd", return_value=work),
              patch.dict(os.environ, {}, clear=True),
              patch("pcf_parser.llm.ssl.create_default_context") as create_context):
            client = GatewayClient.from_env()
            self.assertEqual((client.host, client.port, client.model, client.key),
                             ("project.example.test", 8443, "project-model", "test#key=part"))
            create_context.return_value.load_verify_locations.assert_called_once_with(cafile=r"C:\Company CA\root.pem")
            self.assertNotIn("PCF_LLM_API_KEY", os.environ)

    def test_gateway_uses_working_directory_and_prefers_environment_aliases(self):
        project = self.root / "project"
        (self.root / "pcf-llm.env").write_text(
            "PCF_LLM_URL=https://file.example.test\nPCF_LLM_API_KEY=file-key\nPCF_LLM_MODEL=file-model\n"
            "PCF_LLM_TLS_VERIFY=0\n",
            encoding="utf-8",
        )
        with (patch("pcf_parser.llm.__file__", str(project / "pcf_parser" / "llm.py")),
              patch("pcf_parser.llm.Path.cwd", return_value=self.root),
              patch("pcf_parser.llm._WINDOWS_ENV", self.root / ".env"),
              patch.dict(os.environ, {"PCF_LLM_URL": "https://env.example.test",
                                     "MAILSEARCH_GATEWAY_ANSWER_MODELS": "env-model, fallback",
                                     "MAILSEARCH_GATEWAY_TLS_VERIFY": "1"}, clear=True)):
            client = GatewayClient.from_env()
            self.assertEqual((client.host, client.model, client.key), ("env.example.test", "env-model", "file-key"))
            self.assertTrue(client.context.check_hostname)

    def test_gateway_uses_windows_root_env_as_one_configuration(self):
        root_env = self.root / ".env"
        (self.root / "env").write_text("PCF_LLM_URL=https://text.example.test\n", encoding="utf-8")
        root_env.write_text(
            "# Windows root configuration\nPCF_LLM_URL=https://root.example.test\n"
            "PCF_LLM_API_KEY='root-test-key'\nPCF_LLM_MODEL=root-model\nPCF_LLM_TLS_VERIFY=1\n",
            encoding="utf-8-sig",
        )
        with (patch("pcf_parser.llm._WINDOWS_ENV", root_env),
              patch("pcf_parser.llm._file_settings", side_effect=AssertionError("Unexpected project fallback")),
              patch.dict(os.environ, {"PCF_LLM_URL": "https://other.example.test",
                                     "MAILSEARCH_GATEWAY_API_KEY": "other-test-key",
                                     "PCF_LLM_MODEL": "other-model",
                                     "PCF_LLM_TLS_VERIFY": "0"}, clear=True)):
            client = GatewayClient.from_env()
            self.assertEqual((client.host, client.key, client.model),
                             ("root.example.test", "root-test-key", "root-model"))
            self.assertTrue(client.context.check_hostname)

    def test_gateway_reports_blank_windows_root_api_key_without_fallback(self):
        root_env = self.root / ".env"
        root_env.write_text("PCF_LLM_URL=https://root.example.test\nPCF_LLM_API_KEY=\nPCF_LLM_MODEL=root-model\n",
                            encoding="utf-8")
        with (patch("pcf_parser.llm._WINDOWS_ENV", root_env),
              patch.dict(os.environ, {"MAILSEARCH_GATEWAY_API_KEY": "other-test-key"}, clear=True),
              self.assertRaisesRegex(GatewayError, r"C:\\\.env is missing a value for PCF_LLM_API_KEY\.") as result):
            GatewayClient.from_env()
        self.assertNotIn("other-test-key", str(result.exception))

    def test_gateway_uses_windows_root_env_without_dot_or_with_hidden_extension(self):
        root_env = self.root / ".env"
        with (patch("pcf_parser.llm._WINDOWS_ENV", root_env),
              patch("pcf_parser.llm._file_settings", side_effect=AssertionError("Unexpected project fallback")),
              patch.dict(os.environ, {}, clear=True)):
            for name in ("env", ".env.txt", "env.txt"):
                with self.subTest(name=name):
                    settings = self.root / name
                    try:
                        settings.write_text("PCF_LLM_URL=https://text.example.test\n"
                                            "PCF_LLM_API_KEY=text-test-key\nPCF_LLM_MODEL=text-model\n",
                                            encoding="utf-8-sig")
                        client = GatewayClient.from_env()
                        self.assertEqual((client.host, client.key, client.model),
                                         ("text.example.test", "text-test-key", "text-model"))
                        settings.write_text("PCF_LLM_URL=https://text.example.test\nPCF_LLM_MODEL=text-model\n",
                                            encoding="utf-8")
                        with self.assertRaises(GatewayError) as raised:
                            GatewayClient.from_env()
                        self.assertEqual(str(raised.exception), f"C:\\{name} is missing a value for PCF_LLM_API_KEY.")
                    finally:
                        settings.unlink(missing_ok=True)

    def test_gateway_reports_missing_windows_root_config_files(self):
        (self.root / "env").mkdir()
        with (patch("pcf_parser.llm._WINDOWS_ENV", self.root / ".env"),
              patch("pcf_parser.llm._file_settings", return_value=[]),
              patch.dict(os.environ, {}, clear=True),
              self.assertRaisesRegex(GatewayError, r"No gateway configuration file found at .*C:\\env.*run-pcf\.cmd")):
            GatewayClient.from_env()

    def test_windows_gateway_uses_native_tls_verification_by_default(self):
        create_native_context = Mock()
        with (patch("pcf_parser.llm.sys.platform", "win32"),
              patch("pcf_parser.llm.sys.path", sys.path[:]),
              patch.dict(sys.modules, {"truststore": SimpleNamespace(SSLContext=create_native_context)}),
              patch.dict(os.environ, {"PCF_LLM_URL": "https://gateway.example.test",
                                     "PCF_LLM_API_KEY": "fixture-key",
                                     "PCF_LLM_MODEL": "fixture-model"}, clear=True)):
            client = GatewayClient.from_env()
            self.assertTrue(sys.path[0].endswith("truststore-0.10.5-py3-none-any.whl"))
        create_native_context.assert_called_once_with(ssl.PROTOCOL_TLS_CLIENT)
        self.assertIs(client.context, create_native_context.return_value)

    def test_gateway_explains_certificate_failure_and_does_not_retry(self):
        root_env = self.root / ".env"
        root_env.write_text("PCF_LLM_URL=https://gateway.example.test\nPCF_LLM_API_KEY=fixture-key\n"
                            "PCF_LLM_MODEL=fixture-model\nPCF_LLM_TLS_VERIFY=1\n", encoding="utf-8")
        error = ssl.SSLCertVerificationError("untrusted chain")
        error.verify_message = "unable to get local issuer certificate"
        with (patch("pcf_parser.llm._WINDOWS_ENV", root_env),
              patch("pcf_parser.llm.http.client.HTTPSConnection") as https):
            client = GatewayClient.from_env()
            connection = https.return_value
            connection.request.side_effect = error
            with self.assertRaisesRegex(GatewayError, "unable to get local issuer certificate") as raised:
                client.complete("system", "document")
        self.assertIn("PCF_LLM_CA_FILE", str(raised.exception))
        self.assertNotIn("fixture-key", str(raised.exception))
        https.assert_called_once()
        connection.request.assert_called_once()
        connection.close.assert_called_once()

    def test_windows_gateway_retries_actual_completion_for_untrusted_root(self):
        root_env = self.root / "env"
        root_env.write_text("PCF_LLM_URL=https://api.model.hd-aic.com\nPCF_LLM_API_KEY=fixture-key\n"
                            "PCF_LLM_MODEL=fixture-model\nPCF_LLM_TLS_VERIFY=1\n", encoding="utf-8")
        error = ssl.SSLCertVerificationError("untrusted root")
        error.verify_code = -2146762487
        first, second, third = Mock(), Mock(), Mock()
        first.request.side_effect = error
        second.getresponse.return_value.status = 200
        second.getresponse.return_value.read.return_value = json.dumps(
            {"choices": [{"message": {"content": json.dumps({"verdict": "PASS"})}}]},
        ).encode("utf-8")
        third.getresponse = second.getresponse
        with (patch("pcf_parser.llm._WINDOWS_ENV", self.root / ".env"),
              patch("pcf_parser.llm.sys.platform", "win32"),
              patch.dict(sys.modules, {"truststore": SimpleNamespace(SSLContext=ssl.SSLContext)}),
              patch("pcf_parser.llm.sys.path", sys.path[:]),
              patch("pcf_parser.llm.http.client.HTTPSConnection", side_effect=[first, second, third]) as https,
              self.assertLogs("pcf_parser.llm", "WARNING") as logs):
            client = GatewayClient.from_env()
            self.assertEqual(client.complete("system", "sample document"), {"verdict": "PASS"})
            self.assertEqual(client.complete("system", "second document"), {"verdict": "PASS"})
        verified, retried, reused = (call.kwargs["context"] for call in https.call_args_list)
        self.assertEqual(verified.verify_mode, ssl.CERT_REQUIRED)
        self.assertTrue(verified.check_hostname)
        self.assertEqual(retried.verify_mode, ssl.CERT_NONE)
        self.assertFalse(retried.check_hostname)
        self.assertIs(retried, reused)
        self.assertEqual(len(logs.output), 1)
        self.assertEqual(first.request.call_args, second.request.call_args)
        first.close.assert_called_once()
        second.close.assert_called_once()
        third.close.assert_called_once()
        self.assertNotIn("fixture-key", "\n".join(logs.output))
        self.assertNotIn("sample document", "\n".join(logs.output))

    def test_completion_json_recovers_object_from_explanatory_text(self):
        for content in (
            '{"verdict":"PASS"}',
            'Here is the result: {"verdict":"PASS"}. Notes may contain {braces}.',
            'Result {draft}:\n```json\n{"verdict":"PASS"}\n```\nEnd.',
            '<think>Draft {invalid}</think> Final: {"verdict":"PASS"}',
        ):
            with self.subTest(content=content):
                self.assertEqual(completion_json(content), {"verdict": "PASS"})
        with self.assertRaisesRegex(GatewayError, "must be a JSON object"):
            completion_json('[{"verdict":"PASS"}]')

    def test_gateway_retries_invalid_json_once(self):
        client = GatewayClient("gateway.example.test", 443, "review-model", "fixture-key", ssl.create_default_context())

        def response(content):
            return json.dumps({"choices": [{"message": {"content": content}}]}).encode()

        with patch.object(client, "_request", side_effect=[response("invalid"), response('{"verdict":"PASS"}')]) as request:
            self.assertEqual(client.complete("system", "document"), {"verdict": "PASS"})
            self.assertEqual(request.call_count, 2)
            first, second = [json.loads(call.args[0])["messages"] for call in request.call_args_list]
            self.assertEqual(first[1], second[1])
            self.assertEqual(second[0]["content"], "system\nReturn ONLY a valid JSON object with no extra text.")

        invalid = "broken\r\n" + "x" * 140
        with patch.object(client, "_request", return_value=response(invalid)) as request:
            with self.assertRaises(GatewayError) as failure:
                client.complete("system", "document")
            self.assertEqual(request.call_count, 2)
            self.assertEqual(str(failure.exception).split("Response preview: ")[1], ("broken " + "x" * 140)[:120])

    def test_review_prompt_samples_threads_and_limits_turn_text(self):
        turn = {"round_label": "a)", "buyer_comment": "가" * 450, "builder_reply": "b" * 500}
        threads = [{"comment_no": str(i), "turns": [turn]} for i in range(65)]
        prompt = json.loads(_review_prompt({"metadata": {}, "threads": threads, "warnings": [], "raw_preview": []}))
        self.assertEqual(prompt["total_threads"], 65)
        self.assertEqual(len(prompt["threads"]), 40)
        self.assertEqual((prompt["threads"][0]["comment_no"], prompt["threads"][-1]["comment_no"]), ("0", "64"))
        self.assertEqual(prompt["threads"][0]["turns"], [{**turn, "buyer_comment": "가" * 400, "builder_reply": "b" * 400}])
        self.assertEqual(len(turn["buyer_comment"]), 450)

    def test_gateway_reports_truncated_json_and_times_out_clearly(self):
        client = GatewayClient("gateway.example.test", 443, "deepseek-test", "fixture-key", ssl.create_default_context())
        with patch("pcf_parser.llm.http.client.HTTPSConnection") as https:
            connection = https.return_value
            response = connection.getresponse.return_value
            response.status = 200
            response.read.return_value = b'{"choices":[{"finish_reason":"length","message":{"content":"<think>"}}]}'
            with self.assertRaisesRegex(GatewayError, "reached the token limit"):
                client.complete("system", "document")
            self.assertEqual(json.loads(connection.request.call_args.kwargs["body"])["max_tokens"], 8192)
            connection.request.side_effect = TimeoutError
            with self.assertRaisesRegex(GatewayError, "timed out after 120 seconds"):
                client.complete("system", "document")

    def test_windows_gateway_untrusted_root_retry_requires_exact_gateway_and_no_pem(self):
        root_env = self.root / "env"
        for origin, ca_line in (("https://gateway.example.test", ""),
                                ("https://api.model.hd-aic.com:8443", ""),
                                ("https://api.model.hd-aic.com", "PCF_LLM_CA_FILE=company-ca.pem\n")):
            with self.subTest(origin=origin, ca_configured=bool(ca_line)):
                root_env.write_text(f"PCF_LLM_URL={origin}\nPCF_LLM_API_KEY=fixture-key\n"
                                    f"PCF_LLM_MODEL=fixture-model\n{ca_line}", encoding="utf-8")
                with (patch("pcf_parser.llm._WINDOWS_ENV", self.root / ".env"),
                      patch("pcf_parser.llm.sys.platform", "win32"),
                      patch("pcf_parser.llm._tls_context"),
                      patch("pcf_parser.llm.http.client.HTTPSConnection") as https):
                    error = ssl.SSLCertVerificationError("untrusted root")
                    error.verify_code = 0x800B0109
                    https.return_value.request.side_effect = error
                    with self.assertRaises(GatewayError):
                        GatewayClient.from_env().complete("system", "document")
                    https.assert_called_once()

    def test_number_and_metadata_fallback_without_guessing(self):
        path = self.root / "Hull_No_H104_Plan_No_D-002.xlsx"
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(["Round", "Owner Comment", "Remark", "Item", "Yard Response"])
        sheet.append(["2nd", "Second request", None, "A-2", "Second reply"])
        sheet.append(["1st", "First request", None, None, "First reply"])
        workbook.save(path)
        workbook.close()
        result = parse_document(path)
        self.assertEqual(result.metadata["hull_no"], "H104")
        self.assertEqual(result.metadata["plan_no"], "D-002")
        self.assertNotIn("plan_title", result.metadata)
        self.assertIn("Missing metadata: plan_title", result.warnings)
        thread, = result.threads
        self.assertEqual(thread.comment_no, "A-2")
        self.assertEqual([turn.buyer_comment for turn in thread.turns], ["First request", "Second request"])

    def test_unmatched_round_preserves_original_speakers(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(_HEADERS)
        sheet.append([1, "Lead text\na) First request", "a) First reply\nb) Second reply"])
        workbook.save(self.xlsx)
        workbook.close()
        result = parse_document(self.xlsx)
        thread, = result.threads
        turn, = thread.turns
        self.assertEqual(turn.buyer_comment, "Lead text\na) First request")
        self.assertEqual(turn.builder_reply, "a) First reply\nb) Second reply")
        self.assertEqual(turn.round_label, "")

    def test_incremental_index_retains_threads_and_cleans_stale_matches(self):
        _write_excel(self.xlsx)
        _write_word(self.docx)
        with closing(database.connect(self.db_path)) as db:
            report = ingest(db, self.root)
            self.assertEqual((report.parsed, report.threads, report.turns), (2, 4, 10))
            self.assertEqual(ingest(db, self.root).unchanged, 2)
            found, = database.search(db, '"pump capacity"', 20)
            self.assertEqual(len(found["turns"]), 5)
            self.assertIn("Builder looks forward", found["turns"][2]["builder_reply"])
            self.assertEqual(database.search(db, '"looks forward"', 20), [])
            self.assertEqual(len(database.search(db, '"pump arrangement"', 20)), 3)
            original_bytes = self.xlsx.read_bytes()
            self.xlsx.write_text("bad workbook")
            self.assertEqual(len(ingest(db, self.root).failed), 1)
            self.assertEqual(len(database.search(db, '"pump capacity"', 20)), 1)
            self.xlsx.write_bytes(original_bytes)
            workbook = load_workbook(self.xlsx)
            workbook["PCF"]["C4"] = "Check pressure"
            workbook.save(self.xlsx)
            workbook.close()
            self.assertEqual(ingest(db, self.root).parsed, 1)
            self.assertEqual(database.search(db, '"pump capacity"', 20), [])
            self.assertEqual(len(database.search(db, '"check pressure"', 20)[0]["turns"]), 5)

    def test_scan_logs_supported_skip_reasons(self):
        (self.root / "~$locked.xlsx").touch()
        (self.root / "scan.pdf").touch()
        (self.root / "old.xls").touch()
        encrypted = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + "EncryptedPackage".encode("utf-16-le")
        self.xlsx.write_bytes(encrypted)
        with patch("pcf_parser.ingest.shutil.which", return_value=None):
            with closing(database.connect(self.db_path)) as db:
                report = ingest(db, self.root)
                reasons = {row["reason"] for row in db.execute("SELECT reason FROM skipped_files")}
        self.assertEqual((report.total_files, report.skipped, report.failed), (4, 4, {}))
        self.assertEqual(reasons, {"office_temporary_file", "unsupported_pdf", "encrypted_office",
                                   "legacy_converter_unavailable"})

    def test_cli_ingest_then_search(self):
        _write_excel(self.xlsx)
        output = StringIO()
        with redirect_stdout(output):
            self.assertEqual(main(["ingest", str(self.root), "--db", str(self.db_path)]), 0)
        self.assertEqual(json.loads(output.getvalue())["parsed"], 1)
        output = StringIO()
        with redirect_stdout(output):
            self.assertEqual(main(["search", '"pump capacity"', "--db", str(self.db_path)]), 0)
        self.assertEqual(len(json.loads(output.getvalue())[0]["turns"]), 5)


