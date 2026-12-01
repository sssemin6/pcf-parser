from dataclasses import dataclass, field
from pathlib import Path
import re

from .models import Document, Thread, Turn
from .office import Cell, Table, read_excel, read_word


class ParseError(ValueError):
    pass


_METADATA = {
    "hull_no": r"hull\s*(?:no\.?|number)",
    "rev_no": r"rev(?:ision)?\.?\s*(?:no\.?|number)?",
    "ship_type": r"(?:ship|vessel)\s*type",
    "plan_title": r"(?:plan|drawing)\s*title",
    "plan_no": r"(?:plan|drawing)\s*(?:no\.?|number)",
    "comment_party": r"comment\s*party",
    "total": r"(?:number\s+of\s+)?total(?:\s+comments?)?",
    "open": r"(?:number\s+of\s+)?open(?:\s+comments?)?",
}
_COLUMN = {
    "number": r"(?:(?:comment|item)\s+)?(?:no\.?|number)|item|#",
    "buyer": r"(?:buyer|owner|class)(?:['’]s|s)?\s+comments?",
    "builder": r"(?:builder|yard)(?:['’]s|s)?\s+(?:repl(?:y|ies)|responses?)",
    "status": r"status|remarks?",
    "round": r"round(?:\s+no\.?)?|revision|rev\.?",
    "initial": r"(?:(?:reviewer|buyer|owner|class)(?:['’]s|s)?\s+)?initials?",
}
_ROUND_LABEL = r"[a-z]\)|\d{1,3}(?:st|nd|rd|th)\b\)?"
_ROUND = re.compile(rf"[ \t]*\(?(?P<label>{_ROUND_LABEL})[.\s:–-]*", re.I)
_NUMBER = re.compile(r"(?=[A-Za-z0-9./-]*[0-9])[A-Za-z0-9]+(?:[./-][A-Za-z0-9]+)*\.?\)?")
_REV_VALUE = re.compile(r"[A-Z0-9][A-Z0-9./-]*", re.I)
_RESERVED_NUMBERS = {"rev", "org", "no", "item", "total"}
_FOLLOW_UP = re.compile(r"^(?:the\s+)?(?:builder|yard)\s+(?:is\s+)?look(?:s|ing)?\s+forward\s+to\b", re.I)
_HULL_VALUE = r"[A-Z0-9]+(?:[ \t]*[./-][ \t]*[A-Z0-9]+)*"
_HULL_INLINE = re.compile(
    rf"\b(?P<label>{_METADATA['hull_no']})(?![\w.])"
    rf"(?:(?:\s*[:：]\s*|\s+)(?P<value>{_HULL_VALUE})\b)?", re.I,
)
_SHIP_LABEL_VALUE = re.compile(rf"{_METADATA['ship_type']}(?:\s*[:：]\s*|\s+)([^\s:：].*)", re.I)
_SHIP_DESCRIPTION = re.compile(
    r"(?<![A-Z])(?:CBM|M[³3]|DWT|TEU|CEU|GT)\b"
    r"|\b(?:LNG|LPG|VLCC|ULCC|PCTC|FPSO|FSRU|BULK|CONTAINER|CARRIER|TANKER|SHIP|VESSEL"
    r"|RO[ -]?RO|AFRAMAX|SUEZMAX|PANAMAX|CAPESIZE|HANDYMAX|HANDYSIZE|FERRY)\b",
    re.I,
)
_METADATA_LABEL = re.compile(rf"^(?:{'|'.join(_METADATA.values())})(?=\s|[:：]|$)", re.I)
_APPROVAL = {label.casefold(): label for label in ("Approved", "Approved with comments", "Not approved", "Noted")}
_CHECK = {"x", "✓", "✔", "☑", "☒", "√", "v", "o"}
_ADMIN = re.compile(
    r"(?:waiting\s+(?:(?:for|your|buyer['’]?s|builder['’]?s|owner['’]?s|class|the|final)\s+)*confirmation"
    r"|can\s+(?:the\s+)?builder\s+understand\s+that\s+(?:the|this)\s+comment\s+is\s+closed"
    r"|noted[,.\s]+(?:many\s+)?thanks?"
    r"|thank\s+you[,.!\s]+(?:confirmed|agreed)(?:\s*/\s*(?:confirmed|agreed))?)\s*[.!?]*",
    re.I,
)
_EMPTY = Cell()


def _normalize(text: str) -> str:
    return " ".join(text.split()).removesuffix(":").removesuffix("：").strip().casefold()


def _right_cell(cells: list[tuple[int, Cell]], position: int) -> Cell:
    edge, cell = cells[position]
    for column, neighbor in cells[position + 1:]:
        if neighbor.origin != cell.origin:
            return neighbor if column == edge + 1 else _EMPTY
        edge = column
    return _EMPTY


def _ship_description(lines: list[str]) -> str:
    for line in lines:
        text = line.strip()
        match = _SHIP_LABEL_VALUE.fullmatch(text)
        if match:
            return match[1]
        if _SHIP_DESCRIPTION.search(text) and not _METADATA_LABEL.match(text):
            return text
    return ""


def _comment_revision(row: dict[int, Cell], below: dict[int, Cell]) -> str:
    cells = sorted(row.items())
    for position, (column, cell) in enumerate(cells):
        if match := re.fullmatch(r"rev\.?\s*(?:[:：]\s*|\s+)([0-9]+)", cell.text, re.I):
            return match[1]
        if re.fullmatch(r"rev\.?", _normalize(cell.text), re.I):
            right = _right_cell(cells, position)
            for candidate in (right, below.get(column, _EMPTY)):
                if candidate.origin != cell.origin and candidate.text.isdecimal():
                    return candidate.text
    return ""


def _approval_choices(row: dict[int, Cell]) -> set[str]:
    choices = set()
    for cell in _row_cells(row, tuple(row)):
        text = _normalize(cell.text)
        for mark in _CHECK:
            if cell.checked is not False and (text.startswith(mark + " ") or text.endswith(" " + mark)):
                label = text.removeprefix(mark + " ").removesuffix(" " + mark)
                if label in _APPROVAL:
                    choices.add(_APPROVAL[label])
        if text not in _APPROVAL:
            continue
        span = [c for c, value in row.items() if value.origin == cell.origin]
        marks = [cell, row.get(min(span) - 1, _EMPTY), row.get(max(span) + 1, _EMPTY)]
        if any(mark.checked is True or (mark.checked is None and _normalize(mark.text) in _CHECK) for mark in marks):
            choices.add(_APPROVAL[text])
    return choices


def _count(text: str) -> int | None:
    if re.fullmatch(r"[0-9]+(?:\.0+)?", text):
        return int(text.split(".")[0])
    return None


def _metadata(table: Table, *, preserve_hull_spacing: bool = False) -> dict[str, str | int]:
    found: dict[str, str | int] = {}
    ship_fallback = ""
    approval_choices: set[str] = set()
    for index, row in sorted(table.rows.items()):
        if _headers(row):
            break
        below = table.rows.get(index + 1, {})
        if _headers(below):
            below = {}
        if revision := _comment_revision(row, below):
            found.setdefault("comment_rev", revision)
        approval_choices.update(_approval_choices(row))
        cells = list(sorted(row.items()))
        for position, (column, cell) in enumerate(cells):
            if not cell.text:
                continue
            text = cell.text.strip()
            hull = _HULL_INLINE.search(text)
            if hull:
                hull_value = hull["value"] or ""
                has_inline_value = any(char.isdigit() for char in hull_value)
                remainder = text[hull.end() if has_inline_value else hull.end("label"):]
                same_line, _, following_lines = remainder.partition("\n")
                description = following_lines.splitlines()
                if not has_inline_value and not same_line.strip(" \t\r:："):
                    neighbor_lines = _right_cell(cells, position).text.splitlines()
                    if neighbor_lines:
                        candidate = neighbor_lines[0].strip()
                        if re.fullmatch(_HULL_VALUE, candidate, re.I) and any(char.isdigit() for char in candidate):
                            hull_value = candidate
                            description.extend(neighbor_lines[1:])
                if any(char.isdigit() for char in hull_value):
                    value = hull_value if preserve_hull_spacing else re.sub(r"\s*([./-])\s*", r"\1", hull_value)
                    found.setdefault("hull_no", value)
                if not ship_fallback:
                    description.extend(
                        line for c in sorted(below) if c >= column and below[c].origin != cell.origin
                        for line in below[c].text.splitlines()
                    )
                    ship_fallback = _ship_description(description)
            for field_name, pattern in _METADATA.items():
                if field_name in found or field_name in {"hull_no", "approval_status"}:
                    continue
                match = re.fullmatch(rf"(?:{pattern})\s*[:：]\s*(.+)", text, re.I)
                is_label = re.fullmatch(pattern, _normalize(text))
                if field_name == "rev_no" and re.match(r"^rev\.?(?=\s*[:：]|\s+[0-9]|$)", text, re.I):
                    continue
                if not match and not is_label and field_name in {"total", "open"}:
                    match = re.fullmatch(rf"{pattern}(?:\s*=\s*|\s+)([0-9]+(?:\.0+)?)", text, re.I)
                if not match and not is_label and field_name == "rev_no":
                    match = re.fullmatch(rf"(?:{pattern})\s+([A-Z0-9][A-Z0-9./-]*)", text, re.I)
                if not match and not is_label and field_name == "ship_type":
                    match = _SHIP_LABEL_VALUE.fullmatch(text)
                if match:
                    value = match[1].strip()
                    if field_name not in {"total", "open"}:
                        found[field_name] = value
                    elif (count := _count(value)) is not None:
                        found[field_name] = count
                elif is_label:
                    neighbor = _right_cell(cells, position).text
                    if field_name == "rev_no":
                        lower_cell = below.get(column, _EMPTY)
                        candidates = [neighbor.strip()]
                        if lower_cell.origin != cell.origin:
                            candidates.append(lower_cell.text.strip())
                        for value in candidates:
                            normalized = _normalize(value)
                            if (_REV_VALUE.fullmatch(value) and not _METADATA_LABEL.match(value)
                                    and normalized != "date"
                                    and not any(re.fullmatch(header, normalized) for header in _COLUMN.values())):
                                found[field_name] = value
                                break
                    elif field_name in {"total", "open"}:
                        lower_cell = below.get(column, _EMPTY)
                        for value in (neighbor, lower_cell.text if lower_cell.origin != cell.origin else ""):
                            if (count := _count(value)) is not None:
                                found[field_name] = count
                                break
                    elif neighbor and not _METADATA_LABEL.match(neighbor.strip()):
                        found[field_name] = neighbor
    if ship_fallback:
        found.setdefault("ship_type", ship_fallback)
    if len(approval_choices) == 1:
        found["approval_status"] = approval_choices.pop()
    return found


def _comment_history(table: Table) -> list[dict]:
    history = []
    columns: dict[str, int] = {}
    for index, row in sorted(table.rows.items()):
        if _headers(row):
            break
        labels = {column: _normalize(cell.text) for column, cell in sorted(row.items())}
        refs = {}
        for column, label in labels.items():
            match = re.fullmatch(r"(buyer|builder)(?:['’]s)?\s+ref(?:erence)?\.?\s*(?:no\.?|number)", label)
            if match:
                refs.setdefault(match[1], column)
        if refs:
            columns = {f"{side}_ref_no": column for side, column in refs.items()}
            side = ""
            for column, label in labels.items():
                side = next((owner for owner, start in refs.items() if start == column), side)
                if label in {"buyer date", "builder date"}:
                    columns[f"{label.split()[0]}_date"] = column
                elif label == "date" and side:
                    columns.setdefault(f"{side}_date", column)
            continue
        if columns:
            values = {key: row.get(column, _EMPTY).text for key, column in columns.items()}
            if not any(values.values()) or any(_METADATA_LABEL.match(value) for value in values.values()):
                columns = {}
            elif any(values.get(f"{side}_ref_no") for side in ("buyer", "builder")):
                history.append({"source": table.name, "row": index + 1, **values})
    return history


def _path_metadata(path: Path) -> dict[str, str]:
    result = {}
    for part in (path.stem, *reversed(path.parent.parts)):
        for field_name in ("hull_no", "plan_no", "ship_type"):
            if field_name in result:
                continue
            if field_name == "ship_type":
                pattern = r"(?:ship|vessel)[ _-]*type[ _:=-]+([A-Za-z]+(?:[ -][A-Za-z]+)*)"
            else:
                label = "hull" if field_name == "hull_no" else "(?:plan|drawing)"
                pattern = rf"{label}(?:[ _-]*(?:no\.?|number))?[ _:=-]+([A-Z0-9]+(?:[.-][A-Z0-9]+)*)"
            match = re.search(rf"(?:^|[^\w]|_){pattern}(?=$|[^\w]|_)", part, re.I)
            if match and (field_name == "ship_type" or any(char.isdigit() for char in match[1])):
                result[field_name] = match[1]
    return result


def _headers(row: dict[int, Cell]) -> dict[str, tuple[int, ...]]:
    columns: dict[str, tuple[int, ...]] = {}
    for column, cell in sorted(row.items()):
        for role, pattern in _COLUMN.items():
            if role not in columns and re.fullmatch(pattern, _normalize(cell.text)):
                columns[role] = tuple(c for c in sorted(row) if row[c].origin == cell.origin)
    return columns if {"number", "buyer", "builder"} <= columns.keys() else {}


@dataclass
class _Part:
    label: str
    text: str
    has_image: bool = False
    attachments: tuple[str, ...] = ()


def _side_parts(cells: list[Cell], seen: set[object], *, split_columns: bool) -> list[_Part]:
    label = ""
    if split_columns and cells:
        first = cells[0]
        marker = _ROUND.fullmatch(first.text)
        if marker:
            label = marker["label"].casefold()
        cells = [Cell(origin=first.origin, has_image=first.has_image, attachments=first.attachments), *cells[1:]]
    contents = []
    for cell in cells:
        if cell.origin not in seen:
            seen.add(cell.origin)
            contents.append(cell)
    text = "\n".join(cell.text for cell in contents if cell.text)
    files = tuple(dict.fromkeys(name for cell in contents for name in cell.attachments))
    image = any(cell.has_image for cell in contents)
    return [_Part(label, text, image, files)] if text or image or files else []


def _row_cells(row: dict[int, Cell], columns: tuple[int, ...]) -> list[Cell]:
    return list({row[column].origin: row[column] for column in columns if column in row}.values())


def _field(row: dict[int, Cell], columns: dict[str, tuple[int, ...]], role: str) -> str:
    return " ".join(cell.text for cell in _row_cells(row, columns.get(role, ())) if cell.text)


def _round_key(label: str) -> tuple[str, int]:
    label = label.strip().lower()
    match = _ROUND.fullmatch(label)
    if match:
        token = match["label"]
        if token[0].isdigit():
            return "number", int(re.match(r"\d+", token)[0])
        return "letter", ord(token[0])
    return label, 0


def _join_parts(buyer: list[_Part], builder: list[_Part]) -> list[tuple[_Part | None, _Part | None]]:
    pairs: list[tuple[_Part | None, _Part | None]] = []
    remaining = list(builder)
    for left in buyer:
        position = next((i for i, right in enumerate(remaining)
                         if _round_key(left.label) == _round_key(right.label)), None)
        pairs.append((left, remaining.pop(position) if position is not None else None))
    one_side_is_unlabeled = not (any(part.label for part in buyer) and any(part.label for part in builder))
    if len(buyer) == len(builder) and one_side_is_unlabeled:
        for index, (left, matched) in enumerate(pairs):
            if matched is None and remaining:
                pairs[index] = (left, remaining.pop(0))
    pairs.extend((None, right) for right in remaining)
    return pairs


def _with_tags(part: _Part | None) -> str:
    if part is None:
        return ""
    tags = [f"[FILE_ATTACHED: {filename}]" for filename in part.attachments]
    if part.has_image:
        tags.insert(0, "[IMAGE_ATTACHED]")
    return "\n".join(filter(None, [part.text, *tags]))


@dataclass
class _ThreadState:
    thread: Thread
    seen: set[object] = field(default_factory=set)
    turns_by_round: dict[tuple[str, int], list[Turn]] = field(default_factory=dict)
    number_origin: object = None

    def _add_turn(self, turn: Turn) -> None:
        key = _round_key(turn.round_label)
        if turn.round_label:
            same_round = self.turns_by_round.setdefault(key, [])
            for previous in same_round:
                if (previous.buyer_comment and turn.buyer_comment) or (previous.builder_reply and turn.builder_reply):
                    continue
                previous.buyer_comment = previous.buyer_comment or turn.buyer_comment
                previous.builder_reply = previous.builder_reply or turn.builder_reply
                previous.has_image = previous.has_image or turn.has_image
                previous.attachments = tuple(dict.fromkeys(previous.attachments + turn.attachments))
                return
            same_round.append(turn)
        self.thread.turns.append(turn)

    def add(self, buyer: list[Cell], builder: list[Cell], round_label: str, *,
            buyer_split: bool, builder_split: bool) -> tuple[bool, bool]:
        left_parts = _side_parts(buyer, self.seen, split_columns=buyer_split)
        right_parts = _side_parts(builder, self.seen, split_columns=builder_split)
        pairs = _join_parts(left_parts, right_parts)
        for left, right in pairs:
            label = (left and left.label) or (right and right.label) or round_label
            image = bool((left and left.has_image) or (right and right.has_image))
            files = tuple(dict.fromkeys((left.attachments if left else ()) + (right.attachments if right else ())))
            self._add_turn(Turn(label, _with_tags(left), _with_tags(right), image, files))
        return bool(pairs), bool(left_parts and right_parts and any(left is None or right is None for left, right in pairs))


def _has_subcolumn(row: dict[int, Cell], columns: tuple[int, ...]) -> bool:
    if len(columns) < 2 or (left := row.get(columns[0])) is None:
        return False
    # A round label can span several columns, but it must leave room for a separate body cell.
    return any(column not in row or row[column].origin != left.origin for column in columns[1:])


def _round_subcolumns(table: Table) -> dict[int, set[str]]:
    layouts: dict[int, set[str]] = {}
    headers = {}
    for index, row in sorted(table.rows.items()):
        if new_headers := _headers(row):
            headers = new_headers
            roles: set[str] = set()
            layouts[index] = roles
            continue
        for role in ("buyer", "builder"):
            columns = headers.get(role, ())
            if _has_subcolumn(row, columns) and _ROUND.fullmatch(row[columns[0]].text):
                roles.add(role)
    return layouts


def _word_number_cell(table: Table, index: int, column: int) -> Cell:
    origin = table.merge_origins.get((index, column))
    if origin is not None:
        end_row, end_column = table.merge_ranges[origin]
        if origin[1] == column and origin[0] <= index <= end_row and column <= end_column:
            return table.rows[origin[0]][column]
        return _EMPTY
    cell = table.rows[index].get(column, _EMPTY)
    return cell if cell.origin == (index, column) else _EMPTY


def _parse_table(table: Table, *, strict_number_span: bool) -> tuple[list[Thread], list[str], str, list[dict]]:
    threads: list[Thread] = []
    warnings = []
    columns: dict[str, tuple[int, ...]] = {}
    current: _ThreadState | None = None
    party = ""
    unassigned: list[dict] = []
    revision = ""
    assigned_numbers: set[tuple[str, str]] = set()
    seen_word_cells: set[object] = set()
    word_threads: dict[object, _ThreadState] = {}
    round_subcolumns = _round_subcolumns(table)
    round_roles: set[str] = set()
    for index, row in sorted(table.rows.items()):
        first_text = next((cell.text for _, cell in sorted(row.items()) if cell.text), "")
        if not columns or re.match(r"^rev\.?(?:\s|:|$)", first_text, re.I):
            if new_revision := _comment_revision(row, {}):
                if new_revision != revision:
                    current = None
                    revision = new_revision
                continue
        headers = _headers(row)
        if headers:
            columns = headers
            round_roles = round_subcolumns[index]
            if strict_number_span:
                current = None
            party = "Class" if _normalize(_field(row, columns, "buyer")).startswith("class") else "Buyer"
            continue
        if not columns:
            continue

        number_cells = (_word_number_cell(table, index, columns["number"][0]),) if strict_number_span else (
            _row_cells(row, columns["number"])
        )
        number = " ".join(cell.text or cell.number_label for cell in number_cells if cell.text or cell.number_label)
        if _normalize(number).rstrip(". )") in _RESERVED_NUMBERS:
            current = None
            continue
        number_origin = number_cells[0].origin if number_cells else None
        buyer = _row_cells(row, columns["buyer"])
        builder = _row_cells(row, columns["builder"])
        status = _field(row, columns, "status")
        shared_round = _ROUND.fullmatch(_field(row, columns, "round"))
        round_label = shared_round["label"].casefold() if shared_round else ""
        buyer_split = "buyer" in round_roles and _has_subcolumn(row, columns["buyer"])
        builder_split = "builder" in round_roles and _has_subcolumn(row, columns["builder"])
        reason = "comment number missing"
        if _NUMBER.fullmatch(number):
            if current is None or current.number_origin != number_origin:
                current = word_threads.get(number_origin) if strict_number_span else None
                if current is None:
                    thread = Thread(number, table.name)
                    current = _ThreadState(thread, seen=seen_word_cells if strict_number_span else set(),
                                           number_origin=number_origin)
                    if strict_number_span:
                        word_threads[number_origin] = current
                    threads.append(thread)
        elif number:
            current = None
            reason = "invalid comment number"
        elif strict_number_span:
            current = None
        if current is None:
            seen = seen_word_cells if strict_number_span else set()
            left = _side_parts(buyer, seen, split_columns=buyer_split)
            right = _side_parts(builder, seen, split_columns=builder_split)
            if left or right:
                block_origin = table.merge_origins.get((index, columns["number"][0]))
                if strict_number_span and block_origin is not None and not number:
                    reason = "unnumbered merged comment block"
                warnings.append(f"{table.name}, row {index + 1}: {reason}")
                unassigned.append({"source": table.name, "row": index + 1, "reason": reason,
                                   "buyer_comment": left[0].text if left else "",
                                   "builder_reply": right[0].text if right else "",
                                   "has_image": any(part.has_image for part in left + right),
                                   "attachments": list(dict.fromkeys(name for part in left + right
                                                                      for name in part.attachments))})
                if strict_number_span:
                    start, end = index, index
                    if block_origin is not None:
                        start = block_origin[0]
                        end = table.merge_ranges[block_origin][0]
                    unassigned[-1].update(block_start_row=start + 1, block_end_row=end + 1)
            continue
        if status:
            current.thread.raw_status = status
        if not current.thread.reviewer_initial:
            current.thread.reviewer_initial = _field(row, columns, "initial")
        has_payload, ambiguous = current.add(buyer, builder, round_label, buyer_split=buyer_split,
                                             builder_split=builder_split)
        if has_payload:
            key = revision, current.thread.comment_no.casefold()
            if not current.thread.source_rows and key in assigned_numbers:
                warnings.append(f"{table.name}, row {index + 1}: duplicate comment number {current.thread.comment_no}"
                                + (f" in REV {revision}" if revision else ""))
            assigned_numbers.add(key)
            current.thread.source_rows.append(index + 1)
        if ambiguous:
            warnings.append(f"{table.name}, row {index + 1}: ambiguous rounds for comment {current.thread.comment_no}")
    for thread in threads:
        families = {_round_key(turn.round_label)[0] for turn in thread.turns}
        if families in ({"number"}, {"letter"}):
            thread.turns.sort(key=lambda turn: _round_key(turn.round_label)[1])
    return [thread for thread in threads if thread.turns], warnings, party, unassigned


def _raw_preview(tables: list[Table], accepted: list[Table]) -> list[dict]:
    preview = []
    preferred = {table.name: table for table in tables[:1] + accepted + tables}
    for table in list(preferred.values())[:5]:
        remaining = 35
        rows = []
        ordered = sorted(table.rows.items())
        header_start = next((i for i, (_, row) in enumerate(ordered) if _headers(row)), None)
        head = ordered[:6]
        body = ordered[header_start:header_start + 8] if header_start is not None else ordered[6:12]
        for index, row in dict(head + body).items():
            cells = []
            columns = tuple(sorted(row)[:20])
            for cell in _row_cells(row, columns):
                if not (cell.text or cell.has_image or cell.attachments or cell.checked is not None):
                    continue
                span = [column + 1 for column in columns if row[column].origin == cell.origin]
                cells.append({"columns": span, "text": cell.text[:160], "has_image": cell.has_image,
                              "attachments": [name[:80] for name in cell.attachments[:3]]})
                if cell.checked is not None:
                    cells[-1]["checked"] = cell.checked
                remaining -= 1
                if not remaining:
                    break
            if cells:
                rows.append({"row": index + 1, "cells": cells})
            if not remaining:
                break
        preview.append({"source": table.name[:150], "rows": rows})
    return preview


def parse_document(path: Path, original_path: Path | None = None, *, include_preview: bool = False) -> Document:
    file_type = path.suffix.lower()
    if file_type == ".xlsx":
        tables = read_excel(path)
    elif file_type == ".docx":
        tables = read_word(path)
    else:
        raise ParseError(f"Unsupported document format: {file_type}")

    threads: list[Thread] = []
    warnings = []
    parties = set()
    accepted_tables = []
    unassigned = []
    for table in tables:
        parsed, table_warnings, party, table_unassigned = _parse_table(table, strict_number_span=file_type == ".docx")
        warnings.extend(table.warnings)
        unassigned.extend(table_unassigned)
        if parsed:
            threads.extend(parsed)
            accepted_tables.append(table)
            parties.add(party)
        if party:
            warnings.extend(table_warnings)
    if not threads:
        message = "No comment threads found in a table with recognized headers"
        if not include_preview:
            raise ParseError(message)
        warnings.append(message)

    metadata: dict[str, str | int] = {}
    if file_type == ".xlsx":
        names = {table.name for table in accepted_tables}
        metadata_sources = accepted_tables + [table for table in tables if table.name not in names]
    else:
        metadata_sources = tables[:1]
    for table in metadata_sources:
        for key, value in _metadata(table, preserve_hull_spacing=file_type == ".docx").items():
            metadata.setdefault(key, value)
    if file_type == ".docx":
        # Prefer the latest explicitly labelled comment revision across the Word tables.
        for table in tables[1:]:
            if revision := _metadata(table).get("comment_rev"):
                metadata["comment_rev"] = revision
    for key, value in _path_metadata(original_path or path).items():
        metadata.setdefault(key, value)
    if "comment_party" in metadata:
        party = _normalize(metadata["comment_party"])
        if party in {"owner", "buyer", "class"}:
            metadata["comment_party"] = "Class" if party == "class" else "Buyer"
    elif len(parties) == 1:
        metadata["comment_party"] = parties.pop()
    for key in ("hull_no", "plan_title"):
        if not metadata.get(key):
            warnings.append(f"Missing metadata: {key}")
    return Document(metadata, threads, warnings, _raw_preview(tables, accepted_tables) if include_preview else [],
                    unassigned, [entry for table in tables for entry in _comment_history(table)])


def search_text(thread: Thread) -> str:
    passages = []
    for turn in thread.turns:
        if not turn.buyer_comment and _FOLLOW_UP.match(turn.builder_reply):
            continue
        for text in (turn.buyer_comment, turn.builder_reply):
            passages.extend(line for line in text.splitlines() if line.strip() and not _ADMIN.fullmatch(line.strip()))
    return "\n".join(passages)


