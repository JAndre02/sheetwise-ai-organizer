"""Read-only, anonymous inspection of XLSX structure and schema coverage."""

from collections import Counter
from dataclasses import dataclass
from datetime import date, datetime, time
from hashlib import sha256
from io import BytesIO
import json
from math import isfinite
from pathlib import Path, PurePosixPath
import posixpath
import re
import stat
from time import perf_counter
from typing import BinaryIO
from urllib.parse import unquote, urlsplit
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile
from zlib import error as ZlibError

from openpyxl.styles.numbers import BUILTIN_FORMATS, is_date_format, is_timedelta_format
from openpyxl.utils.cell import column_index_from_string, range_boundaries
from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH, from_excel

from .workbook_limits import (
    EXPORT_UNSUPPORTED_PARTS,
    MAX_PROCESSING_FILE_BYTES,
    MAX_PROCESSING_PACKAGE_BYTES,
    MAX_PROCESSING_WORKSHEET_AREA,
)


MAX_FILE_BYTES = 64_000_000
MAX_UNCOMPRESSED_BYTES = 256_000_000
MAX_XML_BYTES = 16_000_000
MAX_MEMBERS = 4096
MAX_SHEETS = 128
MAX_CELLS = 500_000
MAX_SCHEMA_BYTES = 1_000_000
MAX_SCHEMA_CHECK_WORK = 2_000_000
MAX_REPORTED_IMAGE_PLACEMENTS = 10_000
MAX_ROW = 1_048_576
MAX_COLUMN = 16_384

_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_STRICT_MAIN = "http://purl.oclc.org/ooxml/spreadsheetml/main"
_DOC_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_STRICT_REL = "http://purl.oclc.org/ooxml/officeDocument/relationships"
_PKG_REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"
_TYPES = "{http://schemas.openxmlformats.org/package/2006/content-types}"
_DRAWING = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
_STRICT_DRAWING = "http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing"
_BLIP_TAGS = {"{http://schemas.openxmlformats.org/drawingml/2006/main}blip",
              "{http://purl.oclc.org/ooxml/drawingml/main}blip"}
_CELL_REF = re.compile(r"([A-Z]{1,3})([1-9][0-9]{0,6})")
_RANGE_REF = re.compile(r"[A-Z]{1,3}[1-9][0-9]{0,6}(?::[A-Z]{1,3}[1-9][0-9]{0,6})?")
_FIELD_TYPES = {"date", "number", "text"}


class _InspectionError(Exception):
    """An inspection failure with a fixed, publishable reason code."""


class _NoDtdTree(ET.TreeBuilder):
    def doctype(self, name, pubid, system):
        raise _InspectionError("XML_DTD_UNSUPPORTED")


def _regular_size(path: Path) -> int:
    info = path.stat()
    if not stat.S_ISREG(info.st_mode):
        raise _InspectionError("INPUT_NOT_REGULAR_FILE")
    return info.st_size


def _hash_file(stream: BinaryIO) -> tuple[int, str]:
    digest, size = sha256(), 0
    while chunk := stream.read(1_048_576):
        size += len(chunk)
        if size > MAX_FILE_BYTES:
            raise _InspectionError("FILE_SIZE_LIMIT")
        digest.update(chunk)
    return size, digest.hexdigest()


def _namespace(root: ET.Element, name: str, namespaces: tuple[str, ...]) -> str:
    for ns in namespaces:
        if root.tag == f"{{{ns}}}{name}":
            return f"{{{ns}}}"
    raise _InspectionError("UNRECOGNIZED_XML_STRUCTURE")


def _rel_id(element: ET.Element, key: str = "id") -> str | None:
    return element.get(f"{{{_DOC_REL}}}{key}") or element.get(f"{{{_STRICT_REL}}}{key}")


@dataclass(frozen=True)
class _Relationship:
    kind: str
    target: str | None
    external: bool


class _Package:
    def __init__(self, archive: ZipFile):
        self.archive = archive
        entries = archive.infolist()
        if len(entries) > MAX_MEMBERS:
            raise _InspectionError("PACKAGE_MEMBER_LIMIT")
        self.expanded_size = sum(entry.file_size for entry in entries)
        if self.expanded_size > MAX_UNCOMPRESSED_BYTES:
            raise _InspectionError("PACKAGE_SIZE_LIMIT")
        self.members = {entry.filename: entry for entry in entries if not entry.is_dir()}
        if len(self.members) != sum(not entry.is_dir() for entry in entries):
            raise _InspectionError("AMBIGUOUS_PACKAGE_MEMBERS")
        if any(name.startswith("/") or "\\" in name or ":" in name or ".." in name.split("/")
               for name in self.members):
            raise _InspectionError("INVALID_PACKAGE_MEMBER_PATH")
        self.defaults: dict[str, str] = {}
        self.overrides: dict[str, str] = {}
        self.related_images: set[str] = set()
        types = self.xml("[Content_Types].xml")
        if types.tag != _TYPES + "Types":
            raise _InspectionError("UNRECOGNIZED_XML_STRUCTURE")
        self.defaults = {e.attrib["Extension"].lower(): e.attrib["ContentType"].lower()
                         for e in types.findall(_TYPES + "Default")}
        self.overrides = {e.attrib["PartName"].lstrip("/"): e.attrib["ContentType"].lower()
                          for e in types.findall(_TYPES + "Override")}
        self.relationships: dict[str, dict[str, _Relationship]] = {}
        for part in self.members:
            path = PurePosixPath(part)
            if path.parent.name == "_rels" and part.endswith(".rels"):
                source = "" if part == "_rels/.rels" else str(path.parent.parent / path.name[:-5])
                self.relationships[source] = self._relationships(source, part)
        self.related_images = {
            link.target for group in self.relationships.values() for link in group.values()
            if link.kind == "image" and link.target is not None
        }

    def content_type(self, part: str) -> str:
        return self.overrides.get(part, self.defaults.get(PurePosixPath(part).suffix[1:].lower(), ""))

    def xml(self, part: str) -> ET.Element:
        member = self.members.get(part)
        if member is None or not part.lower().endswith((".xml", ".rels")):
            raise _InspectionError("MISSING_OR_INVALID_XML_PART")
        if part in self.related_images or self.content_type(part).startswith("image/"):
            raise _InspectionError("MISSING_OR_INVALID_XML_PART")
        if member.file_size > MAX_XML_BYTES:
            raise _InspectionError("XML_PART_SIZE_LIMIT")
        with self.archive.open(member) as stream:
            data = stream.read(MAX_XML_BYTES + 1)
        if len(data) > MAX_XML_BYTES:
            raise _InspectionError("XML_PART_SIZE_LIMIT")
        return ET.fromstring(data, parser=ET.XMLParser(target=_NoDtdTree()))

    def _relationships(self, source: str, part: str) -> dict[str, _Relationship]:
        root = self.xml(part)
        if root.tag != _PKG_REL + "Relationships":
            raise _InspectionError("UNRECOGNIZED_XML_STRUCTURE")
        result = {}
        for link in root.findall(_PKG_REL + "Relationship"):
            identifier = link.attrib["Id"]
            if identifier in result:
                raise _InspectionError("AMBIGUOUS_PACKAGE_RELATIONSHIP")
            kind = link.attrib["Type"].rsplit("/", 1)[-1].lower()
            external = link.get("TargetMode", "").lower() == "external"
            target = None if external else self._target(source, link.attrib["Target"])
            result[identifier] = _Relationship(kind, target, external)
        return result

    def _target(self, source: str, target: str) -> str | None:
        uri = urlsplit(target)
        if uri.netloc or uri.scheme or uri.query or uri.fragment or not uri.path:
            return None
        path = unquote(uri.path, errors="strict")
        if (path.count("/") != uri.path.count("/") or any(char in path for char in "\\:\x00")
                or any(part == ".." and raw != ".." for raw, part in zip(uri.path.split("/"), path.split("/")))):
            return None
        parent = posixpath.dirname(source)
        components = parent.split("/") if parent and not path.startswith("/") else []
        for part in path.split("/"):
            if part == "..":
                if not components:
                    return None
                components.pop()
            elif part and part != ".":
                components.append(part)
        normalized = "/".join(components)
        return normalized if normalized in self.members else None

    def links(self, source: str) -> dict[str, _Relationship]:
        return self.relationships.get(source, {})

    def linked_part(self, source: str, kind: str) -> str | None:
        matches = [link for link in self.links(source).values() if link.kind == kind]
        if len(matches) > 1 or (matches and matches[0].target is None):
            raise _InspectionError("MISSING_OR_AMBIGUOUS_PACKAGE_PART")
        return matches[0].target if matches else None


def _column(value: str) -> int:
    if not isinstance(value, str) or re.fullmatch(r"[A-Za-z]{1,3}", value) is None:
        raise ValueError("Invalid column")
    column = column_index_from_string(value)
    if column > MAX_COLUMN:
        raise ValueError("Column out of bounds")
    return column


def _row(value: int | str) -> int:
    if type(value) is not int and (not isinstance(value, str) or not re.fullmatch(r"[1-9][0-9]{0,6}", value)):
        raise ValueError("Invalid row")
    row = int(value)
    if not 1 <= row <= MAX_ROW:
        raise ValueError("Row out of bounds")
    return row


def _range_extents(ref: str) -> tuple[int, int]:
    if not _RANGE_REF.fullmatch(ref):
        raise ValueError("Invalid range")
    first_col, first_row, last_col, last_row = range_boundaries(ref)
    if not (first_col <= last_col <= MAX_COLUMN and first_row <= last_row <= MAX_ROW):
        raise ValueError("Range out of bounds")
    return last_row, last_col


@dataclass(frozen=True)
class _Layout:
    header_row: int
    headers: dict[int, str]


@dataclass(frozen=True)
class _Table:
    start: int
    last_column: int
    fields: dict[int, dict]
    unique_key: int
    conditional: list[tuple[int, object, int]]
    date_pairs: list[tuple[int, int]]
    layout: _Layout | None


@dataclass(frozen=True)
class _Overview:
    name: str
    start: int
    name_column: int
    reported_column: int
    targets: set[str]
    layout: _Layout | None


@dataclass(frozen=True)
class _Schema:
    tables: dict[str, _Table]
    overview: _Overview | None


def _normalize_header(text: str) -> str:
    return " ".join(text.casefold().split())


def _layout(config: dict, start: int, required: set[int], last: int = MAX_COLUMN) -> _Layout | None:
    raw = config.get("layout")
    if raw is None:
        return None
    header_row = _row(raw["header_row"])
    headers = {}
    for letter, label in raw["headers"].items():
        column = _column(letter)
        if column in headers or column > last or not isinstance(label, str) or not _normalize_header(label):
            raise ValueError("Invalid header expectation")
        headers[column] = _normalize_header(label)
    if not headers or not required <= headers.keys() or header_row >= start:
        raise ValueError("Incomplete header expectations")
    return _Layout(header_row, headers)


def _table(config: dict) -> _Table:
    last = _column(config["last_column"])
    fields = {_column(column): rule for column, rule in config["fields"].items()}
    for column, rule in fields.items():
        if (column > last or rule["type"] not in _FIELD_TYPES
                or ("required" in rule and not isinstance(rule["required"], bool))
                or ("positive" in rule and not isinstance(rule["positive"], bool))
                or ("allowed" in rule and not isinstance(rule["allowed"], list))):
            raise ValueError("Unsupported field rule")
    unique_key = _column(config["unique_key"])
    structural_columns = set(fields) | {unique_key}
    conditional = []
    conditional_rules = config.get("conditional_rules", [])
    date_rules = config.get("date_order_rules", [])
    if not isinstance(conditional_rules, list) or not isinstance(date_rules, list):
        raise ValueError("Invalid rule lists")
    for rule in conditional_rules:
        groups = [rule.get("required_columns", []), rule.get("empty_columns", [])]
        if any(not isinstance(group, list) for group in groups):
            raise ValueError("Invalid conditional rule")
        targets = [_column(column) for group in groups for column in group]
        trigger = _column(rule["when_column"])
        if max((trigger, *targets)) > last:
            raise ValueError("Conditional rule outside the table")
        structural_columns.update((trigger, *targets))
        conditional.append((trigger, rule["equals"], len(targets)))
    pairs = [(_column(rule["earlier_column"]), _column(rule["later_column"])) for rule in date_rules]
    if unique_key > last or any(max(pair) > last for pair in pairs):
        raise ValueError("Rule outside the table")
    for pair in pairs:
        structural_columns.update(pair)
    start = _row(config["start_row"])
    return _Table(start, last, fields, unique_key, conditional, pairs,
                  _layout(config, start, structural_columns, last))


def _read_schema(path: Path) -> tuple[_Schema | None, str | None]:
    try:
        if _regular_size(path) > MAX_SCHEMA_BYTES:
            return None, "SCHEMA_SIZE_LIMIT"
        with path.open("rb") as stream:
            content = stream.read(MAX_SCHEMA_BYTES + 1)
    except (OSError, _InspectionError):
        return None, "SCHEMA_UNAVAILABLE"
    return _parse_schema(content)


def _parse_schema(content: bytes | None) -> tuple[_Schema | None, str | None]:
    if content is None:
        return None, "SCHEMA_UNAVAILABLE"
    if len(content) > MAX_SCHEMA_BYTES:
        return None, "SCHEMA_SIZE_LIMIT"
    try:
        config = json.loads(content)
        if not isinstance(config["schema_version"], str) or not isinstance(config["sheets"], dict):
            raise ValueError("Invalid schema")
        tables = {name: _table(table) for name, table in config["sheets"].items()}
        overview = None
        raw = config.get("overview")
        if raw is not None and not isinstance(raw, dict):
            raise ValueError("Invalid overview rule")
        if raw:
            name, targets = raw["sheet"], raw["targets"]
            if (not isinstance(name, str) or not isinstance(targets, list)
                    or any(not isinstance(target, str) for target in targets)):
                raise ValueError("Invalid overview rule")
            start, name_column, reported_column = (
                _row(raw["start_row"]), _column(raw["sheet_column"]), _column(raw["reported_column"])
            )
            overview = _Overview(name, start, name_column, reported_column, set(targets),
                                 _layout(raw, start, {name_column, reported_column}))
        return _Schema(tables, overview), None
    except (ValueError, KeyError, TypeError, AttributeError, RecursionError):
        return None, "SCHEMA_INVALID_OR_UNSUPPORTED"


def _rich_text(element: ET.Element, ns: str) -> str:
    direct = element.findtext(ns + "t", "")
    return direct + "".join(run.findtext(ns + "t", "") for run in element.findall(ns + "r"))


def _shared_strings(package: _Package, workbook: str) -> list[str]:
    if (part := package.linked_part(workbook, "sharedstrings")) is None:
        return []
    root = package.xml(part)
    ns = _namespace(root, "sst", (_MAIN, _STRICT_MAIN))
    return [_rich_text(item, ns) for item in root.findall(ns + "si")]


def _number_styles(package: _Package, workbook: str) -> list[str]:
    if (part := package.linked_part(workbook, "styles")) is None:
        return ["number"]
    styles = package.xml(part)
    ns = _namespace(styles, "styleSheet", (_MAIN, _STRICT_MAIN))
    formats = {int(e.attrib["numFmtId"]): e.attrib["formatCode"]
               for e in styles.findall(f"{ns}numFmts/{ns}numFmt")}
    kinds = []
    for style in styles.findall(f"{ns}cellXfs/{ns}xf"):
        identifier = int(style.get("numFmtId", "0"))
        code = formats.get(identifier, BUILTIN_FORMATS.get(identifier))
        if code is None or len(code) > 4096:
            kinds.append("other")
        elif is_timedelta_format(code):
            kinds.append("time_or_duration")
        else:
            kinds.append("date" if is_date_format(code) else "number")
    return kinds or ["number"]


@dataclass(frozen=True)
class _Cell:
    kind: str
    value: str | float | bool | None = None


def _is_iso_date(value: str) -> bool:
    try:
        datetime.fromisoformat(value)
        return True
    except ValueError:
        return False


def _read_cell(element: ET.Element, ns: str, strings: list[str], styles: list[str], epoch: datetime) -> _Cell | None:
    if element.find(ns + "f") is not None:
        return _Cell("formula")
    raw = element.findtext(ns + "v")
    cell_type = element.get("t", "n")
    if cell_type == "inlineStr" and (inline := element.find(ns + "is")) is not None:
        raw = _rich_text(inline, ns)
    if raw is None or raw == "":
        return None
    if cell_type == "s":
        index = int(raw)
        if not 0 <= index < len(strings):
            raise ValueError("Invalid shared string index")
        raw = strings[index]
    if cell_type in {"s", "str", "inlineStr"}:
        return _Cell("text", raw) if raw else None
    if cell_type == "e":
        return _Cell("error")
    if cell_type == "b":
        return _Cell("boolean", raw == "1") if raw in {"0", "1"} else _Cell("other")
    if cell_type == "d":
        if _is_iso_date(raw):
            return _Cell("date")
        try:
            time.fromisoformat(raw)
        except ValueError:
            return _Cell("other")
        return _Cell("time_or_duration")
    if cell_type == "n":
        style = int(element.get("s", "0"))
        if not 0 <= style < len(styles):
            raise ValueError("Invalid style index")
        try:
            number = float(raw)
            if not isfinite(number):
                return _Cell("other")
            kind = styles[style]
            if kind == "date":
                converted = from_excel(number, epoch)
                return _Cell("date" if isinstance(converted, date) else "time_or_duration")
            return _Cell(kind, number if kind == "number" else None)
        except (ValueError, OverflowError):
            return _Cell("other")
    return _Cell("other")


@dataclass
class _Sheet:
    summary: dict
    data_rows: dict[int, dict[int, _Cell]]
    overview_rows: dict[int, dict[int, _Cell]]
    header_cells: dict[tuple[int, int], _Cell]
    drawing_parts: set[str]
    unmeasured_drawings: bool


def _read_sheet(
    package: _Package, part: str, index: int, visibility: str, strings: list[str], styles: list[str],
    epoch: datetime, table: _Table | None, overview: _Overview | None, remaining_cells: int,
) -> _Sheet:
    root = package.xml(part)
    ns = _namespace(root, "worksheet", (_MAIN, _STRICT_MAIN))
    sheet_data = root.find(ns + "sheetData")
    if sheet_data is None:
        raise ValueError("Missing worksheet data")
    dimensions, types, caches = [0, 0], Counter(), Counter()
    data_rows, overview_rows, header_cells = {}, {}, {}
    layouts = [section.layout for section in (table, overview) if section and section.layout]
    row_number = cell_records = 0
    for row in sheet_data.findall(ns + "row"):
        cells = row.findall(ns + "c")
        explicit_row = row.get("r")
        if explicit_row is None:
            first_ref = next((cell.get("r") for cell in cells if cell.get("r")), "")
            first_position = _CELL_REF.fullmatch(first_ref)
            explicit_row = first_position[2] if first_position else row_number + 1
        next_row = _row(explicit_row)
        if next_row <= row_number:
            raise ValueError("Duplicate or unordered worksheet row")
        row_number = next_row
        column = 0
        for element in cells:
            cell_records += 1
            if cell_records > remaining_cells:
                raise _InspectionError("CELL_RECORD_LIMIT")
            if ref := element.get("r"):
                position = _CELL_REF.fullmatch(ref)
                if position is None or _row(position[2]) != row_number:
                    raise ValueError("Invalid cell coordinate")
                next_column = _column(position[1])
            else:
                next_column = column + 1
            if not column < next_column <= MAX_COLUMN:
                raise ValueError("Duplicate or unordered cell coordinate")
            column = next_column
            dimensions = [max(dimensions[0], row_number), max(dimensions[1], column)]
            cell = _read_cell(element, ns, strings, styles, epoch)
            if cell is None:
                continue
            types[cell.kind] += 1
            if cell.kind == "formula":
                if element.findtext(ns + "v"):
                    caches["with_cached_result"] += 1
                    caches["cached_errors"] += element.get("t") == "e"
                else:
                    caches["without_cached_result"] += 1
            # Whitespace is stored content, but the schema validator treats it as missing.
            if cell.kind == "text" and not cell.value.strip():
                continue
            for layout in layouts:
                if row_number == layout.header_row and column in layout.headers:
                    header_cells[row_number, column] = cell
            if table and row_number >= table.start and column <= table.last_column:
                data_rows.setdefault(row_number, {})[column] = cell
            if overview and row_number >= overview.start and column in (overview.name_column, overview.reported_column):
                overview_rows.setdefault(row_number, {})[column] = cell

    merges = root.findall(f"{ns}mergeCells/{ns}mergeCell")
    for merge in merges:
        merge_row, merge_column = _range_extents(merge.attrib["ref"])
        dimensions = [max(dimensions[0], merge_row), max(dimensions[1], merge_column)]

    drawing_parts = set()
    unmeasured_drawings = (root.find(ns + "legacyDrawing") is not None
                           or root.find(ns + "legacyDrawingHF") is not None)
    for drawing in root.findall(ns + "drawing"):
        link = package.links(part).get(_rel_id(drawing))
        if link and link.kind == "drawing" and link.target:
            drawing_parts.add(link.target)
        else:
            unmeasured_drawings = True

    comments = 0
    if (comment_part := package.linked_part(part, "comments")) is not None:
        comment_root = package.xml(comment_part)
        comment_ns = _namespace(comment_root, "comments", (_MAIN, _STRICT_MAIN))
        comments = len(comment_root.findall(f"{comment_ns}commentList/{comment_ns}comment"))

    protection = root.find(ns + "sheetProtection")
    summary = {
        "index": index, "visibility": visibility,
        "populated_cell_count": types.total(),
        "cell_record_count": cell_records,
        "cell_types": dict(types),
        "observed_dimensions": {"max_row": dimensions[0], "max_column": dimensions[1]},
        "merged_range_count": len(merges),
        "traditional_comment_count": comments,
        "formula_count": types["formula"],
        "formula_cache": {key: caches[key] for key in ("with_cached_result", "without_cached_result", "cached_errors")},
        "protected": protection is not None and protection.get("sheet") in {"1", "true"},
    }
    return _Sheet(summary, data_rows, overview_rows, header_cells, drawing_parts, unmeasured_drawings)


def _cell_anchor(anchor: ET.Element, ns: str, marker: str) -> dict | None:
    node = anchor.find(ns + marker)
    if node is None:
        return None
    try:
        row = int(node.findtext(ns + "row", ""))
        column = int(node.findtext(ns + "col", ""))
    except ValueError:
        return None
    if 0 <= row < MAX_ROW and 0 <= column < MAX_COLUMN:
        return {"row": row + 1, "column": column + 1}
    return None


def _anchor_position(anchor: ET.Element, ns: str, kind: str) -> tuple[dict, bool]:
    position = {"anchor_type": kind}
    if kind == "absolute":
        node = anchor.find(ns + "pos")
        if node is not None:
            try:
                x, y = int(node.attrib["x"]), int(node.attrib["y"])
                if all(-(2**63) <= value < 2**63 for value in (x, y)):
                    position["position_emu"] = {"x": x, "y": y}
            except (KeyError, ValueError):
                pass
        return position, "position_emu" not in position

    position["from_cell"] = _cell_anchor(anchor, ns, "from")
    if kind == "two_cell":
        position["to_cell"] = _cell_anchor(anchor, ns, "to")
    return position, None in position.values()


@dataclass(frozen=True)
class _DrawingPlacement:
    anchor_index: int
    picture_index: int
    media_part: str
    position: dict


def _drawing_inventory(package: _Package, part: str, remaining: int) -> tuple[int, list[_DrawingPlacement], bool]:
    try:
        root = package.xml(part)
        ns = _namespace(root, "wsDr", (_DRAWING, _STRICT_DRAWING))
    except (_InspectionError, OSError, ET.ParseError, BadZipFile, RuntimeError, NotImplementedError, EOFError, ZlibError):
        return 0, [], True
    kinds = {ns + "oneCellAnchor": "one_cell", ns + "twoCellAnchor": "two_cell", ns + "absoluteAnchor": "absolute"}
    count, positions, incomplete = 0, [], False
    links = package.links(part)
    used_images = set()
    for anchor_index, anchor in enumerate(root, 1):
        kind = kinds.get(anchor.tag)
        if kind is None:
            incomplete = True
            continue
        inspected_blips = set()
        for picture_index, picture in enumerate(anchor.findall(ns + "pic"), 1):
            blips = [node for node in picture.iter() if node.tag in _BLIP_TAGS]
            inspected_blips.update(blips)
            embeds = [_rel_id(node, "embed") for node in blips]
            resolved = {identifier for identifier in embeds if identifier in links and links[identifier].kind == "image"
                        and links[identifier].target}
            used_images.update(resolved)
            fill = picture.find(ns + "blipFill")
            if (len(blips) != 1 or len(resolved) != 1 or fill is None
                    or blips[0] not in fill or _rel_id(blips[0], "link")):
                incomplete = True
                continue
            count += 1
            position, missing_coordinates = _anchor_position(anchor, ns, kind)
            incomplete |= missing_coordinates
            if len(positions) < remaining:
                part_name = links[embeds[0]].target
                positions.append(_DrawingPlacement(anchor_index, picture_index, part_name, position))
        incomplete |= any((node.tag in _BLIP_TAGS and node not in inspected_blips)
                          or node.tag.endswith("}AlternateContent") for node in anchor.iter())
        incomplete |= anchor.find(ns + "grpSp") is not None
    incomplete |= any(link.kind == "image" and identifier not in used_images for identifier, link in links.items())
    return count, positions, incomplete


def _image_placements(
    package: _Package, sheets: list[_Sheet], image_sources: dict[str, tuple[str, str]] | None,
) -> tuple[int, list[dict], bool]:
    total, recorded, cached = 0, 0, 0
    inventory, drawings = [], {}
    incomplete = False
    for sheet in sheets:
        count, placements = 0, []
        sheet_index = sheet.summary["index"]
        for drawing_index, part in enumerate(sorted(sheet.drawing_parts), 1):
            if part not in drawings:
                drawings[part] = _drawing_inventory(package, part, MAX_REPORTED_IMAGE_PLACEMENTS - cached)
                cached += len(drawings[part][1])
            part_count, positions, partial = drawings[part]
            count += part_count
            incomplete |= partial
            additions = positions[:MAX_REPORTED_IMAGE_PLACEMENTS - recorded]
            for item in additions:
                placement_id = f"sheet-{sheet_index}-drawing-{drawing_index}-anchor-{item.anchor_index}-picture-{item.picture_index}"
                media_id = "media-" + sha256(item.media_part.encode("utf-8")).hexdigest()
                placements.append({**item.position, "placement_id": placement_id, "media_id": media_id})
                if image_sources is not None:
                    image_sources[placement_id] = (item.media_part, package.content_type(item.media_part))
            recorded += len(additions)
        total += count
        if count:
            inventory.append({"worksheet_index": sheet.summary["index"], "placement_count": count,
                              "placements": placements})
    return total, inventory, incomplete or recorded < total


def _embedded_objects(
    package: _Package, sheets: list[_Sheet], other_sheets: list[str], image_sources: dict[str, tuple[str, str]] | None,
) -> dict:
    names = {name.lower() for name in package.members}
    links = [link for group in package.relationships.values() for link in group.values()]
    kinds = {link.kind for link in links}
    drawing_parts = {part for sheet in sheets for part in sheet.drawing_parts}
    unassociated_drawings = any(
        part not in drawing_parts and (package.content_type(part).endswith("drawing+xml")
                                       or (part.lower().startswith("xl/drawings/") and part.lower().endswith(".xml")))
        for part in package.members
    )
    image_parts = {part for part in package.members if part.lower().startswith("xl/media/")
                   and package.content_type(part).startswith("image/")}
    image_parts.update(package.related_images)
    count, inventory, incomplete = _image_placements(package, sheets, image_sources)
    incomplete |= (unassociated_drawings or any(sheet.unmeasured_drawings for sheet in sheets) or "vmldrawing" in kinds
                   or any(name.endswith(".vml") for name in names))
    incomplete |= any(link.kind == "drawing" and link.target not in drawing_parts for link in links)
    incomplete |= any(link.kind == "image" for source, group in package.relationships.items()
                      if source not in drawing_parts for link in group.values())

    def known_parts(prefix):
        return any(name.startswith(prefix) for name in names)

    rich_data = known_parts("xl/richdata/") or "xl/cellimages.xml" in names
    extra = {
        "pivot_tables": known_parts("xl/pivottables/"),
        "slicers": known_parts(("xl/slicers/", "xl/slicercaches/")),
        "query_tables": known_parts("xl/querytables/"),
        "active_x": known_parts("xl/activex/"),
        "connections": "xl/connections.xml" in names,
        "non_worksheet_sheets": bool(other_sheets),
        "rich_data_or_cell_images": rich_data,
    }
    return {
        "stored_image_media_entries": len(image_parts),
        "identifiable_embedded_image_placements": count,
        "image_placements_by_worksheet": inventory,
        "image_placement_inspection": "INCOMPLETE" if incomplete or rich_data else "STANDARD_DRAWING_ANCHORS_CHECKED",
        "drawings_present": (bool(drawing_parts) or unassociated_drawings or known_parts("xl/drawings/")
                             or bool(kinds & {"drawing", "vmldrawing"})
                             or any(sheet.unmeasured_drawings for sheet in sheets)),
        "charts_present": known_parts("xl/charts/") or bool(kinds & {"chart", "chartsheet"}),
        "external_links_present": any(link.external for link in links) or known_parts("xl/externallinks/"),
        "embedded_objects_present": known_parts("xl/embeddings/") or bool(kinds & {"oleobject", "package"}),
        "macros_present": ("xl/vbaproject.bin" in names or bool(kinds & {"vbaproject", "macrosheet", "intlmacrosheet"})
                           or any("macroenabled" in value for value in package.overrides.values())),
        "threaded_comments_present": (known_parts("xl/threadedcomments/")
                                      or bool(kinds & {"threadedcomment", "threadedcomments"})),
        "other_unsupported_features": sorted(feature for feature, present in extra.items() if present),
    }


def _compatible_type(cell: _Cell, expected: str) -> bool:
    return cell.kind == expected or (expected == "date" and cell.kind == "text" and _is_iso_date(cell.value))


def _field_coverage(sheet: _Sheet, table: _Table, rules: Counter) -> dict:
    field_counts = []
    rows = tuple(sheet.data_rows.values())
    for column, rule in sorted(table.fields.items()):
        cells = [row[column] for row in rows if column in row]
        eligible = [cell for cell in cells if _compatible_type(cell, rule["type"])]
        unknown = sum(cell.kind == "other" for cell in cells)
        incompatible = len(cells) - len(eligible) - unknown
        required = rule.get("required", False)
        rules["required_field_checks"] += len(rows) if required else 0
        rules["field_type_checks"] += len(cells) - unknown
        if rule.get("positive"):
            rules["positive_number_checks"] += sum(cell.kind == "number" for cell in eligible)
        if "allowed" in rule:
            rules["allowed_value_checks"] += len(eligible)
        field_counts.append({
            "column_index": column, "required": required, "expected_type": rule["type"],
            "type_matches": len(eligible), "type_mismatches": incompatible, "type_unknown": unknown,
            "missing_required_cells": len(rows) - len(cells) if required else 0,
        })
    for row in rows:
        rules["unique_key_candidates"] += table.unique_key in row and row[table.unique_key].kind == "text"
        for column, trigger, check_count in table.conditional:
            if column in row and row[column].value is not None and row[column].value == trigger:
                rules["conditional_field_checks"] += check_count
        for earlier, later in table.date_pairs:
            if all(column in row and _compatible_type(row[column], "date") for column in (earlier, later)):
                rules["date_order_checks"] += 1
    return {"worksheet_index": sheet.summary["index"], "observed_data_rows": len(rows), "fields": field_counts}


def _layout_coverage(sheet: _Sheet | None, layout: _Layout | None) -> dict:
    result = {"worksheet_index": sheet.summary["index"] if sheet else None}
    if sheet is None:
        return {**result, "state": "MISSING_WORKSHEET"}
    if layout is None:
        return {**result, "state": "NO_HEADER_EXPECTATIONS"}
    observed = sum((layout.header_row, column) in sheet.header_cells for column in layout.headers)
    matching = 0
    for column, header in layout.headers.items():
        cell = sheet.header_cells.get((layout.header_row, column))
        matching += cell is not None and cell.kind == "text" and _normalize_header(cell.value) == header
    expected = len(layout.headers)
    if matching == expected:
        state = "MATCHED"
    elif matching >= 2:
        state = "PARTIAL"
    elif observed >= min(2, expected) and not matching:
        state = "MISMATCH"
    else:
        state = "INSUFFICIENT_HEADER_EVIDENCE"
    return {**result, "state": state, "expected_headers": expected, "matching_headers": matching,
            "conflicting_headers": observed - matching, "missing_headers": expected - observed}


def _schema_compatibility(schema: _Schema | None, issue: str | None, sheets: dict[str, _Sheet] | None) -> dict:
    result = {"state": "INDETERMINATE", "reason": issue or "WORKBOOK_INSPECTION_INCOMPLETE"}
    if schema is None:
        return result
    configured = set(schema.tables)
    if schema.overview:
        configured.add(schema.overview.name)
    result["configured_worksheet_count"] = len(configured)
    if sheets is None:
        return result
    matched = configured & sheets.keys()
    additional = [sheet.summary["index"] for name, sheet in sheets.items() if name not in configured]
    result.update(
        configured_worksheets_found=len(matched),
        missing_configured_worksheets=len(configured - matched),
        additional_worksheets=len(additional),
        additional_worksheet_indices=additional,
    )
    table_layouts = {name: _layout_coverage(sheets.get(name), table.layout) for name, table in schema.tables.items()}
    recognized = [name for name, layout in table_layouts.items() if layout["state"] == "MATCHED"]
    overview = schema.overview
    overview_layout = _layout_coverage(sheets.get(overview.name), overview.layout) if overview else None
    states = {layout["state"] for layout in table_layouts.values()}
    if not table_layouts:
        state, reason = "INDETERMINATE", "NO_CONFIGURED_DATA_STRUCTURES"
    elif states == {"MATCHED"} and (overview_layout is None or overview_layout["state"] == "MATCHED"):
        state, reason = "COMPATIBLE", "CONFIGURED_HEADERS_MATCH"
    elif states & {"MATCHED", "PARTIAL"}:
        state, reason = "PARTIALLY_COMPATIBLE", "INCOMPLETE_CONFIGURED_LAYOUT"
    elif states <= {"MISSING_WORKSHEET", "MISMATCH"}:
        state, reason = "UNSUPPORTED", "NO_CONFIGURED_DATA_STRUCTURE_RECOGNIZED"
    else:
        state, reason = "INDETERMINATE", "INSUFFICIENT_HEADER_EVIDENCE"
    result.update(state=state, reason=reason, recognized_data_worksheets=len(recognized),
                  configured_table_layouts=list(table_layouts.values()), overview_layout=overview_layout)

    # Sparse sheets can still generate many candidate checks when the schema is wide.
    work = sum(
        len(sheets[name].data_rows) * (1 + len(schema.tables[name].fields)
                                      + len(schema.tables[name].conditional) + len(schema.tables[name].date_pairs))
        for name in recognized
    )
    if work > MAX_SCHEMA_CHECK_WORK:
        return {**result, "applicable_rule_coverage": None, "rule_coverage_limitation": "SCHEMA_COVERAGE_LIMIT"}
    rules = Counter(dict.fromkeys(("required_field_checks", "field_type_checks", "positive_number_checks",
                                  "allowed_value_checks", "unique_key_candidates", "conditional_field_checks",
                                  "date_order_checks", "overview_count_checks"), 0))
    tables = [_field_coverage(sheets[name], schema.tables[name], rules) for name in recognized]
    if overview_layout and overview_layout["state"] == "MATCHED":
        targets = overview.targets.intersection(recognized)
        for row in sheets[overview.name].overview_rows.values():
            name, reported = row.get(overview.name_column), row.get(overview.reported_column)
            if name and name.kind == "text" and name.value in targets:
                valid_count = reported and reported.kind == "number" and reported.value.is_integer()
                rules["overview_count_checks"] += 2 if valid_count else 1
    return {
        **result,
        "configured_table_coverage": tables,
        "applicable_rule_coverage": {"total_candidate_checks": rules.total(), **rules},
    }


def _inspect_package(
    archive: ZipFile, size: int, schema: _Schema | None, schema_issue: str | None,
    *, image_sources: dict[str, tuple[str, str]] | None = None,
) -> dict:
    package = _Package(archive)
    workbook = package.linked_part("", "officedocument")
    if workbook is None:
        raise _InspectionError("WORKBOOK_PART_UNAVAILABLE")
    root = package.xml(workbook)
    ns = _namespace(root, "workbook", (_MAIN, _STRICT_MAIN))
    sheet_refs = root.findall(f"{ns}sheets/{ns}sheet")
    if not sheet_refs:
        raise _InspectionError("WORKBOOK_SHEETS_UNAVAILABLE")
    if len(sheet_refs) > MAX_SHEETS:
        raise _InspectionError("WORKSHEET_COUNT_LIMIT")
    properties = root.find(ns + "workbookPr")
    epoch = MAC_EPOCH if properties is not None and properties.get("date1904") in {"1", "true"} else WINDOWS_EPOCH
    strings, styles = _shared_strings(package, workbook), _number_styles(package, workbook)
    sheets = {}
    other_sheets = []
    seen_parts = set()
    seen_names = set()
    remaining_cells = MAX_CELLS
    for sheet in sheet_refs:
        link = package.links(workbook).get(_rel_id(sheet))
        if link is None or link.target is None:
            raise _InspectionError("WORKSHEET_PART_UNAVAILABLE")
        name = sheet.attrib["name"]
        if name.casefold() in seen_names or link.target in seen_parts:
            raise _InspectionError("AMBIGUOUS_WORKSHEET_METADATA")
        seen_names.add(name.casefold())
        seen_parts.add(link.target)
        if link.kind != "worksheet":
            other_sheets.append(link.kind)
            continue
        visibility = sheet.get("state", "visible")
        if visibility not in {"visible", "hidden", "veryHidden"}:
            raise _InspectionError("UNRECOGNIZED_WORKSHEET_VISIBILITY")
        overview = schema.overview if schema and schema.overview and schema.overview.name == name else None
        observed = _read_sheet(package, link.target, len(sheets) + 1, visibility, strings, styles, epoch,
                               schema.tables.get(name) if schema else None, overview, remaining_cells)
        remaining_cells -= observed.summary["cell_record_count"]
        sheets[name] = observed

    summaries = [sheet.summary for sheet in sheets.values()]
    objects = _embedded_objects(package, list(sheets.values()), other_sheets, image_sources)
    restrictions = []
    if size > MAX_PROCESSING_FILE_BYTES:
        restrictions.append("EXPORT_FILE_SIZE_LIMIT")
    if package.expanded_size > MAX_PROCESSING_PACKAGE_BYTES:
        restrictions.append("EXPORT_PACKAGE_SIZE_LIMIT")
    if "xl/workbook.xml" not in package.members or ns == "{" + _STRICT_MAIN + "}":
        restrictions.append("WORKBOOK_LAYOUT_OUTSIDE_EXPORT_SUPPORT")
    if (any(part.startswith(EXPORT_UNSUPPORTED_PARTS) or part == "xl/connections.xml" for part in package.members)
            or objects["charts_present"] or objects["embedded_objects_present"] or objects["macros_present"]
            or objects["drawings_present"] or objects["threaded_comments_present"] or other_sheets
            or objects["stored_image_media_entries"]
            or any(link.kind in {"externallink", "externallinkpath"}
                   for group in package.relationships.values() for link in group.values())):
        restrictions.append("UNSUPPORTED_PACKAGE_FEATURES")
    if any(item["observed_dimensions"]["max_row"] * item["observed_dimensions"]["max_column"]
           > MAX_PROCESSING_WORKSHEET_AREA
           for item in summaries):
        restrictions.append("EXPORT_WORKSHEET_AREA_LIMIT")
    if any(item["protected"] for item in summaries):
        restrictions.append("PROTECTED_DESTINATION_WORKSHEET")
    uncertain_export_features = [
        feature for feature in objects["other_unsupported_features"] if feature == "rich_data_or_cell_images"
    ]
    export_state = "NO_KNOWN_STRUCTURAL_RESTRICTION"
    if restrictions:
        export_state = "RESTRICTIONS_DETECTED"
    elif uncertain_export_features:
        export_state = "INDETERMINATE"
    visibility = Counter(item["visibility"] for item in summaries)
    return {
        "worksheets": {
            "worksheet_count": len(summaries), "visible_count": visibility["visible"],
            "hidden_count": visibility["hidden"], "very_hidden_count": visibility["veryHidden"],
            "other_sheet_count": len(other_sheets),
            "populated_cell_count": sum(item["populated_cell_count"] for item in summaries),
            "formula_count": sum(item["formula_count"] for item in summaries),
            "formula_cache": {key: sum(item["formula_cache"][key] for item in summaries)
                              for key in ("with_cached_result", "without_cached_result", "cached_errors")},
            "merged_range_count": sum(item["merged_range_count"] for item in summaries),
            "traditional_comment_count": sum(item["traditional_comment_count"] for item in summaries),
            "details": summaries,
        },
        "embedded_objects": objects,
        "schema_compatibility": _schema_compatibility(schema, schema_issue, sheets),
        "export_compatibility": {
            "state": export_state,
            "restrictions": restrictions,
            "unverified_features": uncertain_export_features,
            "merged_destinations_restricted": any(item["merged_range_count"] for item in summaries),
        },
    }


def _inspect_stream(stream: BinaryIO, size: int, schema: _Schema | None, issue: str | None) -> tuple[dict | None, str | None]:
    try:
        with ZipFile(stream) as archive:
            return _inspect_package(archive, size, schema, issue), None
    except _InspectionError as error:
        return None, str(error)
    except OSError:
        return None, "WORKBOOK_UNREADABLE"
    except (BadZipFile, ET.ParseError, ValueError, TypeError, KeyError, RuntimeError,
            NotImplementedError, EOFError, ZlibError):
        return None, "MALFORMED_OR_UNSUPPORTED_XLSX"


def _inspection_report(started, size, before, after, failure, inspected, schema, schema_issue) -> dict:
    if failure or inspected is None:
        inspected = {
            "worksheets": None,
            "embedded_objects": None,
            "schema_compatibility": _schema_compatibility(schema, schema_issue, None),
            "export_compatibility": {"state": "INDETERMINATE", "restrictions": []},
        }
    return {
        "report_version": 2,
        "workbook": {
            "file_size_bytes": size, "sha256_before": before, "sha256_after": after,
            "source_integrity": "UNVERIFIED" if after is None else ("UNCHANGED" if before == after else "CHANGED"),
            "extraction_status": "FAILED" if failure else "SUCCESS",
            "failure_code": failure, "inspection_seconds": round(perf_counter() - started, 6),
        },
        **inspected,
    }


def inspect_workbook_compatibility(workbook: str | Path, schema_path: str | Path) -> dict:
    """Inspect a local workbook without saving it or returning source content."""
    started = perf_counter()
    workbook, schema_path = Path(workbook), Path(schema_path)
    size, before, after, failure, inspected = None, None, None, None, None
    schema, schema_issue = _read_schema(schema_path)
    try:
        size = _regular_size(workbook)
        if size > MAX_FILE_BYTES:
            raise _InspectionError("FILE_SIZE_LIMIT")
        with workbook.open("rb") as stream:
            size, before = _hash_file(stream)
            if workbook.suffix.lower() != ".xlsx":
                raise _InspectionError("XLSX_REQUIRED")
            stream.seek(0)
            inspected, failure = _inspect_stream(stream, size, schema, schema_issue)
    except _InspectionError as error:
        failure = str(error)
    except (OSError, ValueError):
        failure = "WORKBOOK_UNREADABLE"

    if before is not None:
        try:
            _regular_size(workbook)
            with workbook.open("rb") as stream:
                _, after = _hash_file(stream)
        except (OSError, ValueError, _InspectionError):
            failure = "SOURCE_INTEGRITY_UNVERIFIED"
        else:
            if before != after:
                failure = "SOURCE_CHANGED_DURING_INSPECTION"
    return _inspection_report(started, size, before, after, failure, inspected, schema, schema_issue)


def inspect_workbook_compatibility_bytes(data: bytes, schema_content: bytes | None) -> dict:
    """Inspect a read-only upload snapshot with the same bounds as the CLI."""
    started = perf_counter()
    schema, schema_issue = _parse_schema(schema_content)
    size = len(data)
    if size > MAX_FILE_BYTES:
        return _inspection_report(started, size, None, None, "FILE_SIZE_LIMIT", None, schema, schema_issue)
    digest = sha256(data).hexdigest()
    with BytesIO(data) as stream:
        inspected, failure = _inspect_stream(stream, size, schema, schema_issue)
    # The uploaded bytes are immutable. No filesystem path is involved.
    return _inspection_report(started, size, digest, digest, failure, inspected, schema, schema_issue)
