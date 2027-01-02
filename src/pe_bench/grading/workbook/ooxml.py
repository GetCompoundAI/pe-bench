import bisect
import io
import posixpath
import xml.etree.ElementTree as ET
import zipfile
from collections import defaultdict
from dataclasses import dataclass
from pathlib import PurePosixPath

from pe_bench.office.deliverable_checks.cells import (
    column_number,
    coord_at,
    norm_ref,
    parse_coord,
)

_NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_NS_DOC_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"


@dataclass(frozen=True, slots=True)
class Relationship:
    rel_type: str
    target: str
    target_mode: str | None = None


@dataclass(frozen=True, slots=True)
class XlsxDataTable:
    sheet_name: str
    ref: str
    r1: str | None
    r2: str | None
    two_inputs: bool
    row_input: bool
    cells: frozenset[str]


def xlsx_data_tables(file_bytes: bytes) -> tuple[XlsxDataTable, ...]:
    found: list[XlsxDataTable] = []
    with zipfile.ZipFile(io.BytesIO(file_bytes)) as archive:
        workbook_path = "xl/workbook.xml"
        workbook_root = _read_xml(archive, workbook_path)
        if workbook_root is None:
            return ()
        sheet_paths = _parse_sheet_paths(
            workbook_root, workbook_path, _read_relationships(archive, workbook_path)
        )
        names = set(archive.namelist())
        for sheet_name, sheet_path in sheet_paths.items():
            if sheet_path not in names:
                continue
            if not _part_contains(archive, sheet_path, b"dataTable"):
                continue
            written_by_col, tables = _stream_data_tables(archive, sheet_path)
            for ref, r1, r2, two_inputs, row_input in tables:
                found.append(
                    XlsxDataTable(
                        sheet_name=sheet_name,
                        ref=ref,
                        r1=r1,
                        r2=r2,
                        two_inputs=two_inputs,
                        row_input=row_input,
                        cells=_cells_within_index(ref, written_by_col),
                    )
                )
    return tuple(found)


_SHEET_DATA_TAG = f"{{{_NS_MAIN}}}sheetData"
_ROW_TAG = f"{{{_NS_MAIN}}}row"
_CELL_TAG = f"{{{_NS_MAIN}}}c"
_FORMULA_TAG = f"{{{_NS_MAIN}}}f"


def _part_contains(archive: zipfile.ZipFile, path: str, needle: bytes) -> bool:
    overlap = len(needle) - 1
    tail = b""
    with archive.open(path) as stream:
        while chunk := stream.read(65536):
            buf = tail + chunk
            if needle in buf:
                return True
            tail = buf[-overlap:] if overlap > 0 else b""
    return False


def _stream_data_tables(
    archive: zipfile.ZipFile, sheet_path: str
) -> tuple[
    dict[int, list[int]],
    list[tuple[str, str | None, str | None, bool, bool]],
]:
    by_col: dict[int, list[int]] = defaultdict(list)
    tables: list[tuple[str, str | None, str | None, bool, bool]] = []
    sheet_data: ET.Element | None = None
    current_row: ET.Element | None = None
    row_number = 0
    column = 0
    with archive.open(sheet_path) as stream:
        for event, elem in ET.iterparse(stream, events=("start", "end")):
            if event == "start":
                if elem.tag == _SHEET_DATA_TAG and sheet_data is None:
                    sheet_data = elem
                elif elem.tag == _ROW_TAG and current_row is None:
                    current_row = elem
                    row_number = int(elem.get("r") or row_number + 1)
                    column = 0
            else:
                if elem.tag == _FORMULA_TAG:
                    ref = elem.get("ref")
                    if elem.get("t") == "dataTable" and ref:
                        tables.append(
                            (
                                ref,
                                elem.get("r1"),
                                elem.get("r2"),
                                bool(_attr_bool(elem, "dt2D")),
                                bool(_attr_bool(elem, "dtr")),
                            )
                        )
                elif elem.tag == _CELL_TAG:
                    if current_row is not None:
                        ref = elem.get("r")
                        if ref:
                            letters, at_row = parse_coord(norm_ref(ref))
                            column = column_number(letters)
                            by_col[column].append(at_row)
                        else:
                            column += 1
                            by_col[column].append(row_number)
                        elem.clear()
                        if len(current_row) and current_row[-1] is elem:
                            del current_row[-1]
                elif current_row is not None and elem is current_row:
                    elem.clear()
                    if (
                        sheet_data is not None
                        and len(sheet_data)
                        and sheet_data[-1] is elem
                    ):
                        del sheet_data[-1]
                    current_row = None
                elif elem is sheet_data:
                    sheet_data = None
    for rows in by_col.values():
        rows.sort()
    return by_col, tables


def _cells_within_index(
    ref: str, written_by_col: dict[int, list[int]]
) -> frozenset[str]:
    start, _, end = ref.partition(":")
    first_letters, first_row = parse_coord(norm_ref(start))
    last_letters, last_row = parse_coord(norm_ref(end or start))
    low_col, high_col = sorted(
        (column_number(first_letters), column_number(last_letters))
    )
    low_row, high_row = sorted((first_row, last_row))
    cols = (
        range(low_col, high_col + 1)
        if high_col - low_col < len(written_by_col)
        else [col for col in written_by_col if low_col <= col <= high_col]
    )
    found: set[str] = set()
    for col in cols:
        rows = written_by_col.get(col)
        if not rows:
            continue
        lo = bisect.bisect_left(rows, low_row)
        hi = bisect.bisect_right(rows, high_row)
        for row in rows[lo:hi]:
            found.add(coord_at(col, row))
    return frozenset(found)


def _read_xml(archive: zipfile.ZipFile, path: str) -> ET.Element | None:
    try:
        raw = archive.read(path)
    except KeyError:
        return None
    return ET.fromstring(raw)


def _read_worksheet_without_cells(
    archive: zipfile.ZipFile, path: str
) -> ET.Element | None:
    try:
        stream = archive.open(path)
    except KeyError:
        return None
    root: ET.Element | None = None
    with stream:
        for _, elem in ET.iterparse(stream, events=("end",)):
            tag = elem.tag
            if tag == _CELL_TAG or tag == _ROW_TAG or tag == _SHEET_DATA_TAG:
                elem.clear()
            root = elem
    return root


def _read_relationships(
    archive: zipfile.ZipFile, part_path: str
) -> dict[str, Relationship]:
    part = PurePosixPath(part_path)
    root = _read_xml(archive, str(part.parent / "_rels" / f"{part.name}.rels"))
    if root is None:
        return {}

    rels: dict[str, Relationship] = {}
    for rel_elem in root.findall(f"{{{_NS_PKG_REL}}}Relationship"):
        rel_id = rel_elem.get("Id")
        rel_type = rel_elem.get("Type")
        target = rel_elem.get("Target")
        if rel_id is None or rel_type is None or target is None:
            continue
        rels[rel_id] = Relationship(
            rel_type=rel_type,
            target=target,
            target_mode=rel_elem.get("TargetMode"),
        )
    return rels


def _resolve_target(part_path: str, relationship: Relationship) -> str:
    if relationship.target_mode == "External":
        return relationship.target
    if relationship.target.startswith("/"):
        return relationship.target.lstrip("/")
    if relationship.target.startswith("xl/"):
        return relationship.target
    base_dir = PurePosixPath(part_path).parent
    return posixpath.normpath(str(base_dir / relationship.target))


def _local_name(tag: str) -> str:
    if "}" not in tag:
        return tag
    return tag.split("}", 1)[1]


def _child(parent: ET.Element | None, namespace: str, tag: str) -> ET.Element | None:
    if parent is None:
        return None
    return parent.find(f"{{{namespace}}}{tag}")


def _children(parent: ET.Element | None, namespace: str, tag: str) -> list[ET.Element]:
    if parent is None:
        return []
    return parent.findall(f"{{{namespace}}}{tag}")


def _attr_bool(elem: ET.Element | None, name: str) -> bool | None:
    if elem is None:
        return None
    raw = elem.get(name)
    if raw is None:
        return None
    return raw in {"1", "true", "True"}


def _parse_sheet_paths(
    workbook_root: ET.Element,
    workbook_path: str,
    workbook_rels: dict[str, Relationship],
) -> dict[str, str]:
    sheet_paths: dict[str, str] = {}
    sheets_elem = _child(workbook_root, _NS_MAIN, "sheets")
    if sheets_elem is None:
        return sheet_paths

    rel_attr = f"{{{_NS_DOC_REL}}}id"
    for sheet_elem in _children(sheets_elem, _NS_MAIN, "sheet"):
        name = sheet_elem.get("name")
        rel_id = sheet_elem.get(rel_attr)
        if name is None or rel_id is None:
            continue
        relationship = workbook_rels.get(rel_id)
        if relationship is None or not relationship.rel_type.endswith("/worksheet"):
            continue
        sheet_paths[name] = _resolve_target(workbook_path, relationship)
    return sheet_paths
