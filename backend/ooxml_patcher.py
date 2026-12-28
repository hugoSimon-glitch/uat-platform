"""Byte-level OOXML worksheet patcher for true lossless .xlsx / .xlsm export.

Instead of re-serializing the entire workbook (which risks corrupting PivotTables,
AutoFilters, conditional formatting, drawings, customXml sensitivity labels, or
taking seconds on 7,000+ row report tabs), this patcher:
  1. Copies EVERY untouched ZIP entry (all other sheets, pivotTables, pivotCache,
     charts, drawings, media, vbaProject.bin, customXml, docProps, sharedStrings)
     BYTE-FOR-BYTE untouched.
  2. Patches ONLY the target worksheet XML (using standard OOXML `inlineStr` cells
     so `sharedStrings.xml` is never mutated) while preserving each cell's original
     `s="..."` style index and respecting merged cell master coordinates.
  3. Sets `fullCalcOnLoad="1"` on `xl/workbook.xml` so Excel automatically
     recalculates cross-sheet VLOOKUP / COUNTIF / Summary formulas on open.
"""

from __future__ import annotations

import io
import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any

from openpyxl.utils import column_index_from_string, get_column_letter

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

# Register standard OOXML namespaces to preserve clean XML prefixes when writing
_KNOWN_NAMESPACES = {
    "": MAIN_NS,
    "r": REL_NS,
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "x14ac": "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac",
    "xr": "http://schemas.microsoft.com/office/spreadsheetml/2014/revision",
    "xr2": "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2",
    "xr3": "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3",
    "x14": "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
    "xm": "http://schemas.microsoft.com/office/excel/2006/main",
}
for _prefix, _uri in _KNOWN_NAMESPACES.items():
    ET.register_namespace(_prefix, _uri)

_CELL_REF_RE = re.compile(r"^([A-Z]+)(\d+)$")
_RANGE_REF_RE = re.compile(r"^([A-Z]+)(\d+):([A-Z]+)(\d+)$")


def _q(tag: str) -> str:
    return f"{{{MAIN_NS}}}{tag}"


def _parse_cell_ref(ref: str) -> tuple[int, int]:
    m = _CELL_REF_RE.match(ref.upper())
    if not m:
        raise ValueError(f"Invalid cell ref: {ref}")
    col_str, row_str = m.groups()
    return int(row_str), column_index_from_string(col_str)


def _find_sheet_zip_path(zf: zipfile.ZipFile, sheet_name: str) -> str:
    wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
    rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))

    rid_to_target: dict[str, str] = {}
    for rel in rels_root.findall(f"{{{PKG_REL_NS}}}Relationship"):
        rid = rel.attrib.get("Id")
        target = rel.attrib.get("Target")
        if rid and target:
            rid_to_target[rid] = target

    sheets_el = wb_root.find(_q("sheets"))
    if sheets_el is None:
        raise ValueError("Workbook XML 中找不到 sheets 定義。")

    target_rid = None
    for sh in sheets_el.findall(_q("sheet")):
        if sh.attrib.get("name") == sheet_name:
            target_rid = sh.attrib.get(f"{{{REL_NS}}}id")
            break

    if not target_rid or target_rid not in rid_to_target:
        raise ValueError(f"原始母版中找不到工作表「{sheet_name}」。")

    raw_target = rid_to_target[target_rid].lstrip("/")
    if not raw_target.startswith("xl/"):
        raw_target = f"xl/{raw_target}"
    return raw_target


def _parse_merge_map_from_sheet_xml(root: ET.Element) -> dict[tuple[int, int], tuple[int, int, int, int]]:
    merge_map: dict[tuple[int, int], tuple[int, int, int, int]] = {}
    mc_el = root.find(_q("mergeCells"))
    if mc_el is None:
        return merge_map
    for m_el in mc_el.findall(_q("mergeCell")):
        ref = m_el.attrib.get("ref", "")
        m = _RANGE_REF_RE.match(ref.upper())
        if not m:
            continue
        c1, r1, c2, r2 = m.groups()
        min_col = column_index_from_string(c1)
        max_col = column_index_from_string(c2)
        min_row = int(r1)
        max_row = int(r2)
        bounds = (min_row, min_col, max_row, max_col)
        for r in range(min_row, max_row + 1):
            for c in range(min_col, max_col + 1):
                merge_map[(r, c)] = bounds
    return merge_map


def _register_original_prefixes(xml_bytes: bytes) -> None:
    """Register any extra xmlns:prefix declarations present in the source XML."""
    try:
        for _event, (prefix, uri) in ET.iterparse(io.BytesIO(xml_bytes), events=["start-ns"]):
            if prefix is not None and uri:
                try:
                    ET.register_namespace(prefix, uri)
                except ValueError:
                    pass
    except Exception:
        pass


def _set_cell_element_value(c_el: ET.Element, value: Any) -> bool:
    """Update a <c> element in-place while preserving its style attribute `s`.

    Returns True if a formula `<f>` child was removed.
    """
    had_formula = c_el.find(_q("f")) is not None

    # Remove existing value/formula/inlineStr children
    for child in list(c_el):
        if child.tag in {_q("v"), _q("is"), _q("f")}:
            c_el.remove(child)

    if value is None or value == "":
        c_el.attrib.pop("t", None)
        return had_formula

    if isinstance(value, bool):
        c_el.attrib["t"] = "b"
        v_el = ET.SubElement(c_el, _q("v"))
        v_el.text = "1" if value else "0"
        return had_formula

    if isinstance(value, (int, float)):
        c_el.attrib.pop("t", None)
        v_el = ET.SubElement(c_el, _q("v"))
        v_el.text = str(value)
        return had_formula

    text = str(value)
    # Use standard OOXML inlineStr so xl/sharedStrings.xml stays 100% untouched!
    c_el.attrib["t"] = "inlineStr"
    is_el = ET.SubElement(c_el, _q("is"))
    t_el = ET.SubElement(is_el, _q("t"))
    if text.startswith(" ") or text.endswith(" ") or "\n" in text or "\r" in text:
        t_el.attrib["{http://www.w3.org/XML/1998/namespace}space"] = "preserve"
    t_el.text = text
    return had_formula


def _get_or_insert_row(sheet_data: ET.Element, row_idx: int) -> ET.Element:
    insert_pos = len(sheet_data)
    for i, row_el in enumerate(sheet_data):
        if row_el.tag != _q("row"):
            continue
        r_attr = row_el.attrib.get("r")
        if r_attr is None:
            continue
        r_num = int(r_attr)
        if r_num == row_idx:
            return row_el
        if r_num > row_idx:
            insert_pos = i
            break

    new_row = ET.Element(_q("row"), {"r": str(row_idx)})
    sheet_data.insert(insert_pos, new_row)
    return new_row


def _get_or_insert_cell(row_el: ET.Element, row_idx: int, col_idx: int) -> ET.Element:
    ref = f"{get_column_letter(col_idx)}{row_idx}"
    insert_pos = len(row_el)
    for i, c_el in enumerate(row_el):
        if c_el.tag != _q("c"):
            continue
        c_ref = c_el.attrib.get("r", "")
        if not c_ref:
            continue
        _, existing_col = _parse_cell_ref(c_ref)
        if existing_col == col_idx:
            return c_el
        if existing_col > col_idx:
            insert_pos = i
            break

    new_cell = ET.Element(_q("c"), {"r": ref})
    row_el.insert(insert_pos, new_cell)
    return new_cell


def _patch_workbook_full_calc(wb_xml_bytes: bytes) -> bytes:
    """Inject fullCalcOnLoad="1" into <calcPr> without disturbing any other XML."""
    text = wb_xml_bytes.decode("utf-8")
    if "fullCalcOnLoad" in text:
        text = re.sub(r'fullCalcOnLoad\s*=\s*"[^"]*"', 'fullCalcOnLoad="1"', text)
        return text.encode("utf-8")

    if re.search(r"<calcPr\b", text):
        text = re.sub(r"<calcPr\b", '<calcPr fullCalcOnLoad="1"', text, count=1)
        return text.encode("utf-8")

    # Insert <calcPr fullCalcOnLoad="1"/> right before </workbook>
    text = re.sub(r"</workbook>", '<calcPr fullCalcOnLoad="1"/></workbook>', text, count=1)
    return text.encode("utf-8")


def patch_workbook_bytes(
    template_path: Path,
    sheet_name: str,
    cell_updates: dict[tuple[int, int], Any],
) -> bytes:
    """Patch specific (row, col) cells in `sheet_name` while copying all other ZIP entries verbatim.

    - Merged cell coordinates are automatically redirected to their top-left master cell.
    - All other sheets, PivotTables, pivotCaches, AutoFilters, charts, drawings,
      customXml (sensitivity labels), and VBA macros remain 100% byte-for-byte identical.
    """
    with zipfile.ZipFile(str(template_path), "r") as zin:
        sheet_zip_path = _find_sheet_zip_path(zin, sheet_name)
        sheet_xml_bytes = zin.read(sheet_zip_path)
        _register_original_prefixes(sheet_xml_bytes)

        sheet_root = ET.fromstring(sheet_xml_bytes)
        merge_map = _parse_merge_map_from_sheet_xml(sheet_root)
        sheet_data = sheet_root.find(_q("sheetData"))
        if sheet_data is None:
            raise ValueError(f"工作表「{sheet_name}」缺少 sheetData 節點。")

        # Resolve merged coordinates to their master cells
        resolved_updates: dict[tuple[int, int], Any] = {}
        for (r, c), val in cell_updates.items():
            if r < 1 or c < 1:
                continue
            bounds = merge_map.get((r, c))
            if bounds:
                resolved_updates[(bounds[0], bounds[1])] = val
            else:
                resolved_updates[(r, c)] = val

        any_formula_removed = False
        for (r, c), val in sorted(resolved_updates.items()):
            row_el = _get_or_insert_row(sheet_data, r)
            c_el = _get_or_insert_cell(row_el, r, c)
            if _set_cell_element_value(c_el, val):
                any_formula_removed = True

        patched_sheet_bytes = ET.tostring(sheet_root, encoding="utf-8", xml_declaration=True)
        patched_wb_bytes = _patch_workbook_full_calc(zin.read("xl/workbook.xml"))

        out_buf = io.BytesIO()
        with zipfile.ZipFile(out_buf, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                # If a formula cell was overwritten with a literal value, omit stale calcChain
                # (Excel rebuilds it cleanly without repair warning when fullCalcOnLoad=1).
                if any_formula_removed and item.filename == "xl/calcChain.xml":
                    continue
                if item.filename == sheet_zip_path:
                    zout.writestr(item, patched_sheet_bytes)
                elif item.filename == "xl/workbook.xml":
                    zout.writestr(item, patched_wb_bytes)
                else:
                    # BYTE-FOR-BYTE COPY of every other sheet, PivotTable, customXml, VBA, etc.
                    zout.writestr(item, zin.read(item.filename))

        return out_buf.getvalue()
