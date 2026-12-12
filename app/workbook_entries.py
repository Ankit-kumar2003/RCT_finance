from __future__ import annotations

import datetime as dt
import csv
import hashlib
import json
import os
import posixpath
import re
import shutil
import threading
import uuid
import zipfile
from pathlib import Path
from typing import Any

from lxml import etree
from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import coordinate_from_string, column_index_from_string

from app.models import NewEntryRequest

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
DOC_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CONTENT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
XML_NS = "http://www.w3.org/XML/1998/namespace"
WORKSHEET_REL_TYPE = f"{DOC_REL_NS}/worksheet"
WORKSHEET_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
)

STAGING_COLUMNS = [
    ("entry_id", "Entry ID"),
    ("status", "Status"),
    ("created_at", "Created At"),
    ("merged_at", "Merged At"),
    ("case_no_raw", "Case No."),
    ("respondent_railway", "Respondent Railway"),
    ("date_of_decree", "Date of Decree"),
    ("decreed_amount", "Decreed amount"),
    ("interest_amount", "Amount of interest on money"),
    ("total_deposited", "Total deposited"),
    ("date_of_deposit", "Date of deposit of money by the respondent Railway"),
    ("utr_no", "UTR No."),
    ("declared_beneficiaries", "Total number of beneficiaries"),
    ("verification_date", "Verification date"),
    ("address", "Address"),
    ("advocate", "Applicant Advocate"),
    ("applicant_index", "Applicant #"),
    ("name", "Name of the Applicant"),
    ("account_no", "Account No."),
    ("bank_name", "Bank Name"),
    ("branch_name", "Branch Name"),
    ("ifsc_code", "IFSC Code"),
    ("aadhar", "Aadhar Card"),
    ("pan", "Pan Card"),
    ("neft", "NEFT"),
    ("fdr", "FDR"),
    ("total_compensation", "Total Compensation"),
    ("compensation_type", "Type of Compensation"),
    ("judgement_text", "Judgement Text"),
    ("merge_metadata", "Merge Metadata"),
    ("discarded_at", "Discarded At"),
    ("rolled_back_at", "Rolled Back At"),
    ("modified_at", "Modified At"),
]
LEGACY_STAGING_COLUMNS = STAGING_COLUMNS[:-4]

CASE_FIELD_ALIASES = {
    "case_no_raw": "case_no",
    "respondent_railway": "respondent_railway",
    "date_of_decree": "date_of_decree",
    "decreed_amount": "decreed_amount",
    "interest_amount": "interest_amount",
    "total_deposited": "total_deposited",
    "date_of_deposit": "date_of_deposit",
    "utr_no": "utr_no",
    "declared_beneficiaries": "total_beneficiaries",
    "verification_date": "verification_date",
    "address": "address",
    "advocate": "advocate",
}

APPLICANT_FIELDS = [
    "name",
    "account_no",
    "bank_name",
    "branch_name",
    "ifsc_code",
    "aadhar",
    "pan",
    "neft",
    "fdr",
    "total_compensation",
    "compensation_type",
    "judgement_text",
]

APPLICANT_HEADER_PREFIXES = {
    "name": ("name of the applicant",),
    "account_no": ("account no",),
    "bank_name": ("bank name",),
    "branch_name": ("branch name",),
    "ifsc_code": ("ifsc",),
    "aadhar": ("aadhar", "aadhaar"),
    "pan": ("pan",),
    "neft": ("neft",),
    "fdr": ("fdr", "fd"),
    "total_compensation": ("total compensation",),
    "compensation_type": ("type of compens",),
    "judgement_text": ("judgement text", "judgment text"),
}

_WORKBOOK_LOCK = threading.RLock()


class WorkbookEntryError(ValueError):
    pass


def _normalize(value: Any) -> str:
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value)).strip().lower()


def _case_identity(value: Any) -> str:
    normalized = _normalize(value)
    match = re.search(r"(\d+\s*/\s*\d+)\s*$", normalized)
    return re.sub(r"\s+", "", match.group(1)) if match else normalized


def _text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def _staging_sheet_name(config: dict[str, Any]) -> str:
    return config.get("entry_staging_sheet", "New_Entries")


def _main_sheet_config(config: dict[str, Any]) -> dict[str, Any]:
    for sheet in config.get("sheets", []):
        if sheet.get("name") == "Single_App" and sheet.get("enabled", True):
            return sheet
    raise WorkbookEntryError("The configured Single_App worksheet is unavailable.")


def _check_path(path: Path) -> None:
    if not path.exists():
        raise FileNotFoundError(f"Active workbook not found: {path.name}")
    if path.suffix.lower() not in {".xlsx", ".xlsm"}:
        raise WorkbookEntryError("The active workbook must be an .xlsx or .xlsm file.")


def _load_readonly(path: Path):
    return load_workbook(path, read_only=True, data_only=True)


def _column_by_alias(
    headers: list[Any],
    aliases: dict[str, list[str]],
    alias_key: str,
) -> int | None:
    expected = {_normalize(alias) for alias in aliases.get(alias_key, [])}
    for col, header in enumerate(headers, start=1):
        if _normalize(header) in expected:
            return col
    return None


def _main_case_rows(ws, config: dict[str, Any]) -> dict[str, list[int]]:
    sheet_cfg = _main_sheet_config(config)
    header_row = sheet_cfg.get("header_row", 3)
    data_start_row = sheet_cfg.get("data_start_row", header_row + 1)
    headers = next(
        ws.iter_rows(min_row=header_row, max_row=header_row, values_only=True),
        (),
    )
    case_col = _column_by_alias(
        list(headers),
        config.get("header_aliases", {}),
        "case_no",
    )
    if case_col is None:
        raise WorkbookEntryError("Could not locate the Case No. column in Single_App.")

    rows: dict[str, list[int]] = {}
    for row_num, (value,) in enumerate(
        ws.iter_rows(
            min_row=data_start_row,
            min_col=case_col,
            max_col=case_col,
            values_only=True,
        ),
        start=data_start_row,
    ):
        case_no = _text(value)
        if case_no:
            rows.setdefault(_normalize(case_no), []).append(row_num)
    return rows


def _case_rows_by_identity(rows: dict[str, list[int]]) -> dict[str, list[int]]:
    identities: dict[str, list[int]] = {}
    for case_no, row_numbers in rows.items():
        identities.setdefault(_case_identity(case_no), []).extend(row_numbers)
    return identities


def _staging_headers(ws) -> dict[str, int]:
    header_values = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ())
    columns = {_normalize(name): idx for idx, name in enumerate(header_values, start=1)}
    missing = [
        label
        for _, label in LEGACY_STAGING_COLUMNS
        if _normalize(label) not in columns
    ]
    if missing:
        raise WorkbookEntryError(
            "The New_Entries sheet has an unexpected layout; missing columns: "
            + ", ".join(missing)
        )
    return {
        key: columns[_normalize(label)]
        for key, label in STAGING_COLUMNS
        if _normalize(label) in columns
    }


def _read_staged_entries(ws) -> list[dict[str, Any]]:
    columns = _staging_headers(ws)
    entries: dict[str, dict[str, Any]] = {}
    case_fields = [key for key, _ in STAGING_COLUMNS if key in CASE_FIELD_ALIASES]
    applicant_fields = list(APPLICANT_FIELDS)

    for row_num, values in enumerate(
        ws.iter_rows(min_row=2, values_only=True),
        start=2,
    ):
        entry_id = _text(values[columns["entry_id"] - 1])
        if not entry_id:
            continue
        entry = entries.setdefault(
            entry_id,
            {
                "entry_id": entry_id,
                "status": _text(values[columns["status"] - 1]),
                "created_at": _text(values[columns["created_at"] - 1]),
                "merged_at": _text(values[columns["merged_at"] - 1]),
                "merge_metadata": "",
                "discarded_at": "",
                "rolled_back_at": "",
                "modified_at": "",
                "staging_rows": [],
                "applicants": [],
            },
        )
        current_status = _text(values[columns["status"] - 1])
        if current_status != entry["status"]:
            raise WorkbookEntryError(
                f"Entry {entry_id} has inconsistent statuses in New_Entries."
            )
        entry["staging_rows"].append(row_num)
        for field in ("merge_metadata", "discarded_at", "rolled_back_at", "modified_at"):
            col = columns.get(field)
            if col and values[col - 1]:
                entry[field] = _text(values[col - 1])
        for field in case_fields:
            entry.setdefault(field, _text(values[columns[field] - 1]))
        applicant = {
            field: _text(values[columns[field] - 1])
            for field in applicant_fields
        }
        try:
            applicant_index = int(values[columns["applicant_index"] - 1] or 0)
        except (TypeError, ValueError):
            applicant_index = len(entry["applicants"]) + 1
        applicant["applicant_index"] = applicant_index
        entry["applicants"].append(applicant)

    for entry in entries.values():
        entry["applicants"].sort(key=lambda applicant: applicant["applicant_index"])
    return list(entries.values())


def _parse_merge_metadata(value: str) -> dict[str, Any]:
    if not value:
        return {}
    try:
        parsed = json.loads(value)
    except json.JSONDecodeError as exc:
        raise WorkbookEntryError("A staged entry has invalid merge metadata.") from exc
    if not isinstance(parsed, dict) or not isinstance(parsed.get("rows", []), list):
        raise WorkbookEntryError("A staged entry has invalid merge metadata.")
    for row in parsed.get("rows", []):
        if (
            not isinstance(row, dict)
            or not isinstance(row.get("cells"), dict)
            or not isinstance(row.get("fingerprint"), str)
        ):
            raise WorkbookEntryError("A staged entry has invalid merge metadata.")
        try:
            row["row"] = int(row["row"])
        except (KeyError, TypeError, ValueError) as exc:
            raise WorkbookEntryError("A staged entry has invalid merge metadata.") from exc
    return parsed


def _merge_rows(value: str) -> list[int]:
    metadata = _parse_merge_metadata(value)
    return [int(item["row"]) for item in metadata.get("rows", []) if "row" in item]


def _entry_request_data(entry: dict[str, Any]) -> dict[str, Any]:
    return {
        **{
            field: entry.get(field, "")
            for field in CASE_FIELD_ALIASES
        },
        "applicants": [
            {field: applicant.get(field, "") for field in APPLICANT_FIELDS}
            for applicant in entry["applicants"]
        ],
    }


def get_staged_entry_details(
    path: Path,
    config: dict[str, Any],
    entry_id: str,
) -> dict[str, Any]:
    _check_path(path)
    with _WORKBOOK_LOCK:
        entry = _find_staged_entry(path, config, entry_id)
        return {
            "entry_id": entry_id,
            "details": _entry_request_data(entry),
        }


def list_new_entries(path: Path, config: dict[str, Any]) -> dict[str, Any]:
    _check_path(path)
    with _WORKBOOK_LOCK:
        wb = _load_readonly(path)
        try:
            staging_name = _staging_sheet_name(config)
            if staging_name not in wb.sheetnames:
                return {"entries": [], "pending_count": 0}
            if "Single_App" not in wb.sheetnames:
                raise WorkbookEntryError("Single_App worksheet does not exist.")
            entries = _read_staged_entries(wb[staging_name])
            existing_rows = _main_case_rows(wb["Single_App"], config)
            existing_case_identities = _case_rows_by_identity(existing_rows)
            summaries = []
            for entry in entries:
                existing = existing_case_identities.get(
                    _case_identity(entry.get("case_no_raw"))
                )
                applicants = entry["applicants"]
                summaries.append(
                    {
                        "entry_id": entry["entry_id"],
                        "status": entry["status"],
                        "created_at": entry["created_at"],
                        "merged_at": entry["merged_at"],
                        "merged_rows": _merge_rows(entry.get("merge_metadata", "")),
                        "merge_backup": _parse_merge_metadata(
                            entry.get("merge_metadata", "")
                        ).get("backup_filename", ""),
                        "discarded_at": entry["discarded_at"],
                        "rolled_back_at": entry["rolled_back_at"],
                        "modified_at": entry["modified_at"],
                        "case_no_raw": entry.get("case_no_raw", ""),
                        "respondent_railway": entry.get("respondent_railway", ""),
                        "lead_applicant": applicants[0]["name"] if applicants else "",
                        "applicant_names": [applicant["name"] for applicant in applicants],
                        "beneficiary_count": len(applicants),
                        "existing_case": bool(existing),
                        "existing_rows": existing or [],
                    }
                )
            pending_count = sum(
                1 for entry in summaries if entry["status"].lower() == "pending"
            )
            return {"entries": summaries, "pending_count": pending_count}
        finally:
            wb.close()


def _q(namespace: str, local_name: str) -> str:
    return f"{{{namespace}}}{local_name}"


def _part_path(target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join("xl", target))


def _worksheet_parts(archive: zipfile.ZipFile) -> dict[str, str]:
    try:
        workbook_root = etree.fromstring(archive.read("xl/workbook.xml"))
        relationships_root = etree.fromstring(
            archive.read("xl/_rels/workbook.xml.rels")
        )
    except (KeyError, etree.XMLSyntaxError) as exc:
        raise WorkbookEntryError("The workbook package is missing valid sheet metadata.") from exc
    relationships = {
        rel.get("Id"): rel.get("Target")
        for rel in relationships_root.findall(_q(PKG_REL_NS, "Relationship"))
    }
    sheets_node = workbook_root.find(_q(MAIN_NS, "sheets"))
    if sheets_node is None:
        raise WorkbookEntryError("The workbook has no worksheet list.")
    parts = {}
    for sheet in sheets_node.findall(_q(MAIN_NS, "sheet")):
        rel_id = sheet.get(_q(DOC_REL_NS, "id"))
        target = relationships.get(rel_id)
        if not target:
            raise WorkbookEntryError(
                f"Could not locate worksheet data for {sheet.get('name', 'unknown sheet')}."
            )
        parts[sheet.get("name", "")] = _part_path(target)
    return parts


def _serialize_xml(root) -> bytes:
    return etree.tostring(
        root,
        encoding="UTF-8",
        xml_declaration=True,
        standalone=True,
    )


def _write_package(
    path: Path,
    updates: dict[str, bytes],
    added_parts: dict[str, bytes] | None = None,
) -> None:
    temporary_path = path.with_name(f".{path.stem}.{uuid.uuid4().hex}.tmp{path.suffix}")
    try:
        with zipfile.ZipFile(path, "r") as source, zipfile.ZipFile(
            temporary_path, "w", compression=zipfile.ZIP_DEFLATED
        ) as target:
            target.comment = source.comment
            for item in source.infolist():
                target.writestr(item, updates.get(item.filename, source.read(item.filename)))
            for part, content in (added_parts or {}).items():
                target.writestr(part, content, compress_type=zipfile.ZIP_DEFLATED)
        os.replace(temporary_path, path)
    finally:
        if temporary_path.exists():
            temporary_path.unlink()


def _inline_cell(row, ref: str, value: Any, style: str | None = None):
    attrs = {"r": ref, "t": "inlineStr"}
    if style:
        attrs["s"] = style
    cell = etree.SubElement(row, _q(MAIN_NS, "c"), attrs)
    inline = etree.SubElement(cell, _q(MAIN_NS, "is"))
    text = etree.SubElement(inline, _q(MAIN_NS, "t"))
    text_value = "" if value is None else str(value)
    if text_value[:1].isspace() or text_value[-1:].isspace():
        text.set(_q(XML_NS, "space"), "preserve")
    text.text = text_value
    return cell


def _create_staging_sheet_xml() -> bytes:
    root = etree.Element(
        _q(MAIN_NS, "worksheet"),
        nsmap={None: MAIN_NS, "r": DOC_REL_NS},
    )
    last_col = get_column_letter(len(STAGING_COLUMNS))
    etree.SubElement(root, _q(MAIN_NS, "dimension"), ref=f"A1:{last_col}1")
    views = etree.SubElement(root, _q(MAIN_NS, "sheetViews"))
    etree.SubElement(views, _q(MAIN_NS, "sheetView"), workbookViewId="0")
    etree.SubElement(root, _q(MAIN_NS, "sheetFormatPr"), defaultRowHeight="15")
    data = etree.SubElement(root, _q(MAIN_NS, "sheetData"))
    header_row = etree.SubElement(data, _q(MAIN_NS, "row"), r="1")
    for col_num, (_, label) in enumerate(STAGING_COLUMNS, start=1):
        _inline_cell(header_row, f"{get_column_letter(col_num)}1", label)
    etree.SubElement(
        root,
        _q(MAIN_NS, "pageMargins"),
        left="0.7",
        right="0.7",
        top="0.75",
        bottom="0.75",
        header="0.3",
        footer="0.3",
    )
    return _serialize_xml(root)


def _new_staging_sheet_parts(archive: zipfile.ZipFile, sheet_name: str):
    workbook_root = etree.fromstring(archive.read("xl/workbook.xml"))
    relationships_root = etree.fromstring(
        archive.read("xl/_rels/workbook.xml.rels")
    )
    content_root = etree.fromstring(archive.read("[Content_Types].xml"))
    sheets_node = workbook_root.find(_q(MAIN_NS, "sheets"))
    if sheets_node is None:
        raise WorkbookEntryError("The workbook has no worksheet list.")

    sheet_ids = [
        int(sheet.get("sheetId", "0"))
        for sheet in sheets_node.findall(_q(MAIN_NS, "sheet"))
    ]
    next_sheet_id = max(sheet_ids, default=0) + 1
    relationship_ids = [
        int(match.group(1))
        for rel in relationships_root.findall(_q(PKG_REL_NS, "Relationship"))
        if (match := re.fullmatch(r"rId(\d+)", rel.get("Id", "")))
    ]
    next_relationship_id = max(relationship_ids, default=0) + 1
    sheet_parts = [
        int(match.group(1))
        for name in archive.namelist()
        if (match := re.fullmatch(r"xl/worksheets/sheet(\d+)\.xml", name))
    ]
    next_part = max(sheet_parts, default=0) + 1
    part_name = f"xl/worksheets/sheet{next_part}.xml"

    sheet = etree.SubElement(
        sheets_node,
        _q(MAIN_NS, "sheet"),
        {
            "name": sheet_name,
            "sheetId": str(next_sheet_id),
            _q(DOC_REL_NS, "id"): f"rId{next_relationship_id}",
        },
    )
    relationship = etree.SubElement(
        relationships_root,
        _q(PKG_REL_NS, "Relationship"),
        {
            "Id": f"rId{next_relationship_id}",
            "Type": WORKSHEET_REL_TYPE,
            "Target": f"worksheets/sheet{next_part}.xml",
        },
    )
    override = etree.SubElement(
        content_root,
        _q(CONTENT_NS, "Override"),
        {
            "PartName": f"/{part_name}",
            "ContentType": WORKSHEET_CONTENT_TYPE,
        },
    )
    updates = {
        "xl/workbook.xml": _serialize_xml(workbook_root),
        "xl/_rels/workbook.xml.rels": _serialize_xml(relationships_root),
        "[Content_Types].xml": _serialize_xml(content_root),
    }
    return part_name, updates, {part_name: _create_staging_sheet_xml()}


def _update_dimension(root, max_row: int, max_col: int) -> None:
    dimension = root.find(_q(MAIN_NS, "dimension"))
    if dimension is None:
        dimension = etree.Element(_q(MAIN_NS, "dimension"))
        root.insert(0, dimension)
        start = "A1"
    else:
        start = dimension.get("ref", "A1").split(":")[0]
    end = f"{get_column_letter(max_col)}{max_row}"
    dimension.set("ref", f"{start}:{end}" if start != end else start)


def _max_row_number(root) -> int:
    data = root.find(_q(MAIN_NS, "sheetData"))
    if data is None:
        return 0
    return max(
        (int(row.get("r", "0")) for row in data.findall(_q(MAIN_NS, "row"))),
        default=0,
    )


def _ensure_staging_columns(path: Path, sheet_name: str) -> None:
    wb = _load_readonly(path)
    try:
        if sheet_name not in wb.sheetnames:
            return
        ws = wb[sheet_name]
        headers = list(next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ()))
        existing = {_normalize(header) for header in headers}
        missing = [
            (key, label)
            for key, label in STAGING_COLUMNS
            if _normalize(label) not in existing
        ]
    finally:
        wb.close()
    if not missing:
        return

    with zipfile.ZipFile(path, "r") as archive:
        part = _worksheet_parts(archive).get(sheet_name)
        if not part:
            raise WorkbookEntryError(f"{sheet_name} worksheet is unavailable.")
        root = etree.fromstring(archive.read(part))
        data = root.find(_q(MAIN_NS, "sheetData"))
        header_row = next(
            (
                row for row in data.findall(_q(MAIN_NS, "row"))
                if row.get("r") == "1"
            ),
            None,
        ) if data is not None else None
        if header_row is None:
            raise WorkbookEntryError(f"{sheet_name} worksheet has no header row.")
        next_col = max(len(headers), 0) + 1
        for _, label in missing:
            _inline_cell(header_row, f"{get_column_letter(next_col)}1", label)
            next_col += 1
        _update_dimension(root, max(1, _max_row_number(root)), next_col - 1)
        updates = {part: _serialize_xml(root)}
    _write_package(path, updates)


def _append_inline_rows(root, rows: list[list[Any]], start_row: int) -> list[int]:
    data = root.find(_q(MAIN_NS, "sheetData"))
    if data is None:
        data = etree.SubElement(root, _q(MAIN_NS, "sheetData"))
    written_rows = []
    for offset, values in enumerate(rows):
        row_num = start_row + offset
        row = etree.SubElement(data, _q(MAIN_NS, "row"), r=str(row_num))
        for col_num, value in enumerate(values, start=1):
            _inline_cell(row, f"{get_column_letter(col_num)}{row_num}", value)
        written_rows.append(row_num)
    if rows:
        _update_dimension(root, start_row + len(rows) - 1, len(rows[0]))
    return written_rows


def _remove_sheet_rows(root, row_numbers: list[int]) -> None:
    data = root.find(_q(MAIN_NS, "sheetData"))
    if data is None:
        raise WorkbookEntryError("New_Entries worksheet has no sheet data.")
    removed = sorted(set(row_numbers))
    for row in list(data.findall(_q(MAIN_NS, "row"))):
        old_num = int(row.get("r", "0"))
        if old_num in removed:
            data.remove(row)
            continue
        shift = sum(1 for removed_num in removed if removed_num < old_num)
        if not shift:
            continue
        new_num = old_num - shift
        row.set("r", str(new_num))
        for cell in row.findall(_q(MAIN_NS, "c")):
            ref = cell.get("r")
            if not ref:
                continue
            col_letters, _ = coordinate_from_string(ref)
            cell.set("r", f"{col_letters}{new_num}")
    _update_dimension(root, max(1, _max_row_number(root)), len(STAGING_COLUMNS))


def _read_staging_header(path: Path, staging_name: str) -> bool:
    wb = _load_readonly(path)
    try:
        if staging_name not in wb.sheetnames:
            return False
        _staging_headers(wb[staging_name])
        return True
    finally:
        wb.close()


def _stage_row_values(
    entry_id: str,
    created_at: str,
    request: NewEntryRequest,
    applicant_index: int,
    applicant: dict[str, Any],
) -> list[Any]:
    case_values = request.model_dump(exclude={"applicants"})
    values = {
        **case_values,
        "entry_id": entry_id,
        "status": "Pending",
        "created_at": created_at,
        "merged_at": "",
        "merge_metadata": "",
        "discarded_at": "",
        "rolled_back_at": "",
        "modified_at": "",
        "applicant_index": applicant_index,
        **applicant,
    }
    return [values.get(key, "") for key, _ in STAGING_COLUMNS]


def _append_rows_to_sheet(
    path: Path,
    sheet_name: str,
    rows: list[list[Any]],
) -> None:
    updates: dict[str, bytes] = {}
    added_parts: dict[str, bytes] = {}
    with zipfile.ZipFile(path, "r") as archive:
        parts = _worksheet_parts(archive)
        if sheet_name not in parts:
            if sheet_name == "Single_App":
                raise WorkbookEntryError("Single_App worksheet does not exist.")
            part, updates, added_parts = _new_staging_sheet_parts(archive, sheet_name)
            root = etree.fromstring(added_parts[part])
            start_row = 2
        else:
            part = parts[sheet_name]
            if not _read_staging_header(path, sheet_name):
                raise WorkbookEntryError(f"{sheet_name} worksheet is unavailable.")
            root = etree.fromstring(archive.read(part))
            start_row = _max_row_number(root) + 1
        _append_inline_rows(root, rows, start_row)
        if part in added_parts:
            added_parts[part] = _serialize_xml(root)
        else:
            updates[part] = _serialize_xml(root)
    _write_package(path, updates, added_parts)


def stage_new_entry(
    path: Path,
    request: NewEntryRequest,
    config: dict[str, Any],
) -> dict[str, Any]:
    _check_path(path)
    with _WORKBOOK_LOCK:
        staging_name = _staging_sheet_name(config)
        if staging_name == "Single_App":
            raise WorkbookEntryError("The staging worksheet cannot be Single_App.")
        _ensure_staging_columns(path, staging_name)
        entry_id = str(uuid.uuid4())
        created_at = dt.datetime.now().isoformat(timespec="seconds")
        rows = [
            _stage_row_values(
                entry_id,
                created_at,
                request,
                applicant_index,
                applicant.model_dump(),
            )
            for applicant_index, applicant in enumerate(request.applicants, start=1)
        ]
        _append_rows_to_sheet(path, staging_name, rows)
        _log_entry_activity(
            path,
            "stage",
            entry_id=entry_id,
            case_no_raw=request.case_no_raw,
        )
        return {
            "entry_id": entry_id,
            "status": "Pending",
            "case_no_raw": request.case_no_raw,
            "beneficiary_count": len(request.applicants),
            "message": "Entry saved to New_Entries.",
        }


def _find_staged_entry(path: Path, config: dict[str, Any], entry_id: str) -> dict[str, Any]:
    wb = _load_readonly(path)
    try:
        staging_name = _staging_sheet_name(config)
        if staging_name not in wb.sheetnames:
            raise WorkbookEntryError("There are no staged entries in the active workbook.")
        entry = next(
            (
                item for item in _read_staged_entries(wb[staging_name])
                if item["entry_id"] == entry_id
            ),
            None,
        )
        if entry is None:
            raise WorkbookEntryError("The selected staged entry was not found.")
        return entry
    finally:
        wb.close()


def _replace_staging_entry(
    path: Path,
    staging_name: str,
    old_entry: dict[str, Any],
    request: NewEntryRequest,
) -> None:
    created_at = old_entry["created_at"]
    modified_at = dt.datetime.now().isoformat(timespec="seconds")
    rows = [
        _stage_row_values(
            old_entry["entry_id"],
            created_at,
            request,
            applicant_index,
            applicant.model_dump(),
        )
        for applicant_index, applicant in enumerate(request.applicants, start=1)
    ]
    modified_col = next(
        index for index, (key, _) in enumerate(STAGING_COLUMNS) if key == "modified_at"
    )
    for row in rows:
        row[modified_col] = modified_at

    with zipfile.ZipFile(path, "r") as archive:
        parts = _worksheet_parts(archive)
        part = parts.get(staging_name)
        if not part:
            raise WorkbookEntryError("New_Entries worksheet is unavailable.")
        root = etree.fromstring(archive.read(part))
        _remove_sheet_rows(root, old_entry["staging_rows"])
        start_row = _max_row_number(root) + 1
        _append_inline_rows(root, rows, start_row)
        updates = {part: _serialize_xml(root)}
    _write_package(path, updates)


def update_staged_entry(
    path: Path,
    config: dict[str, Any],
    entry_id: str,
    request: NewEntryRequest,
) -> dict[str, Any]:
    _check_path(path)
    with _WORKBOOK_LOCK:
        staging_name = _staging_sheet_name(config)
        _ensure_staging_columns(path, staging_name)
        entry = _find_staged_entry(path, config, entry_id)
        if entry["status"].lower() != "pending":
            raise WorkbookEntryError("Only pending entries can be edited.")
        backup = _backup_path(path, "edit")
        shutil.copy2(path, backup)
        _replace_staging_entry(path, staging_name, entry, request)
        _log_entry_activity(
            path,
            "edit",
            entry_id=entry_id,
            case_no_raw=request.case_no_raw,
            backup_filename=backup.name,
        )
        return {
            "entry_id": entry_id,
            "backup_filename": backup.name,
            "message": "Pending entry updated.",
        }


def _set_entry_status(
    path: Path,
    config: dict[str, Any],
    entry_id: str,
    status: str,
    action: str,
) -> dict[str, Any]:
    staging_name = _staging_sheet_name(config)
    _ensure_staging_columns(path, staging_name)
    entry = _find_staged_entry(path, config, entry_id)
    current_status = entry["status"].lower()
    if action == "discard" and current_status != "pending":
        raise WorkbookEntryError("Only pending entries can be discarded.")
    if action == "reopen" and current_status not in {"discarded", "rolled back"}:
        raise WorkbookEntryError("Only discarded or rolled-back entries can be reopened.")

    backup = _backup_path(path, action)
    shutil.copy2(path, backup)
    wb = _load_readonly(path)
    try:
        columns = _staging_headers(wb[staging_name])
    finally:
        wb.close()
    with zipfile.ZipFile(path, "r") as archive:
        parts = _worksheet_parts(archive)
        part = parts.get(staging_name)
        if not part:
            raise WorkbookEntryError("New_Entries worksheet is unavailable.")
        root = etree.fromstring(archive.read(part))
        timestamp = dt.datetime.now().isoformat(timespec="seconds")
        for row_num in entry["staging_rows"]:
            _set_cell_value(root, row_num, columns["status"], status)
            if action == "discard":
                _set_cell_value(root, row_num, columns["discarded_at"], timestamp)
            else:
                _set_cell_value(root, row_num, columns["discarded_at"], "")
                _set_cell_value(root, row_num, columns["modified_at"], timestamp)
                if current_status == "rolled back":
                    _set_cell_value(root, row_num, columns["merged_at"], "")
                    _set_cell_value(root, row_num, columns["rolled_back_at"], "")
                    _set_cell_value(root, row_num, columns["merge_metadata"], "")
        updates = {part: _serialize_xml(root)}
    _write_package(path, updates)
    _log_entry_activity(
        path,
        action,
        entry_id=entry_id,
        case_no_raw=entry.get("case_no_raw", ""),
        backup_filename=backup.name,
    )
    return {
        "entry_id": entry_id,
        "backup_filename": backup.name,
        "message": f"Entry marked {status}.",
    }


def discard_staged_entry(path: Path, config: dict[str, Any], entry_id: str) -> dict[str, Any]:
    _check_path(path)
    with _WORKBOOK_LOCK:
        return _set_entry_status(path, config, entry_id, "Discarded", "discard")


def reopen_staged_entry(path: Path, config: dict[str, Any], entry_id: str) -> dict[str, Any]:
    _check_path(path)
    with _WORKBOOK_LOCK:
        return _set_entry_status(path, config, entry_id, "Pending", "reopen")


def _main_layout(ws, config: dict[str, Any]) -> dict[str, Any]:
    sheet_cfg = _main_sheet_config(config)
    header_row = sheet_cfg.get("header_row", 3)
    start_row = sheet_cfg.get("data_start_row", header_row + 1)
    headers = list(
        next(ws.iter_rows(min_row=header_row, max_row=header_row, values_only=True), ())
    )
    aliases = config.get("header_aliases", {})
    case_columns = {}
    for field, alias_key in CASE_FIELD_ALIASES.items():
        col = _column_by_alias(headers, aliases, alias_key)
        if col is None:
            raise WorkbookEntryError(
                f"Could not locate the {alias_key.replace('_', ' ')} column in Single_App."
            )
        case_columns[field] = col

    slot_starts = [
        col
        for col, header in enumerate(headers, start=1)
        if _normalize(header).startswith("name of the applicant")
    ]
    slots = []
    for index, start_col in enumerate(slot_starts):
        end_col = slot_starts[index + 1] if index + 1 < len(slot_starts) else len(headers) + 1
        slot = {}
        for col in range(start_col, end_col):
            header = _normalize(headers[col - 1])
            for field, prefixes in APPLICANT_HEADER_PREFIXES.items():
                if header.startswith(prefixes):
                    slot[field] = col
                    break
        missing = [field for field in APPLICANT_FIELDS if field not in slot]
        if missing:
            raise WorkbookEntryError(
                "Single_App applicant columns are incomplete: " + ", ".join(missing)
            )
        slots.append(slot)
    if not slots:
        raise WorkbookEntryError("Could not locate applicant columns in Single_App.")
    return {
        "header_row": header_row,
        "start_row": start_row,
        "case_columns": case_columns,
        "slots": slots,
        "max_column": max(ws.max_column, len(headers)),
    }


def _style_map(row) -> dict[int, str]:
    styles = {}
    if row is None:
        return styles
    for cell in row.findall(_q(MAIN_NS, "c")):
        ref = cell.get("r")
        if not ref:
            continue
        col_letters, _ = coordinate_from_string(ref)
        style = cell.get("s")
        if style:
            styles[column_index_from_string(col_letters)] = style
    return styles


def _fingerprint_cells(cells: dict[str, str]) -> str:
    encoded = json.dumps(cells, sort_keys=True, ensure_ascii=False, separators=(",", ":"))
    return hashlib.sha256(encoded.encode("utf-8")).hexdigest()


def _entry_row_cells(
    entry: dict[str, Any],
    layout: dict[str, Any],
) -> list[dict[str, str]]:
    case_columns = layout["case_columns"]
    slots = layout["slots"]
    written_columns = sorted(set(case_columns.values()).union(
        col for slot in slots for col in slot.values()
    ))
    rows = []
    for offset in range(0, len(entry["applicants"]), len(slots)):
        row_values = {
            col: entry.get(field, "")
            for field, col in case_columns.items()
        }
        for slot, applicant in zip(slots, entry["applicants"][offset : offset + len(slots)]):
            for field, col in slot.items():
                row_values[col] = applicant.get(field, "")
        rows.append(
            {
                str(col): "" if row_values.get(col) is None else str(row_values.get(col))
                for col in written_columns
            }
        )
    return rows


def _append_main_rows(
    root,
    layout: dict[str, Any],
    entries: list[dict[str, Any]],
    first_row: int,
    style_row_num: int,
) -> dict[str, list[dict[str, Any]]]:
    data = root.find(_q(MAIN_NS, "sheetData"))
    if data is None:
        raise WorkbookEntryError("Single_App worksheet has no sheet data.")
    rows_by_num = {
        int(row.get("r", "0")): row
        for row in data.findall(_q(MAIN_NS, "row"))
    }
    style_row = rows_by_num.get(style_row_num)
    styles = _style_map(style_row)
    max_column = layout["max_column"]
    appended_rows: dict[str, list[dict[str, Any]]] = {}
    current_row = first_row

    for entry in entries:
        entry_rows = appended_rows.setdefault(entry["entry_id"], [])
        for cells in _entry_row_cells(entry, layout):
            row = etree.SubElement(
                data,
                _q(MAIN_NS, "row"),
                {"r": str(current_row), "spans": f"1:{max_column}"},
            )
            for col, value in ((int(col), value) for col, value in cells.items()):
                _inline_cell(
                    row,
                    f"{get_column_letter(col)}{current_row}",
                    value,
                    styles.get(col),
                )
            entry_rows.append(
                {
                    "row": current_row,
                    "cells": cells,
                    "fingerprint": _fingerprint_cells(cells),
                }
            )
            current_row += 1

    if appended_rows:
        existing_max_row = _max_row_number(root)
        final_row = max(
            item["row"]
            for entry_rows in appended_rows.values()
            for item in entry_rows
        )
        _update_dimension(root, max(existing_max_row, final_row), max_column)
    return appended_rows


def _set_cell_value(root, row_num: int, col_num: int, value: str) -> None:
    data = root.find(_q(MAIN_NS, "sheetData"))
    if data is None:
        raise WorkbookEntryError("New_Entries worksheet has no sheet data.")
    row = next(
        (
            candidate
            for candidate in data.findall(_q(MAIN_NS, "row"))
            if int(candidate.get("r", "0")) == row_num
        ),
        None,
    )
    if row is None:
        raise WorkbookEntryError(f"Staging row {row_num} no longer exists.")
    ref = f"{get_column_letter(col_num)}{row_num}"
    cell = next(
        (
            candidate
            for candidate in row.findall(_q(MAIN_NS, "c"))
            if candidate.get("r") == ref
        ),
        None,
    )
    if cell is None:
        cell = etree.SubElement(row, _q(MAIN_NS, "c"), {"r": ref})
    style = cell.get("s")
    cell.clear()
    cell.set("r", ref)
    cell.set("t", "inlineStr")
    if style:
        cell.set("s", style)
    inline = etree.SubElement(cell, _q(MAIN_NS, "is"))
    text = etree.SubElement(inline, _q(MAIN_NS, "t"))
    text.text = value


def _clear_cell_value(root, row_num: int, col_num: int) -> None:
    data = root.find(_q(MAIN_NS, "sheetData"))
    if data is None:
        raise WorkbookEntryError("Single_App worksheet has no sheet data.")
    row = next(
        (
            candidate for candidate in data.findall(_q(MAIN_NS, "row"))
            if int(candidate.get("r", "0")) == row_num
        ),
        None,
    )
    if row is None:
        raise WorkbookEntryError(f"Single_App row {row_num} no longer exists.")
    ref = f"{get_column_letter(col_num)}{row_num}"
    cell = next(
        (
            candidate for candidate in row.findall(_q(MAIN_NS, "c"))
            if candidate.get("r") == ref
        ),
        None,
    )
    if cell is None:
        return
    style = cell.get("s")
    cell.clear()
    cell.set("r", ref)
    if style:
        cell.set("s", style)


def _backup_path(path: Path, action: str = "merge") -> Path:
    backup_dir = path.parent / "backups"
    backup_dir.mkdir(parents=True, exist_ok=True)
    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    return backup_dir / f"{path.stem}_before_{action}_{stamp}{path.suffix}"


def _activity_path(path: Path) -> Path:
    return path.parent / f"{path.stem}_entry_activity.csv"


def _log_entry_activity(
    path: Path,
    action: str,
    entry_id: str = "",
    case_no_raw: str = "",
    rows: list[int] | None = None,
    backup_filename: str = "",
) -> None:
    log_path = _activity_path(path)
    write_header = not log_path.exists()
    with open(log_path, "a", newline="", encoding="utf-8") as file:
        writer = csv.DictWriter(
            file,
            fieldnames=[
                "timestamp",
                "workbook",
                "action",
                "entry_id",
                "case_no",
                "rows",
                "backup",
            ],
        )
        if write_header:
            writer.writeheader()
        writer.writerow(
            {
                "timestamp": dt.datetime.now().isoformat(timespec="seconds"),
                "workbook": path.name,
                "action": action,
                "entry_id": entry_id,
                "case_no": case_no_raw,
                "rows": ", ".join(str(row) for row in (rows or [])),
                "backup": backup_filename,
            }
        )


def list_entry_activity(path: Path, limit: int = 100) -> list[dict[str, str]]:
    log_path = _activity_path(path)
    if not log_path.exists():
        return []
    with open(log_path, "r", newline="", encoding="utf-8") as file:
        events = list(csv.DictReader(file))
    return list(reversed(events[-max(1, min(limit, 500)):]))


def list_workbook_backups(path: Path) -> list[dict[str, Any]]:
    backup_dir = path.parent / "backups"
    if not backup_dir.exists():
        return []
    prefix = f"{path.stem}_before_"
    backups = []
    for candidate in backup_dir.iterdir():
        if (
            candidate.is_file()
            and candidate.name.startswith(prefix)
            and candidate.suffix.lower() == path.suffix.lower()
        ):
            stats = candidate.stat()
            backups.append(
                {
                    "filename": candidate.name,
                    "created_at": dt.datetime.fromtimestamp(
                        stats.st_mtime
                    ).isoformat(timespec="seconds"),
                    "size_bytes": stats.st_size,
                }
            )
    return sorted(backups, key=lambda item: item["created_at"], reverse=True)


def restore_workbook_backup(path: Path, filename: str) -> dict[str, str]:
    _check_path(path)
    backup_dir = (path.parent / "backups").resolve()
    backup = (backup_dir / Path(filename).name).resolve()
    if (
        backup.parent != backup_dir
        or not backup.name.startswith(f"{path.stem}_before_")
        or backup.suffix.lower() != path.suffix.lower()
        or not backup.is_file()
    ):
        raise WorkbookEntryError("The selected backup does not belong to this workbook.")
    if not zipfile.is_zipfile(backup):
        raise WorkbookEntryError("The selected backup is not a valid Excel workbook.")
    try:
        backup_workbook = load_workbook(backup, read_only=True, data_only=True)
    except (InvalidFileException, KeyError, OSError, ValueError, zipfile.BadZipFile) as exc:
        raise WorkbookEntryError("The selected backup is not a readable Excel workbook.") from exc
    try:
        if "Single_App" not in backup_workbook.sheetnames:
            raise WorkbookEntryError(
                "The selected backup does not contain the Single_App worksheet."
            )
    finally:
        backup_workbook.close()

    with _WORKBOOK_LOCK:
        safety_backup = _backup_path(path, "restore")
        shutil.copy2(path, safety_backup)
        temporary_path = path.with_name(
            f".{path.stem}.{uuid.uuid4().hex}.restore{path.suffix}"
        )
        try:
            shutil.copy2(backup, temporary_path)
            os.replace(temporary_path, path)
        finally:
            if temporary_path.exists():
                temporary_path.unlink()
        _log_entry_activity(
            path,
            "restore_backup",
            backup_filename=backup.name,
        )
        return {
            "backup_filename": backup.name,
            "safety_backup_filename": safety_backup.name,
            "message": f"Restored workbook from {backup.name}.",
        }


def _read_row_snapshot(ws, row_num: int, expected_cells: dict[str, str]) -> dict[str, str]:
    return {
        col: "" if ws.cell(row_num, int(col)).value is None
        else str(ws.cell(row_num, int(col)).value)
        for col in expected_cells
    }


def _row_has_untracked_values(
    ws,
    row_num: int,
    expected_cells: dict[str, str],
) -> bool:
    expected_columns = {int(col) for col in expected_cells}
    values = next(
        ws.iter_rows(min_row=row_num, max_row=row_num, values_only=True),
        (),
    )
    return any(
        value is not None and str(value) != ""
        for col_num, value in enumerate(values, start=1)
        if col_num not in expected_columns
    )


def _verify_rollback_persisted(path: Path, snapshots: list[dict[str, Any]]) -> None:
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        if "Single_App" not in wb.sheetnames:
            raise WorkbookEntryError(
                "Rollback could not be verified: Single_App worksheet is missing."
            )
        ws = wb["Single_App"]
        for snapshot in snapshots:
            row_num = int(snapshot["row"])
            values = next(
                ws.iter_rows(min_row=row_num, max_row=row_num, values_only=True),
                (),
            )
            if any(value is not None and str(value) != "" for value in values):
                raise WorkbookEntryError(
                    f"Rollback could not be verified: Single_App row {row_num} "
                    "still contains data."
                )
    finally:
        wb.close()


def _infer_merge_rows(ws, layout: dict[str, Any], entry: dict[str, Any]) -> list[dict[str, Any]]:
    expected_rows = _entry_row_cells(entry, layout)
    matches = []
    for expected in expected_rows:
        candidate_rows = []
        for row_num in range(layout["start_row"], ws.max_row + 1):
            current = _read_row_snapshot(ws, row_num, expected)
            if current == expected:
                candidate_rows.append(row_num)
        if len(candidate_rows) != 1:
            raise WorkbookEntryError(
                "This older merged entry has no saved row map and cannot be matched "
                "uniquely. Use a pre-merge backup or review it manually."
            )
        matches.append(candidate_rows[0])
    if matches != sorted(set(matches)):
        raise WorkbookEntryError("Could not safely identify the merged rows for rollback.")
    return [
        {
            "row": row_num,
            "cells": expected,
            "fingerprint": _fingerprint_cells(expected),
        }
        for row_num, expected in zip(matches, expected_rows)
    ]


def rollback_merged_entry(
    path: Path,
    config: dict[str, Any],
    entry_id: str,
) -> dict[str, Any]:
    _check_path(path)
    with _WORKBOOK_LOCK:
        staging_name = _staging_sheet_name(config)
        _ensure_staging_columns(path, staging_name)
        entry = _find_staged_entry(path, config, entry_id)
        if entry["status"].lower() != "merged":
            raise WorkbookEntryError("Only merged entries can be rolled back.")

        wb = load_workbook(path, read_only=True, data_only=False)
        try:
            if "Single_App" not in wb.sheetnames:
                raise WorkbookEntryError("Single_App worksheet does not exist.")
            main_ws = wb["Single_App"]
            layout = _main_layout(main_ws, config)
            metadata = _parse_merge_metadata(entry.get("merge_metadata", ""))
            snapshots = metadata.get("rows") or _infer_merge_rows(
                main_ws, layout, entry
            )
            for snapshot in snapshots:
                row_num = int(snapshot["row"])
                if row_num < layout["start_row"] or row_num > main_ws.max_row:
                    raise WorkbookEntryError(
                        "Rollback stopped safely: the recorded Single_App row is missing."
                    )
                expected = snapshot["cells"]
                actual = _read_row_snapshot(main_ws, row_num, expected)
                if (
                    actual != expected
                    or _fingerprint_cells(actual) != snapshot.get("fingerprint")
                    or _row_has_untracked_values(main_ws, row_num, expected)
                ):
                    raise WorkbookEntryError(
                        f"Rollback stopped safely: Single_App row {row_num} has "
                        "changed since this entry was merged."
                    )
        finally:
            wb.close()

        rows = [int(snapshot["row"]) for snapshot in snapshots]
        if len(rows) != len(set(rows)):
            raise WorkbookEntryError("Merge metadata contains duplicate row numbers.")

        backup = _backup_path(path, "rollback")
        shutil.copy2(path, backup)
        with zipfile.ZipFile(path, "r") as archive:
            parts = _worksheet_parts(archive)
            staging_part = parts.get(staging_name)
            main_part = parts.get("Single_App")
            if not staging_part or not main_part:
                raise WorkbookEntryError("Required workbook worksheets are missing.")
            staging_root = etree.fromstring(archive.read(staging_part))
            main_root = etree.fromstring(archive.read(main_part))
            wb = _load_readonly(path)
            try:
                staging_columns = _staging_headers(wb[staging_name])
            finally:
                wb.close()
            rolled_back_at = dt.datetime.now().isoformat(timespec="seconds")
            for snapshot in snapshots:
                row_num = int(snapshot["row"])
                for col in snapshot["cells"]:
                    _clear_cell_value(main_root, row_num, int(col))
            for row_num in entry["staging_rows"]:
                _set_cell_value(staging_root, row_num, staging_columns["status"], "Rolled Back")
                _set_cell_value(
                    staging_root,
                    row_num,
                    staging_columns["rolled_back_at"],
                    rolled_back_at,
                )
                _set_cell_value(
                    staging_root,
                    row_num,
                    staging_columns["modified_at"],
                    rolled_back_at,
                )
            _set_cell_value(
                staging_root,
                entry["staging_rows"][0],
                staging_columns["merge_metadata"],
                json.dumps({"rows": snapshots}, separators=(",", ":"), ensure_ascii=False),
            )
            updates = {
                staging_part: _serialize_xml(staging_root),
                main_part: _serialize_xml(main_root),
            }
        _write_package(path, updates)
        _verify_rollback_persisted(path, snapshots)
        _log_entry_activity(
            path,
            "rollback",
            entry_id=entry_id,
            case_no_raw=entry.get("case_no_raw", ""),
            rows=rows,
            backup_filename=backup.name,
        )
        return {
            "entry_id": entry_id,
            "rows": rows,
            "backup_filename": backup.name,
            "message": f"Rolled back the entry from Single_App row(s) {', '.join(map(str, rows))}.",
        }


def merge_new_entries(
    path: Path,
    config: dict[str, Any],
    confirm_existing_cases: bool = False,
    entry_ids: list[str] | None = None,
) -> dict[str, Any]:
    _check_path(path)
    with _WORKBOOK_LOCK:
        staging_name = _staging_sheet_name(config)
        _ensure_staging_columns(path, staging_name)
        wb = _load_readonly(path)
        try:
            if staging_name not in wb.sheetnames:
                return {
                    "merged": 0,
                    "requires_confirmation": False,
                    "message": "There are no staged entries to merge.",
                }
            if "Single_App" not in wb.sheetnames:
                raise WorkbookEntryError("Single_App worksheet does not exist.")
            staged_entries = _read_staged_entries(wb[staging_name])
            if entry_ids is None:
                pending = [
                    entry for entry in staged_entries
                    if entry["status"].lower() == "pending"
                ]
            else:
                by_id = {entry["entry_id"]: entry for entry in staged_entries}
                missing = [entry_id for entry_id in entry_ids if entry_id not in by_id]
                if missing:
                    raise WorkbookEntryError(
                        "One or more selected entries no longer exist. Refresh the list."
                    )
                pending = [by_id[entry_id] for entry_id in dict.fromkeys(entry_ids)]
                if any(entry["status"].lower() != "pending" for entry in pending):
                    raise WorkbookEntryError(
                        "Only pending entries can be merged. Refresh the list and retry."
                    )
            if not pending:
                return {
                    "merged": 0,
                    "requires_confirmation": False,
                    "message": "There are no pending entries to merge.",
                }

            existing_rows = _main_case_rows(wb["Single_App"], config)
            existing_case_identities = _case_rows_by_identity(existing_rows)
            conflicts = [
                {
                    "entry_id": entry["entry_id"],
                    "case_no_raw": entry.get("case_no_raw", ""),
                    "existing_rows": existing_case_identities.get(
                        _case_identity(entry.get("case_no_raw")), []
                    ),
                }
                for entry in pending
                if existing_case_identities.get(
                    _case_identity(entry.get("case_no_raw"))
                )
            ]
            if conflicts and not confirm_existing_cases:
                return {
                    "merged": 0,
                    "requires_confirmation": True,
                    "conflicts": conflicts,
                    "message": "Some case numbers already exist in Single_App.",
                }
            main_layout = _main_layout(wb["Single_App"], config)
            staging_columns = _staging_headers(wb[staging_name])
            max_main_row = wb["Single_App"].max_row
            style_row_num = max(
                (row for rows in existing_rows.values() for row in rows),
                default=main_layout["start_row"],
            )
            first_new_row = max_main_row + 1
            staging_row_numbers = [
                row_num for entry in pending for row_num in entry["staging_rows"]
            ]
            entry_count = len(pending)
            applicant_count = sum(len(entry["applicants"]) for entry in pending)
        finally:
            wb.close()

        backup = _backup_path(path)
        shutil.copy2(path, backup)

        with zipfile.ZipFile(path, "r") as archive:
            parts = _worksheet_parts(archive)
            staging_part = parts.get(staging_name)
            main_part = parts.get("Single_App")
            if not staging_part or not main_part:
                raise WorkbookEntryError("Required workbook worksheets are missing.")
            staging_root = etree.fromstring(archive.read(staging_part))
            main_root = etree.fromstring(archive.read(main_part))
            status_col = staging_columns["status"]
            merged_at_col = staging_columns["merged_at"]
            merge_metadata_col = staging_columns["merge_metadata"]
            merged_at = dt.datetime.now().isoformat(timespec="seconds")
            for row_num in staging_row_numbers:
                _set_cell_value(staging_root, row_num, status_col, "Merged")
                _set_cell_value(staging_root, row_num, merged_at_col, merged_at)
            merged_rows_by_entry = _append_main_rows(
                main_root,
                main_layout,
                pending,
                first_new_row,
                style_row_num,
            )
            for entry in pending:
                rows = merged_rows_by_entry[entry["entry_id"]]
                _set_cell_value(
                    staging_root,
                    entry["staging_rows"][0],
                    merge_metadata_col,
                    json.dumps(
                        {"rows": rows, "backup_filename": backup.name},
                        separators=(",", ":"),
                        ensure_ascii=False,
                    ),
                )
            updates = {
                staging_part: _serialize_xml(staging_root),
                main_part: _serialize_xml(main_root),
            }
        _write_package(path, updates)
        for entry in pending:
            _log_entry_activity(
                path,
                "merge",
                entry_id=entry["entry_id"],
                case_no_raw=entry.get("case_no_raw", ""),
                rows=[item["row"] for item in merged_rows_by_entry[entry["entry_id"]]],
                backup_filename=backup.name,
            )
        return {
            "merged": entry_count,
            "beneficiaries": applicant_count,
            "entries": [
                {
                    "entry_id": entry["entry_id"],
                    "case_no_raw": entry.get("case_no_raw", ""),
                    "rows": [
                        item["row"] for item in merged_rows_by_entry[entry["entry_id"]]
                    ],
                }
                for entry in pending
            ],
            "requires_confirmation": False,
            "backup_filename": backup.name,
            "message": f"Merged {entry_count} case entry/entries into Single_App.",
        }
