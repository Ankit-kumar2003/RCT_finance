from __future__ import annotations

import zipfile
from pathlib import Path

from lxml import etree
from openpyxl import Workbook, load_workbook
from pydantic import ValidationError
import pytest

from app.models import MergeNewEntriesRequest, NewEntryApplicant, NewEntryRequest
from app.main import (
    _STATE,
    create_new_entry,
    get_new_entry_details,
    get_new_entries,
    merge_staged_entries,
)
from app.reader import ExcelCaseReader, load_config
from app.workbook_entries import list_new_entries, merge_new_entries, stage_new_entry
from app.workbook_entries import (
    discard_staged_entry,
    get_staged_entry_details,
    list_entry_activity,
    list_workbook_backups,
    reopen_staged_entry,
    restore_workbook_backup,
    rollback_merged_entry,
    update_staged_entry,
)

ROOT = Path(__file__).resolve().parent.parent
CFG = load_config(ROOT / "config" / "sheets_config.yaml")
MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"

HEADERS = [
    "Case No.",
    "Respondent Railway",
    "Date of Decree",
    "Decreed amount",
    "Amount of interest on money",
    "The amount deposited by the respondent Railway along with interest",
    "Date of deposit of money by the respondent Railway",
    "UTR No.",
    "Total number of beneficiaries",
    "Verification date",
    "Name of the Applicant1",
    "Account No.1",
    "Bank Name1",
    "Branch Name1",
    "IFSC Code1",
    "Aadhar Card1",
    "Pan Card1",
    "NEFT1",
    "FDR1",
    "Total Compensation1",
    "Type of Compensastion1",
    "Judgement Text1",
    "Name of the Applicant2",
    "Account No.2",
    "Bank Name2",
    "Branch Name2",
    "IFSC Code2",
    "Aadhar Card2",
    "Pan Card2",
    "NEFT2",
    "FDR2",
    "Total Compensation2",
    "Type of Compensastion2",
    "Judgement Text2",
    "Address",
    "Applicant Advocate",
]


def _create_workbook(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Single_App"
    for col, header in enumerate(HEADERS, start=1):
        ws.cell(3, col, header)

    existing_row = [
        "77/2024",
        "Central Railway",
        "01.01.2020",
        "50",
        "40",
        "=D4+E4",
        "02.02.2020",
        "UTR-OLD",
        "5",
        "03.03.2020",
        "Existing Applicant One",
        "111111",
        "Bank A",
        "Branch A",
        "IFSC0001",
        "1111",
        "AAAAA1111A",
        "10",
        "20",
        "30",
        "FD",
        "Existing order one",
        "Existing Applicant Two",
        "222222",
        "Bank B",
        "Branch B",
        "IFSC0002",
        "2222",
        "BBBBB2222B",
        "15",
        "25",
        "40",
        "FD",
        "Existing order two",
        "Test Address",
        "Test Advocate",
    ]
    for col, value in enumerate(existing_row, start=1):
        ws.cell(4, col, value)
    wb.save(path)

    with zipfile.ZipFile(path, "r") as source:
        contents = {item.filename: source.read(item.filename) for item in source.infolist()}
    sheet_root = etree.fromstring(contents["xl/worksheets/sheet1.xml"])
    formula_cell = sheet_root.xpath(
        ".//m:c[@r='F4']", namespaces={"m": MAIN_NS}
    )[0]
    cached_value = formula_cell.find(f"{{{MAIN_NS}}}v")
    if cached_value is None:
        cached_value = etree.SubElement(formula_cell, f"{{{MAIN_NS}}}v")
    cached_value.text = "90"
    contents["xl/worksheets/sheet1.xml"] = etree.tostring(
        sheet_root,
        encoding="UTF-8",
        xml_declaration=True,
        standalone=True,
    )
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as target:
        for name, content in contents.items():
            target.writestr(name, content)


def _applicant(name: str, suffix: str) -> NewEntryApplicant:
    return NewEntryApplicant(
        name=name,
        account_no=f"1234567890{suffix}",
        bank_name="Test Bank",
        branch_name="Test Branch",
        ifsc_code="TEST0123456",
        aadhar="123456789012",
        pan="ABCDE1234F",
        neft="100",
        fdr="200",
        total_compensation="300",
        compensation_type="FD",
        judgement_text=f"Direction {suffix}",
    )


def test_staging_merge_confirms_existing_case_and_preserves_formula_cache(tmp_path: Path):
    workbook_path = tmp_path / "finance.xlsx"
    _create_workbook(workbook_path)
    request = NewEntryRequest(
        case_no_raw="77/2024",
        respondent_railway="Central Railway",
        date_of_decree="01.01.2020",
        decreed_amount="50",
        interest_amount="40",
        total_deposited="90",
        date_of_deposit="02.02.2020",
        utr_no="ABCDEFGHIJ123456789012",
        declared_beneficiaries="5",
        verification_date="03.03.2020",
        address="Test Address",
        advocate="Test Advocate",
        applicants=[
            _applicant("New Applicant One", "01"),
            _applicant("New Applicant Two", "02"),
            _applicant("New Applicant Three", "03"),
        ],
    )

    staged = stage_new_entry(workbook_path, request, CFG)
    summary = list_new_entries(workbook_path, CFG)
    assert summary["pending_count"] == 1
    assert summary["entries"][0]["entry_id"] == staged["entry_id"]
    assert summary["entries"][0]["existing_case"] is True
    assert summary["entries"][0]["existing_rows"] == [4]

    reader = ExcelCaseReader(workbook_path, CFG)
    assert all(sheet["name"] != "New_Entries" for sheet in reader.list_sheets())

    needs_confirmation = merge_new_entries(workbook_path, CFG)
    assert needs_confirmation["requires_confirmation"] is True
    assert needs_confirmation["conflicts"][0]["case_no_raw"] == "77/2024"
    assert not list((tmp_path / "backups").glob("*"))

    merged = merge_new_entries(workbook_path, CFG, confirm_existing_cases=True)
    assert merged["merged"] == 1
    assert merged["beneficiaries"] == 3
    assert (tmp_path / "backups" / merged["backup_filename"]).exists()

    after_merge = list_new_entries(workbook_path, CFG)
    assert after_merge["pending_count"] == 0
    assert after_merge["entries"][0]["status"] == "Merged"

    wb_values = load_workbook(workbook_path, data_only=True)
    try:
        ws = wb_values["Single_App"]
        assert ws["F4"].value == 90
        assert ws["A5"].value == "77/2024"
        assert ws["K5"].value == "New Applicant One"
        assert ws["W5"].value == "New Applicant Two"
        assert ws["A6"].value == "77/2024"
        assert ws["K6"].value == "New Applicant Three"
    finally:
        wb_values.close()

    merged_case = reader.get_case("77/2024", sheet_name="Single_App")
    assert merged_case is not None
    assert len(merged_case.applicants) == 5
    assert merged_case.applicants[-3].name == "New Applicant One"
    assert merged_case.applicants[-2].name == "New Applicant Two"
    assert merged_case.applicants[-1].name == "New Applicant Three"


def test_staging_and_merge_support_xlsm_workbooks(tmp_path: Path):
    workbook_path = tmp_path / "finance.xlsm"
    _create_workbook(workbook_path)
    request = NewEntryRequest(
        case_no_raw="88/2025",
        applicants=[_applicant("Macro Workbook Applicant", "88")],
    )

    stage_new_entry(workbook_path, request, CFG)
    merged = merge_new_entries(workbook_path, CFG)

    assert merged["merged"] == 1
    wb_values = load_workbook(workbook_path, data_only=True, read_only=True)
    try:
        assert wb_values["Single_App"]["K5"].value == "Macro Workbook Applicant"
        assert wb_values["New_Entries"]["B2"].value == "Merged"
    finally:
        wb_values.close()


def test_prefixed_case_number_matches_existing_unprefixed_case(tmp_path: Path):
    workbook_path = tmp_path / "finance.xlsx"
    _create_workbook(workbook_path)
    request = NewEntryRequest(
        case_no_raw="OA (IIu)/MCC/77/2024",
        applicants=[_applicant("Prefixed Applicant", "77")],
    )

    stage_new_entry(workbook_path, request, CFG)

    summary = list_new_entries(workbook_path, CFG)
    assert summary["entries"][0]["existing_case"] is True
    result = merge_new_entries(workbook_path, CFG)
    assert result["requires_confirmation"] is True
    assert result["conflicts"][0]["existing_rows"] == [4]


def test_new_entry_validation_normalizes_identifiers_and_dates():
    applicant = NewEntryApplicant(
        name=" Valid Applicant ",
        account_no="123456789012",
        aadhar="1234 5678-9012",
        pan="abcde1234f",
        ifsc_code="sbin0001234",
    )
    request = NewEntryRequest(
        case_no_raw="OA (IIu)/MCC/98/2020",
        date_of_decree="2020-02-29",
        utr_no="abcdefghij123456789012",
        applicants=[applicant],
    )

    assert applicant.name == "Valid Applicant"
    assert applicant.aadhar == "123456789012"
    assert applicant.pan == "ABCDE1234F"
    assert applicant.ifsc_code == "SBIN0001234"
    assert request.date_of_decree == "29.02.2020"
    assert request.utr_no == "abcdefghij123456789012"


@pytest.mark.parametrize(
    ("field", "value"),
    [
        ("account_no", "1234"),
        ("aadhar", "12345678901X"),
        ("pan", "INVALID"),
        ("ifsc_code", "SBIN1234"),
    ],
)
def test_new_entry_rejects_invalid_beneficiary_identifiers(field: str, value: str):
    with pytest.raises(ValidationError):
        NewEntryApplicant(name="Applicant", **{field: value})


@pytest.mark.parametrize(
    "utr_no",
    ["short-utr", "UTR / REF 2026-12", "a" * 40, "  Mixed-Case ref  "],
)
def test_new_entry_accepts_flexible_utr_formats(utr_no: str):
    request = NewEntryRequest(
        case_no_raw="98/2020",
        utr_no=utr_no,
        applicants=[_applicant("Applicant", "01")],
    )
    assert request.utr_no == utr_no.strip()


def test_new_entry_rejects_invalid_date():
    with pytest.raises(ValidationError):
        NewEntryRequest(
            case_no_raw="98/2020",
            date_of_decree="31.02.2020",
            applicants=[_applicant("Applicant", "01")],
        )


def test_pending_entry_edit_discard_and_reopen(tmp_path: Path):
    workbook_path = tmp_path / "manage.xlsx"
    _create_workbook(workbook_path)
    original = NewEntryRequest(
        case_no_raw="91/2025",
        applicants=[
            _applicant("First Name", "01"),
            _applicant("Second Name", "02"),
        ],
    )
    staged = stage_new_entry(workbook_path, original, CFG)
    changed = NewEntryRequest(
        case_no_raw="92/2025",
        respondent_railway="Western Railway",
        utr_no="utr/reference-7",
        applicants=[_applicant("Updated Name", "03")],
    )

    update_staged_entry(workbook_path, CFG, staged["entry_id"], changed)
    edited = list_new_entries(workbook_path, CFG)
    assert edited["entries"][0]["case_no_raw"] == "92/2025"
    assert edited["entries"][0]["lead_applicant"] == "Updated Name"
    assert edited["entries"][0]["beneficiary_count"] == 1
    assert edited["entries"][0]["respondent_railway"] == "Western Railway"
    details = get_staged_entry_details(workbook_path, CFG, staged["entry_id"])
    assert details["details"]["utr_no"] == "utr/reference-7"

    discard_staged_entry(workbook_path, CFG, staged["entry_id"])
    discarded = list_new_entries(workbook_path, CFG)
    assert discarded["entries"][0]["status"] == "Discarded"
    assert discarded["pending_count"] == 0

    reopen_staged_entry(workbook_path, CFG, staged["entry_id"])
    reopened = list_new_entries(workbook_path, CFG)
    assert reopened["entries"][0]["status"] == "Pending"
    assert reopened["pending_count"] == 1
    assert [event["action"] for event in list_entry_activity(workbook_path)] == [
        "reopen",
        "discard",
        "edit",
        "stage",
    ]


def test_selected_merge_and_safe_rollback(tmp_path: Path):
    workbook_path = tmp_path / "rollback.xlsx"
    _create_workbook(workbook_path)
    first = stage_new_entry(
        workbook_path,
        NewEntryRequest(
            case_no_raw="91/2025",
            applicants=[
                _applicant("Rollback One", "01"),
                _applicant("Rollback Two", "02"),
            ],
        ),
        CFG,
    )
    second = stage_new_entry(
        workbook_path,
        NewEntryRequest(
            case_no_raw="92/2025",
            applicants=[_applicant("Still Pending", "03")],
        ),
        CFG,
    )

    merged = merge_new_entries(workbook_path, CFG, entry_ids=[first["entry_id"]])
    assert merged["merged"] == 1
    assert merged["entries"][0]["rows"] == [5]
    after_merge = {
        entry["entry_id"]: entry for entry in list_new_entries(workbook_path, CFG)["entries"]
    }
    assert after_merge[first["entry_id"]]["status"] == "Merged"
    assert after_merge[first["entry_id"]]["merged_rows"] == [5]
    assert after_merge[second["entry_id"]]["status"] == "Pending"

    rolled_back = rollback_merged_entry(workbook_path, CFG, first["entry_id"])
    assert rolled_back["rows"] == [5]
    after_rollback = {
        entry["entry_id"]: entry for entry in list_new_entries(workbook_path, CFG)["entries"]
    }
    assert after_rollback[first["entry_id"]]["status"] == "Rolled Back"
    assert after_rollback[second["entry_id"]]["status"] == "Pending"
    wb_values = load_workbook(workbook_path, data_only=True)
    try:
        assert wb_values["Single_App"]["A5"].value is None
        assert wb_values["Single_App"]["K5"].value is None
    finally:
        wb_values.close()
    assert len(list_workbook_backups(workbook_path)) == 2
    assert list_entry_activity(workbook_path)[0]["action"] == "rollback"


def test_rollback_fails_if_cleared_rows_are_not_persisted(tmp_path: Path, monkeypatch):
    workbook_path = tmp_path / "unpersisted-rollback.xlsx"
    _create_workbook(workbook_path)
    staged = stage_new_entry(
        workbook_path,
        NewEntryRequest(
            case_no_raw="91/2025",
            applicants=[_applicant("Unpersisted Rollback", "01")],
        ),
        CFG,
    )
    merge_new_entries(workbook_path, CFG, entry_ids=[staged["entry_id"]])

    monkeypatch.setattr("app.workbook_entries._write_package", lambda *args: None)

    with pytest.raises(ValueError, match="Rollback could not be verified"):
        rollback_merged_entry(workbook_path, CFG, staged["entry_id"])

    wb_values = load_workbook(workbook_path, data_only=True)
    try:
        assert wb_values["Single_App"]["A5"].value == "91/2025"
    finally:
        wb_values.close()
    assert list_entry_activity(workbook_path)[0]["action"] == "merge"


def test_rollback_stops_if_merged_row_was_changed(tmp_path: Path):
    workbook_path = tmp_path / "changed-row.xlsx"
    _create_workbook(workbook_path)
    staged = stage_new_entry(
        workbook_path,
        NewEntryRequest(
            case_no_raw="91/2025",
            applicants=[_applicant("Protected Row", "01")],
        ),
        CFG,
    )
    merge_new_entries(workbook_path, CFG, entry_ids=[staged["entry_id"]])
    wb = load_workbook(workbook_path)
    try:
        wb["Single_App"]["K5"] = "Manually edited"
        wb.save(workbook_path)
    finally:
        wb.close()

    with pytest.raises(ValueError, match="has changed since this entry was merged"):
        rollback_merged_entry(workbook_path, CFG, staged["entry_id"])
    wb_values = load_workbook(workbook_path, data_only=True)
    try:
        assert wb_values["Single_App"]["K5"].value == "Manually edited"
    finally:
        wb_values.close()


def test_legacy_merged_entry_without_row_metadata_can_be_rolled_back(tmp_path: Path):
    workbook_path = tmp_path / "legacy-rollback.xlsx"
    _create_workbook(workbook_path)
    staged = stage_new_entry(
        workbook_path,
        NewEntryRequest(
            case_no_raw="91/2025",
            applicants=[_applicant("Legacy Applicant", "01")],
        ),
        CFG,
    )
    merge_new_entries(workbook_path, CFG, entry_ids=[staged["entry_id"]])

    wb = load_workbook(workbook_path)
    try:
        staging_ws = wb["New_Entries"]
        metadata_col = next(
            cell.column for cell in staging_ws[1] if cell.value == "Merge Metadata"
        )
        staging_ws.cell(2, metadata_col).value = None
        wb.save(workbook_path)
    finally:
        wb.close()

    rolled_back = rollback_merged_entry(workbook_path, CFG, staged["entry_id"])

    assert rolled_back["rows"] == [5]
    wb_values = load_workbook(workbook_path, data_only=True)
    try:
        assert wb_values["Single_App"]["A5"].value is None
    finally:
        wb_values.close()


def test_rollback_stops_if_untracked_cells_were_added_to_merged_row(tmp_path: Path):
    workbook_path = tmp_path / "untracked-cell.xlsx"
    _create_workbook(workbook_path)
    wb = load_workbook(workbook_path)
    try:
        wb["Single_App"].cell(3, len(HEADERS) + 1, "Internal Notes")
        wb.save(workbook_path)
    finally:
        wb.close()

    staged = stage_new_entry(
        workbook_path,
        NewEntryRequest(
            case_no_raw="91/2025",
            applicants=[_applicant("Protected Applicant", "01")],
        ),
        CFG,
    )
    merge_new_entries(workbook_path, CFG, entry_ids=[staged["entry_id"]])
    wb = load_workbook(workbook_path)
    try:
        wb["Single_App"].cell(5, len(HEADERS) + 1, "Preserve this note")
        wb.save(workbook_path)
    finally:
        wb.close()

    with pytest.raises(ValueError, match="has changed since this entry was merged"):
        rollback_merged_entry(workbook_path, CFG, staged["entry_id"])
    wb_values = load_workbook(workbook_path, data_only=True)
    try:
        assert wb_values["Single_App"].cell(5, len(HEADERS) + 1).value == "Preserve this note"
    finally:
        wb_values.close()


def test_restore_backup_creates_safety_copy_and_restores_pending_state(tmp_path: Path):
    workbook_path = tmp_path / "restore.xlsx"
    _create_workbook(workbook_path)
    staged = stage_new_entry(
        workbook_path,
        NewEntryRequest(
            case_no_raw="91/2025",
            applicants=[_applicant("Restore Applicant", "01")],
        ),
        CFG,
    )
    merged = merge_new_entries(workbook_path, CFG, entry_ids=[staged["entry_id"]])

    restored = restore_workbook_backup(workbook_path, merged["backup_filename"])

    assert restored["safety_backup_filename"]
    entries = list_new_entries(workbook_path, CFG)["entries"]
    assert entries[0]["status"] == "Pending"
    wb_values = load_workbook(workbook_path, data_only=True)
    try:
        assert wb_values["Single_App"]["A5"].value is None
    finally:
        wb_values.close()
    assert list_entry_activity(workbook_path)[0]["action"] == "restore_backup"


def test_restore_rejects_zip_that_is_not_a_readable_workbook(tmp_path: Path):
    workbook_path = tmp_path / "invalid-backup.xlsx"
    _create_workbook(workbook_path)
    backup_dir = tmp_path / "backups"
    backup_dir.mkdir()
    backup_path = backup_dir / "invalid-backup_before_merge_fake.xlsx"
    with zipfile.ZipFile(backup_path, "w") as archive:
        archive.writestr("not-an-excel-part.txt", "not an Excel workbook")

    with pytest.raises(ValueError, match="not a readable Excel workbook"):
        restore_workbook_backup(workbook_path, backup_path.name)

    wb_values = load_workbook(workbook_path, data_only=True)
    try:
        assert wb_values["Single_App"]["A4"].value == "77/2024"
    finally:
        wb_values.close()


def test_new_entry_api_endpoints_use_active_workbook(tmp_path: Path):
    workbook_path = tmp_path / "api-finance.xlsx"
    _create_workbook(workbook_path)
    original_path = _STATE["excel_path"]
    _STATE["excel_path"] = str(workbook_path)
    request = NewEntryRequest(
        case_no_raw="88/2025",
        applicants=[_applicant("API Applicant", "88")],
    )
    try:
        assert get_new_entries()["entries"] == []
        created = create_new_entry(request)
        assert created["status"] == "Pending"

        staged = get_new_entries()
        assert staged["pending_count"] == 1
        assert staged["entries"][0]["case_no_raw"] == "88/2025"
        assert "details" not in staged["entries"][0]
        assert get_new_entry_details(created["entry_id"])["details"]["applicants"][0][
            "name"
        ] == "API Applicant"

        merged = merge_staged_entries(MergeNewEntriesRequest())
        assert merged["merged"] == 1
        assert merged["backup_filename"]

        after_merge = get_new_entries()
        assert after_merge["pending_count"] == 0
        assert after_merge["entries"][0]["status"] == "Merged"
    finally:
        _STATE["excel_path"] = original_path
