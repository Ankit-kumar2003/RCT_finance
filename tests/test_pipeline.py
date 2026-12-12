from __future__ import annotations

from pathlib import Path
import shutil

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
import asyncio
import httpx

from app.generator import generate_document
from app.main import app
from app.models import GenerateRequest
from app.reader import ExcelCaseReader, load_config
from app.validator import amount_to_indian_words, format_indian_number, validate_case

ROOT = Path(__file__).resolve().parent.parent
CFG = load_config(ROOT / "config" / "sheets_config.yaml")
EXCEL_PATH = ROOT / "Data_Feeding.xlsx_updated.xlsx"


def test_indian_formatting_and_words():
    assert format_indian_number("1213589") == "12,13,589"
    assert format_indian_number("246795") == "2,46,795"
    assert amount_to_indian_words("246795") == "Rupees Two Lakh Forty-Six Thousand Seven Hundred Ninety-Five only"
    assert amount_to_indian_words("360000") == "Rupees Three Lakh Sixty Thousand only"
    assert amount_to_indian_words("0") == "Rupees Zero only"


def test_single_app_238_2021():
    reader = ExcelCaseReader(EXCEL_PATH, CFG)
    rec = reader.get_case("238/2021", sheet_name="Single_App")
    assert rec is not None
    assert rec.case_no_full == "OA (IIu)/MCC/238/2021"
    assert rec.source_sheet == "Single_App"
    assert len(rec.applicants) == 2
    assert rec.applicants[0].name == "Gandhi Mathi Ramasubramaniam Yogeshwar"
    assert rec.applicants[1].name == "Ramasubramaniam Sundaram Yogeshwar"
    assert not rec.has_duplicate_conflict
    issues = validate_case(rec)
    errors = [i for i in issues if i.severity == "error"]
    assert errors == [], f"Unexpected errors: {errors}"


def test_multi_row_merge_3_and_4_beneficiaries():
    reader = ExcelCaseReader(EXCEL_PATH, CFG)
    rec3 = reader.get_case("0194/2019", sheet_name="Single_App")
    assert rec3 is not None
    assert len(rec3.applicants) == 3
    assert len(rec3.source_rows) == 2

    rec4 = reader.get_case("905/2014", sheet_name="Single_App")
    assert rec4 is not None
    assert len(rec4.applicants) == 4
    assert [a.sr_no for a in rec4.applicants] == [1, 2, 3, 4]


def test_duplicate_detection_and_warnings():
    reader = ExcelCaseReader(EXCEL_PATH, CFG)
    dup = reader.get_case("629/2017", sheet_name="Single_App")
    assert dup is not None
    assert dup.has_duplicate_conflict is True
    assert len(dup.duplicate_groups) >= 2
    issues_dup = validate_case(dup)
    assert any(i.code == "DUPLICATE_CASE_ROWS" for i in issues_dup)

    dup_sel = reader.get_case("629/2017", sheet_name="Single_App", group_id=dup.duplicate_groups[0].group_id)
    assert dup_sel is not None
    assert len(dup_sel.source_rows) == 1

    rec84 = reader.get_case("84/2017", sheet_name="Single_App")
    assert rec84 is not None
    codes_84 = {i.code for i in validate_case(rec84)}
    assert "NON_NUMERIC_INTEREST" in codes_84
    assert "INVALID_PAN" in codes_84

    rec165 = reader.get_case("165/2017", sheet_name="Single_App")
    assert rec165 is not None
    codes_165 = {i.code for i in validate_case(rec165)}
    assert "BENEFICIARY_COUNT_MISMATCH" in codes_165


def test_multi_sheet_fallback_sheet1_and_sheet2():
    reader = ExcelCaseReader(EXCEL_PATH, CFG)
    rec_s1 = reader.get_case("118/2018", sheet_name="__ALL__")
    assert rec_s1 is not None
    assert rec_s1.source_sheet == "Sheet1"
    assert len(rec_s1.applicants) == 2

    rec_s2 = reader.get_case("228/2021", sheet_name="Sheet2")
    assert rec_s2 is not None
    assert rec_s2.source_sheet == "Sheet2"
    assert len(rec_s2.applicants) >= 2


def test_generate_docx_and_verify_contents(tmp_path: Path):
    reader = ExcelCaseReader(EXCEL_PATH, CFG)
    rec = reader.get_case("238/2021", sheet_name="Single_App")
    assert rec is not None

    req = GenerateRequest(
        case_no_raw=rec.case_no_raw,
        case_prefix=rec.case_prefix,
        case_no_full=rec.case_no_full,
        source_sheet=rec.source_sheet,
        source_rows=rec.source_rows,
        letter_date="07.12.2026",
        intimation_date="NA",
        verification_date=rec.verification_date,
        respondent_railway=rec.respondent_railway,
        date_of_decree=rec.date_of_decree,
        decreed_amount=rec.decreed_amount,
        interest_amount=rec.interest_amount,
        total_deposited=rec.total_deposited,
        date_of_deposit=rec.date_of_deposit,
        utr_no=rec.utr_no,
        address=rec.address,
        advocate=rec.advocate,
        applicants=rec.applicants,
    )
    resp = generate_document(req, templates_dir=ROOT / "templates", output_dir=tmp_path)
    assert resp.success is True
    out_docx = Path(resp.docx_path)
    assert out_docx.exists()

    doc = Document(out_docx)
    da_paragraph = doc.paragraphs[55]
    assert da_paragraph.alignment == WD_ALIGN_PARAGRAPH.LEFT
    assert any(stop.alignment == WD_TAB_ALIGNMENT.RIGHT for stop in da_paragraph.paragraph_format.tab_stops)
    full_text = "\n".join(p.text for p in doc.paragraphs)
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                full_text += "\n" + cell.text

    assert "OA (IIu)/MCC/238/2021" in full_text
    assert "Rupees Two Lakh Forty-Six Thousand Seven Hundred Ninety-Five only" in full_text
    assert "Rupees Forty Thousand only" not in full_text
    assert "12,13,589" in full_text
    assert "443250369" in full_text
    assert "Gandhi Mathi Ramasubramaniam Yogeshwar + 1" in full_text
    assert req.annexure_a is False
    assert "Issue DD for the amount to be invested in Fixed Deposit/Annuity." in full_text
    assert "DA: As above & Annexure A" not in full_text
    assert len(doc.tables[2].rows) == 3  # header + 2 beneficiaries
    assert len(doc.tables[3].rows) == 3  # header + 2 beneficiaries

    annexure_output_dir = tmp_path / "annexure_a"
    annexure_req = req.model_copy(update={"annexure_a": True})
    annexure_resp = generate_document(
        annexure_req,
        templates_dir=ROOT / "templates",
        output_dir=annexure_output_dir,
    )
    assert annexure_resp.success is True
    annexure_doc = Document(annexure_resp.docx_path)
    annexure_da_paragraph = annexure_doc.paragraphs[55]
    assert annexure_da_paragraph.alignment == WD_ALIGN_PARAGRAPH.LEFT
    assert any(stop.alignment == WD_TAB_ALIGNMENT.RIGHT for stop in annexure_da_paragraph.paragraph_format.tab_stops)
    annexure_text = "\n".join(p.text for p in annexure_doc.paragraphs)
    for table in annexure_doc.tables:
        for row in table.rows:
            for cell in row.cells:
                annexure_text += "\n" + cell.text

    assert "Issue DD for the amount to be invested in Fixed Deposit/Annuity." not in annexure_text
    assert "NEFT/RTGS. A copy of Bank passbook is enclosed." in annexure_text
    assert "DA: As above & Annexure A" in annexure_text
    for applicant in req.applicants:
        assert applicant.dd_title not in annexure_text


def test_generate_4_beneficiaries_dynamic_rows(tmp_path: Path):
    reader = ExcelCaseReader(EXCEL_PATH, CFG)
    rec = reader.get_case("905/2014", sheet_name="Single_App")
    assert rec is not None
    req = GenerateRequest(
        case_no_raw=rec.case_no_raw,
        case_prefix=rec.case_prefix,
        case_no_full=rec.case_no_full,
        source_sheet=rec.source_sheet,
        source_rows=rec.source_rows,
        letter_date="07.12.2026",
        verification_date=rec.verification_date,
        respondent_railway=rec.respondent_railway,
        date_of_decree=rec.date_of_decree,
        decreed_amount=rec.decreed_amount,
        interest_amount=rec.interest_amount,
        total_deposited=rec.total_deposited,
        date_of_deposit=rec.date_of_deposit,
        utr_no=rec.utr_no,
        address=rec.address,
        advocate=rec.advocate,
        applicants=rec.applicants,
    )
    resp = generate_document(req, templates_dir=ROOT / "templates", output_dir=tmp_path)
    assert resp.success is True
    doc = Document(resp.docx_path)
    assert len(doc.tables[2].rows) == 5  # header + 4 beneficiaries
    assert len(doc.tables[3].rows) == 5  # header + 4 beneficiaries


def test_fastapi_endpoints():
    async def _run():
        transport = httpx.ASGITransport(app=app)
        async with httpx.AsyncClient(transport=transport, base_url="http://test") as client:
            r_index = await client.get("/")
            assert r_index.status_code == 200

            r_cfg = await client.get("/api/config")
            assert r_cfg.status_code == 200
            assert r_cfg.json()["excel_exists"] is True

            r_case = await client.get("/api/case", params={"case_no": "238/2021"})
            assert r_case.status_code == 200
            assert r_case.json()["case_no_full"] == "OA (IIu)/MCC/238/2021"

            r_list = await client.get("/api/cases", params={"sheet": "Single_App", "q": "238/2021"})
            assert r_list.status_code == 200
            assert r_list.json()["total"] >= 1

    asyncio.run(_run())
