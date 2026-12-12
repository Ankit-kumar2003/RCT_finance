from __future__ import annotations

import datetime as dt
import re
from typing import Literal, Optional
from pydantic import BaseModel, Field, field_validator


class ApplicantRecord(BaseModel):
    sr_no: int
    name: str = ""
    account_no: str = ""
    bank_name: str = ""
    branch_name: str = ""
    ifsc_code: str = ""
    aadhar: str = ""
    pan: str = ""
    neft: str = "0"
    fdr: str = "0"
    total_compensation: str = "0"
    compensation_type: str = ""
    judgement_text: str = ""
    dd_title: str = ""
    source_row: Optional[int] = None
    source_slot: Optional[str] = None


class AuditIssue(BaseModel):
    severity: Literal["error", "warning", "info"]
    code: str
    message: str
    field: Optional[str] = None


class RowGroupOption(BaseModel):
    group_id: str
    label: str
    source_rows: list[int]
    applicants: list[ApplicantRecord]


class CaseRecord(BaseModel):
    case_no_raw: str
    case_prefix: str = "OA (IIu)/MCC/"
    case_no_full: str = ""
    source_sheet: str
    source_rows: list[int] = Field(default_factory=list)
    respondent_railway: str = ""
    date_of_decree: str = ""
    decreed_amount: str = "0"
    interest_amount: str = "0"
    total_deposited: str = "0"
    date_of_deposit: str = ""
    utr_no: str = ""
    declared_beneficiaries: str = ""
    verification_date: str = ""
    address: str = ""
    advocate: str = ""
    applicants: list[ApplicantRecord] = Field(default_factory=list)
    audit_issues: list[AuditIssue] = Field(default_factory=list)
    has_duplicate_conflict: bool = False
    duplicate_groups: list[RowGroupOption] = Field(default_factory=list)


class CaseSummaryItem(BaseModel):
    case_no_raw: str
    source_sheet: str
    source_rows: list[int]
    lead_applicant: str
    beneficiary_count: int
    total_deposited: str
    date_of_decree: str
    has_duplicate: bool = False


class GenerateRequest(BaseModel):
    case_no_raw: str
    case_prefix: str = "OA (IIu)/MCC/"
    case_no_full: str
    source_sheet: str
    source_rows: list[int] = Field(default_factory=list)
    letter_date: str
    intimation_date: str = "NA"
    verification_date: str = ""
    respondent_railway: str = ""
    date_of_decree: str = ""
    decreed_amount: str = "0"
    interest_rate_text: str = "9 % interest"
    interest_amount: str = "0"
    total_deposited: str = "0"
    date_of_deposit: str = ""
    utr_no: str = ""
    address: str = ""
    advocate: str = ""
    suitors_account_no: str = "42831274963"
    bank_name: str = "State Bank of India,"
    bank_branch: str = "THE International,"
    bank_address: str = "16 Maharshi Karve Road, Churchgate, Mumbai – 400 020."
    signatory_name: str = "Prakash Parmar"
    signatory_title: str = "Additional Registrar"
    bench_code: str = "RCT BB"
    bench_city: str = "RCT Mumbai"
    order_sheet_date: str = ""
    applicants: list[ApplicantRecord]
    template_name: str = "payment_order_template.docx"
    annexure_a: bool = False
    export_pdf: bool = False
    allow_warnings: bool = True


class NewEntryApplicant(BaseModel):
    name: str = Field(min_length=1)
    account_no: str = ""
    bank_name: str = ""
    branch_name: str = ""
    ifsc_code: str = ""
    aadhar: str = ""
    pan: str = ""
    neft: str = "0"
    fdr: str = "0"
    total_compensation: str = "0"
    compensation_type: str = ""
    judgement_text: str = ""

    @field_validator("name")
    @classmethod
    def require_applicant_name(cls, value: str) -> str:
        value = value.strip()
        if not value:
            raise ValueError("Applicant name is required.")
        return value

    @field_validator("account_no")
    @classmethod
    def validate_account_no(cls, value: str) -> str:
        value = value.strip()
        if value and not re.fullmatch(r"\d{9,18}", value):
            raise ValueError("Account number must contain 9 to 18 digits.")
        return value

    @field_validator("aadhar")
    @classmethod
    def validate_aadhar(cls, value: str) -> str:
        value = re.sub(r"[\s-]", "", value)
        if value and not re.fullmatch(r"\d{12}", value):
            raise ValueError("Aadhaar number must contain exactly 12 digits.")
        return value

    @field_validator("pan")
    @classmethod
    def validate_pan(cls, value: str) -> str:
        value = value.strip().upper()
        if value and not re.fullmatch(r"[A-Z]{5}\d{4}[A-Z]", value):
            raise ValueError("PAN must be in the format ABCDE1234F.")
        return value

    @field_validator("ifsc_code")
    @classmethod
    def validate_ifsc(cls, value: str) -> str:
        value = value.strip().upper()
        if value and not re.fullmatch(r"[A-Z]{4}0[A-Z0-9]{6}", value):
            raise ValueError("IFSC code must be 11 characters, e.g. SBIN0001234.")
        return value


class NewEntryRequest(BaseModel):
    case_no_raw: str = Field(min_length=1)
    respondent_railway: str = ""
    date_of_decree: str = ""
    decreed_amount: str = "0"
    interest_amount: str = "0"
    total_deposited: str = "0"
    date_of_deposit: str = ""
    utr_no: str = ""
    declared_beneficiaries: str = ""
    verification_date: str = ""
    address: str = ""
    advocate: str = ""
    applicants: list[NewEntryApplicant] = Field(min_length=1)

    @field_validator("case_no_raw")
    @classmethod
    def require_case_number(cls, value: str) -> str:
        value = value.strip()
        if not value:
            raise ValueError("Case number is required.")
        return value

    @field_validator("utr_no")
    @classmethod
    def validate_utr_no(cls, value: str) -> str:
        return value.strip()

    @field_validator("date_of_decree", "date_of_deposit", "verification_date")
    @classmethod
    def normalize_entry_dates(cls, value: str) -> str:
        value = value.strip()
        if not value:
            return value
        for date_format in ("%Y-%m-%d", "%d.%m.%Y", "%d/%m/%Y"):
            try:
                parsed = dt.datetime.strptime(value, date_format)
                return parsed.strftime("%d.%m.%Y")
            except ValueError:
                continue
        raise ValueError("Enter a valid date.")


class MergeNewEntriesRequest(BaseModel):
    confirm_existing_cases: bool = False
    entry_ids: list[str] | None = None


class RestoreWorkbookBackupRequest(BaseModel):
    filename: str = Field(min_length=1)


class GenerateResponse(BaseModel):
    success: bool
    docx_filename: str
    docx_path: str
    pdf_filename: Optional[str] = None
    pdf_path: Optional[str] = None
    audit_issues: list[AuditIssue] = Field(default_factory=list)
    message: str = ""
