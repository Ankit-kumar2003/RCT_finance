from __future__ import annotations

import re
from decimal import Decimal, InvalidOperation
from typing import Union

from app.models import AuditIssue, CaseRecord, GenerateRequest

_ONES = [
    "", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine",
    "Ten", "Eleven", "Twelve", "Thirteen", "Fourteen", "Fifteen", "Sixteen",
    "Seventeen", "Eighteen", "Nineteen",
]
_TENS = [
    "", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty", "Seventy", "Eighty", "Ninety",
]


def parse_decimal(value: Union[str, int, float, Decimal, None]) -> tuple[Decimal, bool]:
    """Parse numeric rupee strings safely into Decimal. Returns (value, is_valid)."""
    if value is None:
        return Decimal("0"), False
    if isinstance(value, Decimal):
        return value, True
    if isinstance(value, (int, float)):
        return Decimal(str(value)), True
    cleaned = str(value).strip()
    if not cleaned or cleaned in {"-", "--", "NA", "N/A", "nil", "Nil"}:
        return Decimal("0"), False
    cleaned = re.sub(r"[₹,\s]|Rs\.?|/-", "", cleaned, flags=re.IGNORECASE)
    try:
        return Decimal(cleaned), True
    except InvalidOperation:
        return Decimal("0"), False


def format_indian_number(value: Union[str, int, float, Decimal, None]) -> str:
    """Format a number using Indian digit grouping (e.g. 1213589 -> 12,13,589)."""
    dec, valid = parse_decimal(value)
    if not valid and str(value or "").strip() not in {"0", "0.0", "0.00"}:
        raw = str(value or "").strip()
        return raw if raw else "0"

    sign = "-" if dec < 0 else ""
    dec = abs(dec)
    # Show decimals only if non-zero paise exist
    if dec == dec.to_integral_value():
        int_part = str(int(dec))
        frac_part = ""
    else:
        q = f"{dec:.2f}"
        int_part, frac_part = q.split(".")
        frac_part = "." + frac_part

    if len(int_part) <= 3:
        return f"{sign}{int_part}{frac_part}"

    last3 = int_part[-3:]
    rest = int_part[:-3]
    groups = []
    while len(rest) > 2:
        groups.append(rest[-2:])
        rest = rest[:-2]
    if rest:
        groups.append(rest)
    groups.reverse()
    return f"{sign}{','.join(groups)},{last3}{frac_part}"


def _two_digits_words(n: int) -> str:
    if n == 0:
        return ""
    if n < 20:
        return _ONES[n]
    ten, one = divmod(n, 10)
    return f"{_TENS[ten]}-{_ONES[one]}" if one else _TENS[ten]


def _three_digits_words(n: int) -> str:
    hundred, rem = divmod(n, 100)
    parts = []
    if hundred:
        parts.append(f"{_ONES[hundred]} Hundred")
    if rem:
        parts.append(_two_digits_words(rem))
    return " ".join(parts)


def _int_to_indian_words(n: int) -> str:
    if n == 0:
        return "Zero"
    parts = []
    crore, rem = divmod(n, 10_000_000)
    if crore:
        # Recursively handle large crores cleanly
        parts.append(f"{_int_to_indian_words(crore)} Crore")
    lakh, rem = divmod(rem, 100_000)
    if lakh:
        parts.append(f"{_two_digits_words(lakh)} Lakh")
    thousand, rem = divmod(rem, 1_000)
    if thousand:
        parts.append(f"{_two_digits_words(thousand)} Thousand")
    if rem:
        parts.append(_three_digits_words(rem))
    return " ".join(parts).strip()


def amount_to_indian_words(value: Union[str, int, float, Decimal, None]) -> str:
    """Convert rupee amount into exact Indian words: 'Rupees ... only'."""
    dec, valid = parse_decimal(value)
    if not valid and str(value or "").strip() not in {"0", "0.0", "0.00"}:
        return "Rupees Zero only"
    dec = abs(dec).quantize(Decimal("0.01"))
    rupees = int(dec)
    paise = int((dec - rupees) * 100)
    rupee_words = _int_to_indian_words(rupees)
    if paise > 0:
        paise_words = _two_digits_words(paise)
        return f"Rupees {rupee_words} and {paise_words} Paise only"
    return f"Rupees {rupee_words} only"


_IFSC_RE = re.compile(r"^[A-Z]{4}0[A-Z0-9]{6}$")
_PAN_RE = re.compile(r"^[A-Z]{5}[0-9]{4}[A-Z]$")


def validate_case(case: Union[CaseRecord, GenerateRequest]) -> list[AuditIssue]:
    issues: list[AuditIssue] = []

    if isinstance(case, CaseRecord) and case.has_duplicate_conflict:
        issues.append(
            AuditIssue(
                severity="error",
                code="DUPLICATE_CASE_ROWS",
                message=(
                    f"Case {case.case_no_raw} appears multiple times in '{case.source_sheet}' "
                    "with overlapping applicant details. Select the exact row before generating."
                ),
                field="source_rows",
            )
        )

    decreed, dec_ok = parse_decimal(case.decreed_amount)
    interest, int_ok = parse_decimal(case.interest_amount)
    deposited, dep_ok = parse_decimal(case.total_deposited)

    if not dec_ok:
        issues.append(
            AuditIssue(
                severity="warning",
                code="INVALID_DECREED_AMOUNT",
                message=f"Decreed amount '{case.decreed_amount}' is missing or non-numeric.",
                field="decreed_amount",
            )
        )
    if not int_ok and str(case.interest_amount).strip() not in {"0", ""}:
        issues.append(
            AuditIssue(
                severity="warning",
                code="NON_NUMERIC_INTEREST",
                message=f"Interest amount is '{case.interest_amount}'; treated as ₹0 in math checks.",
                field="interest_amount",
            )
        )
    if not dep_ok:
        issues.append(
            AuditIssue(
                severity="error",
                code="INVALID_DEPOSITED_AMOUNT",
                message=f"Total deposited amount '{case.total_deposited}' is missing or non-numeric.",
                field="total_deposited",
            )
        )

    if dec_ok and dep_ok:
        expected_dep = decreed + (interest if int_ok else Decimal("0"))
        diff = abs(expected_dep - deposited)
        if diff > Decimal("5"):
            issues.append(
                AuditIssue(
                    severity="error",
                    code="DEPOSIT_SUM_MISMATCH",
                    message=(
                        f"Decreed ({format_indian_number(decreed)}) + Interest ({format_indian_number(interest)}) "
                        f"= {format_indian_number(expected_dep)}, which differs from Total Deposited "
                        f"({format_indian_number(deposited)}) by ₹{format_indian_number(diff)}."
                    ),
                    field="total_deposited",
                )
            )
        elif diff > Decimal("0"):
            issues.append(
                AuditIssue(
                    severity="warning",
                    code="DEPOSIT_ROUNDING_DIFF",
                    message=f"Small rounding difference of ₹{diff} between Decreed+Interest and Total Deposited.",
                    field="total_deposited",
                )
            )

    if not case.applicants:
        issues.append(
            AuditIssue(
                severity="error",
                code="NO_APPLICANTS",
                message="No applicants were found for this case.",
                field="applicants",
            )
        )
        return issues

    if isinstance(case, CaseRecord) and case.declared_beneficiaries:
        decl_dec, decl_ok = parse_decimal(case.declared_beneficiaries)
        if decl_ok and int(decl_dec) != len(case.applicants):
            issues.append(
                AuditIssue(
                    severity="warning",
                    code="BENEFICIARY_COUNT_MISMATCH",
                    message=(
                        f"Sheet says Total number of beneficiaries = {int(decl_dec)}, "
                        f"but {len(case.applicants)} applicant record(s) were extracted."
                    ),
                    field="declared_beneficiaries",
                )
            )

    grand_total = Decimal("0")
    for idx, app in enumerate(case.applicants, start=1):
        prefix = f"Applicant {idx} ({app.name or 'Unnamed'})"
        neft, neft_ok = parse_decimal(app.neft)
        fdr, fdr_ok = parse_decimal(app.fdr)
        tot, tot_ok = parse_decimal(app.total_compensation)

        if not app.name.strip():
            issues.append(
                AuditIssue(severity="error", code="MISSING_NAME", message=f"{prefix}: Name is blank.", field=f"applicants[{idx-1}].name")
            )
        if not app.account_no.strip():
            issues.append(
                AuditIssue(severity="error", code="MISSING_ACCOUNT", message=f"{prefix}: Bank Account No. is blank.", field=f"applicants[{idx-1}].account_no")
            )

        if tot_ok:
            grand_total += tot
            split_sum = (neft if neft_ok else Decimal("0")) + (fdr if fdr_ok else Decimal("0"))
            if abs(split_sum - tot) > Decimal("1"):
                issues.append(
                    AuditIssue(
                        severity="error",
                        code="APPLICANT_SPLIT_MISMATCH",
                        message=(
                            f"{prefix}: NEFT ({format_indian_number(neft)}) + FDR ({format_indian_number(fdr)}) "
                            f"= {format_indian_number(split_sum)}, != Total Compensation ({format_indian_number(tot)})."
                        ),
                        field=f"applicants[{idx-1}].total_compensation",
                    )
                )
        else:
            issues.append(
                AuditIssue(severity="error", code="INVALID_COMPENSATION", message=f"{prefix}: Total compensation is missing/invalid.", field=f"applicants[{idx-1}].total_compensation")
            )

        ifsc = app.ifsc_code.strip().upper()
        if not ifsc:
            issues.append(
                AuditIssue(severity="warning", code="MISSING_IFSC", message=f"{prefix}: IFSC Code is missing.", field=f"applicants[{idx-1}].ifsc_code")
            )
        elif not _IFSC_RE.match(ifsc):
            issues.append(
                AuditIssue(severity="warning", code="INVALID_IFSC", message=f"{prefix}: IFSC '{app.ifsc_code}' does not match standard 11-character format.", field=f"applicants[{idx-1}].ifsc_code")
            )

        aadhar_digits = re.sub(r"\s+", "", app.aadhar.strip())
        if aadhar_digits and aadhar_digits not in {"-", "NA"} and not re.fullmatch(r"\d{12}", aadhar_digits):
            issues.append(
                AuditIssue(severity="warning", code="INVALID_AADHAR", message=f"{prefix}: Aadhar '{app.aadhar}' is not 12 digits.", field=f"applicants[{idx-1}].aadhar")
            )

        pan = app.pan.strip().upper()
        if pan and pan not in {"-", "NA"} and not _PAN_RE.match(pan):
            issues.append(
                AuditIssue(severity="warning", code="INVALID_PAN", message=f"{prefix}: PAN '{app.pan}' does not match standard 10-character PAN format.", field=f"applicants[{idx-1}].pan")
            )

    if dep_ok and grand_total > 0:
        total_diff = abs(grand_total - deposited)
        if total_diff > Decimal("5"):
            issues.append(
                AuditIssue(
                    severity="error",
                    code="GRAND_TOTAL_MISMATCH",
                    message=(
                        f"Sum of all beneficiaries ({format_indian_number(grand_total)}) differs from "
                        f"Total Deposited ({format_indian_number(deposited)}) by ₹{format_indian_number(total_diff)}."
                    ),
                    field="total_deposited",
                )
            )
        elif total_diff > Decimal("0"):
            issues.append(
                AuditIssue(
                    severity="warning",
                    code="GRAND_TOTAL_ROUNDING",
                    message=f"Rounding difference of ₹{total_diff} between Sum of Beneficiaries and Total Deposited.",
                    field="total_deposited",
                )
            )

    return issues
