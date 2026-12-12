from __future__ import annotations

import csv
import datetime as dt
import re
from pathlib import Path
from typing import Any, Optional

from docxtpl import DocxTemplate

from app.models import GenerateRequest, GenerateResponse
from app.validator import (
    amount_to_indian_words,
    format_indian_number,
    parse_decimal,
    validate_case,
)


def _format_neft_display(neft_raw: str) -> str:
    dec, ok = parse_decimal(neft_raw)
    if not ok or dec == 0:
        return "Nil"
    return f"Rs. {format_indian_number(dec)}/- ({amount_to_indian_words(dec)})"


def _format_fdr_display(fdr_raw: str, judgement_text: str) -> str:
    dec, ok = parse_decimal(fdr_raw)
    jtext = re.sub(r"\s+", " ", (judgement_text or "")).strip()
    if not ok or dec == 0:
        return jtext if jtext else "Nil"

    amt_fmt = format_indian_number(dec)
    words = amount_to_indian_words(dec)

    if not jtext:
        return f"Rs. {amt_fmt}/- ({words}) in Fixed Deposit Scheme."

    # If Judgement Text already starts with "Rs." / "₹", keep it directly without duplicating amount
    if re.match(r"^(Rs\.?|₹)", jtext, flags=re.IGNORECASE):
        return jtext

    return f"Rs. {amt_fmt}/- ({words}) {jtext}"


def _compact_case_no(case_no_full: str) -> str:
    # "OA (IIu)/MCC/238/2021" -> "OA(IIu)/MCC/238/2021" (matches Order Sheet style)
    return case_no_full.replace("OA (", "OA(")


def _safe_filename(name: str) -> str:
    return re.sub(r"[^A-Za-z0-9._-]+", "_", name).strip("_")


def build_template_context(req: GenerateRequest) -> dict[str, Any]:
    apps_ctx = []
    for idx, app in enumerate(req.applicants, start=1):
        apps_ctx.append(
            {
                "sr_no": idx,
                "name": app.name.strip(),
                "account_no": app.account_no.strip(),
                "bank_name": app.bank_name.strip(),
                "branch_name": app.branch_name.strip(),
                "ifsc_code": app.ifsc_code.strip().upper(),
                "aadhar": app.aadhar.strip() or "-",
                "pan": app.pan.strip().upper() or "-",
                "neft_fmt": format_indian_number(app.neft),
                "fdr_fmt": format_indian_number(app.fdr),
                "total_fmt": format_indian_number(app.total_compensation),
                "neft_display": _format_neft_display(app.neft),
                "fdr_display": _format_fdr_display(app.fdr, app.judgement_text),
                "dd_title": app.dd_title.strip(),
                "compensation_type": app.compensation_type.strip(),
            }
        )

    names = [a["name"] for a in apps_ctx if a["name"]]
    lead_name = names[0] if names else ""
    extra_count = len(names) - 1
    applicant_heading = f"{lead_name} + {extra_count}" if extra_count > 0 else lead_name

    resp_raw = req.respondent_railway.strip()
    if resp_raw and not resp_raw.upper().startswith("UOI"):
        respondent_full = f"UOI/G.M. {resp_raw}"
    else:
        respondent_full = resp_raw or "UOI/G.M. Central Railway"

    addr = req.address.strip().rstrip(".")
    adv = req.advocate.strip().rstrip(".")

    return {
        "case_no_raw": req.case_no_raw.strip(),
        "case_no_full": req.case_no_full.strip(),
        "case_no_compact": _compact_case_no(req.case_no_full.strip()),
        "letter_date": req.letter_date.strip(),
        "intimation_date": req.intimation_date.strip() or "NA",
        "verification_date": req.verification_date.strip(),
        "date_of_decree": req.date_of_decree.strip(),
        "decreed_amount_fmt": format_indian_number(req.decreed_amount),
        "interest_rate_text": req.interest_rate_text.strip() or "9 % interest",
        "interest_amount_fmt": format_indian_number(req.interest_amount),
        "total_deposited_fmt": format_indian_number(req.total_deposited),
        "date_of_deposit": req.date_of_deposit.strip(),
        "utr_no": req.utr_no.strip(),
        "beneficiary_count": len(apps_ctx),
        "beneficiary_names_joined": ", ".join(names),
        "applicant_heading": applicant_heading,
        "respondent_full": respondent_full,
        "bank_name": req.bank_name.strip(),
        "bank_branch": req.bank_branch.strip(),
        "bank_address": req.bank_address.strip(),
        "suitors_account_no": req.suitors_account_no.strip(),
        "signatory_name": req.signatory_name.strip(),
        "signatory_title": req.signatory_title.strip(),
        "bench_city": req.bench_city.strip(),
        "address": addr,
        "advocate": adv,
        "order_sheet_date": req.order_sheet_date.strip() or "______________",
        "annexure_a": req.annexure_a,
        "applicants": apps_ctx,
    }


def _try_export_pdf(docx_path: Path) -> Optional[Path]:
    pdf_path = docx_path.with_suffix(".pdf")
    try:
        import docx2pdf  # type: ignore
        docx2pdf.convert(str(docx_path), str(pdf_path))
        if pdf_path.exists():
            return pdf_path
    except Exception:
        pass
    return None


def _append_audit_log(output_dir: Path, req: GenerateRequest, docx_filename: str) -> None:
    log_path = output_dir / "generation_log.csv"
    is_new = not log_path.exists()
    with open(log_path, "a", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        if is_new:
            writer.writerow([
                "timestamp",
                "case_no_full",
                "case_no_raw",
                "source_sheet",
                "source_rows",
                "beneficiaries",
                "total_deposited",
                "letter_date",
                "template_name",
                "output_file",
            ])
        writer.writerow([
            dt.datetime.now().isoformat(timespec="seconds"),
            req.case_no_full,
            req.case_no_raw,
            req.source_sheet,
            ";".join(str(r) for r in req.source_rows),
            len(req.applicants),
            req.total_deposited,
            req.letter_date,
            req.template_name,
            docx_filename,
        ])


def generate_document(
    req: GenerateRequest,
    templates_dir: Path,
    output_dir: Path,
) -> GenerateResponse:
    issues = validate_case(req)
    errors = [i for i in issues if i.severity == "error"]
    if errors and not req.allow_warnings:
        return GenerateResponse(
            success=False,
            docx_filename="",
            docx_path="",
            audit_issues=issues,
            message="Generation blocked due to validation errors.",
        )

    template_path = templates_dir / req.template_name
    if not template_path.exists():
        raise FileNotFoundError(f"Template not found: {template_path}")

    output_dir.mkdir(parents=True, exist_ok=True)
    ctx = build_template_context(req)

    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    safe_case = _safe_filename(req.case_no_full)
    docx_filename = f"{safe_case}_{stamp}.docx"
    docx_path = output_dir / docx_filename

    tpl = DocxTemplate(str(template_path))
    tpl.render(ctx)
    tpl.save(str(docx_path))

    pdf_path = _try_export_pdf(docx_path) if req.export_pdf else None
    _append_audit_log(output_dir, req, docx_filename)

    return GenerateResponse(
        success=True,
        docx_filename=docx_filename,
        docx_path=str(docx_path),
        pdf_filename=pdf_path.name if pdf_path else None,
        pdf_path=str(pdf_path) if pdf_path else None,
        audit_issues=issues,
        message="Document generated successfully.",
    )
