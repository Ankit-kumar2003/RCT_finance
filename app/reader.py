from __future__ import annotations

import datetime as dt
import re
from pathlib import Path
from typing import Any, Optional

import openpyxl
import yaml

from app.models import ApplicantRecord, CaseRecord, CaseSummaryItem, RowGroupOption


def load_config(config_path: Path) -> dict[str, Any]:
    with open(config_path, "r", encoding="utf-8") as f:
        return yaml.safe_load(f)


def _norm(text: Any) -> str:
    if text is None:
        return ""
    return re.sub(r"\s+", " ", str(text)).strip().lower()


def _clean_val(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, (dt.datetime, dt.date)):
        return val.strftime("%d.%m.%Y")
    if isinstance(val, bool):
        return "Yes" if val else "No"
    if isinstance(val, int):
        return str(val)
    if isinstance(val, float):
        if val.is_integer():
            return str(int(val))
        return f"{val:.2f}".rstrip("0").rstrip(".")
    return str(val).strip()


def _eval_simple_formula(ws_val, formula: str) -> Any:
    """Safely evaluate basic cell addition formulas like =E4+F4 when cached value is missing."""
    if not isinstance(formula, str) or not formula.startswith("="):
        return None
    expr = formula[1:].strip()
    # Match simple A1+B1 or A1+B1+C1
    if re.fullmatch(r"[A-Z]{1,3}\d+(?:\s*\+\s*[A-Z]{1,3}\d+)+", expr):
        total = 0.0
        for ref in re.split(r"\s*\+\s*", expr):
            v = ws_val[ref].value
            if v is None:
                continue
            try:
                total += float(v)
            except (ValueError, TypeError):
                return None
        return int(total) if total.is_integer() else total
    return None


def _cell_str(ws_val, ws_frm, row: int, col: int) -> str:
    val = ws_val.cell(row, col).value
    if val is None and ws_frm is not None:
        raw_frm = ws_frm.cell(row, col).value
        if isinstance(raw_frm, str) and raw_frm.startswith("="):
            val = _eval_simple_formula(ws_val, raw_frm)
    return _clean_val(val)


def _build_dd_title(
    case_no_raw: str,
    name: str,
    branch_name: str,
    bank_name: str,
    comp_type: str,
    bench_code: str,
) -> str:
    short_case = case_no_raw.strip()
    loc = branch_name.strip() or bank_name.strip()
    ctype = comp_type.strip() or "FD"
    if ctype.lower().startswith("fd"):
        ctype_label = "FD"
    elif "annuity" in ctype.lower():
        ctype_label = "Annuity"
    else:
        ctype_label = ctype
    parts = [f"OA {short_case}", name.strip()]
    if loc:
        parts.append(loc)
    parts.append(ctype_label)
    if bench_code:
        parts.append(bench_code)
    return f"“{', '.join(parts)}”"


def _compute_prefix(case_no_raw: str, default_prefix: str) -> tuple[str, str]:
    raw = case_no_raw.strip()
    # If Excel cell already carries a tribunal prefix (e.g., OA (IIu)/..., MA/..., RA/...), don't double-prefix
    if re.match(r"^(OA|MA|RA|TA|CA)\b", raw, flags=re.IGNORECASE):
        return "", raw
    return default_prefix, f"{default_prefix}{raw}"


def _match_alias(header_norm: str, aliases: list[str]) -> bool:
    return header_norm in aliases


class ExcelCaseReader:
    def __init__(self, excel_path: Path, config: dict[str, Any]):
        self.excel_path = excel_path
        self.config = config
        self.aliases = config.get("header_aliases", {})
        self.default_prefix = config.get("case_prefix", {}).get("default", "OA (IIu)/MCC/")
        self.bench_code = config.get("bank_defaults", {}).get("bench_code", "RCT BB")

    def _open_workbooks(self):
        wb_val = openpyxl.load_workbook(self.excel_path, data_only=True, read_only=False)
        wb_frm = openpyxl.load_workbook(self.excel_path, data_only=False, read_only=False)
        return wb_val, wb_frm

    def get_configured_and_discovered_sheets(self, wb_val) -> list[dict[str, Any]]:
        configured = [s for s in self.config.get("sheets", []) if s.get("enabled", True)]
        known_names = {s["name"] for s in configured}
        result = [s for s in configured if s["name"] in wb_val.sheetnames]

        if self.config.get("auto_discover_future_sheets", True):
            staging_sheet = self.config.get("entry_staging_sheet", "New_Entries")
            for sname in wb_val.sheetnames:
                if (
                    sname in known_names
                    or sname == staging_sheet
                    or sname.lower() in {"sheet5", "scratch", "temp"}
                ):
                    continue
                ws = wb_val[sname]
                detected = self._detect_sheet_layout(ws, sname)
                if detected:
                    result.append(detected)
        return result

    def _detect_sheet_layout(self, ws, sheet_name: str) -> Optional[dict[str, Any]]:
        # Check rows 1..5 for Case No. header
        for r in range(1, min(6, ws.max_row + 1)):
            row_norms = [_norm(ws.cell(r, c).value) for c in range(1, min(60, ws.max_column + 1))]
            if any(h in self.aliases.get("case_no", ["case no."]) for h in row_norms):
                if any("applicant1" in h for h in row_norms):
                    return {
                        "name": sheet_name,
                        "layout": "wide_multi_applicant",
                        "header_row": r,
                        "data_start_row": r + 1,
                        "enabled": True,
                        "auto_discovered": True,
                    }
                if any("applicant" in h for h in row_norms):
                    return {
                        "name": sheet_name,
                        "layout": "row_per_beneficiary",
                        "header_row": r,
                        "data_start_row": r + 1,
                        "enabled": True,
                        "auto_discovered": True,
                    }
        # Check columns 1..4 for transposed Case No.
        for c in range(1, min(5, ws.max_column + 1)):
            for r in range(1, min(10, ws.max_row + 1)):
                if _norm(ws.cell(r, c).value) in self.aliases.get("case_no", ["case no."]):
                    return {
                        "name": sheet_name,
                        "layout": "transposed_column",
                        "label_col": c,
                        "data_start_col": c + 1,
                        "enabled": True,
                        "auto_discovered": True,
                    }
        return None

    def _extract_wide_multi_applicant(
        self, ws_val, ws_frm, sheet_cfg: dict[str, Any]
    ) -> dict[str, list[dict[str, Any]]]:
        """Parse sheets like Single_App where each row has case meta + 2 (or more) applicant slots."""
        header_row = sheet_cfg.get("header_row", 3)
        start_row = sheet_cfg.get("data_start_row", 4)
        headers: dict[int, str] = {}
        for c in range(1, ws_val.max_column + 1):
            h = _norm(ws_val.cell(header_row, c).value)
            if h:
                headers[c] = h

        # Map case-level columns
        case_cols: dict[str, int] = {}
        for c, h in headers.items():
            for field_key in [
                "case_no",
                "respondent_railway",
                "date_of_decree",
                "decreed_amount",
                "interest_amount",
                "total_deposited",
                "date_of_deposit",
                "utr_no",
                "total_beneficiaries",
                "verification_date",
                "address",
                "advocate",
            ]:
                if field_key not in case_cols and _match_alias(h, self.aliases.get(field_key, [])):
                    case_cols[field_key] = c

        if "case_no" not in case_cols:
            return {}

        # Detect applicant slot blocks starting at each "name of the applicant<k>" column
        slot_starts = [
            c for c, h in sorted(headers.items()) if h.startswith("name of the applicant")
        ]
        slot_defs: list[dict[str, int]] = []
        for idx, start_c in enumerate(slot_starts):
            end_c = slot_starts[idx + 1] if idx + 1 < len(slot_starts) else ws_val.max_column + 1
            smap: dict[str, int] = {}
            for c in range(start_c, end_c):
                h = headers.get(c, "")
                if not h:
                    continue
                if h.startswith("name of the applicant"):
                    smap["name"] = c
                elif h.startswith("account no"):
                    smap["account_no"] = c
                elif h.startswith("bank name"):
                    smap["bank_name"] = c
                elif h.startswith("branch name"):
                    smap["branch_name"] = c
                elif h.startswith("ifsc"):
                    smap["ifsc_code"] = c
                elif h.startswith("aadhar") or h.startswith("aadhaar"):
                    smap["aadhar"] = c
                elif h.startswith("pan"):
                    smap["pan"] = c
                elif h.startswith("neft"):
                    smap["neft"] = c
                elif h.startswith("fdr") or h.startswith("fd"):
                    smap["fdr"] = c
                elif h.startswith("total compensation"):
                    smap["total_compensation"] = c
                elif h.startswith("type of compens"):
                    smap["compensation_type"] = c
                elif h.startswith("judgement text") or h.startswith("judgment text"):
                    smap["judgement_text"] = c
            slot_defs.append(smap)

        grouped: dict[str, list[dict[str, Any]]] = {}
        for r in range(start_row, ws_val.max_row + 1):
            case_no = _cell_str(ws_val, ws_frm, r, case_cols["case_no"])
            if not case_no:
                continue

            row_applicants: list[ApplicantRecord] = []
            for slot_idx, smap in enumerate(slot_defs, start=1):
                name = _cell_str(ws_val, ws_frm, r, smap["name"]) if "name" in smap else ""
                acc = _cell_str(ws_val, ws_frm, r, smap["account_no"]) if "account_no" in smap else ""
                if not name and not acc:
                    continue
                bank = _cell_str(ws_val, ws_frm, r, smap["bank_name"]) if "bank_name" in smap else ""
                branch = _cell_str(ws_val, ws_frm, r, smap["branch_name"]) if "branch_name" in smap else ""
                ifsc = _cell_str(ws_val, ws_frm, r, smap["ifsc_code"]) if "ifsc_code" in smap else ""
                aadhar = _cell_str(ws_val, ws_frm, r, smap["aadhar"]) if "aadhar" in smap else ""
                pan = _cell_str(ws_val, ws_frm, r, smap["pan"]) if "pan" in smap else ""
                neft = _cell_str(ws_val, ws_frm, r, smap["neft"]) if "neft" in smap else "0"
                fdr = _cell_str(ws_val, ws_frm, r, smap["fdr"]) if "fdr" in smap else "0"
                tot = _cell_str(ws_val, ws_frm, r, smap["total_compensation"]) if "total_compensation" in smap else "0"
                ctype = _cell_str(ws_val, ws_frm, r, smap["compensation_type"]) if "compensation_type" in smap else ""
                jtext = _cell_str(ws_val, ws_frm, r, smap["judgement_text"]) if "judgement_text" in smap else ""

                row_applicants.append(
                    ApplicantRecord(
                        sr_no=0,
                        name=name,
                        account_no=acc,
                        bank_name=bank,
                        branch_name=branch,
                        ifsc_code=ifsc,
                        aadhar=aadhar,
                        pan=pan,
                        neft=neft or "0",
                        fdr=fdr or "0",
                        total_compensation=tot or "0",
                        compensation_type=ctype,
                        judgement_text=jtext,
                        dd_title=_build_dd_title(case_no, name, branch, bank, ctype, self.bench_code),
                        source_row=r,
                        source_slot=f"Slot {slot_idx}",
                    )
                )

            entry = {
                "row": r,
                "case_no_raw": case_no,
                "respondent_railway": _cell_str(ws_val, ws_frm, r, case_cols["respondent_railway"]) if "respondent_railway" in case_cols else "",
                "date_of_decree": _cell_str(ws_val, ws_frm, r, case_cols["date_of_decree"]) if "date_of_decree" in case_cols else "",
                "decreed_amount": _cell_str(ws_val, ws_frm, r, case_cols["decreed_amount"]) if "decreed_amount" in case_cols else "0",
                "interest_amount": _cell_str(ws_val, ws_frm, r, case_cols["interest_amount"]) if "interest_amount" in case_cols else "0",
                "total_deposited": _cell_str(ws_val, ws_frm, r, case_cols["total_deposited"]) if "total_deposited" in case_cols else "0",
                "date_of_deposit": _cell_str(ws_val, ws_frm, r, case_cols["date_of_deposit"]) if "date_of_deposit" in case_cols else "",
                "utr_no": _cell_str(ws_val, ws_frm, r, case_cols["utr_no"]) if "utr_no" in case_cols else "",
                "declared_beneficiaries": _cell_str(ws_val, ws_frm, r, case_cols["total_beneficiaries"]) if "total_beneficiaries" in case_cols else "",
                "verification_date": _cell_str(ws_val, ws_frm, r, case_cols["verification_date"]) if "verification_date" in case_cols else "",
                "address": _cell_str(ws_val, ws_frm, r, case_cols["address"]) if "address" in case_cols else "",
                "advocate": _cell_str(ws_val, ws_frm, r, case_cols["advocate"]) if "advocate" in case_cols else "",
                "applicants": row_applicants,
            }
            grouped.setdefault(case_no.lower(), []).append(entry)
        return grouped

    def _extract_row_per_beneficiary(
        self, ws_val, ws_frm, sheet_cfg: dict[str, Any]
    ) -> dict[str, list[dict[str, Any]]]:
        """Parse sheets like Sheet1 where each row is 1 beneficiary."""
        header_row = sheet_cfg.get("header_row", 3)
        start_row = sheet_cfg.get("data_start_row", 4)
        col_map: dict[str, int] = {}
        for c in range(1, ws_val.max_column + 1):
            h = _norm(ws_val.cell(header_row, c).value)
            if not h:
                continue
            for field_key, alias_list in self.aliases.items():
                if field_key not in col_map and _match_alias(h, alias_list):
                    col_map[field_key] = c

        if "case_no" not in col_map:
            return {}

        grouped: dict[str, list[dict[str, Any]]] = {}
        for r in range(start_row, ws_val.max_row + 1):
            case_no = _cell_str(ws_val, ws_frm, r, col_map["case_no"])
            if not case_no:
                continue
            name = _cell_str(ws_val, ws_frm, r, col_map["applicant_name"]) if "applicant_name" in col_map else ""
            acc = _cell_str(ws_val, ws_frm, r, col_map["account_no"]) if "account_no" in col_map else ""
            bank = _cell_str(ws_val, ws_frm, r, col_map["bank_name"]) if "bank_name" in col_map else ""
            branch = _cell_str(ws_val, ws_frm, r, col_map["branch_name"]) if "branch_name" in col_map else ""
            ifsc = _cell_str(ws_val, ws_frm, r, col_map["ifsc_code"]) if "ifsc_code" in col_map else ""
            aadhar = _cell_str(ws_val, ws_frm, r, col_map["aadhar"]) if "aadhar" in col_map else ""
            pan = _cell_str(ws_val, ws_frm, r, col_map["pan"]) if "pan" in col_map else ""
            neft = _cell_str(ws_val, ws_frm, r, col_map["neft"]) if "neft" in col_map else "0"
            fdr = _cell_str(ws_val, ws_frm, r, col_map["fdr"]) if "fdr" in col_map else "0"
            tot = _cell_str(ws_val, ws_frm, r, col_map["total_compensation"]) if "total_compensation" in col_map else "0"
            ctype = _cell_str(ws_val, ws_frm, r, col_map["compensation_type"]) if "compensation_type" in col_map else ""
            jtext = _cell_str(ws_val, ws_frm, r, col_map["judgement_text"]) if "judgement_text" in col_map else ctype

            apps = []
            if name or acc:
                apps.append(
                    ApplicantRecord(
                        sr_no=0,
                        name=name,
                        account_no=acc,
                        bank_name=bank,
                        branch_name=branch,
                        ifsc_code=ifsc,
                        aadhar=aadhar,
                        pan=pan,
                        neft=neft or "0",
                        fdr=fdr or "0",
                        total_compensation=tot or "0",
                        compensation_type=ctype,
                        judgement_text=jtext,
                        dd_title=_build_dd_title(case_no, name, branch, bank, ctype, self.bench_code),
                        source_row=r,
                        source_slot="Row",
                    )
                )

            entry = {
                "row": r,
                "case_no_raw": case_no,
                "respondent_railway": _cell_str(ws_val, ws_frm, r, col_map["respondent_railway"]) if "respondent_railway" in col_map else "",
                "date_of_decree": _cell_str(ws_val, ws_frm, r, col_map["date_of_decree"]) if "date_of_decree" in col_map else "",
                "decreed_amount": _cell_str(ws_val, ws_frm, r, col_map["decreed_amount"]) if "decreed_amount" in col_map else "0",
                "interest_amount": _cell_str(ws_val, ws_frm, r, col_map["interest_amount"]) if "interest_amount" in col_map else "0",
                "total_deposited": _cell_str(ws_val, ws_frm, r, col_map["total_deposited"]) if "total_deposited" in col_map else "0",
                "date_of_deposit": _cell_str(ws_val, ws_frm, r, col_map["date_of_deposit"]) if "date_of_deposit" in col_map else "",
                "utr_no": _cell_str(ws_val, ws_frm, r, col_map["utr_no"]) if "utr_no" in col_map else "",
                "declared_beneficiaries": _cell_str(ws_val, ws_frm, r, col_map["total_beneficiaries"]) if "total_beneficiaries" in col_map else "",
                "verification_date": _cell_str(ws_val, ws_frm, r, col_map["verification_date"]) if "verification_date" in col_map else "",
                "address": _cell_str(ws_val, ws_frm, r, col_map["address"]) if "address" in col_map else "",
                "advocate": _cell_str(ws_val, ws_frm, r, col_map["advocate"]) if "advocate" in col_map else "",
                "applicants": apps,
            }
            grouped.setdefault(case_no.lower(), []).append(entry)
        return grouped

    def _extract_transposed_column(
        self, ws_val, ws_frm, sheet_cfg: dict[str, Any]
    ) -> dict[str, list[dict[str, Any]]]:
        """Parse sheets like Sheet2 where fields are rows in label_col and each case is a column."""
        label_col = sheet_cfg.get("label_col", 3)
        start_col = sheet_cfg.get("data_start_col", 4)
        labels: dict[int, str] = {}
        for r in range(1, ws_val.max_row + 1):
            lbl = _norm(ws_val.cell(r, label_col).value)
            if lbl:
                labels[r] = lbl

        case_rows: dict[str, int] = {}
        for r, h in labels.items():
            for field_key in [
                "case_no",
                "respondent_railway",
                "date_of_decree",
                "decreed_amount",
                "interest_amount",
                "total_deposited",
                "date_of_deposit",
                "utr_no",
                "total_beneficiaries",
                "verification_date",
                "address",
                "advocate",
            ]:
                if field_key not in case_rows and _match_alias(h, self.aliases.get(field_key, [])):
                    case_rows[field_key] = r

        if "case_no" not in case_rows:
            return {}

        slot_starts = [r for r, h in sorted(labels.items()) if h.startswith("name of the applicant")]
        slot_defs: list[dict[str, int]] = []
        for idx, start_r in enumerate(slot_starts):
            end_r = slot_starts[idx + 1] if idx + 1 < len(slot_starts) else ws_val.max_row + 1
            smap: dict[str, int] = {}
            for r in range(start_r, end_r):
                h = labels.get(r, "")
                if not h:
                    continue
                if h.startswith("name of the applicant"):
                    smap["name"] = r
                elif h.startswith("account no"):
                    smap["account_no"] = r
                elif h.startswith("bank name"):
                    smap["bank_name"] = r
                elif h.startswith("branch name"):
                    smap["branch_name"] = r
                elif h.startswith("ifsc"):
                    smap["ifsc_code"] = r
                elif h.startswith("aadhar") or h.startswith("aadhaar"):
                    smap["aadhar"] = r
                elif h.startswith("pan"):
                    smap["pan"] = r
                elif h.startswith("neft"):
                    smap["neft"] = r
                elif h.startswith("fdr") or h.startswith("fd"):
                    smap["fdr"] = r
                elif h.startswith("total compensation"):
                    smap["total_compensation"] = r
                elif h.startswith("type of compens"):
                    smap["compensation_type"] = r
                elif h.startswith("judgement text") or h.startswith("judgment text"):
                    smap["judgement_text"] = r
            slot_defs.append(smap)

        grouped: dict[str, list[dict[str, Any]]] = {}
        for c in range(start_col, ws_val.max_column + 1):
            case_no = _cell_str(ws_val, ws_frm, case_rows["case_no"], c)
            if not case_no:
                continue
            col_apps: list[ApplicantRecord] = []
            for slot_idx, smap in enumerate(slot_defs, start=1):
                name = _cell_str(ws_val, ws_frm, smap["name"], c) if "name" in smap else ""
                acc = _cell_str(ws_val, ws_frm, smap["account_no"], c) if "account_no" in smap else ""
                if not name and not acc:
                    continue
                bank = _cell_str(ws_val, ws_frm, smap["bank_name"], c) if "bank_name" in smap else ""
                branch = _cell_str(ws_val, ws_frm, smap["branch_name"], c) if "branch_name" in smap else ""
                ifsc = _cell_str(ws_val, ws_frm, smap["ifsc_code"], c) if "ifsc_code" in smap else ""
                aadhar = _cell_str(ws_val, ws_frm, smap["aadhar"], c) if "aadhar" in smap else ""
                pan = _cell_str(ws_val, ws_frm, smap["pan"], c) if "pan" in smap else ""
                neft = _cell_str(ws_val, ws_frm, smap["neft"], c) if "neft" in smap else "0"
                fdr = _cell_str(ws_val, ws_frm, smap["fdr"], c) if "fdr" in smap else "0"
                tot = _cell_str(ws_val, ws_frm, smap["total_compensation"], c) if "total_compensation" in smap else "0"
                ctype = _cell_str(ws_val, ws_frm, smap["compensation_type"], c) if "compensation_type" in smap else ""
                jtext = _cell_str(ws_val, ws_frm, smap["judgement_text"], c) if "judgement_text" in smap else ""
                col_apps.append(
                    ApplicantRecord(
                        sr_no=0,
                        name=name,
                        account_no=acc,
                        bank_name=bank,
                        branch_name=branch,
                        ifsc_code=ifsc,
                        aadhar=aadhar,
                        pan=pan,
                        neft=neft or "0",
                        fdr=fdr or "0",
                        total_compensation=tot or "0",
                        compensation_type=ctype,
                        judgement_text=jtext,
                        dd_title=_build_dd_title(case_no, name, branch, bank, ctype, self.bench_code),
                        source_row=c,
                        source_slot=f"Col {openpyxl.utils.get_column_letter(c)} Slot {slot_idx}",
                    )
                )

            entry = {
                "row": c,
                "case_no_raw": case_no,
                "respondent_railway": _cell_str(ws_val, ws_frm, case_rows["respondent_railway"], c) if "respondent_railway" in case_rows else "",
                "date_of_decree": _cell_str(ws_val, ws_frm, case_rows["date_of_decree"], c) if "date_of_decree" in case_rows else "",
                "decreed_amount": _cell_str(ws_val, ws_frm, case_rows["decreed_amount"], c) if "decreed_amount" in case_rows else "0",
                "interest_amount": _cell_str(ws_val, ws_frm, case_rows["interest_amount"], c) if "interest_amount" in case_rows else "0",
                "total_deposited": _cell_str(ws_val, ws_frm, case_rows["total_deposited"], c) if "total_deposited" in case_rows else "0",
                "date_of_deposit": _cell_str(ws_val, ws_frm, case_rows["date_of_deposit"], c) if "date_of_deposit" in case_rows else "",
                "utr_no": _cell_str(ws_val, ws_frm, case_rows["utr_no"], c) if "utr_no" in case_rows else "",
                "declared_beneficiaries": _cell_str(ws_val, ws_frm, case_rows["total_beneficiaries"], c) if "total_beneficiaries" in case_rows else "",
                "verification_date": _cell_str(ws_val, ws_frm, case_rows["verification_date"], c) if "verification_date" in case_rows else "",
                "address": _cell_str(ws_val, ws_frm, case_rows["address"], c) if "address" in case_rows else "",
                "advocate": _cell_str(ws_val, ws_frm, case_rows["advocate"], c) if "advocate" in case_rows else "",
                "applicants": col_apps,
            }
            grouped.setdefault(case_no.lower(), []).append(entry)
        return grouped

    def _extract_sheet(self, wb_val, wb_frm, sheet_cfg: dict[str, Any]) -> dict[str, list[dict[str, Any]]]:
        ws_val = wb_val[sheet_cfg["name"]]
        ws_frm = wb_frm[sheet_cfg["name"]]
        layout = sheet_cfg["layout"]
        if layout == "wide_multi_applicant":
            return self._extract_wide_multi_applicant(ws_val, ws_frm, sheet_cfg)
        if layout == "row_per_beneficiary":
            return self._extract_row_per_beneficiary(ws_val, ws_frm, sheet_cfg)
        if layout == "transposed_column":
            return self._extract_transposed_column(ws_val, ws_frm, sheet_cfg)
        return {}

    def _build_case_record(
        self,
        entries: list[dict[str, Any]],
        sheet_name: str,
        selected_group_id: Optional[str] = None,
    ) -> CaseRecord:
        first = entries[0]
        case_no_raw = first["case_no_raw"]
        prefix, full_no = _compute_prefix(case_no_raw, self.default_prefix)

        # Detect whether multiple entries are distinct continuation rows (3+ beneficiaries)
        # vs accidental duplicate entries (identical applicant names/accounts).
        seen_sigs: set[tuple[str, str]] = set()
        has_overlap = False
        for e in entries:
            for a in e["applicants"]:
                sig = (_norm(a.name), _norm(a.account_no))
                if sig != ("", ""):
                    if sig in seen_sigs:
                        has_overlap = True
                        break
                    seen_sigs.add(sig)
            if has_overlap:
                break

        duplicate_groups: list[RowGroupOption] = []
        chosen_entries = entries
        if has_overlap and len(entries) > 1:
            for idx, e in enumerate(entries, start=1):
                apps_copy = [a.model_copy(update={"sr_no": i + 1}) for i, a in enumerate(e["applicants"])]
                lead = apps_copy[0].name if apps_copy else "(No applicant)"
                gid = f"row_{e['row']}"
                duplicate_groups.append(
                    RowGroupOption(
                        group_id=gid,
                        label=f"Row/Col {e['row']}: {lead} ({len(apps_copy)} applicant(s))",
                        source_rows=[e["row"]],
                        applicants=apps_copy,
                    )
                )
            if selected_group_id:
                matched = [e for e in entries if f"row_{e['row']}" == selected_group_id]
                chosen_entries = matched if matched else [entries[0]]
            else:
                chosen_entries = [entries[0]]

        merged_applicants: list[ApplicantRecord] = []
        source_rows: list[int] = []
        meta = dict(chosen_entries[0])
        for e in chosen_entries:
            source_rows.append(e["row"])
            for field in [
                "respondent_railway",
                "date_of_decree",
                "decreed_amount",
                "interest_amount",
                "total_deposited",
                "date_of_deposit",
                "utr_no",
                "declared_beneficiaries",
                "verification_date",
                "address",
                "advocate",
            ]:
                if not meta.get(field) and e.get(field):
                    meta[field] = e[field]
            for a in e["applicants"]:
                merged_applicants.append(
                    a.model_copy(update={"sr_no": len(merged_applicants) + 1})
                )

        return CaseRecord(
            case_no_raw=case_no_raw,
            case_prefix=prefix,
            case_no_full=full_no,
            source_sheet=sheet_name,
            source_rows=source_rows,
            respondent_railway=meta["respondent_railway"],
            date_of_decree=meta["date_of_decree"],
            decreed_amount=meta["decreed_amount"] or "0",
            interest_amount=meta["interest_amount"] or "0",
            total_deposited=meta["total_deposited"] or "0",
            date_of_deposit=meta["date_of_deposit"],
            utr_no=meta["utr_no"],
            declared_beneficiaries=meta["declared_beneficiaries"],
            verification_date=meta["verification_date"],
            address=meta["address"],
            advocate=meta["advocate"],
            applicants=merged_applicants,
            has_duplicate_conflict=has_overlap and len(entries) > 1,
            duplicate_groups=duplicate_groups,
        )

    def list_sheets(self) -> list[dict[str, Any]]:
        wb_val, _ = self._open_workbooks()
        try:
            return self.get_configured_and_discovered_sheets(wb_val)
        finally:
            wb_val.close()

    def list_cases(self, sheet_name: Optional[str] = None) -> list[CaseSummaryItem]:
        wb_val, wb_frm = self._open_workbooks()
        try:
            sheets = self.get_configured_and_discovered_sheets(wb_val)
            if sheet_name and sheet_name != "__ALL__":
                sheets = [s for s in sheets if s["name"] == sheet_name]

            items: list[CaseSummaryItem] = []
            for scfg in sheets:
                grouped = self._extract_sheet(wb_val, wb_frm, scfg)
                for _, entries in grouped.items():
                    rec = self._build_case_record(entries, scfg["name"])
                    lead = rec.applicants[0].name if rec.applicants else ""
                    items.append(
                        CaseSummaryItem(
                            case_no_raw=rec.case_no_raw,
                            source_sheet=scfg["name"],
                            source_rows=rec.source_rows,
                            lead_applicant=lead,
                            beneficiary_count=len(rec.applicants),
                            total_deposited=rec.total_deposited,
                            date_of_decree=rec.date_of_decree,
                            has_duplicate=rec.has_duplicate_conflict,
                        )
                    )
            return items
        finally:
            wb_val.close()
            wb_frm.close()

    def get_case(
        self,
        case_no: str,
        sheet_name: Optional[str] = None,
        group_id: Optional[str] = None,
    ) -> Optional[CaseRecord]:
        key = case_no.strip().lower()
        wb_val, wb_frm = self._open_workbooks()
        try:
            sheets = self.get_configured_and_discovered_sheets(wb_val)
            if sheet_name and sheet_name != "__ALL__":
                sheets = [s for s in sheets if s["name"] == sheet_name]

            for scfg in sheets:
                grouped = self._extract_sheet(wb_val, wb_frm, scfg)
                if key in grouped:
                    return self._build_case_record(grouped[key], scfg["name"], selected_group_id=group_id)
            return None
        finally:
            wb_val.close()
            wb_frm.close()
