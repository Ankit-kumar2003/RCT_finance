"""Builds templates/payment_order_template.docx from OA_ON_TEST.docx preserving exact official formatting."""
from __future__ import annotations

from copy import deepcopy
from pathlib import Path
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml.text.paragraph import CT_P
from docx.oxml.table import CT_Tbl
from docx.table import Table
from docx.text.paragraph import Paragraph


def _set_paragraph_single_run(p: Paragraph, text: str, bold: bool | None = None, font_name: str = "Bookman Old Style", size_pt: float = 10.5) -> None:
    from docx.shared import Pt

    # Preserve paragraph properties (pPr) while replacing runs cleanly
    p_elm = p._p
    for child in list(p_elm):
        if child.tag.endswith("}r"):
            p_elm.remove(child)
    run = p.add_run(text)
    if bold is not None:
        run.bold = bold
    run.font.name = font_name
    run.font.size = Pt(size_pt)


def _set_cell_text(cell, text: str, bold: bool | None = None) -> None:
    # Keep first paragraph formatting, drop extra paragraphs in cell
    for p in cell.paragraphs[1:]:
        p._element.getparent().remove(p._element)
    _set_paragraph_single_run(cell.paragraphs[0], text, bold=bold)


def build_template(source_docx: Path, dest_template: Path) -> Path:
    dest_template.parent.mkdir(parents=True, exist_ok=True)
    doc = Document(source_docx)

    paragraphs: list[Paragraph] = []
    tables: list[Table] = []
    for child in doc.element.body:
        if isinstance(child, CT_P):
            paragraphs.append(Paragraph(child, doc))
        elif isinstance(child, CT_Tbl):
            tables.append(Table(child, doc))

    # --- TABLE 1: Case Summary (7x2) ---
    t1 = tables[1]
    _set_cell_text(t1.cell(0, 1), "{{ case_no_full }}")
    _set_cell_text(t1.cell(1, 1), "{{ date_of_decree }}")
    _set_cell_text(t1.cell(2, 1), "Rs. {{ decreed_amount_fmt }}/- + {{ interest_rate_text }}")
    _set_cell_text(t1.cell(3, 1), "₹{{ interest_amount_fmt }}/-")
    _set_cell_text(t1.cell(4, 1), "{% if utr_no %}UTR no. {{ utr_no }}\n{% else %}UTR no. \n{% endif %}Rs. {{ total_deposited_fmt }}/-")
    _set_cell_text(t1.cell(5, 1), "{{ date_of_deposit }}")
    _set_cell_text(t1.cell(6, 1), "{{ beneficiary_count }}")

    # --- PARAGRAPHS: Verification Checklist ---
    _set_paragraph_single_run(paragraphs[6], "       Beneficiary Name: - {{ beneficiary_names_joined }}.")
    _set_paragraph_single_run(paragraphs[8], "Date of intimation to beneficiaries for verification - {{ intimation_date }}")
    _set_paragraph_single_run(paragraphs[17], "Verification Date: {{ verification_date }}")
    _set_paragraph_single_run(paragraphs[24], "               CA/RCT on {{ letter_date }}", bold=True)

    # --- TABLE 2: Verification Beneficiary Summary (dynamic rows via docxtpl {%tr ... %}) ---
    t2 = tables[2]
    # Ensure 4 rows: [0]=header, [1]={%tr for ... %}, [2]=template data row, [3]={%tr endfor %}
    while len(t2.rows) < 4:
        t2._tbl.append(deepcopy(t2.rows[1]._tr))

    # Row 2 gets the template data cells (preserving Row 1's cell borders/widths)
    data_row_t2 = t2.rows[2]
    _set_cell_text(data_row_t2.cells[0], "{{ app.sr_no }}.", bold=True)
    _set_cell_text(data_row_t2.cells[1], "{{ app.name }}")
    _set_cell_text(data_row_t2.cells[2], "{{ app.bank_name }}")
    _set_cell_text(data_row_t2.cells[3], "{{ app.account_no }}")
    _set_cell_text(data_row_t2.cells[4], "Rs. {{ app.total_fmt }}/-")
    _set_cell_text(data_row_t2.cells[5], "Rs. {{ app.neft_fmt }}/- \n+\nRs. {{ app.fdr_fmt }}/-")
    _set_cell_text(data_row_t2.cells[6], "{{ app.aadhar }}\n&\n{{ app.pan }}")

    # Row 1: {%tr for app in applicants %}
    _set_cell_text(t2.rows[1].cells[0], "{%tr for app in applicants %}")
    for c_idx in range(1, 7):
        _set_cell_text(t2.rows[1].cells[c_idx], "")

    # Row 3: {%tr endfor %}
    _set_cell_text(t2.rows[3].cells[0], "{%tr endfor %}")
    for c_idx in range(1, 7):
        _set_cell_text(t2.rows[3].cells[c_idx], "")

    # --- PARAGRAPHS: SBI Bank Letter ---
    _set_paragraph_single_run(paragraphs[35], "Case No. {{ case_no_full }}\t\t\t\t\t\tDate: {{ letter_date }}")
    _set_paragraph_single_run(paragraphs[37], "Mr. {{ applicant_heading }}\t\t\t\t\t\t…. Applicant")
    _set_paragraph_single_run(paragraphs[39], "{{ respondent_full }}\t\t\t\t\t\t\t…. Respondent")
    _set_paragraph_single_run(paragraphs[43], "{{ bank_name }}")
    _set_paragraph_single_run(paragraphs[44], "{{ bank_branch }}")
    _set_paragraph_single_run(paragraphs[45], "{{ bank_address }}")
    _set_paragraph_single_run(paragraphs[47], "Sub: {{ case_no_full }} – {{ bench_city }}.")

    # Preserve bold runs inside P49 ("dated {{ date_of_decree }}" and "Rs.{{ total_deposited_fmt }}/-")
    from docx.shared import Pt
    p49 = paragraphs[49]
    for child in list(p49._p):
        if child.tag.endswith("}r"):
            p49._p.remove(child)
    segments = [
        ("Hon’ble Members Railway Claims Tribunal, Mumbai Bench have given directions vide Judgment ", False),
        ("dated {{ date_of_decree }}", True),
        (" (Copy enclosed). As per Judgment ", False),
        ("Rs.{{ total_deposited_fmt }}/-", True),
        (" is required to be disbursed as follows:", False),
    ]
    for txt, is_bold in segments:
        r = p49.add_run(txt)
        r.bold = is_bold
        r.font.name = "Bookman Old Style"
        r.font.size = Pt(10.5)

    # --- TABLE 3: SBI Instruction Table (dynamic rows via docxtpl {%tr ... %}) ---
    t3 = tables[3]
    while len(t3.rows) < 4:
        t3._tbl.append(deepcopy(t3.rows[1]._tr))

    r3_data = t3.rows[2]
    _set_cell_text(r3_data.cells[0], "{{ app.name }}")

    # Cell [1]: bold account no & bank name, normal branch, bold IFSC:
    c1 = r3_data.cells[1]
    for p in c1.paragraphs[1:]:
        p._element.getparent().remove(p._element)
    p_c1 = c1.paragraphs[0]
    for child in list(p_c1._p):
        if child.tag.endswith("}r"):
            p_c1._p.remove(child)
    for txt, is_b in [
        ("{{ app.account_no }}\n\n{{ app.bank_name }}\n", True),
        ("{{ app.branch_name }}\n\n", False),
        ("IFSC:", True),
        (" {{ app.ifsc_code }}", False),
    ]:
        rr = p_c1.add_run(txt)
        rr.bold = is_b
        rr.font.name = "Bookman Old Style"
        rr.font.size = Pt(10.5)

    _set_cell_text(r3_data.cells[2], "{{ app.neft_display }}")

    # Cell [3]: FDR judgement text + bold DD title
    c3 = r3_data.cells[3]
    for p in c3.paragraphs[1:]:
        p._element.getparent().remove(p._element)
    p_c3 = c3.paragraphs[0]
    for child in list(p_c3._p):
        if child.tag.endswith("}r"):
            p_c3._p.remove(child)
    for txt, is_b in [
        ("{{ app.fdr_display }}\n\n", False),
        ("{% if not annexure_a %}{{ app.dd_title }}{% endif %}", True),
    ]:
        rr = p_c3.add_run(txt)
        rr.bold = is_b
        rr.font.name = "Bookman Old Style"
        rr.font.size = Pt(10.5)

    # Row 1: {%tr for app in applicants %}
    _set_cell_text(t3.rows[1].cells[0], "{%tr for app in applicants %}")
    for c_idx in range(1, 4):
        _set_cell_text(t3.rows[1].cells[c_idx], "")

    # Row 3: {%tr endfor %}
    _set_cell_text(t3.rows[3].cells[0], "{%tr endfor %}")
    for c_idx in range(1, 4):
        _set_cell_text(t3.rows[3].cells[c_idx], "")

    _set_paragraph_single_run(
        paragraphs[52],
        "\tIt is requested to kindly transfer the amount from RCT’s Savings Bank Suitors Money Account No: {{ suitors_account_no }} to Beneficiary Bank Account as above through NEFT/RTGS{% if annexure_a %}. A copy of Bank passbook is enclosed.{% else %} and Issue DD for the amount to be invested in Fixed Deposit/Annuity. A copy of Bank passbook is enclosed.{% endif %}",
    )
    da_paragraph = paragraphs[55]
    _set_paragraph_single_run(
        da_paragraph,
        "DA: As above{% if annexure_a %} & Annexure A{% endif %}\t({{ signatory_name }})\n\t{{ signatory_title }}",
        bold=False,
    )
    da_paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    da_format = da_paragraph.paragraph_format
    da_format.tab_stops.clear_all()
    text_width = (
        doc.sections[0].page_width
        - doc.sections[0].left_margin
        - doc.sections[0].right_margin
        - (da_format.left_indent or 0)
    )
    da_format.tab_stops.add_tab_stop(text_width, WD_TAB_ALIGNMENT.RIGHT)
    _set_paragraph_single_run(
        paragraphs[56],
        "C/-\t1) {{ applicant_heading }}- R/at: {{ address }}.",
    )
    _set_paragraph_single_run(
        paragraphs[58],
        "2)   Advocate {{ advocate }}.",
    )

    # --- ORDER SHEET ---
    _set_paragraph_single_run(
        paragraphs[75],
        "Case No. {{ case_no_compact }}, Judg. dtd.{{ date_of_decree }}",
        bold=True,
    )
    t5 = tables[5]
    _set_cell_text(t5.cell(0, 0), "DATE: -\n\n{{ order_sheet_date }}", bold=True)

    doc.save(dest_template)
    return dest_template


if __name__ == "__main__":
    root = Path(__file__).resolve().parent.parent
    out = build_template(root / "OA_ON_TEST.docx", root / "templates" / "payment_order_template.docx")
    print(f"Built template at: {out}")
