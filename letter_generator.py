import io
import os
import re
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
LOGO_PATH = os.path.join(BASE_DIR, "logo.png")

EXAM_LIST = [
    "T.Y.B.SC. V (60:40)",
    "T.Y.B.SC. V (75:25) OLD",
    "T.Y.B.SC V (CBSGS) 07 GRADE",
    "T.Y.B.SC V (CBCGS) (REV) 10 GRADE",
    "T.Y.B.SC V (CBCGS) (OLD) 10 GRADE",
    "T.Y.B.SC V (CS)(CBCGS) (REV) 10 GRADE",
    "T.Y.B.SC V (CS)(CBCGS) (OLD) 10 GRADE",
    "T.Y.B.SC V (CBCGS) CS - IDOL",
    "T.Y.B.SC V (BT) (CBCGS) (REV) 10 GRADE",
    "T.Y.B.SC V (BT) (CBCGS) (OLD) 10 GRADE",
    "T.Y.B.SC V (CBCGS) DS (REV) 10 GRADE",
    "T.Y.B.SC. VI (60:40)",
    "T.Y.B.SC. VI (75:25) OLD",
    "T.Y.B.SC VI (CBSGS) 07 GRADE",
    "T.Y.B.SC VI (CBCGS) (REV) 10 GRADE",
    "T.Y.B.SC VI (CBCGS) (OLD) 10 GRADE",
    "T.Y.B.SC VI (CS)(CBCGS) (REV) 10 GRADE",
    "T.Y.B.SC VI (CS)(CBCGS) (OLD) 10 GRADE",
    "T.Y.B.SC VI (CBCGS) CS- IDOL",
    "T.Y.B.SC VI (BT) (CBCGS) (REV) 10 GRADE",
    "T.Y.B.SC VI (BT) (CBCGS) (OLD) 10 GRADE",
    "T.Y.B.SC VI (CBCGS) DS (REV) 10 GRADE",
]


def is_sem_v_exam(exam_name: str) -> bool:
    """Return True if the selected exam is a Semester V exam, False for Semester VI."""
    if not exam_name:
        return False
    # Check VI first because 'VI' starts with 'V'
    if re.search(r'\bVI\b', exam_name):
        return False
    return bool(re.search(r'\bV\b', exam_name))


def set_cell_border(cell, **kwargs):
    """
    Set cell borders:
    kwargs can contain top, bottom, left, right with dict(sz=4, val='single', color='000000') or None
    """
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = parse_xml(f'<w:tcBorders {nsdecls("w")}/>')
    for border_name in ['top', 'left', 'bottom', 'right']:
        border_props = kwargs.get(border_name)
        if border_props:
            val = border_props.get('val', 'single')
            sz = str(border_props.get('sz', 4))
            space = str(border_props.get('space', 0))
            color = border_props.get('color', '000000')
            el = parse_xml(
                f'<w:{border_name} {nsdecls("w")} w:val="{val}" w:sz="{sz}" '
                f'w:space="{space}" w:color="{color}"/>'
            )
            tcBorders.append(el)
        else:
            el = parse_xml(f'<w:{border_name} {nsdecls("w")} w:val="none"/>')
            tcBorders.append(el)
    tcPr.append(tcBorders)


def set_cell_margins(cell, top=30, bottom=30, left=40, right=40):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/>'
        f'<w:right w:w="{right}" w:type="dxa"/>'
        f'</w:tcMar>'
    )
    tcPr.append(tcMar)


def _append_letter_to_doc(doc: docx.Document, data: dict, logo_path: str):
    """Appends one complete RLE/RPV letter onto the provided Document object."""
    # --- HEADER TABLE (3 Columns) ---
    # Printable width: 8.27 - 1.50 = 6.77 inches
    # Col 0 (Left spacer): 2.15 in
    # Col 1 (Center): 2.47 in
    # Col 2 (Right Box - Examination House): 2.15 in -> Extreme right
    header_table = doc.add_table(rows=1, cols=3)
    header_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    header_table.autofit = False

    col_widths = [Inches(2.15), Inches(2.47), Inches(2.15)]
    for row in header_table.rows:
        for i, w in enumerate(col_widths):
            row.cells[i].width = w
            set_cell_border(row.cells[i])
            set_cell_margins(row.cells[i], top=0, bottom=0, left=15, right=15)

    cell_spacer = header_table.cell(0, 0)
    cell_center = header_table.cell(0, 1)
    cell_right = header_table.cell(0, 2)

    p_sp = cell_spacer.paragraphs[0]
    p_sp.paragraph_format.space_before = Pt(0)
    p_sp.paragraph_format.space_after = Pt(0)

    include_univ_header = data.get('include_univ_header', False)
    p_univ = cell_center.paragraphs[0]
    p_univ.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_univ.paragraph_format.space_before = Pt(0)
    p_univ.paragraph_format.space_after = Pt(0)

    if include_univ_header:
        p_univ.paragraph_format.space_after = Pt(2)
        r_univ = p_univ.add_run("University of Mumbai")
        r_univ.font.name = 'Old English Text MT'
        r_univ.font.size = Pt(16.5)
        r_univ.bold = True
        if os.path.exists(logo_path):
            p_logo = cell_center.add_paragraph()
            p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_logo.paragraph_format.space_before = Pt(0)
            p_logo.paragraph_format.space_after = Pt(0)
            p_logo.add_run().add_picture(logo_path, width=Inches(1.05))

    # Right Cell: Examination House Address (Extreme Right)
    p_addr = cell_right.paragraphs[0]
    p_addr.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_addr.paragraph_format.space_before = Pt(0)
    p_addr.paragraph_format.space_after = Pt(0)
    p_addr.paragraph_format.line_spacing = 1.05

    addr_lines = [
        ("Examination House", True),
        ("Science Unit", False),
        ("Chhatrapati Shivaji Maharaj Bhavan,", False),
        ("Vidyanagari, Santacruz (E),", False),
        ("Mumbai - 400 098.", False),
    ]
    for text, is_bold in addr_lines:
        r = p_addr.add_run(text + "\n")
        r.font.name = 'Times New Roman'
        r.font.size = Pt(9.5)
        r.bold = is_bold

    outward_no = str(data.get('outward_no', '')).strip() or '         '
    year = str(data.get('year', '2026')).strip()
    date_str = str(data.get('date', '')).strip() or f'    /    / {year}'

    p_outward = cell_right.add_paragraph()
    p_outward.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_outward.paragraph_format.space_before = Pt(3)
    p_outward.paragraph_format.space_after = Pt(0)
    p_outward.paragraph_format.line_spacing = 1.05

    r_no = p_outward.add_run(f"No. Exam/Sc./ {outward_no} of {year}\n")
    r_no.font.name = 'Times New Roman'
    r_no.font.size = Pt(9.5)

    r_dt = p_outward.add_run(f"{date_str}")
    r_dt.font.name = 'Times New Roman'
    r_dt.font.size = Pt(9.5)

    # --- TO SECTION ---
    p_to = doc.add_paragraph()
    p_to.paragraph_format.space_before = Pt(6 if not include_univ_header else 4)
    p_to.paragraph_format.space_after = Pt(0)
    p_to.paragraph_format.line_spacing = 1.05
    p_to.paragraph_format.right_indent = Inches(2.2)

    name = str(data.get('name', '')).strip()
    college_name = str(data.get('college_name', '')).strip()
    college_address = str(data.get('college_address', '')).strip()

    r_name = p_to.add_run(f"{name}\n")
    r_name.font.size = Pt(10)

    r_principal = p_to.add_run("C/o. The Principal,\n")
    r_principal.font.size = Pt(10)

    if college_name:
        r_cname = p_to.add_run(f"{college_name}\n")
        r_cname.font.size = Pt(10)
    if college_address:
        r_caddr = p_to.add_run(f"{college_address}")
        r_caddr.font.size = Pt(10)

    # --- SUBJECT LINE ---
    seat_no = str(data.get('seat_no', '')).strip()
    exam_name = str(data.get('exam_name', '')).strip() or EXAM_LIST[-1]
    exam_session = str(data.get('exam_session', '')).strip()
    sem_v = is_sem_v_exam(exam_name)

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.space_before = Pt(6)
    p_sub.paragraph_format.space_after = Pt(6)
    p_sub.paragraph_format.line_spacing = 1.15

    r_sub1 = p_sub.add_run(f"(Candidate No. {seat_no} {exam_name}\n")
    r_sub1.font.size = Pt(10)
    r_sub1.underline = True

    r_sub2 = p_sub.add_run(f"Examination {exam_session})")
    r_sub2.font.size = Pt(10)
    r_sub2.underline = True

    # --- SALUTATION ---
    p_sal = doc.add_paragraph()
    p_sal.paragraph_format.space_before = Pt(3)
    p_sal.paragraph_format.space_after = Pt(2)
    r_sal = p_sal.add_run("Sir/Madam,")
    r_sal.font.size = Pt(10)

    # --- BODY PARAGRAPH ---
    cgpa = str(data.get('cgpa', '')).strip() or '_____'
    use_exact_typo = data.get('use_exact_typo', True)
    result_word = "rsesult" if use_exact_typo else "result"

    p_body = doc.add_paragraph()
    p_body.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_body.paragraph_format.space_before = Pt(2)
    p_body.paragraph_format.space_after = Pt(4)
    p_body.paragraph_format.line_spacing = 1.15
    p_body.paragraph_format.first_line_indent = Inches(0.4)

    if sem_v:
        body_text = (
            f"With reference to your result at the {exam_name} examination held in {exam_session}, "
            f"which was held in reserve, I am to inform you that your {result_word} is now hereby declared to have "
            f"successful at the {exam_name} examination GPA:- {cgpa}"
        )
    else:
        body_text = (
            f"With reference to your result at the {exam_name} examination held in {exam_session}, "
            f"which was held in reserve, I am to inform you that your {result_word} is now hereby declared to have "
            f"successful at the {exam_name} examination Final (Overall ) CGPA:- {cgpa}"
        )
    r_body = p_body.add_run(body_text)
    r_body.font.size = Pt(10)

    # --- GPA TABLE ---
    if sem_v:
        headers = ["Sem", "I", "II", "III", "IV"]
        gpa_vals = [
            "GPA",
            str(data.get('gpa_1', '') or ''),
            str(data.get('gpa_2', '') or ''),
            str(data.get('gpa_3', '') or ''),
            str(data.get('gpa_4', '') or ''),
        ]
        col_widths_tbl = [Inches(0.9)] + [Inches(0.8)] * 4
    else:
        headers = ["Sem", "I", "II", "III", "IV", "V"]
        gpa_vals = [
            "GPA",
            str(data.get('gpa_1', '') or ''),
            str(data.get('gpa_2', '') or ''),
            str(data.get('gpa_3', '') or ''),
            str(data.get('gpa_4', '') or ''),
            str(data.get('gpa_5', '') or ''),
        ]
        col_widths_tbl = [Inches(0.9)] + [Inches(0.75)] * 5

    table = doc.add_table(rows=2, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    for row_idx, row in enumerate(table.rows):
        values = headers if row_idx == 0 else gpa_vals
        for col_idx, cell in enumerate(row.cells):
            cell.width = col_widths_tbl[col_idx]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_border(
                cell,
                top=dict(val='single', sz=4, color='000000'),
                bottom=dict(val='single', sz=4, color='000000'),
                left=dict(val='single', sz=4, color='000000'),
                right=dict(val='single', sz=4, color='000000'),
            )
            set_cell_margins(cell, top=40, bottom=40, left=40, right=40)

            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.0
            r = p.add_run(values[col_idx])
            r.font.name = 'Times New Roman'
            r.font.size = Pt(9.5)
            if row_idx == 0:
                r.bold = True

    # --- COLLECTION NOTICE ---
    p_col = doc.add_paragraph()
    p_col.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_col.paragraph_format.space_before = Pt(5)
    p_col.paragraph_format.space_after = Pt(3)
    p_col.paragraph_format.line_spacing = 1.15
    p_col.paragraph_format.first_line_indent = Inches(0.4)
    r_col = p_col.add_run(
        "You are requested to collect your statement of marks from Chhatrapati Shivaji Maharaj Bhavan, "
        "First Floor, Vidyanagari, Mumbai - 400 098."
    )
    r_col.font.size = Pt(10)

    # --- FIRST SIGN-OFF (Shifted slightly left by 0.4 in from right margin, aligned with date below) ---
    p_sign1 = doc.add_paragraph()
    p_sign1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_sign1.paragraph_format.right_indent = Inches(0.4)
    p_sign1.paragraph_format.space_before = Pt(2)
    p_sign1.paragraph_format.space_after = Pt(4)
    p_sign1.paragraph_format.line_spacing = 1.05

    r_yf = p_sign1.add_run("Yours faithfully,\n\n\n")
    r_yf.font.size = Pt(10)

    r_reg1 = p_sign1.add_run("for ASSISTANT REGISTRAR")
    r_reg1.font.size = Pt(9.5)
    r_reg1.italic = True

    # --- DIVIDING LINE & COPY FORWARDED HEADER ---
    copy_outward_no = str(data.get('copy_outward_no', '')).strip() or '         '
    fwd_table = doc.add_table(rows=1, cols=2)
    fwd_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    fwd_table.autofit = False
    fwd_col_widths = [Inches(4.5), Inches(2.27)]
    for row in fwd_table.rows:
        for i, w in enumerate(fwd_col_widths):
            row.cells[i].width = w
            set_cell_border(row.cells[i], top=dict(val='single', sz=6, color='000000'))
            set_cell_margins(row.cells[i], top=40, bottom=0, left=0, right=0)

    cell_fwd_left = fwd_table.cell(0, 0)
    cell_fwd_right = fwd_table.cell(0, 1)

    p_fwd_no = cell_fwd_left.paragraphs[0]
    p_fwd_no.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_fwd_no.paragraph_format.space_before = Pt(3)
    p_fwd_no.paragraph_format.space_after = Pt(1)
    r_fn = p_fwd_no.add_run(f"No. Exam/Sc./ {copy_outward_no} of {year}")
    r_fn.font.size = Pt(9.5)

    p_fwd_dt = cell_fwd_right.paragraphs[0]
    p_fwd_dt.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_fwd_dt.paragraph_format.right_indent = Inches(0.4)
    p_fwd_dt.paragraph_format.space_before = Pt(3)
    p_fwd_dt.paragraph_format.space_after = Pt(1)
    r_fdt = p_fwd_dt.add_run(f"{date_str}")
    r_fdt.font.size = Pt(9.5)

    # Forward Title (Left-aligned)
    p_fwd_title = doc.add_paragraph()
    p_fwd_title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_fwd_title.paragraph_format.space_before = Pt(1)
    p_fwd_title.paragraph_format.space_after = Pt(2)
    r_fwd_t = p_fwd_title.add_run("Copy forwarded with compliments for information to:-")
    r_fwd_t.font.size = Pt(9.5)

    # Item 1: The Principal (Left-aligned, wrapped cleanly)
    p_item1 = doc.add_paragraph()
    p_item1.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_item1.paragraph_format.left_indent = Inches(0.25)
    p_item1.paragraph_format.first_line_indent = Inches(-0.25)
    p_item1.paragraph_format.right_indent = Inches(1.8)
    p_item1.paragraph_format.space_before = Pt(1)
    p_item1.paragraph_format.space_after = Pt(2)
    p_item1.paragraph_format.line_spacing = 1.05

    item1_text = "1. The Principal,\n"
    if college_name:
        item1_text += f"   {college_name}\n"
    if college_address:
        item1_text += f"   {college_address}"
    r_i1 = p_item1.add_run(item1_text)
    r_i1.font.size = Pt(9.5)

    # Item 2: Asstt Registrar (Left-aligned)
    p_item2 = doc.add_paragraph()
    p_item2.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_item2.paragraph_format.left_indent = Inches(0.25)
    p_item2.paragraph_format.first_line_indent = Inches(-0.25)
    p_item2.paragraph_format.space_before = Pt(1)
    p_item2.paragraph_format.space_after = Pt(2)
    p_item2.paragraph_format.line_spacing = 1.05
    r_i2 = p_item2.add_run(
        "2. The Asstt. Registrar, Marks & Certificate Unit, Examination House .(issued marksheet after "
        "verification from the original records)."
    )
    r_i2.font.size = Pt(9.5)

    # Item 3: Director CCF (Left-aligned)
    p_item3 = doc.add_paragraph()
    p_item3.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_item3.paragraph_format.left_indent = Inches(0.25)
    p_item3.paragraph_format.first_line_indent = Inches(-0.25)
    p_item3.paragraph_format.space_before = Pt(1)
    p_item3.paragraph_format.space_after = Pt(2)
    p_item3.paragraph_format.line_spacing = 1.05
    r_i3 = p_item3.add_run("3. The Director, Central Computing Facility, for information and necessary action.")
    r_i3.font.size = Pt(9.5)

    # Second Sign-off (Aligned with first sign-off at 0.4 in from right margin)
    p_sign2 = doc.add_paragraph()
    p_sign2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_sign2.paragraph_format.right_indent = Inches(0.4)
    p_sign2.paragraph_format.space_before = Pt(2)
    p_sign2.paragraph_format.space_after = Pt(1)
    p_sign2.paragraph_format.line_spacing = 1.0

    p_sign2.add_run("\n\n")
    r_reg2 = p_sign2.add_run("for ASSISTANT REGISTRAR")
    r_reg2.font.size = Pt(9.5)
    r_reg2.italic = True

    # Bottom Left Note
    p_foot = doc.add_paragraph()
    p_foot.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_foot.paragraph_format.space_before = Pt(1)
    p_foot.paragraph_format.space_after = Pt(0)
    r_foot = p_foot.add_run("Sc./RLE/RPV")
    r_foot.font.size = Pt(8)


def generate_docx(data_or_list, output=None, logo_path: str = None):
    """
    Generates one or more official RLE/RPV Letters into a single Word (.docx) file or BytesIO stream.
    Accepts either a single dict or a list of student data dicts (each rendered on its own page).
    """
    if logo_path is None:
        logo_path = LOGO_PATH

    students = data_or_list if isinstance(data_or_list, list) else [data_or_list]
    if not students:
        students = [{}]

    doc = docx.Document()

    # Page Setup: Standard A4
    section = doc.sections[0]
    section.page_width = Inches(8.27)
    section.page_height = Inches(11.69)
    section.top_margin = Inches(0.4)
    section.bottom_margin = Inches(0.4)
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)

    # Normal style
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Times New Roman'
    font.size = Pt(10)
    font.color.rgb = RGBColor(0, 0, 0)

    for idx, student_data in enumerate(students):
        if idx > 0:
            # Minimal-height page break so next letter starts cleanly at the top of the next page
            p_brk = doc.add_paragraph()
            p_brk.paragraph_format.space_before = Pt(0)
            p_brk.paragraph_format.space_after = Pt(0)
            p_brk.paragraph_format.line_spacing = Pt(1)
            r_brk = p_brk.add_run()
            r_brk.font.size = Pt(1)
            r_brk.add_break(WD_BREAK.PAGE)

        _append_letter_to_doc(doc, student_data, logo_path)

    if output is None:
        bio = io.BytesIO()
        doc.save(bio)
        bio.seek(0)
        return bio
    elif isinstance(output, str):
        doc.save(output)
        return output
    else:
        doc.save(output)
        return output
