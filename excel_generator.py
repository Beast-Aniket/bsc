import io
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import letter_generator


COLUMNS = [
    ("Sr. No.", 8),
    ("Outward No.", 14),
    ("Copy Outward No.", 16),
    ("Year", 8),
    ("Date", 14),
    ("Candidate Name", 28),
    ("College Code", 13),
    ("College Name", 42),
    ("College Address", 32),
    ("Seat / Candidate No.", 18),
    ("Exam Name", 28),
    ("Exam Session", 16),
    ("CGPA / Sem V GPA", 18),
    ("Sem I GPA", 11),
    ("Sem II GPA", 11),
    ("Sem III GPA", 11),
    ("Sem IV GPA", 11),
    ("Sem V GPA", 11),
]


def generate_excel(students_data: list, output=None):
    """
    Generates an Excel (.xlsx) workbook containing all entered student records.
    Returns a BytesIO stream if output is None, otherwise saves to output path/stream.
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "RLE_RPV_Letters"

    header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="000000")
    data_font = Font(name="Calibri", size=10)
    thin_side = Side(style="thin", color="BFBFBF")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    # Header row
    for col_idx, (title, width) in enumerate(COLUMNS, start=1):
        cell = ws.cell(row=1, column=col_idx, value=title)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = cell_border
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.row_dimensions[1].height = 26
    ws.freeze_panes = "A2"

    # Data rows
    for row_idx, item in enumerate(students_data, start=2):
        exam_name = str(item.get("exam_name", "")).strip()
        sem_v = letter_generator.is_sem_v_exam(exam_name)
        sem5_cell_val = "" if sem_v else str(item.get("gpa_5", "")).strip()

        row_values = [
            row_idx - 1,
            str(item.get("outward_no", "")).strip(),
            str(item.get("copy_outward_no", "")).strip(),
            str(item.get("year", "")).strip(),
            str(item.get("date", "")).strip(),
            str(item.get("name", "")).strip(),
            str(item.get("college_code", "")).strip(),
            str(item.get("college_name", "")).strip(),
            str(item.get("college_address", "")).strip(),
            str(item.get("seat_no", "")).strip(),
            exam_name,
            str(item.get("exam_session", "")).strip(),
            str(item.get("cgpa", "")).strip(),
            str(item.get("gpa_1", "")).strip(),
            str(item.get("gpa_2", "")).strip(),
            str(item.get("gpa_3", "")).strip(),
            str(item.get("gpa_4", "")).strip(),
            sem5_cell_val,
        ]

        for col_idx, val in enumerate(row_values, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.font = data_font
            cell.border = cell_border
            if col_idx in (1, 4, 7, 10, 13, 14, 15, 16, 17, 18):
                cell.alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            # Keep numeric strings (like 7.00, 1014900, 0399) as text
            if col_idx > 1:
                cell.number_format = "@"

    if output is None:
        bio = io.BytesIO()
        wb.save(bio)
        bio.seek(0)
        return bio
    elif isinstance(output, str):
        wb.save(output)
        return output
    else:
        wb.save(output)
        return output
