"""Write the filtered attendance report as an Excel workbook in memory."""

from datetime import date
from io import BytesIO
from math import isfinite

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


COLUMNS = (
    ("日期", 15), ("工号", 17), ("员工名字", 16), ("劳务公司", 18),
    ("学徒", 20), ("匹配依据", 26), ("初稿汇总工时", 18), ("总表工时", 15),
    ("差值（初稿-总表）", 22), ("核对结果", 21), ("说明", 55),
    ("初稿来源", 65), ("总表来源", 65),
)
HOUR_COLUMNS = (7, 8, 9)


def build_workbook(rows):
    if not isinstance(rows, list) or len(rows) >= 1_048_576:
        raise ValueError("导出记录数量超出 Excel 工作表范围")

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "工时核对"
    sheet.freeze_panes = "A2"
    sheet.row_dimensions[1].height = 23
    header_font = Font(bold=True, color="25423B")
    header_fill = PatternFill("solid", fgColor="EAF4F0")
    header_alignment = Alignment(vertical="center")
    date_alignment = Alignment(horizontal="center")
    detail_alignment = Alignment(vertical="top", wrap_text=True)
    for column, (label, width) in enumerate(COLUMNS, 1):
        header = sheet.cell(1, column, label)
        header.font = header_font
        header.fill = header_fill
        header.alignment = header_alignment
        sheet.column_dimensions[header.column_letter].width = width

    for line, row in enumerate(rows, 2):
        if not isinstance(row, list) or len(row) != len(COLUMNS) or not isinstance(row[0], str):
            raise ValueError("导出记录格式无效")
        day = sheet.cell(line, 1, date.fromisoformat(row[0]))
        day.number_format = "yyyy-mm-dd"
        day.alignment = date_alignment
        for column, value in enumerate(row[1:], 2):
            if value is None or value == "":
                continue
            if column in HOUR_COLUMNS:
                if type(value) not in (int, float) or not isfinite(value):
                    raise ValueError("导出记录包含无效工时")
                sheet.cell(line, column, value)
            else:
                if not isinstance(value, str):
                    raise ValueError("导出记录包含无效文本")
                cell = sheet.cell(line, column, ILLEGAL_CHARACTERS_RE.sub("", value))
                cell.data_type = "s"  # Preserve literal text, including IDs and formula-like values.
                if column >= 11:
                    cell.alignment = detail_alignment

    sheet.auto_filter.ref = f"A1:{get_column_letter(len(COLUMNS))}{sheet.max_row}"
    with BytesIO() as output:
        workbook.save(output)
        return output.getvalue()

