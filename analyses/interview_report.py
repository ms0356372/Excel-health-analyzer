"""面談資料專用版面與儲存格格式。"""
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

OUTPUT_HEADERS = (
    "員工編號", "員工姓名", "廠區", "部門", "工作負荷分級",
    "心血管風險分級", "風險等級", "面談建議", "健康管理措施",
)
WIDTHS = (9, 9, 7.25, 26.375, 13, 15.25, 9, 9, 71.625)


def style_interview(sheet: Worksheet) -> None:
    sheet.title = "面談資料"
    sheet.insert_rows(1)
    sheet["A1"] = "基本資料"
    sheet["E1"] = "面談評估結果與建議"
    sheet.merge_cells("A1:D1")
    sheet.merge_cells("E1:I1")
    sheet.sheet_format.defaultRowHeight = 16.5
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.page_setup.orientation = sheet.ORIENTATION_PORTRAIT
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    for col, width in enumerate(WIDTHS, 1):
        sheet.column_dimensions[get_column_letter(col)].width = width

    font = Font(name="新細明體", size=10, bold=False)
    side = Side(style="thin", color="000000")
    border = Border(left=side, right=side, top=side, bottom=side)
    center = Alignment(horizontal="center", vertical="center", shrink_to_fit=True)
    left = Alignment(horizontal="general", vertical="center", shrink_to_fit=True)
    header = PatternFill("solid", fgColor="F2F2F2")
    blue = PatternFill("solid", fgColor="D6DCE4")
    yellow = PatternFill("solid", fgColor="FFFF00")
    colors = {
        5: {"中負荷": blue, "高負荷": yellow},
        6: {"中度": blue, "高度": yellow, "極高": yellow},
        8: {"建議面談": blue, "需要面談": yellow},
    }
    for row in sheet.iter_rows():
        for cell in row:
            cell.font = font
            cell.number_format = "@"
            cell.border = border
            cell.alignment = left if cell.row > 2 and cell.column == 9 else center
            if cell.row <= 2:
                cell.fill = header
            elif cell.column in colors and cell.value in colors[cell.column]:
                cell.fill = colors[cell.column][cell.value]
