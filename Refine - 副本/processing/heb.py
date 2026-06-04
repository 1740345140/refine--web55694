import win32com.client as win32

SOURCE_FILE = r"D:\Refine - 副本\processing\汇总QC工程图.xlsx"
TARGET_SHEET = "汇总"


excel = win32.Dispatch("Excel.Application")
excel.Visible = False
excel.DisplayAlerts = False

wb = excel.Workbooks.Open(SOURCE_FILE)

# 删除旧汇总页
for ws in wb.Worksheets:
    if ws.Name == TARGET_SHEET:
        ws.Delete()
        break

summary = wb.Worksheets.Add()
summary.Name = TARGET_SHEET

target_row = 1

for ws in wb.Worksheets:

    if ws.Name == TARGET_SHEET:
        continue

    used = ws.UsedRange

    first_col = used.Column
    last_col = used.Column + used.Columns.Count - 1

    last_row = ws.Cells(
        ws.Rows.Count,
        first_col
    ).End(-4162).Row      # xlUp

    # 第4行开始
    if last_row < 4:
        continue

    copy_range = ws.Range(
        ws.Cells(4, first_col),
        ws.Cells(last_row, last_col)
    )

    rows_count = copy_range.Rows.Count

    # 整块复制
    copy_range.Copy(
        summary.Cells(target_row, first_col)
    )

    # 同步行高
    for r in range(rows_count):
        summary.Rows(target_row + r).RowHeight = (
            ws.Rows(4 + r).RowHeight
        )

    target_row += rows_count

wb.Save()

wb.Close(False)

excel.Quit()

print("合并完成")