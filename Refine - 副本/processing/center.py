import xlwings as xw

def center_shapes_col_4_5(filename):
    app = xw.App(visible=False, add_book=False)

    try:
        wb = app.books.open(filename)
        ws = wb.sheets[0]

        # D列
        d_left = ws.range("D1").left
        d_width = ws.range("D1").width
        d_right = d_left + d_width
        d_center = d_left + d_width / 2

        # E列
        e_left = ws.range("E1").left
        e_width = ws.range("E1").width
        e_right = e_left + e_width
        e_center = e_left + e_width / 2

        shapes = ws.api.Shapes

        print(f"发现 {shapes.Count} 个对象")

        for i in range(1, shapes.Count + 1):
            try:
                shp = shapes.Item(i)

                # 当前图形中心X
                center_x = shp.Left + shp.Width / 2

                # 在D列
                if d_left <= center_x < d_right:
                    shp.Left = d_center - shp.Width / 2

                # 在E列
                elif e_left <= center_x < e_right:
                    shp.Left = e_center - shp.Width / 2

            except Exception as e:
                print(f"跳过对象 {i}: {e}")

        wb.save()
        print("处理完成")

    finally:
        try:
            wb.close()
        except:
            pass
        app.quit()


if __name__ == "__main__":
    center_shapes_col_4_5("更新总表 1.xlsx")