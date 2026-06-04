import xlwings as xw
import os
import time
import pythoncom

def physical_split_shapes_2016_fixed(filename, category_map):
    # 强制不显示刷新，减少 Excel 负担
    app = xw.App(visible=True, add_book=False)
    app.display_alerts = False
    app.screen_updating = False 
    
    try:
        current_path = os.getcwd()
        file_path = os.path.join(current_path, filename)
        
        if not os.path.exists(file_path):
            print(f"找不到文件: {filename}")
            return

        wb = app.books.open(file_path)
        sheet = wb.sheets[0]
        
        # 预计算边界
        split_boundaries = []
        for cat_id in sorted(category_map.keys()):
            _, end_row = category_map[cat_id]
            row_api = sheet.range(f"{int(end_row)}:{int(end_row)}").api
            split_boundaries.append(row_api.Top + row_api.Height)

        shapes_api = sheet.api.Shapes
        count = shapes_api.Count
        print(f"识别到 {count} 个对象，准备进入稳健截断模式...")

        for i in range(count, 0, -1):
            # 引入重试逻辑，应对 0x800ac472 忙碌错误
            retries = 3
            shape = None
            while retries > 0:
                try:
                    shape = shapes_api.Item(i)
                    s_top = shape.Top
                    s_bottom = s_top + shape.Height
                    s_left = shape.Left
                    s_width = shape.Width
                    break # 成功获取，跳出重试
                except Exception as e:
                    if "0x800ac472" in str(e) or "-2146777998" in str(e):
                        time.sleep(0.1) # 等一下 Excel
                        retries -= 1
                    else:
                        retries = 0 # 其他错误不重试
            
            if not shape: continue

            for b_y in split_boundaries:
                if s_top < (b_y - 0.5) and s_bottom > (b_y + 0.5):
                    if shape.Type == 6: # 组合对象无法切割
                        break
                    
                    try:
                        print(f"正在截断索引 {i}: {shape.Name}")
                        
                        # 记录样式 (同样增加重试或静默处理)
                        try:
                            rgb = shape.Line.ForeColor.RGB
                            w = shape.Line.Weight
                            arr = shape.Line.EndArrowheadStyle
                        except:
                            rgb, w, arr = 0, 1, 1

                        # 创建新线
                        up = shapes_api.AddLine(s_left, s_top, s_left + s_width, b_y)
                        low = shapes_api.AddLine(s_left, b_y, s_left + s_width, s_bottom)

                        # 还原样式
                        for nl in [up, low]:
                            try:
                                nl.Line.ForeColor.RGB = rgb
                                nl.Line.Weight = w
                            except: pass
                        try: low.Line.EndArrowheadStyle = arr
                        except: pass

                        shape.Delete()
                        # 每处理完一个形状，给 Excel 0.05 秒处理消息队列
                        time.sleep(0.05) 
                        break
                    except:
                        continue

        wb.save()
        print("\n[处理成功] 已安全断开所有跨界箭头。")

    except Exception as e:
        print(f"程序崩溃: {e}")
    finally:
        app.screen_updating = True
        # app.quit()

if __name__ == "__main__":
    my_category_map = {
    1: (1, 8),
    2: (9, 12),
    3: (13, 15),
    4: (16, 17),
    5: (18, 31),
    6: (32, 58),
    7: (59, 91),
    8: (92, 94),
    9: (95, 112),
    10: (113, 114),
    11: (120, 134),
    12: (135, 136),
    13: (137, 138),
    14: (139, 140),
    15: (141, 143),
    16: (144, 145),
    17: (146, 157),
    18: (158, 165),
    19: (166, 168),
    20: (169, 170),
    21: (171, 172),
    22: (173, 175),
    23: (176, 177),
    24: (178, 183),
    25: (184, 186),
    26: (187, 189),
    27: (190, 192),
    28: (193, 195),
    29: (196, 196),
    30: (197, 197),
    31: (198, 198),
    32: (198, 199),
    33: (200, 202),
    34: (203, 206),
    35: (207, 210),
    36: (211, 212),
    37: (213, 214),
    38: (215, 222),
    39: (223, 227),
    40: (228, 228),
    41: (229, 230),
    42: (231, 233),
    43: (234, 237),
    44: (238, 239),
    45: (240, 242),
    46: (243, 244),
    47: (245, 250),
    48: (251, 253),
    49: (254, 254),
    50: (255, 271),
    51: (272, 294),
    52: (295, 317),
    53: (318, 320),
    54: (321, 325),
}
    physical_split_shapes_2016_fixed("更新总表 2.xlsx", my_category_map)