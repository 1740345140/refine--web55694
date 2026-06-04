import xlwings as xw
import os

def process_excel_with_shapes(input_filename, output_filename, category_map, selected_categories):
    app = xw.App(visible=False, add_book=False)
    # 禁用屏幕刷新和警告，提高稳定性
    app.display_alerts = False
    app.screen_updating = False
    
    try:
        current_path = os.getcwd()
        src_path = os.path.join(current_path, input_filename)
        res_path = os.path.join(current_path, output_filename)

        wb_src = app.books.open(src_path)
        sheet_src = wb_src.sheets[0]

        wb_res = app.books.add()
        sheet_res = wb_res.sheets[0]

        current_row = 1
        
        for cat_id in selected_categories:
            if cat_id in category_map:
                start, end = category_map[cat_id]
                print(f"正在复制类别 {cat_id}: 行 {start} 到 {end}")
                
                # 确定源范围
                source_range = sheet_src.range(f"{int(start)}:{int(end)}")
                source_range.copy()
                
                # 修复点：确保范围字符串里没有多余空格，并明确指定目标行
                # 使用 rows 属性更加安全
                target_range = sheet_res.api.Rows(f"{current_row}:{current_row + (end - start)}")
                target_range.Select() # 选中
                sheet_res.api.Paste() # 执行原生粘贴
                
                # 更新起始行
                current_row += (end - start + 1)
            else:
                print(f"警告: 类别 {cat_id} 未定义")

        # 另存为并清理
        if os.path.exists(res_path):
            os.remove(res_path)
        wb_res.save(res_path)
        wb_res.close()
        wb_src.close()
        print(f"\n处理成功！生成文件：{output_filename}")

    except Exception as e:
        print(f"运行中出现错误: {e}")
    finally:
        app.quit()
        
if __name__ == "__main__":
    # 分类定义 (Excel 真实行号)
    my_category_map = {
        1: (1, 5),    # 第1到第4行归为第1类
        2: (6, 8),    # 第5到第8行归为第2类
        3: (9, 11),   # 第3类
        4: (12, 12),  
        5: (13, 15), # 第4类
        6: (16, 17),  # ... 依此类推到17类
        7: (18, 43),
        8: (44, 46),
        9: (47, 56),
        10: (57, 61),
        11: (62, 67),
        12: (68, 82),
        13: (83, 86),
        14: (87, 89),
        15: (90, 92),
        16: (93, 96),
        17: (97, 101),
        18: (102, 104),
        19: (105, 107),
        20: (108, 112),
        21: (113, 115),
        22: (116, 118),
        23: (119, 127),
        24: (128, 130),
        25: (131, 132),
        26: (133, 135),
        27: (136, 136),
        28: (137, 156),
        29: (157, 162),
        30: (163, 164),
        30: (165, 166),
        31: (167, 171),

    }

    # 你想要提取的类别和顺序
    my_selection = [1, 2, 4,8,9,22,30,31]

    process_excel_with_shapes("sample.xlsx", "result.xlsx", my_category_map, my_selection)



    import xlwings as xw
import os

def process_excel_perfect_layout(input_filename, output_filename, category_map, selected_categories):
    app = xw.App(visible=False, add_book=False)
    app.display_alerts = False
    app.screen_updating = False
    
    try:
        current_path = os.getcwd()
        src_path = os.path.join(current_path, input_filename)
        res_path = os.path.join(current_path, output_filename)

        wb_src = app.books.open(src_path)
        sheet_src = wb_src.sheets[0]

        wb_res = app.books.add()
        sheet_res = wb_res.sheets[0]

        # --- 关键步骤 1: 统一列宽 ---
        # 流程图乱掉通常是因为列宽变了，导致横向偏移
        for i in range(1, sheet_src.api.UsedRange.Columns.Count + 1):
            sheet_res.api.Columns(i).ColumnWidth = sheet_src.api.Columns(i).ColumnWidth

        current_row = 1
        
        for cat_id in selected_categories:
            if cat_id in category_map:
                start, end = category_map[cat_id]
                num_rows = end - start + 1
                print(f"正在精准复制类别 {cat_id}: 行 {start} 到 {end}")
                
                # 选中源范围
                source_range = sheet_src.range(f"{start}:{end}")
                source_range.copy()
                
                # --- 关键步骤 2: 目标位置行高同步 ---
                # 在粘贴前，先让目标区域的行高变得和源区域一模一样
                for i in range(num_rows):
                    sheet_res.api.Rows(current_row + i).RowHeight = sheet_src.api.Rows(start + i).RowHeight
                
                # 执行粘贴
                target_range = sheet_res.range(f"{current_row}:{current_row}")
                # 使用 Excel 的全部粘贴功能 (xlPasteAll = -4104)
                target_range.api.PasteSpecial(Paste=-4104) 
                
                current_row += num_rows
            else:
                print(f"警告: 类别 {cat_id} 未定义")

        # 清除剪贴板虚线框
        app.api.CutCopyMode = False

        if os.path.exists(res_path):
            os.remove(res_path)
        wb_res.save(res_path)
        wb_res.close()
        wb_src.close()
        print(f"\n处理完成！请检查 {output_filename} 中的流程图位置。")

    except Exception as e:
        print(f"出错: {e}")
    finally:
        app.quit()

if __name__ == "__main__":
    # 配置保持不变
    my_category_map = {
        1: (1, 5),    # 第1到第4行归为第1类
        2: (6, 8),    # 第5到第8行归为第2类
        3: (9, 11),   # 第3类
        4: (12, 12),  
        5: (13, 15), # 第4类
        6: (16, 17),  # ... 依此类推到17类
        7: (18, 43),
        8: (44, 46),
        9: (47, 56),
        10: (57, 61),
        11: (62, 67),
        12: (68, 82),
        13: (83, 86),
        14: (87, 89),
        15: (90, 92),
        16: (93, 96),
        17: (97, 101),
        18: (102, 104),
        19: (105, 107),
        20: (108, 112),
        21: (113, 115),
        22: (116, 118),
        23: (119, 127),
        24: (128, 130),
        25: (131, 132),
        26: (133, 135),
        27: (136, 136),
        28: (137, 156),
        29: (157, 162),
        30: (163, 164),
        30: (165, 166),
        31: (167, 171),

    }

    # 你想要提取的类别和顺序
    my_selection = [1, 2, 4,8,9,22,30,31]
    process_excel_perfect_layout("sample.xlsx", "result.xlsx", my_category_map, my_selection)