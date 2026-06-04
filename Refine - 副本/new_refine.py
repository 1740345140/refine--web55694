import xlwings as xw
import os
import time

def process_excel_force_shapes(input_filename, output_filename, category_map, selected_categories):
    
    app = xw.App(visible=False, add_book=False)
    app.display_alerts = False
    app.screen_updating = False
    
    try:
        current_path = os.getcwd()
        src_path = os.path.join(current_path, input_filename)
        res_path = os.path.join(current_path, output_filename)

        if not os.path.exists(src_path):
            print(f"找不到文件: {input_filename}")
            return

        wb_src = app.books.open(src_path)
        sheet_src = wb_src.sheets[0]

        wb_res = app.books.add()
        sheet_res = wb_res.sheets[0]

        # --- 预判：本次提取是否包含类别 1 或 3 ---
        has_cat1 = 1 in selected_categories
        has_cat3 = 3 in selected_categories
        has_cat20 = 20 in selected_categories
        has_cat15 = 15 in selected_categories
        
        print("同步列宽...")
        col_count = min(sheet_src.api.UsedRange.Columns.Count, 100) 
        
        for i in range(1, col_count + 1):
            sheet_res.api.Columns(i).ColumnWidth = sheet_src.api.Columns(i).ColumnWidth
            if i % 20 == 0:
                time.sleep(0.05)

        current_row = 1
        
        for cat_id in selected_categories:
            if cat_id in category_map:
                start, end = category_map[cat_id]
                num_rows = int(end - start + 1)
                
                print(f"同步行高类别 {cat_id}")
                for i in range(num_rows):
                    src_row_height = sheet_src.api.Rows(start + i).RowHeight
                    sheet_res.api.Rows(current_row + i).RowHeight = src_row_height

                source_range = sheet_src.range(f"{int(start)}:{int(end)}")
                target_range = sheet_res.range(f"{current_row}:{current_row}")
                
                print(f"复制对象类别 {cat_id}: 行 {start}-{end}")
                # 直接复制（包含形状和NOP列内容）
                source_range.api.Copy(Destination=target_range.api)




                
                # --- 动态绑定修改逻辑：针对类别 30 ---
                if cat_id == 30:
                    # 1. 清空 30 类 NOP 列（第2行到第5行）的所有默认内容
                    
                    sheet_res.range((current_row + 1, 14), (current_row + 4, 16)).api.ClearContents()

                    
                    valid_contents = []
                    
                    if has_cat1:
                        # 类别1对应源表第30类映射范围的第2行
                        valid_contents.append(sheet_src.range((start + 1, 14), (start + 1, 16)).value)
                    if has_cat3:
                        # 类别3对应源表第30类映射范围的第3行
                        valid_contents.append(sheet_src.range((start + 2, 14), (start + 2, 16)).value)
                    if has_cat20:
                        valid_contents.append(sheet_src.range((start + 3, 14), (start + 3, 16)).value)
                    if has_cat15:
                        valid_contents.append(sheet_src.range((start + 4, 14), (start + 4, 16)).value)

                    # 3. 依次上提：从第 2 行（current_row + 1）开始填充收集到的内容
                    for index, content in enumerate(valid_contents):
                        write_row = current_row + 1 + index
                        sheet_res.range((write_row, 14), (write_row, 16)).value = content
                
                # ------------------------------------
                
                # 处理形状属性
                for shape in sheet_res.api.Shapes:
                    shape.LockAspectRatio = -1  # 锁定长宽比
                
                current_row += num_rows
            else:
                print(f"error: 类别 {cat_id} 未定义")

        if os.path.exists(res_path):
            os.remove(res_path)
        wb_res.save(res_path)
        print(f"\n生成在 {output_filename}")

    except Exception as e:
        print(f"出错: {e}")
    finally:
        if 'wb_src' in locals(): wb_src.close()
        app.quit()

if __name__ == "__main__":
    

    my_category_map = {
    1: (1, 8), 2: (9, 12), 3: (13, 15), 4: (16, 17), 5: (18, 43), 6: (44, 46), 
    7: (47, 56), 8: (57, 61), 9: (62, 67), 10: (68, 82), 11: (83, 86), 12: (87, 89), 
    13: (90, 92), 14: (93, 96), 15: (97, 101), 16: (102, 104), 17: (105, 107), 18: (108, 112), 
    19: (113, 115), 20: (116, 118), 21: (119, 127), 22: (128, 130), 23: (131, 132), 24: (133, 135), 
    25: (136, 136), 26: (137, 156), 27: (157, 162), 28: (163, 164), 29: (165, 166), 30: (167, 171)
}


    my_selection = [1, 3, 15, 30]
    
    process_excel_force_shapes("sample1.xlsx", "test4.xlsx", my_category_map, my_selection)