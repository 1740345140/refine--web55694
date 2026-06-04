import os
import re
import shutil
import tempfile
import threading
import time
import zipfile
import xml.etree.ElementTree as ET

import xlwings as xw
from flask import Flask, render_template_string, request, send_file
import pythoncom

# --- 配置部分 ---
CATEGORY_NAMES = {
    1: "表头",
    2: "原材料入库/检查待期、入库检查",
    3: "资材保管",
    4: "资材出库",
    5: "SMT",
    6: "SMT",
    7: "SMT",
    8: "SMT检查",
    9: "机插",
    10: "laser marking",
    11: "机插检查",
    12: "准备作业",
    13: "准备作业",
    14: "准备作业",
    15: "准备作业",
    16: "准备作业检查",
    17: "手插预组装",
    18: "手插",
    19: "波峰焊",
    20: "手插检查",
    21: "IPM二次紧固",
    22: "贴条码",
    23: "焊接修整",
    24: "外观检查",
    25: "gono JIG外观检查",
    26: "ICT",
    27: "FCT",
    28: "Coating（正面)",
    29: "Coating（背面)",
    30: "coating干燥",
    31: "coating干燥",
    32: "Coating检查",
    33: "打固定胶",
    34: "放大镜外观检查",
    35: "包装",
    36: "出库检查",
    37: "出库",
    38: "OTP程序烧录",
    39: "变频器组装",
    40: "整机检查",
    41: "粘贴色码标签",
    42: "分板",
    43: "线束安装",
    44: "焊接显示屏",
    45: "安装显示屏",
    46: "色码标识检查",
    47: "PCB与盒体固定",
    48: "安装旋钮",
    49: "旋钮功能测试",
    50: "后工位组装GEN3 6KW",
    51: "后工位组装GEN2 6KW",
    52: "后工位组装GEN2 4KW",
    53: "后工位组装Multiv5",
    54: "表尾",

}

SOURCE_FILE = os.path.abspath("更新总表 2.0.xlsx")

MY_CATEGORY_MAP = {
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
    11: (115, 119),
    12: (120, 134),
    13: (135, 136),
    14: (137, 138),
    15: (139, 140),
    16: (141, 143),
    17: (144, 145),
    18: (146, 157),
    19: (158, 165),
    20: (166, 168),
    21: (169, 170),
    22: (171, 172),
    23: (173, 175),
    24: (176, 177),
    25: (178, 183),
    26: (184, 186),
    27: (187, 189),
    28: (190, 192),
    29: (193, 195),
    30: (196, 196),
    31: (197, 197),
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

INVALID_FILENAME_CHARS = r'[<>:"/\\|?*]+'
MAX_DOWNLOAD_NAME_LENGTH = 80
MAX_BATCH_PIPELINES = 50
MAX_EXCEL_BATCH_ROWS = 200
PART_NUMBER_HEADER = "部品号"


def create_excel_app():
    pythoncom.CoInitialize()

    app = xw.App(
        visible=False,
        add_book=False
    )

    app.display_alerts = False
    app.screen_updating = False
    return app


def quit_excel_app_safely(app):
    if app is None:
        return

    try:
        app.quit()
    except Exception:
        pass

    try:
        import pythoncom
        pythoncom.CoUninitialize()
    except:
        pass


def copy_categories_to_sheet(sheet_src, sheet_res, selected_categories):
    has_cat1 = 1 in selected_categories
    has_cat3 = 3 in selected_categories
    has_cat20 = 20 in selected_categories
    has_cat15 = 15 in selected_categories

    col_count = min(sheet_src.api.UsedRange.Columns.Count, 100)

    for i in range(1, col_count + 1):
        sheet_res.api.Columns(i).ColumnWidth = (
            sheet_src.api.Columns(i).ColumnWidth
        )

    current_row = 1

    # 记录每个工序复制后的行范围
    merge_groups = []

    for cat_id in selected_categories:

        if cat_id not in MY_CATEGORY_MAP:
            continue

        start, end = MY_CATEGORY_MAP[cat_id]
        num_rows = int(end - start + 1)

        group_start = current_row
        group_end = current_row + num_rows - 1
        group_name = CATEGORY_NAMES[cat_id]

        # 保持行高
        for i in range(num_rows):
            sheet_res.api.Rows(current_row + i).RowHeight = (
                sheet_src.api.Rows(start + i).RowHeight
            )

        # 复制整段
        source_range = sheet_src.range(f"{int(start)}:{int(end)}")

        source_range.api.Copy(
            Destination=sheet_res.range(
                f"{current_row}:{current_row}"
            ).api
        )

        # 表尾的工程号，比如cat30，特殊逻辑
        if cat_id == 54:

            sheet_res.range(
                (current_row + 1, 14),
                (current_row + 4, 16)
            ).api.ClearContents()

            valid_contents = []

            if has_cat1:
                valid_contents.append(
                    sheet_src.range(
                        (start + 1, 14),
                        (start + 1, 16)
                    ).value
                )

            if has_cat3:
                valid_contents.append(
                    sheet_src.range(
                        (start + 2, 14),
                        (start + 2, 16)
                    ).value
                )

            if has_cat20:
                valid_contents.append(
                    sheet_src.range(
                        (start + 3, 14),
                        (start + 3, 16)
                    ).value
                )

            if has_cat15:
                valid_contents.append(
                    sheet_src.range(
                        (start + 4, 14),
                        (start + 4, 16)
                    ).value
                )

            for index, content in enumerate(valid_contents):
                write_row = current_row + 1 + index

                sheet_res.range(
                    (write_row, 14),
                    (write_row, 16)
                ).value = content


        # 保存工序区间
        # 总表1~8(表头)和321~325(表尾)不参与B列自动合并
        # 所有组装不修改B列

        if not (
            (start == 1 and end == 8)
            or
            (start == 255 and end == 325)
        ):
            if not (start >= 255 and end <= 325):
                merge_groups.append(
                    (group_name, group_start, group_end)
                )

        current_row += num_rows

    # 合并连续同名工序(B列)


    if merge_groups:

        merged_groups = []

        name, start_row, end_row = merge_groups[0]

        for next_name, next_start, next_end in merge_groups[1:]:

            if next_name == name:
                end_row = next_end
            else:
                merged_groups.append(
                    (name, start_row, end_row)
                )

                name = next_name
                start_row = next_start
                end_row = next_end

        merged_groups.append(
            (name, start_row, end_row)
        )

        for name, start_row, end_row in merged_groups:

            #print(name, start_row, end_row)

            if end_row <= start_row:
                continue

            rng = sheet_res.range(
                (start_row, 2),
                (end_row, 2)
            )

            try:
                rng.api.Merge()

                rng.value = name

                rng.api.HorizontalAlignment = -4108
                rng.api.VerticalAlignment = -4108

            except Exception as e:
                print(
                    f"合并失败 {name}: "
                    f"{start_row}-{end_row}, {e}"
                )
        


def build_excel_file_from_sheet(app, sheet_src, selected_categories, output_path):
    if not selected_categories:
        raise ValueError("No categories selected")

    wb_res = None
    try:
        wb_res = app.books.add()
        sheet_res = wb_res.sheets[0]
        copy_categories_to_sheet(sheet_src, sheet_res, selected_categories)

        if os.path.exists(output_path):
            os.remove(output_path)
        wb_res.save(output_path)
    finally:
        close_workbook_safely(wb_res)


def process_excel_logic(selected_categories, output_path):
    if not os.path.isfile(SOURCE_FILE):
        raise FileNotFoundError(f"Source file not found: {SOURCE_FILE}")

    app = None
    wb_src = None
    try:
        app = create_excel_app()
        wb_src = app.books.open(SOURCE_FILE)
        build_excel_file_from_sheet(app, wb_src.sheets[0], selected_categories, output_path)
    finally:
        close_workbook_safely(wb_src)
        quit_excel_app_safely(app)


def parse_category_ids(raw_text):
    ids = []
    seen = set()

    for part in raw_text.split(","):
        value = part.strip()
        if not value:
            continue
        if not value.isdigit():
            raise ValueError(f"存在无效工程编号：{value}")

        cat_id = int(value)
        if cat_id not in CATEGORY_NAMES:
            raise ValueError(f"工程编号不存在：{cat_id}")
        if cat_id not in seen:
            ids.append(cat_id)
            seen.add(cat_id)

    return ids


def sanitize_filename(name, fallback):
    cleaned = re.sub(INVALID_FILENAME_CHARS, "_", name).strip().strip(".")
    return (cleaned or fallback)[:MAX_DOWNLOAD_NAME_LENGTH]


def normalize_text(value):
    if value is None:
        return ""
    return re.sub(r"\s+", "", str(value)).strip()


def normalize_part_number(value):
    if value is None:
        return ""
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return format(value, ".15g")

    text = normalize_text(value)
    if re.fullmatch(r"\d+\.0+", text):
        return text.split(".", 1)[0]
    return text


def normalize_sheet_rows(values):
    if values is None:
        return []
    if not isinstance(values, list):
        return [[values]]
    if values and not isinstance(values[0], list):
        return [values]
    return values


def parse_order_marker(value):
    if value is None:
        return None
    if isinstance(value, str):
        stripped = value.strip()
        if not stripped:
            return None
        try:
            numeric = float(stripped)
        except ValueError as exc:
            raise ValueError(f"Invalid order marker: {value}") from exc
    elif isinstance(value, (int, float)):
        numeric = float(value)
    else:
        raise ValueError(f"Invalid order marker: {value}")

    if numeric <= 0:
        raise ValueError(f"Order marker must be greater than 0: {value}")
    return numeric


def trim_trailing_empty_cells(row):
    values = list(row) if isinstance(row, list) else [row]
    while values and not normalize_text(values[-1]):
        values.pop()
    return values


def row_has_visible_data(row):
    values = list(row) if isinstance(row, list) else [row]
    return any(normalize_text(value) for value in values)


def get_excel_namespace(tag):
    if tag.startswith("{") and "}" in tag:
        return tag[1 : tag.index("}")]
    return ""


def build_excel_tag(namespace, local_name):
    return f"{{{namespace}}}{local_name}" if namespace else local_name


def column_letters_to_index(column_letters):
    index = 0
    for char in column_letters.upper():
        if not ("A" <= char <= "Z"):
            continue
        index = index * 26 + (ord(char) - ord("A") + 1)
    return index


def cell_reference_to_column_index(cell_reference):
    match = re.match(r"([A-Za-z]+)", cell_reference or "")
    if not match:
        return None
    return column_letters_to_index(match.group(1))


def extract_shared_string_text(string_item, namespace):
    text_parts = []
    for text_node in string_item.iter(build_excel_tag(namespace, "t")):
        text_parts.append(text_node.text or "")
    return "".join(text_parts)


def read_openxml_cell_value(cell, shared_strings, namespace):
    cell_type = cell.attrib.get("t")
    value_node = cell.find(build_excel_tag(namespace, "v"))

    if cell_type == "inlineStr":
        inline_string = cell.find(build_excel_tag(namespace, "is"))
        if inline_string is None:
            return ""
        return extract_shared_string_text(inline_string, namespace)

    if value_node is None:
        return ""

    raw_value = value_node.text or ""
    if cell_type == "s":
        try:
            index = int(raw_value)
        except ValueError:
            return raw_value
        return shared_strings[index] if 0 <= index < len(shared_strings) else raw_value

    return raw_value


def load_excel_matrix_from_openxml(file_path):
    with zipfile.ZipFile(file_path) as workbook_zip:
        shared_strings = []
        if "xl/sharedStrings.xml" in workbook_zip.namelist():
            shared_root = ET.fromstring(workbook_zip.read("xl/sharedStrings.xml"))
            shared_namespace = get_excel_namespace(shared_root.tag)
            for string_item in shared_root.findall(build_excel_tag(shared_namespace, "si")):
                shared_strings.append(extract_shared_string_text(string_item, shared_namespace))

        workbook_root = ET.fromstring(workbook_zip.read("xl/workbook.xml"))
        workbook_namespace = get_excel_namespace(workbook_root.tag)
        sheets = workbook_root.find(build_excel_tag(workbook_namespace, "sheets"))
        if sheets is None:
            return []

        first_sheet = sheets.find(build_excel_tag(workbook_namespace, "sheet"))
        if first_sheet is None:
            return []

        relationship_id = first_sheet.attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
        if not relationship_id:
            return []

        rels_root = ET.fromstring(workbook_zip.read("xl/_rels/workbook.xml.rels"))
        rels_namespace = get_excel_namespace(rels_root.tag)
        target_path = None
        for relationship in rels_root.findall(build_excel_tag(rels_namespace, "Relationship")):
            if relationship.attrib.get("Id") == relationship_id:
                target_path = relationship.attrib.get("Target")
                break

        if not target_path:
            return []

        sheet_path = target_path.replace("\\", "/").lstrip("/")
        if not sheet_path.startswith("xl/"):
            sheet_path = f"xl/{sheet_path}"

        sheet_root = ET.fromstring(workbook_zip.read(sheet_path))
        sheet_namespace = get_excel_namespace(sheet_root.tag)
        sheet_data = sheet_root.find(build_excel_tag(sheet_namespace, "sheetData"))
        if sheet_data is None:
            return []

        rows = []
        for row_node in sheet_data.findall(build_excel_tag(sheet_namespace, "row")):
            row_values = []
            last_column_index = 0
            for cell in row_node.findall(build_excel_tag(sheet_namespace, "c")):
                column_index = cell_reference_to_column_index(cell.attrib.get("r"))
                if column_index is None:
                    continue
                if column_index > last_column_index + 1:
                    row_values.extend([""] * (column_index - last_column_index - 1))
                row_values.append(read_openxml_cell_value(cell, shared_strings, sheet_namespace))
                last_column_index = column_index
            rows.append(row_values)

        return rows


def load_excel_matrix_via_excel(file_path):
    app = None
    workbook = None

    app = xw.App(visible=False, add_book=False)
    app.display_alerts = False
    app.screen_updating = False
    try:
        workbook = app.books.open(file_path)
        sheet = workbook.sheets[0]
        return normalize_sheet_rows(sheet.used_range.value)
    finally:
        close_workbook_safely(workbook)
        if app is not None:
            app.quit()


def load_excel_matrix(file_path):
    if zipfile.is_zipfile(file_path):
        return normalize_sheet_rows(load_excel_matrix_from_openxml(file_path))
    return load_excel_matrix_via_excel(file_path)


def parse_uploaded_batch_excel(file_path):
    rows = load_excel_matrix(file_path)
    if not rows:
        raise ValueError("Uploaded Excel is empty")

    header_row = trim_trailing_empty_cells(rows[0])
    if len(header_row) < 2:
        raise ValueError("Uploaded Excel must contain part number and at least one process column")
    if normalize_text(header_row[0]) != PART_NUMBER_HEADER:
        raise ValueError(f"First column header must be {PART_NUMBER_HEADER}")

    process_headers = []
    seen_processes = set()
    category_name_to_id = {
        normalize_text(name): cat_id
        for cat_id, name in CATEGORY_NAMES.items()
    }

    for col_index, header in enumerate(header_row[1:], start=2):
        normalized_header = normalize_text(header)
        if not normalized_header:
            raise ValueError(f"Column {col_index} header is empty")
        if normalized_header not in category_name_to_id:
            raise ValueError(f"Unknown process name in column {col_index}: {header}")
        if normalized_header in seen_processes:
            raise ValueError(f"Duplicate process name in column {col_index}: {header}")

        seen_processes.add(normalized_header)
        process_headers.append((col_index, category_name_to_id[normalized_header]))

    data_rows = [row for row in rows[1:] if row_has_visible_data(row)]
    pipelines = []
    if len(data_rows) > MAX_EXCEL_BATCH_ROWS:
        raise ValueError(f"Too many rows in uploaded Excel. Limit: {MAX_EXCEL_BATCH_ROWS}")

    for row_index, row in enumerate(rows[1:], start=2):
        if not row_has_visible_data(row):
            continue

        normalized_row = trim_trailing_empty_cells(row)
        if len(normalized_row) < len(header_row):
            normalized_row.extend([None] * (len(header_row) - len(normalized_row)))

        part_number = normalize_part_number(normalized_row[0])
        markers = []

        for col_index, cat_id in process_headers:
            marker = parse_order_marker(normalized_row[col_index - 1] if col_index - 1 < len(normalized_row) else None)
            if marker is not None:
                markers.append((marker, col_index, cat_id))

        if not part_number:
            if markers:
                raise ValueError(f"Row {row_index} is missing part number")
            continue
        if not markers:
            continue

        markers.sort(key=lambda item: (item[0], item[1]))
        ordered_ids = [cat_id for _, _, cat_id in markers]
        pipelines.append((part_number, ordered_ids))

    if not pipelines:
        raise ValueError("Uploaded Excel does not contain any valid data rows")

    return pipelines


def close_workbook_safely(workbook):
    if workbook is None:
        return
    try:
        workbook.close()
    except Exception:
        pass


def remove_file_safely(path):
    if not path:
        return
    try:
        if os.path.exists(path):
            os.remove(path)
    except Exception:
        pass


def create_temp_output_path(suffix):
    file_descriptor, path = tempfile.mkstemp(prefix="refine_", suffix=suffix)
    os.close(file_descriptor)
    return path


def send_generated_file(file_path, download_name):
    response = send_file(file_path, as_attachment=True, download_name=download_name)
    response.call_on_close(lambda: remove_file_safely(file_path))
    return response


def split_download_name(custom_name, default_stem, extension):
    if custom_name:
        provided_name = custom_name.strip()
        if provided_name.lower().endswith(extension):
            provided_name = provided_name[: -len(extension)]
        stem = sanitize_filename(provided_name, default_stem)
    else:
        stem = default_stem
    return f"{stem}{extension}"


def build_excel_download_name(custom_name):
    if custom_name:
        return custom_name if custom_name.lower().endswith(".xlsx") else f"{custom_name}.xlsx"
    return f"工程图_{time.strftime('%H%M%S')}.xlsx"


def build_zip_download_name(custom_name):
    if custom_name:
        return custom_name if custom_name.lower().endswith(".zip") else f"{custom_name}.zip"
    return f"批量线体_{time.strftime('%H%M%S')}.zip"


def parse_pipeline_configs(raw_text):
    pipelines = []
    lines = [line.strip() for line in raw_text.splitlines() if line.strip()]

    if not lines:
        raise ValueError("请至少填写一条流水线配置")

    for index, line in enumerate(lines, start=1):
        if "：" in line:
            line_name, ids_text = line.split("：", 1)
        elif ":" in line:
            line_name, ids_text = line.split(":", 1)
        else:
            line_name, ids_text = f"流水线_{index}", line

        line_name = line_name.strip() or f"流水线_{index}"
        ids = parse_category_ids(ids_text)
        if not ids:
            raise ValueError(f"{line_name} 未配置任何工程编号")

        pipelines.append((line_name, ids))

    return pipelines


def create_batch_zip(pipelines, zip_path):
    temp_work_dir = tempfile.mkdtemp(prefix="refine_batch_")
    used_names = set()

    try:
        with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zip_file:
            for index, (line_name, ids) in enumerate(pipelines, start=1):
                safe_base_name = sanitize_filename(line_name, f"流水线_{index}")
                excel_name = f"{safe_base_name}.xlsx"

                duplicate_index = 2
                while excel_name.lower() in used_names:
                    excel_name = f"{safe_base_name}_{duplicate_index}.xlsx"
                    duplicate_index += 1
                used_names.add(excel_name.lower())

                excel_path = os.path.join(temp_work_dir, excel_name)
                process_excel_logic(ids, excel_path)
                zip_file.write(excel_path, arcname=excel_name)
    finally:
        shutil.rmtree(temp_work_dir, ignore_errors=True)


def parse_category_ids(raw_text):
    ids = []
    seen = set()
    parts = [part.strip() for part in raw_text.split(",")]

    if not any(parts):
        return ids

    for position, value in enumerate(parts, start=1):
        if not value:
            raise ValueError(f"Empty category id at position {position}")
        if not value.isdigit():
            raise ValueError(f"Invalid category id: {value}")

        cat_id = int(value)
        if cat_id not in CATEGORY_NAMES:
            raise ValueError(f"Category id not found: {cat_id}")
        if cat_id not in seen:
            ids.append(cat_id)
            seen.add(cat_id)

    return ids


def build_excel_download_name(custom_name):
    return split_download_name(custom_name, f"excel_{time.strftime('%H%M%S')}", ".xlsx")


def build_zip_download_name(custom_name):
    return split_download_name(custom_name, f"batch_{time.strftime('%H%M%S')}", ".zip")


def parse_pipeline_configs(raw_text):
    pipelines = []
    lines = [line.strip() for line in raw_text.splitlines() if line.strip()]

    if not lines:
        raise ValueError("Please provide at least one pipeline config")
    if len(lines) > MAX_BATCH_PIPELINES:
        raise ValueError(f"Too many pipeline configs. Limit: {MAX_BATCH_PIPELINES}")

    for index, line in enumerate(lines, start=1):
        if ":" in line or "\uff1a" in line:
            line_name, ids_text = re.split(r"[:\uff1a]", line, maxsplit=1)
        else:
            line_name, ids_text = f"pipeline_{index}", line

        line_name = line_name.strip() or f"pipeline_{index}"
        try:
            ids = parse_category_ids(ids_text.strip())
        except ValueError as exc:
            raise ValueError(f"Pipeline line {index} ({line_name}) is invalid: {exc}") from exc

        if not ids:
            raise ValueError(f"Pipeline line {index} ({line_name}) has no category ids")

        pipelines.append((line_name, ids))

    return pipelines


def create_batch_zip(pipelines, zip_path):
    temp_work_dir = tempfile.mkdtemp(prefix="refine_batch_")
    used_names = set()
    app = None
    wb_src = None

    try:
        if not os.path.isfile(SOURCE_FILE):
            raise FileNotFoundError(f"Source file not found: {SOURCE_FILE}")

        app = create_excel_app()
        wb_src = app.books.open(SOURCE_FILE)
        sheet_src = wb_src.sheets[0]

        with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zip_file:
            for index, (line_name, ids) in enumerate(pipelines, start=1):
                safe_base_name = sanitize_filename(line_name, f"pipeline_{index}")
                excel_name = f"{safe_base_name}.xlsx"

                duplicate_index = 2
                while excel_name.lower() in used_names:
                    excel_name = f"{safe_base_name}_{duplicate_index}.xlsx"
                    duplicate_index += 1
                used_names.add(excel_name.lower())

                excel_path = os.path.join(temp_work_dir, excel_name)
                try:
                    build_excel_file_from_sheet(app, sheet_src, ids, excel_path)
                except Exception as exc:
                    raise RuntimeError(f"Failed to generate '{line_name}': {exc}") from exc

                zip_file.write(excel_path, arcname=excel_name)
    finally:
        close_workbook_safely(wb_src)
        quit_excel_app_safely(app)
        shutil.rmtree(temp_work_dir, ignore_errors=True)


app = Flask(__name__)
excel_lock = threading.Lock()

HTML_PAGE = """
<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<title>MES 工程图提取系统</title>
<style>
:root { --primary: #0052d9; --text: #1d2129; --border: #e5e6eb; --accent: #ff7d00; }
body { background: #f4f5f5; font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif; margin: 0; padding: 20px; color: var(--text); }
.container { max-width: 1000px; margin: 0 auto; background: #fff; border-radius: 4px; box-shadow: 0 2px 8px rgba(0,0,0,0.05); display: flex; flex-direction: column; min-height: 80vh; }
.header { padding: 16px 24px; border-bottom: 1px solid var(--border); display: flex; justify-content: space-between; align-items: center; }
.header h1 { font-size: 18px; margin: 0; font-weight: 600; }
.main { display: flex; flex: 1; }
.list-section { flex: 1; padding: 0; border-right: 1px solid var(--border); }
.table { width: 100%; border-collapse: collapse; }
.table th { padding: 12px 16px; text-align: left; border-bottom: 1px solid var(--border); background: #fafafa; font-size: 13px; }
.row-item { cursor: pointer; border-bottom: 1px solid #f2f3f5; }
.row-item:hover { background: #f2f3f5; }
.row-item.selected { background: #e8f3ff; }
.row-item td { padding: 14px 16px; font-size: 14px; }
.panel { width: 320px; padding: 24px; background: #fff; position: sticky; top: 0; height: fit-content; }
.order-card { background: #fff7e8; border: 1px solid #ffcf8b; padding: 12px; border-radius: 4px; margin-bottom: 15px; }
.order-label { font-size: 12px; color: #ff7d00; font-weight: bold; margin-bottom: 5px; display: block; }
#selected_order_text { font-family: "Consolas", monospace; font-size: 16px; color: #d94300; word-break: break-all; letter-spacing: 1px; }
.card { background: #f9fafb; border: 1px solid var(--border); padding: 16px; border-radius: 4px; margin-bottom: 20px; font-size: 13px; }
.btn-run { background: var(--primary); color: white; border: none; padding: 12px; border-radius: 3px; font-size: 15px; font-weight: 500; cursor: pointer; width: 100%; transition: 0.2s; }
.btn-run:hover { background: #003eb3; }
.btn-run:disabled { background: #94bfff; cursor: not-allowed; }
.btn-run.secondary { background: var(--accent); margin-top: 12px; }
.btn-run.secondary:hover { background: #d25f00; }
.filename-input { width: 100%; padding: 8px; box-sizing: border-box; border: 1px solid var(--border); border-radius: 3px; margin-top: 10px; font-size: 14px; }
.batch-section { padding: 0 24px 24px; }
.batch-card { border-top: 1px solid var(--border); padding-top: 20px; }
.batch-card h2 { font-size: 16px; margin: 0 0 8px; }
.batch-card p { margin: 0 0 10px; color: #4e5969; font-size: 13px; line-height: 1.6; }
.batch-textarea { width: 100%; min-height: 120px; resize: vertical; box-sizing: border-box; border: 1px solid var(--border); border-radius: 3px; padding: 10px; font-size: 14px; font-family: "Consolas", monospace; }
</style>
</head>
<body>
<div class="container">
<div class="header">
    <div>
        <h1>工程图提取控制台</h1>
        <div style="font-size:12px; color:#86909c; margin-top:4px">数据源：{{ source_name }}</div>
    </div>
    <div style="font-size: 13px;">
        <a href="javascript:void(0)" onclick="toggleAll(true)" style="text-decoration:none; color:var(--primary)">全选</a>
        <span style="margin:0 8px; color:#ccc">|</span>
        <a href="javascript:void(0)" onclick="toggleAll(false)" style="text-decoration:none; color:var(--primary)">清空选择</a>
    </div>
</div>

<form action="/run" method="post" onsubmit="return handleFormSubmit(this)">
<div class="main">
    <div class="list-section">
        <table class="table">
            <thead>
                <tr>
                    <th width="40">选择</th>
                    <th width="60">ID</th>
                    <th>流程节点名称</th>
                </tr>
            </thead>
            <tbody>
                {% for id, name in names.items() %}
                <tr class="row-item {% if id == 1 %}selected{% endif %}">
                    <td>
                        <input
                            type="checkbox"
                            name="cats"
                            id="cat_{{ id }}"
                            value="{{ id }}"
                            {% if id == 1 %}checked{% endif %}
                            onchange="handleToggle(this)"
                        >
                    </td>
                    <td style="color:#86909c">
                        <label for="cat_{{ id }}" style="cursor:pointer; display:block; width:100%;">{{ "%02d"|format(id) }}</label>
                    </td>
                    <td>
                        <label for="cat_{{ id }}" style="cursor:pointer; display:block; width:100%;">{{ name }}</label>
                    </td>
                </tr>
                {% endfor %}
            </tbody>
        </table>
    </div>

    <div class="panel">
        <div class="order-card">
            <span class="order-label">当前提取顺序：</span>
            <div id="selected_order_text">表头</div>
        </div>

        <div class="card">
            <p><b>操作提示：</b><br>1. 点击文字或勾选框均可选中。<br>2. 生成顺序由点击的先后顺序决定。</p>
            <p style="margin-top:15px; margin-bottom:5px;"><b>保存文件名：</b></p>
            <input type="text" name="custom_filename" class="filename-input" placeholder="输入文件名（可选）">
            <input type="hidden" name="ordered_cats" id="ordered_cats" value="1">
        </div>
        <button type="submit" class="btn-run" id="subBtn">开始生成所选工程图</button>
    </div>
</div>
</form>

<div class="batch-section">
    <form action="/run_batch" method="post" onsubmit="return handleBatchSubmit(this)">
        <div class="batch-card">
            <h2>批量线体生成</h2>
            <p>每行填写一条流水线，支持格式“流水线名称: 工程编号列表”或直接填写“工程编号列表”。</p>
            <p>示例：<br>流水线1: 1,2,3,6,7,9,22,29<br>流水线2: 1,5,6,10,15,22,29</p>
            <textarea name="pipeline_configs" class="batch-textarea" placeholder="流水线1: 1,2,3,6,7,9,22,29&#10;流水线2: 1,5,6,10,15,22,29"></textarea>
            <input type="text" name="batch_filename" class="filename-input" placeholder="输入压缩包文件名（可选）">
            <button type="submit" class="btn-run secondary" id="batchBtn">批量生成多个线体 Excel</button>
        </div>
    </form>
    <form action="/run_batch_excel" method="post" enctype="multipart/form-data" onsubmit="return handleBatchExcelSubmit(this)">
        <div class="batch-card">
            <h2>Excel 导入批量生成</h2>
            <p>第一列表头为部品号，第二列到最后一列表头为工程名。单元格填写数字时表示包含该工程，空白表示不包含。</p>
            <p>每一行会按数字升序批量生成，并以部品号作为文件名导出 Excel 压缩包。</p>
            <input type="file" name="batch_excel_file" class="filename-input" accept=".xlsx,.xlsm,.xls">
            <input type="text" name="batch_excel_zip_name" class="filename-input" placeholder="输入压缩包文件名（可选）">
            <button type="submit" class="btn-run secondary" id="batchExcelBtn">通过 Excel 批量生成</button>
        </div>
    </form>
</div>
</div>

<script>
let selectedOrder = [1];

function updateDisplay() {
    const nameOrder = selectedOrder.map(id => {
        const checkbox = document.querySelector(`input[name="cats"][value="${id}"]`);
        if (checkbox) {
            return checkbox.closest("tr").cells[2].innerText.trim();
        }
        return id;
    });

    const orderStr = nameOrder.join(" -> ");
    document.getElementById("selected_order_text").innerText = orderStr || "未选择";
    document.getElementById("ordered_cats").value = selectedOrder.join(",");
}

function handleToggle(checkbox) {
    const row = checkbox.closest("tr");
    const id = parseInt(checkbox.value, 10);

    if (checkbox.checked) {
        row.classList.add("selected");
        if (!selectedOrder.includes(id)) {
            selectedOrder.push(id);
        }
    } else {
        row.classList.remove("selected");
        selectedOrder = selectedOrder.filter(i => i !== id);
    }
    updateDisplay();
}

function toggleAll(status) {
    const checkboxes = document.querySelectorAll('input[name="cats"]');
    selectedOrder = [];
    checkboxes.forEach(cb => {
        cb.checked = status;
        const row = cb.closest("tr");
        if (status) {
            row.classList.add("selected");
            selectedOrder.push(parseInt(cb.value, 10));
        } else {
            row.classList.remove("selected");
        }
    });
    updateDisplay();
}

function handleFormSubmit(form) {
    if (selectedOrder.length === 0) {
        alert("请至少选择一个节点");
        return false;
    }
    const btn = form.querySelector("#subBtn");
    btn.disabled = true;
    btn.innerText = "正在执行，请稍候...";
    return true;
}

function handleBatchSubmit(form) {
    const textarea = form.querySelector('textarea[name="pipeline_configs"]');
    if (!textarea.value.trim()) {
        alert("请至少填写一条流水线配置");
        return false;
    }
    const btn = form.querySelector("#batchBtn");
    btn.disabled = true;
    btn.innerText = "正在批量生成，请稍候...";
    return true;
}

function handleBatchExcelSubmit(form) {
    const fileInput = form.querySelector('input[name="batch_excel_file"]');
    if (!fileInput.files || fileInput.files.length === 0) {
        alert("请上传 Excel 文件");
        return false;
    }
    const btn = form.querySelector("#batchExcelBtn");
    btn.disabled = true;
    btn.innerText = "正在解析 Excel 并生成，请稍候...";
    return true;
}

window.onload = updateDisplay;
</script>
</body>
</html>
"""


@app.route("/")
def index():
    return render_template_string(HTML_PAGE, names=CATEGORY_NAMES, source_name=os.path.basename(SOURCE_FILE))


@app.route("/run", methods=["POST"])
def run_task():
    ordered_ids_str = request.form.get("ordered_cats", "")
    custom_name = request.form.get("custom_filename", "").strip()
    if not ordered_ids_str:
        return "未选择任何项目"

    try:
        ids = parse_category_ids(ordered_ids_str)
    except ValueError as e:
        return f"Error: {str(e)}", 400

    download_name = build_excel_download_name(custom_name)
    target_path = create_temp_output_path(".xlsx")

    with excel_lock:
        try:
            process_excel_logic(ids, target_path)
            return send_generated_file(target_path, download_name)
        except ValueError as e:
            remove_file_safely(target_path)
            return f"Error: {str(e)}", 400
        except FileNotFoundError as e:
            remove_file_safely(target_path)
            return f"Error: {str(e)}", 500
        except Exception as e:
            remove_file_safely(target_path)
            return f"Error: {str(e)}", 500


@app.route("/run_batch", methods=["POST"])
def run_batch_task():
    raw_configs = request.form.get("pipeline_configs", "").strip()
    custom_name = request.form.get("batch_filename", "").strip()

    try:
        pipelines = parse_pipeline_configs(raw_configs)
    except ValueError as e:
        return f"Error: {str(e)}", 400

    download_name = build_zip_download_name(custom_name)
    zip_path = create_temp_output_path(".zip")

    with excel_lock:
        try:
            create_batch_zip(pipelines, zip_path)
            return send_generated_file(zip_path, download_name)
        except ValueError as e:
            remove_file_safely(zip_path)
            return f"Error: {str(e)}", 400
        except FileNotFoundError as e:
            remove_file_safely(zip_path)
            return f"Error: {str(e)}", 500
        except RuntimeError as e:
            remove_file_safely(zip_path)
            return f"Error: {str(e)}", 500
        except Exception as e:
            remove_file_safely(zip_path)
            return f"Error: {str(e)}", 500


@app.route("/run_batch_excel", methods=["POST"])
def run_batch_excel_task():
    uploaded_file = request.files.get("batch_excel_file")
    custom_name = request.form.get("batch_excel_zip_name", "").strip()

    if uploaded_file is None or not uploaded_file.filename:
        return "Error: 请上传 Excel 文件", 400

    upload_suffix = os.path.splitext(uploaded_file.filename)[1] or ".xlsx"
    temp_excel_path = create_temp_output_path(upload_suffix)
    zip_path = create_temp_output_path(".zip")

    try:
        uploaded_file.save(temp_excel_path)
    except Exception as e:
        remove_file_safely(temp_excel_path)
        remove_file_safely(zip_path)
        return f"Error: {str(e)}", 500

    try:
        pipelines = parse_uploaded_batch_excel(temp_excel_path)
    except ValueError as e:
        remove_file_safely(temp_excel_path)
        remove_file_safely(zip_path)
        return f"Error: {str(e)}", 400
    except Exception as e:
        remove_file_safely(temp_excel_path)
        remove_file_safely(zip_path)
        return f"Error: {str(e)}", 500
    finally:
        remove_file_safely(temp_excel_path)

    download_name = build_zip_download_name(custom_name)

    with excel_lock:
        try:
            create_batch_zip(pipelines, zip_path)
            return send_generated_file(zip_path, download_name)
        except ValueError as e:
            remove_file_safely(zip_path)
            return f"Error: {str(e)}", 400
        except FileNotFoundError as e:
            remove_file_safely(zip_path)
            return f"Error: {str(e)}", 500
        except RuntimeError as e:
            remove_file_safely(zip_path)
            return f"Error: {str(e)}", 500
        except Exception as e:
            remove_file_safely(zip_path)
            return f"Error: {str(e)}", 500


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5050, debug=True, use_reloader=False)
