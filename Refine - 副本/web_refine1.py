import xlwings as xw
import os
import time
import threading
import tempfile
from flask import Flask, request, render_template_string, send_file

# --- 配置部分 ---
CATEGORY_NAMES = {
    1: "表头", 2: "原材料入库/检查待期、入库检查", 3: "资材保管", 4: "资材出库",
    5: "SMT", 6: "SMT检查", 7: "机插", 8: "机插检查", 9: "准备作业",
    10: "手插", 11: "贴标签", 12: "焊接修整", 13: "焊接部品放置", 14: "焊接IGBT,IPM,BD",
    15: "外观检查(初检)", 16: "AOI", 17: "ICT", 18: "外观检查(复检)", 19: "FCT",
    20: "JIG检查", 21: "Coating", 22: "打固定胶", 23: "放大镜检查", 24: "扫描",
    25: "Coating检查", 26: "组装", 27: "包装", 28: "出库检查", 29: "出库", 30: "表尾"
}

SOURCE_FILE = os.path.abspath("更新总表 1.xlsx")

MY_CATEGORY_MAP = {
    1: (1, 8), 2: (9, 12), 3: (13, 15), 4: (16, 17), 5: (18, 31), 6: (32, 58), 
    7: (47, 56), 8: (57, 61), 9: (62, 67), 10: (68, 82), 11: (83, 86), 12: (87, 89), 
    13: (90, 92), 14: (93, 96), 15: (97, 101), 16: (102, 104), 17: (105, 107), 18: (108, 112), 
    19: (113, 115), 20: (116, 118), 21: (119, 127), 22: (128, 130), 23: (131, 132), 24: (133, 135), 
    25: (136, 136), 26: (137, 156), 27: (157, 162), 28: (163, 164), 29: (165, 166), 30: (167, 171)
}


def process_excel_logic(selected_categories, output_path):
    app = xw.App(visible=False, add_book=False)
    app.display_alerts = False
    app.screen_updating = False
    try:
        wb_src = app.books.open(SOURCE_FILE)
        sheet_src = wb_src.sheets[0]
        wb_res = app.books.add()
        sheet_res = wb_res.sheets[0]
        
        has_cat1 = 1 in selected_categories
        has_cat3 = 3 in selected_categories
        has_cat20 = 20 in selected_categories
        has_cat15 = 15 in selected_categories

        col_count = min(sheet_src.api.UsedRange.Columns.Count, 100)
        for i in range(1, col_count + 1):
            sheet_res.api.Columns(i).ColumnWidth = sheet_src.api.Columns(i).ColumnWidth

        current_row = 1
        for cat_id in selected_categories:
            if cat_id in MY_CATEGORY_MAP:
                start, end = MY_CATEGORY_MAP[cat_id]
                num_rows = int(end - start + 1)
                for i in range(num_rows):
                    sheet_res.api.Rows(current_row + i).RowHeight = sheet_src.api.Rows(start + i).RowHeight
                
                source_range = sheet_src.range(f"{int(start)}:{int(end)}")
                source_range.api.Copy(Destination=sheet_res.range(f"{current_row}:{current_row}").api)

                if cat_id == 30:
                    sheet_res.range((current_row + 1, 14), (current_row + 4, 16)).api.ClearContents()
                    valid_contents = []
                    if has_cat1: valid_contents.append(sheet_src.range((start + 1, 14), (start + 1, 16)).value)
                    if has_cat3: valid_contents.append(sheet_src.range((start + 2, 14), (start + 2, 16)).value)
                    if has_cat20: valid_contents.append(sheet_src.range((start + 3, 14), (start + 3, 16)).value)
                    if has_cat15: valid_contents.append(sheet_src.range((start + 4, 14), (start + 4, 16)).value)
                    for index, content in enumerate(valid_contents):
                        write_row = current_row + 1 + index
                        sheet_res.range((write_row, 14), (write_row, 16)).value = content
                current_row += num_rows

        if os.path.exists(output_path): os.remove(output_path)
        wb_res.save(output_path)
        wb_src.close()
        wb_res.close()
    finally:
        app.quit()

# --- Flask 页面 ---
app = Flask(__name__)
excel_lock = threading.Lock()

HTML_PAGE = '''
<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<title>MES 工程图提取系统</title>
<style>
:root { --primary: #0052d9; --text: #1d2129; --border: #e5e6eb; --accent: #ff7d00; }
body { background: #f4f5f5; font-family: -apple-system, sans-serif; margin: 0; padding: 20px; color: var(--text); }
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

/* 右侧面板及顺序显示优化 */
.panel { width: 320px; padding: 24px; background: #fff; position: sticky; top: 0; height: fit-content; }
.order-card { background: #fff7e8; border: 1px solid #ffcf8b; padding: 12px; border-radius: 4px; margin-bottom: 15px; }
.order-label { font-size: 12px; color: #ff7d00; font-weight: bold; margin-bottom: 5px; display: block; }
#selected_order_text { font-family: "Consolas", monospace; font-size: 16px; color: #d94300; word-break: break-all; letter-spacing: 1px; }

.card { background: #f9fafb; border: 1px solid var(--border); padding: 16px; border-radius: 4px; margin-bottom: 20px; font-size: 13px; }
.btn-run { background: var(--primary); color: white; border: none; padding: 12px; border-radius: 3px; font-size: 15px; font-weight: 500; cursor: pointer; width: 100%; transition: 0.2s; }
.btn-run:hover { background: #003eb3; }
.btn-run:disabled { background: #94bfff; cursor: not-allowed; }
.filename-input { width: 100%; padding: 8px; box-sizing: border-box; border: 1px solid var(--border); border-radius: 3px; margin-top: 10px; font-size: 14px; }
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
                    <!-- 方案：通过 label 的 for 属性绑定 input 的 id -->
                    <td>
                        <input type="checkbox" 
                               name="cats" 
                               id="cat_{{ id }}" 
                               value="{{ id }}" 
                               {% if id == 1 %}checked{% endif %} 
                               onchange="handleToggle(this)">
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
            <input type="text" name="custom_filename" class="filename-input" placeholder="输入文件名 (可选)">
            <input type="hidden" name="ordered_cats" id="ordered_cats" value="1">
        </div>
        <button type="submit" class="btn-run" id="subBtn">开始生成所选工程图</button>
    </div>
</div>
</form>
</div>

<script>
// 初始化顺序列表
let selectedOrder = [1]; 

function updateDisplay() {
    const nameOrder = selectedOrder.map(id => {
        const checkbox = document.querySelector(`input[name="cats"][value="${id}"]`);
        if (checkbox) {
            // 找到 checkbox 所在行的第三列文字
            return checkbox.closest('tr').cells[2].innerText.trim();
        }
        return id;
    });

    const orderStr = nameOrder.join(' → ');
    document.getElementById('selected_order_text').innerText = orderStr || '未选择';
    document.getElementById('ordered_cats').value = selectedOrder.join(',');
}

// 核心：监听 Checkbox 的状态改变
function handleToggle(checkbox) {
    const row = checkbox.closest('tr');
    const id = parseInt(checkbox.value);

    if (checkbox.checked) {
        row.classList.add('selected');
        if (!selectedOrder.includes(id)) {
            selectedOrder.push(id);
        }
    } else {
        row.classList.remove('selected');
        selectedOrder = selectedOrder.filter(i => i !== id);
    }
    updateDisplay();
}

function toggleAll(status) {
    const checkboxes = document.querySelectorAll('input[name="cats"]');
    selectedOrder = [];
    checkboxes.forEach(cb => {
        cb.checked = status;
        const row = cb.closest('tr');
        if (status) {
            row.classList.add('selected');
            selectedOrder.push(parseInt(cb.value));
        } else {
            row.classList.remove('selected');
        }
    });
    updateDisplay();
}

function handleFormSubmit(form) {
    if (selectedOrder.length === 0) {
        alert("请至少选择一个节点");
        return false;
    }
    const btn = form.querySelector('#subBtn');
    btn.disabled = true;
    btn.innerText = "正在执行，请稍候...";
    return true;
}

window.onload = updateDisplay;
</script>
</body>
</html>
'''

# --- 路由 ---
@app.route('/')
def index():
    return render_template_string(HTML_PAGE, names=CATEGORY_NAMES, source_name=os.path.basename(SOURCE_FILE))

@app.route('/run', methods=['POST'])
def run_task():
    ordered_ids_str = request.form.get('ordered_cats', '')
    custom_name = request.form.get('custom_filename', '').strip()
    if not ordered_ids_str: 
        return "未选择任何项目"
    
    ids = [int(i) for i in ordered_ids_str.split(',')]
    
    if custom_name:
        download_name = custom_name if custom_name.lower().endswith('.xlsx') else f"{custom_name}.xlsx"
    else:
        download_name = f"工程图_{time.strftime('%H%M%S')}.xlsx"
    
    temp_dir = tempfile.gettempdir()
    target_path = os.path.join(temp_dir, f"tmp_{time.time()}.xlsx")
    
    with excel_lock:
        try:
            process_excel_logic(ids, target_path)
            return send_file(target_path, as_attachment=True, download_name=download_name)
        except Exception as e:
            return f"Error: {str(e)}"

if __name__ == '__main__':
    # 禁用 use_reloader 防止启动双进程干扰 Socket
    app.run(host='0.0.0.0', port=5050, debug=True, use_reloader=False)
