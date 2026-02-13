import os
import re
import copy
from docx import Document
import openpyxl

# =========================
# 配置部分（按需修改）
# =========================
folder_path = r"C:\Users\User\Desktop\Try\copy of approved\Approved"  # Excel 文件夹
word_folder = r"C:\Users\User\Desktop\Try\copy of reports\4. Reports"  # Word 文件夹
output_folder = os.path.join(folder_path, "modified")
os.makedirs(output_folder, exist_ok=True)

pattern_b05 = re.compile(r"^(B05\d{3,})$", re.IGNORECASE)
pattern_job = re.compile(r"(J\d{3,})", re.IGNORECASE)

# =========================
# 通用工具
# =========================
def copy_cell_style(source_cell, target_cell):
    """复制单个单元格样式（安全容错）"""
    try:
        if source_cell is None or target_cell is None:
            return
        if getattr(source_cell, "has_style", False):
            target_cell.font = copy.copy(source_cell.font)
            target_cell.border = copy.copy(source_cell.border)
            target_cell.fill = copy.copy(source_cell.fill)
            target_cell.number_format = source_cell.number_format
            target_cell.protection = copy.copy(source_cell.protection)
            target_cell.alignment = copy.copy(source_cell.alignment)
    except Exception:
        pass

def extract_number(text):
    """从字符串中提取第一个数字（整数或小数），否则返回 None"""
    if text is None:
        return None
    s = str(text).replace(",", "")
    m = re.search(r"([-+]?\d*\.\d+|\d+)", s)
    return float(m.group(0)) if m else None

def table_to_mat(table):
    """把 python-docx 的表格转换为二维字符串列表"""
    return [[cell.text.strip() for cell in row.cells] for row in table.rows]

# =========================
# 找 Word 文件
# =========================
def find_word_for_job(job_code):
    job_code_lower = job_code.lower()
    for fn in sorted(os.listdir(word_folder)):
        if fn.lower().endswith(".docx") and job_code_lower in fn.lower():
            return os.path.join(word_folder, fn)
    return None

# =========================
# 🧩 改进后的 Word 提取逻辑
# =========================
def extract_amount_unit_quantity_from_docx(docx_path, target_b_text):
    """
    返回 (amount_val, unit_val, quantity_val)
    改进逻辑：
      - 能在任意列匹配到含有 “Add 10N NaOH”、“Add 6N HCl”、“adjust pH”
      - 从同列提取 Amount_measured、Unit、Quantity
    """
    try:
        doc = Document(docx_path)
    except Exception:
        return None, None, None

    keywords = ["add 10n naoh", "add 6n hcl", "adjust ph"]
    amount_val = None
    unit_val = None
    quantity_val = None

    # 遍历所有表格
    for ti, table in enumerate(doc.tables):
        mat = table_to_mat(table)
        if not mat or not mat[0]:
            continue

        n_rows = len(mat)
        n_cols = len(mat[0])

        # === 找目标列 ===
        target_col = None
        for c in range(n_cols):
            col_text = " ".join((mat[r][c].lower() for r in range(n_rows)))
            if any(k in col_text for k in keywords):
                target_col = c
                snippet = col_text[:80].replace("\n", " ")
                print(f"🧭 找到目标列[{ti},{c}]: {snippet} ...")
                break
        if target_col is None:
            continue

        # === 提取 Amount_measured ===
        for r, row in enumerate(mat):
            if any(re.search(r"amount[_\s]?measured", cell.lower()) for cell in row if cell):
                raw = row[target_col] if target_col < len(row) else ""
                nv = extract_number(raw)
                if nv is None:
                    for cell in row:
                        nv = extract_number(cell)
                        if nv is not None:
                            break
                amount_val = nv
                break

        # === 提取 Unit ===
        for r, row in enumerate(mat):
            if any("unit" in (cell.lower() if cell else "") for cell in row):
                if target_col < len(row):
                    unit_val = row[target_col].strip()
                break

        # === 提取 Quantity ===
        for r, row in enumerate(mat):
            if any("quantity" in (cell.lower() if cell else "") for cell in row):
                # 优先同行右侧
                for c2 in range(target_col, min(len(row), target_col + 3)):
                    q = extract_number(row[c2])
                    if q is not None:
                        quantity_val = q
                        break
                # 或者下一行同列
                if quantity_val is None and r + 1 < len(mat):
                    q = extract_number(mat[r + 1][target_col])
                    if q is not None:
                        quantity_val = q
                        break
                break

        if amount_val or unit_val or quantity_val:
            break

    return amount_val, unit_val, quantity_val

# =========================
# 主处理逻辑
# =========================
def process_excel(file_path):
    wb = openpyxl.load_workbook(file_path)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    modified = False

    for i, row in enumerate(rows):
        a_val = str(row[0]) if row[0] else ""
        b_val = str(row[1]) if len(row) > 1 and row[1] else ""

        if a_val.startswith("B05") and b_val.strip() == "Starting pH check":
            print(f"✅ 找到匹配行: {a_val} ({b_val})")
            try:
                num = int(a_val[3:])
            except Exception:
                num = None
            if num is None:
                print("⚠️ 无法解析 A 列编号，跳过此文件。")
                break

            new_code = f"B05{num + 1:03d}"
            insert_row_index = i + 2
            ws.insert_rows(insert_row_index)

            # 复制样式
            new_a = ws.cell(row=insert_row_index, column=1, value=new_code)
            prev_a = ws.cell(row=insert_row_index - 1, column=1)
            copy_cell_style(prev_a, new_a)

            # 复制下一行的 B、D 列
            next_row = insert_row_index + 1
            for col in (2, 4):
                src = ws.cell(row=next_row, column=col)
                dest = ws.cell(row=insert_row_index, column=col)
                dest.value = src.value
                copy_cell_style(src, dest)

            # Word 数据提取
            fname = os.path.basename(file_path)
            m = pattern_job.search(fname)
            amount_val = unit_val = quantity_val = None
            if m:
                job_code = m.group(1)
                word_path = find_word_for_job(job_code)
                if word_path:
                    target_b_text = ws.cell(row=insert_row_index, column=2).value
                    amount_val, unit_val, quantity_val = extract_amount_unit_quantity_from_docx(
                        word_path, str(target_b_text or "")
                    )
                    print(f"🔍 Word 匹配: Amount={amount_val}, Quantity={quantity_val}, Unit={unit_val} (file {os.path.basename(word_path)})")
                else:
                    print(f"⚪ 未找到包含 {job_code} 的 Word 文件（在 {word_folder} 中）")
            else:
                print("⚪ 无法从 Excel 文件名提取 Job 编号（Jxxxxx）")

            # 写入 J、K 列
            j_cell = ws.cell(row=insert_row_index, column=10)
            k_cell = ws.cell(row=insert_row_index, column=11)

            if amount_val is not None and quantity_val is not None and quantity_val != 0:
                j_cell.value = round(amount_val / quantity_val, 1)
            else:
                j_cell.value = None
            k_cell.value = unit_val if unit_val else None

            # 复制 J、K 样式
            below_row = insert_row_index + 1
            for col in (10, 11):
                src = ws.cell(row=below_row, column=col)
                dest = ws.cell(row=insert_row_index, column=col)
                copy_cell_style(src, dest)

            modified = True
            break

    if modified:
        out = os.path.join(output_folder, os.path.basename(file_path))
        wb.save(out)
        print(f"💾 已保存修改文件: {out}")
    else:
        print(f"⚪ 未修改: {file_path}")

# =========================
# 主程序入口
# =========================
if __name__ == "__main__":
    for filename in os.listdir(folder_path):
        if filename.endswith(".xlsx") and not filename.startswith("~$"):
            process_excel(os.path.join(folder_path, filename))
