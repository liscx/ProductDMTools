import os
import sys
from collections import defaultdict
from openpyxl import load_workbook

# ==================== 配置区 ====================
EXPECTED_HEADERS = [
    "分类", "寻源询价ID", "品牌分级", "品牌",
    "原始名称", "原始属性及参数", "新末级名称", "商品名称"
]

NULLABLE_COLUMNS = {"原始属性及参数", "品牌分级", "本周价格"}
FILENAME_MATCH_COLUMNS = ["新末级名称", "商品名称"]
EXPECTED_LAST_THREE = ["归一化单位", "销售单位", "本周价格"]
CONDITIONAL_COLUMNS = {"内包装规格": 4}


# ================================================

def get_col_letter(col_idx):
    """将0-based索引转为Excel列字母"""
    result = ""
    while True:
        result = chr(65 + col_idx % 26) + result
        col_idx = col_idx // 26 - 1
        if col_idx < 0:
            break
    return result


def get_filename_without_ext(filepath):
    """获取不含扩展名的文件名"""
    return os.path.splitext(os.path.basename(filepath))[0]


def check_excel_file(filepath):
    messages = []
    try:
        wb = load_workbook(filename=filepath, read_only=True, data_only=True)
        try:
            results = [(sheet.title, check_sheet(filepath,sheet)) for sheet in wb.worksheets]
            for title,(passed,details) in results:
                messages.append(f"【工作表 {title}】" + ("通过" if passed else "未通过"))
                messages.extend(details)
            return bool(results) and all(item[1][0] for item in results), messages
        finally:
            wb.close()
    except Exception as e:
        return False, [f"读取异常: {e}"]


def check_sheet(filepath,ws):
    messages = []
    try:
        sheet_name = ws.title if ws.title else ""

        # 1. 读取表头
        header_row = []
        for row in ws.iter_rows(min_row=1, max_row=1, values_only=True):
            header_row = list(row)
            break

        if not header_row:
            return False, ["文件为空或无法读取第一行"]

        actual_headers = [str(h) if h is not None else "" for h in header_row]

        # 2. 校验表头
        header_errors = []

        # 2.1 校验前 EXPECTED_HEADERS 列
        check_len = min(len(EXPECTED_HEADERS), len(actual_headers))
        for i in range(check_len):
            if EXPECTED_HEADERS[i] != actual_headers[i]:
                col_letter = get_col_letter(i)
                header_errors.append(f"  第{col_letter}列: 期望[{EXPECTED_HEADERS[i]}], 实际[{actual_headers[i]}]")

        if len(actual_headers) < len(EXPECTED_HEADERS):
            for i in range(len(actual_headers), len(EXPECTED_HEADERS)):
                col_letter = get_col_letter(i)
                header_errors.append(f"  第{col_letter}列: 期望[{EXPECTED_HEADERS[i]}], 实际[缺失]")

        # 2.2 校验最后三列表头
        if len(actual_headers) >= 3:
            for i, expected in enumerate(EXPECTED_LAST_THREE):
                actual_idx = len(actual_headers) - 3 + i
                actual = actual_headers[actual_idx]
                if expected != actual:
                    col_letter = get_col_letter(actual_idx)
                    pos_desc = f"倒数第{3 - i}列"
                    header_errors.append(f"  {pos_desc}(第{col_letter}列): 期望[{expected}], 实际[{actual}]")
        else:
            header_errors.append(f"  表头总列数不足3列，无法校验最后三列[{', '.join(EXPECTED_LAST_THREE)}]")

        # 2.3 校验条件表头位置
        for col_name, expected_reverse_pos in CONDITIONAL_COLUMNS.items():
            if col_name in actual_headers:
                if actual_headers.count(col_name)>1:
                    header_errors.append(f"  [{col_name}] 表头重复，只能位于倒数第4列")
                idx = actual_headers.index(col_name)
                expected_idx = len(actual_headers) - expected_reverse_pos

                if expected_idx < 0 or idx != expected_idx:
                    actual_letter = get_col_letter(idx)
                    if expected_idx < 0:
                        expected_desc = f"不存在(总列数不足{expected_reverse_pos}列)"
                    else:
                        expected_letter = get_col_letter(expected_idx)
                        expected_desc = f"倒数第{expected_reverse_pos}列(第{expected_letter}列)"
                    header_errors.append(f"  [{col_name}] 期望在{expected_desc}, 实际在第{actual_letter}列")

        if header_errors:
            messages.append("【表头不一致】\n" + "\n".join(header_errors))
            messages.append("⚠️  表头不一致，后续检查基于实际列位置，结果仅供参考")

        # 3. 动态定位关键列索引
        filename_match_indices = {}
        for col_name in FILENAME_MATCH_COLUMNS:
            idx = next((i for i, h in enumerate(actual_headers) if h == col_name), None)
            if idx is not None:
                filename_match_indices[col_name] = idx

        filename_stem = get_filename_without_ext(filepath)
        if sheet_name != filename_stem:
            messages.append(f"【命名不一致】文件名[{filename_stem}]，工作表名[{sheet_name}]")

        # 4. 单次遍历：空值 + 文件名/Sheet名一致性
        cols_to_check = [
            i for i, name in enumerate(EXPECTED_HEADERS)
            if name not in NULLABLE_COLUMNS and i < len(actual_headers)
        ]

        null_cells = []
        consistency_mismatches = []

        row_count = 0
        for row in ws.iter_rows(min_row=2, values_only=True):
            row_count += 1
            excel_row = row_count + 1

            # 空值检查
            for col_idx in cols_to_check:
                if col_idx >= len(row):
                    col_letter = get_col_letter(col_idx)
                    null_cells.append((excel_row, EXPECTED_HEADERS[col_idx], col_letter))
                else:
                    val = row[col_idx]
                    if val is None or str(val).strip() == "":
                        col_letter = get_col_letter(col_idx)
                        null_cells.append((excel_row, EXPECTED_HEADERS[col_idx], col_letter))

            # 文件名与Sheet页名一致性检查
            for col_name, col_idx in filename_match_indices.items():
                if col_idx < len(row):
                    cell_val = row[col_idx]
                    if cell_val is not None and str(cell_val).strip() != "":
                        clean_val = str(cell_val)

                        if clean_val != filename_stem:
                            consistency_mismatches.append((excel_row, col_name, clean_val, "文件名", filename_stem))

                        if clean_val != sheet_name:
                            consistency_mismatches.append((excel_row, col_name, clean_val, "Sheet页名", sheet_name))


        # 5. 汇总空值
        if null_cells:
            col_nulls = defaultdict(list)
            for r, cname, cletter in null_cells:
                col_nulls[(cletter, cname)].append(r)
            lines = ["【存在空值】"]
            for (cletter, cname), rows in sorted(col_nulls.items()):
                compressed = _compress_rows(rows)
                lines.append(f"  第{cletter}列[{cname}]: 共{len(rows)}处空值, 行号: {compressed}")
            messages.append("\n".join(lines))

        # 6. 汇总文件名与Sheet名不一致
        if consistency_mismatches:
            lines = [f"【与文件名/Sheet页名不一致】"]
            lines.append(f"  当前文件名(无扩展名): {filename_stem}")
            lines.append(f"  当前Sheet页名: {sheet_name}")

            mismatch_groups = defaultdict(list)
            for r, col_name, val, target_type, target_val in consistency_mismatches:
                mismatch_groups[(col_name, target_type)].append((r, val, target_val))

            for (col_name, target_type), items in mismatch_groups.items():
                sample_rows = _compress_rows([r for r, _, _ in items])
                examples = "; ".join([f"行{r}: 单元格值[{v}] != {target_type}[{tv}]" for r, v, tv in items[:3]])
                suffix = f" ...等共{len(items)}处" if len(items) > 3 else ""

                lines.append(f"  [{col_name}] 列与{target_type}不一致 -> {examples}{suffix}")
                lines.append(f"    涉及行号: {sample_rows}")

            messages.append("\n".join(lines))

        is_valid = sheet_name == filename_stem and len(header_errors) == 0 and len(null_cells) == 0 and len(consistency_mismatches) == 0
        return is_valid, messages

    except Exception as e:
        return False, [f"读取异常: {str(e)}"]


def _compress_rows(rows):
    if not rows:
        return ""
    rows = sorted(set(rows))
    parts = []
    start = end = rows[0]
    for r in rows[1:]:
        if r == end + 1:
            end = r
        else:
            parts.append(f"{start}-{end}" if start != end else str(start))
            start = end = r
    parts.append(f"{start}-{end}" if start != end else str(start))
    result = ", ".join(parts)
    if len(result) > 200:
        result = result[:197] + "..."
    return result



