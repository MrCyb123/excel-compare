#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Excel 数据对比工具
功能：读取两个 Excel 文件，按关键列逐行对比，生成独立的差异报告。
依赖：openpyxl（.xlsx）、xlrd（.xls）
"""

import argparse
import csv
import difflib
import json
import os
import sys
from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple, Union

import xlrd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter

try:
    from rapidfuzz import fuzz, process

    _HAS_RAPIDFUZZ = True
except ImportError:
    _HAS_RAPIDFUZZ = False


def _cell_to_str(value: Any) -> str:
    """将单元格值统一转为字符串，避免浮点数带 .0。"""
    if value is None:
        return ""
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return str(value)
    return str(value).strip()


def _load_xlsx(path: str, sheet_name: Any) -> tuple[List[str], List[List[Any]]]:
    wb = load_workbook(path, data_only=True)
    if isinstance(sheet_name, int):
        ws = wb.worksheets[sheet_name]
    else:
        ws = wb[sheet_name]

    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return [], []

    headers = [_cell_to_str(c) for c in rows[0]]
    data = [[_cell_to_str(c) for c in row] for row in rows[1:]]
    return headers, data


def _load_xls(path: str, sheet_name: Any) -> tuple[List[str], List[List[Any]]]:
    book = xlrd.open_workbook(path)
    if isinstance(sheet_name, int):
        sheet = book.sheet_by_index(sheet_name)
    else:
        sheet = book.sheet_by_name(sheet_name)

    if sheet.nrows == 0:
        return [], []

    headers = [_cell_to_str(sheet.cell_value(0, c)) for c in range(sheet.ncols)]
    data = []
    for r in range(1, sheet.nrows):
        data.append([_cell_to_str(sheet.cell_value(r, c)) for c in range(sheet.ncols)])
    return headers, data


def _load_csv(path: str) -> tuple[List[str], List[List[Any]]]:
    """读取 CSV 文件，自动检测常见编码（utf-8-sig / gbk / utf-8）。"""
    for encoding in ("utf-8-sig", "gbk", "utf-8"):
        try:
            with open(path, newline="", encoding=encoding) as f:
                reader = csv.reader(f)
                rows = list(reader)
            if rows:
                headers = [_cell_to_str(c) for c in rows[0]]
                data = [[_cell_to_str(c) for c in row] for row in rows[1:]]
                return headers, data
            return [], []
        except (UnicodeDecodeError, UnicodeError):
            continue
    raise ValueError(f"无法读取 CSV 文件（尝试 utf-8/gbk 均失败）: {path}")


def load_excel_data(path: str, sheet_name: Any = 0) -> tuple[List[str], List[List[Any]]]:
    """
    读取 Excel / CSV 文件，返回表头和数据行。
    支持 .xlsx（openpyxl）、.xls（xlrd）和 .csv（自动编码检测）。
    """
    if not os.path.isfile(path):
        raise FileNotFoundError(f"文件不存在: {path}")

    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        return _load_csv(path)
    if ext == ".xls":
        return _load_xls(path, sheet_name)
    if ext in (".xlsx", ".xlsm", ".xltx", ".xltm"):
        return _load_xlsx(path, sheet_name)

    # 未知扩展名，先尝试 openpyxl，失败再尝试 xlrd
    try:
        return _load_xlsx(path, sheet_name)
    except Exception:
        return _load_xls(path, sheet_name)


def deduplicate_data(
    headers: List[str],
    data: List[List[Any]],
    column: Optional[int] = None,
) -> tuple[List[str], List[List[Any]], int]:
    """
    对数据去重，返回 (headers, 去重后数据, 删除的重复行数)。
    - column 为 None：按整行去重（所有列拼接后比较）。
    - column 为整数：仅按指定列去重，保留首次出现的行。
    - 空值行不参与去重，始终保留。
    """
    if not data:
        return headers, data, 0

    seen: set = set()
    unique: List[List[Any]] = []

    for row in data:
        if column is not None and 0 <= column < len(row):
            key = str(row[column]).strip()
        else:
            key = tuple(str(v).strip() for v in row)

        # 空值不参与去重，始终保留
        if key == "" or key == tuple():
            unique.append(row)
        elif key not in seen:
            seen.add(key)
            unique.append(row)

    removed = len(data) - len(unique)
    return headers, unique, removed


def find_key_column(headers: List[str], key_column: Optional[str]) -> str:
    """
    确定关键列。未指定则使用第一列。
    """
    if key_column:
        if key_column not in headers:
            raise ValueError(f"指定的关键列不存在: {key_column}，可用列: {headers}")
        return key_column
    return headers[0]


def build_indexed_rows(headers: List[str], data: List[List[Any]], key_column: str) -> Dict[str, Dict[str, str]]:
    """
    按关键列建立索引：{关键列值: {列名: 单元格值}}
    """
    key_idx = headers.index(key_column)
    indexed = {}
    for row in data:
        if key_idx >= len(row):
            continue
        key_value = str(row[key_idx])
        indexed[key_value] = {headers[i]: str(row[i]) if i < len(row) else "" for i in range(len(headers))}
    return indexed


def compare_data(
    headers1: List[str],
    data1: List[List[Any]],
    headers2: List[str],
    data2: List[List[Any]],
    key_column: str,
    ignore_columns: Optional[List[str]] = None,
) -> Dict[str, Any]:
    """
    对比两组 Excel 数据。
    """
    ignore_columns = set(ignore_columns or [])
    # 使用文件1的列顺序，但只保留两文件都有的列
    compare_columns = [c for c in headers1 if c not in ignore_columns and c in headers2]

    rows1 = build_indexed_rows(headers1, data1, key_column)
    rows2 = build_indexed_rows(headers2, data2, key_column)

    keys1 = set(rows1.keys())
    keys2 = set(rows2.keys())

    only_in_1 = sorted(keys1 - keys2)
    only_in_2 = sorted(keys2 - keys1)
    common_keys = keys1 & keys2

    modified_rows: List[Dict[str, Any]] = []
    cell_diffs: List[Dict[str, Any]] = []

    for key in common_keys:
        row1 = rows1[key]
        row2 = rows2[key]
        diffs = []
        for col in compare_columns:
            if col == key_column:
                continue
            val1 = row1.get(col, "")
            val2 = row2.get(col, "")
            if val1 != val2:
                diffs.append({
                    "key": key,
                    "column": col,
                    "file1_value": val1,
                    "file2_value": val2,
                })
        if diffs:
            modified_rows.append({"key": key, "diff_count": len(diffs)})
            cell_diffs.extend(diffs)

    return {
        "headers": compare_columns,
        "key_column": key_column,
        "file1_total": len(data1),
        "file2_total": len(data2),
        "identical_count": len(common_keys) - len(modified_rows),
        "only_in_file1_count": len(only_in_1),
        "only_in_file2_count": len(only_in_2),
        "modified_count": len(modified_rows),
        "only_in_file1_keys": only_in_1,
        "only_in_file2_keys": only_in_2,
        "modified_rows": modified_rows,
        "cell_diffs": cell_diffs,
        "rows1": rows1,
        "rows2": rows2,
    }


def calc_similarity(a: str, b: str) -> float:
    """
    计算两个字符串的相似度，返回 0.0 ~ 1.0。
    优先使用 rapidfuzz（C++ 加速），未安装则回退到 difflib.SequenceMatcher。
    """
    if _HAS_RAPIDFUZZ:
        return float(fuzz.ratio(a, b)) / 100.0
    return difflib.SequenceMatcher(None, a, b).ratio()


def _similarity_match_naive(
    data1: List[List[Any]],
    data2: List[List[Any]],
    idx1: int,
    idx2: int,
    threshold: float,
) -> Dict[str, Any]:
    """difflib 回退实现（保留一对一贪心匹配）。"""
    matches: List[Dict[str, Any]] = []
    unmatched1: List[int] = []
    used_file2_indices: set = set()

    for i1, row1 in enumerate(data1):
        val1 = str(row1[idx1]) if idx1 < len(row1) else ""
        best_idx = -1
        best_ratio = 0.0

        for i2, row2 in enumerate(data2):
            if i2 in used_file2_indices:
                continue
            val2 = str(row2[idx2]) if idx2 < len(row2) else ""
            ratio = calc_similarity(val1, val2)
            if ratio > best_ratio:
                best_ratio = ratio
                best_idx = i2

        if best_idx >= 0 and best_ratio >= threshold:
            matches.append({
                "file1_index": i1,
                "file1_row": row1,
                "file2_index": best_idx,
                "file2_row": data2[best_idx],
                "similarity": round(best_ratio, 4),
            })
            used_file2_indices.add(best_idx)
        else:
            unmatched1.append(i1)

    unmatched2 = [i for i in range(len(data2)) if i not in used_file2_indices]
    return matches, unmatched1, unmatched2


def _similarity_match_rapidfuzz(
    data1: List[List[Any]],
    data2: List[List[Any]],
    idx1: int,
    idx2: int,
    threshold: float,
) -> tuple[List[Dict[str, Any]], List[int], List[int]]:
    """使用 rapidfuzz 加速的贪心一对一匹配。"""
    queries = [str(row[idx1]) if idx1 < len(row) else "" for row in data1]
    choices = [str(row[idx2]) if idx2 < len(row) else "" for row in data2]

    matches: List[Dict[str, Any]] = []
    unmatched1: List[int] = []
    used_file2_indices: set = set()

    for i1, query in enumerate(queries):
        available_indices = [i for i in range(len(choices)) if i not in used_file2_indices]
        if not available_indices:
            unmatched1.append(i1)
            continue

        available_choices = [choices[i] for i in available_indices]
        result = process.extractOne(query, available_choices, scorer=fuzz.ratio)
        if result is None:
            unmatched1.append(i1)
            continue

        # result: (choice, score, index_in_available_choices)
        best_local_idx = result[2]
        best_idx = available_indices[best_local_idx]
        best_ratio = float(result[1]) / 100.0

        if best_ratio >= threshold:
            matches.append({
                "file1_index": i1,
                "file1_row": data1[i1],
                "file2_index": best_idx,
                "file2_row": data2[best_idx],
                "similarity": round(best_ratio, 4),
            })
            used_file2_indices.add(best_idx)
        else:
            unmatched1.append(i1)

    unmatched2 = [i for i in range(len(data2)) if i not in used_file2_indices]
    return matches, unmatched1, unmatched2


def similarity_match(
    headers1: List[str],
    data1: List[List[Any]],
    headers2: List[str],
    data2: List[List[Any]],
    similarity_column: Union[str, int],
    threshold: float,
    similarity_column2: Optional[Union[str, int]] = None,
    original_data1: Optional[List[List[Any]]] = None,
    original_data2: Optional[List[List[Any]]] = None,
) -> Dict[str, Any]:
    """
    按指定列的文本相似度进行模糊匹配。
    每个文件1中的行，在文件2中找到相似度最高且大于阈值的行。
    similarity_column 可以是列名字符串，也可以是 0 开始的列索引整数。
    similarity_column2 可单独指定文件2的匹配列，为 None 时与文件1相同。
    original_data1/2: 去重前的原始数据，传入后报告中会包含所有原始行（重复行继承匹配结果）。
    安装 rapidfuzz 后，内部使用 C++ 加速的 scorer，比 difflib 快很多。
    """
    # 解析文件1的列索引
    if isinstance(similarity_column, int):
        idx1 = similarity_column
    else:
        if similarity_column not in headers1:
            raise ValueError(f"文件1中不存在相似度匹配列: {similarity_column}")
        idx1 = headers1.index(similarity_column)

    # 解析文件2的列索引
    col2 = similarity_column2 if similarity_column2 is not None else similarity_column
    if isinstance(col2, int):
        idx2 = col2
    else:
        if col2 not in headers2:
            raise ValueError(f"文件2中不存在相似度匹配列: {col2}")
        idx2 = headers2.index(col2)

    if not (0 <= idx1 < len(headers1)):
        raise ValueError(f"文件1的相似度匹配列索引越界: {idx1}，总列数: {len(headers1)}")
    if not (0 <= idx2 < len(headers2)):
        raise ValueError(f"文件2的相似度匹配列索引越界: {idx2}，总列数: {len(headers2)}")

    if _HAS_RAPIDFUZZ:
        matches, unmatched1, unmatched2 = _similarity_match_rapidfuzz(
            data1, data2, idx1, idx2, threshold
        )
    else:
        matches, unmatched1, unmatched2 = _similarity_match_naive(
            data1, data2, idx1, idx2, threshold
        )

    # 如果有原始数据，将去重后的匹配结果映射回全量行（重复行继承匹配结果）
    if original_data1 is not None or original_data2 is not None:
        orig1 = original_data1 if original_data1 is not None else data1
        orig2 = original_data2 if original_data2 is not None else data2

        # 构建去重索引 → 原始索引的映射
        dedup_to_orig1: Dict[int, List[int]] = {}
        dedup_lookup1: Dict[tuple, int] = {}
        for orig_i, row in enumerate(orig1):
            key = tuple(str(v) for v in row)
            if key not in dedup_lookup1:
                dedup_idx = len(dedup_lookup1)
                dedup_lookup1[key] = dedup_idx
                dedup_to_orig1[dedup_idx] = []
            dedup_to_orig1[dedup_lookup1[key]].append(orig_i)

        dedup_to_orig2: Dict[int, List[int]] = {}
        dedup_lookup2: Dict[tuple, int] = {}
        for orig_i, row in enumerate(orig2):
            key = tuple(str(v) for v in row)
            if key not in dedup_lookup2:
                dedup_idx = len(dedup_lookup2)
                dedup_lookup2[key] = dedup_idx
                dedup_to_orig2[dedup_idx] = []
            dedup_to_orig2[dedup_lookup2[key]].append(orig_i)

        # 展开匹配：每个去重匹配扩展为所有对应的原始行
        expanded_matches: List[Dict[str, Any]] = []
        matched_orig1: set = set()
        matched_orig2: set = set()
        for match in matches:
            orig_indices1 = dedup_to_orig1.get(match["file1_index"], [match["file1_index"]])
            orig_indices2 = dedup_to_orig2.get(match["file2_index"], [match["file2_index"]])
            for oi1 in orig_indices1:
                for oi2 in orig_indices2:
                    expanded_matches.append({
                        "file1_index": oi1,
                        "file1_row": orig1[oi1],
                        "file2_index": oi2,
                        "file2_row": orig2[oi2],
                        "similarity": match["similarity"],
                    })
                    matched_orig1.add(oi1)
                    matched_orig2.add(oi2)

        # 展开未匹配
        expanded_unmatched1: List[int] = []
        for di in unmatched1:
            expanded_unmatched1.extend(dedup_to_orig1.get(di, [di]))
        expanded_unmatched2: List[int] = []
        for di in unmatched2:
            expanded_unmatched2.extend(dedup_to_orig2.get(di, [di]))

        # 补充：不在任何映射中的原始行也算未匹配
        for i in range(len(orig1)):
            if i not in matched_orig1 and i not in expanded_unmatched1:
                expanded_unmatched1.append(i)
        for i in range(len(orig2)):
            if i not in matched_orig2 and i not in expanded_unmatched2:
                expanded_unmatched2.append(i)

        return {
            "similarity_column": similarity_column,
            "similarity_column2": col2,
            "threshold": threshold,
            "matches": expanded_matches,
            "unmatched1": expanded_unmatched1,
            "unmatched2": expanded_unmatched2,
            "unmatched1_rows": [orig1[i] for i in expanded_unmatched1],
            "unmatched2_rows": [orig2[i] for i in expanded_unmatched2],
            "file1_total": len(orig1),
            "file2_total": len(orig2),
            "matched_count": len(expanded_matches),
        }

    return {
        "similarity_column": similarity_column,
        "similarity_column2": col2,
        "threshold": threshold,
        "matches": matches,
        "unmatched1": unmatched1,
        "unmatched2": unmatched2,
        "unmatched1_rows": [data1[i] for i in unmatched1],
        "unmatched2_rows": [data2[i] for i in unmatched2],
        "file1_total": len(data1),
        "file2_total": len(data2),
        "matched_count": len(matches),
    }


def write_summary_sheet(ws, result: Dict[str, Any]) -> None:
    """写入汇总工作表。"""
    ws.title = "汇总"
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=12)
    thin_border = Border(left=Side(style="thin"), right=Side(style="thin"), top=Side(style="thin"), bottom=Side(style="thin"))

    summary = [
        ["对比项目", "结果"],
        ["对比时间", datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
        ["关键列", result["key_column"]],
        ["参与对比列", ", ".join(result["headers"])],
        ["文件1总记录数", result["file1_total"]],
        ["文件2总记录数", result["file2_total"]],
        ["完全相同记录数", result["identical_count"]],
        ["仅文件1存在", result["only_in_file1_count"]],
        ["仅文件2存在", result["only_in_file2_count"]],
        ["存在差异记录", result["modified_count"]],
        ["字段级差异数", len(result["cell_diffs"])],
    ]

    for r_idx, row_data in enumerate(summary, 1):
        for c_idx, value in enumerate(row_data, 1):
            cell = ws.cell(row=r_idx, column=c_idx, value=value)
            cell.border = thin_border
            cell.alignment = Alignment(vertical="center")
            if r_idx == 1:
                cell.fill = header_fill
                cell.font = header_font

    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 50


def style_header(cell):
    cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    cell.font = Font(color="FFFFFF", bold=True, size=11)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = Border(left=Side(style="thin"), right=Side(style="thin"), top=Side(style="thin"), bottom=Side(style="thin"))


def style_data_cell(cell):
    cell.border = Border(left=Side(style="thin"), right=Side(style="thin"), top=Side(style="thin"), bottom=Side(style="thin"))
    cell.alignment = Alignment(vertical="center")


def write_data_sheet(ws, title: str, headers: List[str], rows: List[List[Any]], highlight_column: Optional[str] = None) -> None:
    """写入数据工作表。"""
    ws.title = title
    highlight_fill = PatternFill(start_color="FFE699", end_color="FFE699", fill_type="solid")

    if not rows:
        ws.cell(row=1, column=1, value="无数据")
        return

    # 表头
    for c_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c_idx, value=header)
        style_header(cell)

    # 数据
    for r_idx, row in enumerate(rows, 2):
        for c_idx, header in enumerate(headers, 1):
            value = row[c_idx - 1] if c_idx - 1 < len(row) else ""
            cell = ws.cell(row=r_idx, column=c_idx, value=value)
            style_data_cell(cell)
            if highlight_column and header == highlight_column:
                cell.fill = highlight_fill

    # 列宽
    for c_idx, header in enumerate(headers, 1):
        values = [str(row[c_idx - 1]) if c_idx - 1 < len(row) else "" for row in rows]
        max_len = max([len(str(header))] + [len(v) for v in values])
        ws.column_dimensions[get_column_letter(c_idx)].width = min(max_len + 4, 50)


def rows_to_list(rows_dict: Dict[str, Dict[str, str]], headers: List[str], keys: List[str]) -> List[List[Any]]:
    """将索引行转为列表形式。"""
    result = []
    for key in keys:
        row = rows_dict.get(key, {})
        result.append([row.get(h, "") for h in headers])
    return result


def _build_sorted_similarity_rows(
    sim_result: Dict[str, Any], headers1: List[str], headers2: List[str]
) -> List[List[Any]]:
    """把匹配记录和未匹配记录合并，按相似度从高到低排序。"""
    empty1 = [""] * len(headers1)
    empty2 = [""] * len(headers2)
    rows: List[tuple[float, List[Any]]] = []

    for match in sim_result.get("matches", []):
        combined = list(match["file1_row"]) + list(match["file2_row"]) + [match["similarity"]]
        rows.append((match["similarity"], combined))

    for row1 in sim_result.get("unmatched1_rows", []):
        combined = list(row1) + empty2 + [0]
        rows.append((0.0, combined))

    for row2 in sim_result.get("unmatched2_rows", []):
        combined = empty1 + list(row2) + [0]
        rows.append((0.0, combined))

    rows.sort(key=lambda x: x[0], reverse=True)
    return [r[1] for r in rows]


def write_similarity_sheet(ws, sim_result: Dict[str, Any], headers1: List[str], headers2: List[str]) -> None:
    """写入相似度匹配工作表，相似记录放在同一行，并按相似度降序排列。"""
    ws.title = "相似度匹配"
    header_fill = PatternFill(start_color="70AD47", end_color="70AD47", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    thin_border = Border(left=Side(style="thin"), right=Side(style="thin"), top=Side(style="thin"), bottom=Side(style="thin"))
    high_sim_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    med_sim_fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
    zero_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")

    # 表头：文件1列 + 文件2列 + 相似度
    combined_headers = [f"文件1_{h}" for h in headers1] + [f"文件2_{h}" for h in headers2] + ["相似度"]
    for c_idx, header in enumerate(combined_headers, 1):
        cell = ws.cell(row=1, column=c_idx, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.border = thin_border
        cell.alignment = Alignment(horizontal="center", vertical="center")

    sorted_rows = _build_sorted_similarity_rows(sim_result, headers1, headers2)
    if not sorted_rows:
        ws.cell(row=2, column=1, value="无记录")
        return

    for r_idx, combined_row in enumerate(sorted_rows, 2):
        ratio = combined_row[-1]
        for c_idx, value in enumerate(combined_row, 1):
            cell = ws.cell(row=r_idx, column=c_idx, value=value)
            cell.border = thin_border
            cell.alignment = Alignment(vertical="center")

        # 相似度单元格着色
        sim_cell = ws.cell(row=r_idx, column=len(combined_row))
        if ratio == 0:
            sim_cell.fill = zero_fill
        elif ratio >= 0.9:
            sim_cell.fill = high_sim_fill
        elif ratio >= 0.8:
            sim_cell.fill = med_sim_fill

    # 列宽
    all_headers = headers1 + headers2
    for c_idx, _ in enumerate(combined_headers, 1):
        if c_idx <= len(all_headers):
            values = [str(r[c_idx - 1]) if c_idx - 1 < len(r) else "" for r in sorted_rows]
            max_len = max([len(str(combined_headers[c_idx - 1]))] + [len(v) for v in values])
        else:
            max_len = 10
        ws.column_dimensions[get_column_letter(c_idx)].width = min(max_len + 4, 50)


def generate_report(
    result: Optional[Dict[str, Any]],
    output_path: str,
    sim_result: Optional[Dict[str, Any]] = None,
    headers1: List[str] = None,
    headers2: List[str] = None,
) -> None:
    """生成差异报告 Excel。
    当 result 为 None 时，只生成相似度匹配工作表。
    """
    wb = Workbook()

    if result:
        write_summary_sheet(wb.active, result)

        headers = result["headers"]
        key_col = result["key_column"]

        # 仅文件1存在
        ws1 = wb.create_sheet("仅文件1存在")
        rows1 = rows_to_list(result["rows1"], headers, result["only_in_file1_keys"])
        write_data_sheet(ws1, "仅文件1存在", headers, rows1, highlight_column=key_col)

        # 仅文件2存在
        ws2 = wb.create_sheet("仅文件2存在")
        rows2 = rows_to_list(result["rows2"], headers, result["only_in_file2_keys"])
        write_data_sheet(ws2, "仅文件2存在", headers, rows2, highlight_column=key_col)

        # 差异记录对比
        ws3 = wb.create_sheet("差异记录对比")
        modified_keys = [r["key"] for r in result["modified_rows"]]
        if modified_keys:
            combined_headers = headers + ["数据来源"]
            combined_rows = []
            for key in modified_keys:
                row1 = [result["rows1"][key].get(h, "") for h in headers] + ["文件1"]
                row2 = [result["rows2"][key].get(h, "") for h in headers] + ["文件2"]
                combined_rows.append(row1)
                combined_rows.append(row2)
            write_data_sheet(ws3, "差异记录对比", combined_headers, combined_rows)
        else:
            ws3.cell(row=1, column=1, value="无差异记录")

        # 字段差异明细
        ws4 = wb.create_sheet("字段差异明细")
        diff_headers = ["关键列值", "差异字段", "文件1值", "文件2值"]
        diff_rows = [[d["key"], d["column"], d["file1_value"], d["file2_value"]] for d in result["cell_diffs"]]
        write_data_sheet(ws4, "字段差异明细", diff_headers, diff_rows)

        # 相似度匹配
        if sim_result and headers1 and headers2:
            ws5 = wb.create_sheet("相似度匹配")
            write_similarity_sheet(ws5, sim_result, headers1, headers2)
    else:
        # 只生成相似度匹配工作表
        if sim_result and headers1 and headers2:
            write_similarity_sheet(wb.active, sim_result, headers1, headers2)
        else:
            wb.active.cell(row=1, column=1, value="无数据")

    os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)
    wb.save(output_path)


def main():
    parser = argparse.ArgumentParser(description="Excel 数据对比工具")
    parser.add_argument("--config", "-c", default="config.json", help="配置文件路径")
    args = parser.parse_args()

    if not os.path.isfile(args.config):
        print(f"配置文件不存在: {args.config}")
        sys.exit(1)

    with open(args.config, "r", encoding="utf-8") as f:
        config = json.load(f)

    file1 = config.get("file1", "data/file1.xlsx")
    file2 = config.get("file2", "data/file2.xlsx")
    output = config.get("output", "output/diff_report.xlsx")
    sheet_name = config.get("sheet_name", 0)
    key_column = config.get("key_column")
    ignore_columns = config.get("ignore_columns", [])
    similarity_mode = config.get("similarity_mode", False)
    similarity_column = config.get("similarity_column", "kehzhzwm")
    similarity_threshold = config.get("similarity_threshold", 0.8)

    print(f"读取文件1: {file1}")
    headers1, data1 = load_excel_data(file1, sheet_name)
    print(f"读取文件2: {file2}")
    headers2, data2 = load_excel_data(file2, sheet_name)

    if not headers1 or not headers2:
        print("错误：Excel 文件为空")
        sys.exit(1)

    key_column = find_key_column(headers1, key_column)
    print(f"使用关键列: {key_column}")

    result = compare_data(headers1, data1, headers2, data2, key_column, ignore_columns)

    print("\n对比结果:")
    print(f"  文件1总记录数: {result['file1_total']}")
    print(f"  文件2总记录数: {result['file2_total']}")
    print(f"  完全相同记录数: {result['identical_count']}")
    print(f"  仅文件1存在: {result['only_in_file1_count']}")
    print(f"  仅文件2存在: {result['only_in_file2_count']}")
    print(f"  存在差异记录: {result['modified_count']}")
    print(f"  字段级差异数: {len(result['cell_diffs'])}")

    sim_result = None
    if similarity_mode:
        print(f"\n启用相似度匹配：列={similarity_column}，阈值={similarity_threshold}")
        sim_result = similarity_match(headers1, data1, headers2, data2, similarity_column, similarity_threshold)
        print(f"  匹配成功: {sim_result['matched_count']}")
        print(f"  文件1未匹配: {len(sim_result['unmatched1'])}")
        print(f"  文件2未匹配: {len(sim_result['unmatched2'])}")

    generate_report(result, output, sim_result, headers1, headers2)
    print(f"\n差异报告已生成: {output}")


if __name__ == "__main__":
    main()
