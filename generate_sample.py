#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
生成示例 Excel 文件，用于测试 compare_excel.py。
仅依赖 openpyxl。
"""

import os

from openpyxl import Workbook


def write_excel(path: str, headers: list, data: list) -> None:
    wb = Workbook()
    ws = wb.active
    ws.append(headers)
    for row in data:
        ws.append(row)
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    wb.save(path)


def main():
    headers = ["yewuriqi", "zhuxuhoo", "kehuzhao", "kehzhzwm"]

    file1_data = [
        ["20240101", "A001", "10001", "北京张三科技有限公司"],
        ["20240102", "A002", "10002", "李四餐饮有限公司"],
        ["20240103", "A003", "10003", "上海王五贸易有限公司"],
        ["20240104", "A004", "10004", "赵六网络科技"],
        ["20240105", "A005", "10005", "孙七信息服务"],
    ]

    # file2: 修改部分客户姓名（相似但不完全相同），新增 A006
    file2_data = [
        ["20240101", "A001", "10001", "北京张叁科技有限公司"],  # 与“张三”相似
        ["20240102", "A002", "10002", "李四餐饮有限公司"],       # 完全相同
        ["20240103", "A003", "10003", "上海王伍贸易有限公司"],  # 与“王五”相似
        ["20240104", "A004", "10004", "赵六网络科技"],          # 完全相同
        ["20240106", "A006", "10006", "周八新企业"],            # 新增
    ]

    write_excel("data/file1.xlsx", headers, file1_data)
    write_excel("data/file2.xlsx", headers, file2_data)

    print("示例文件已生成:")
    print("  data/file1.xlsx")
    print("  data/file2.xlsx")


if __name__ == "__main__":
    main()
