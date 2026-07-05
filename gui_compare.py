#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Excel 单列相似度比对桌面端
功能：选择 A、B 两个 Excel/CSV 文件，按指定列（A/B/C/D...）的文本相似度生成 C 报告。
依赖：openpyxl、xlrd、tkinter（tkinter 为 Python 标准库）
"""

import os
import tkinter as tk
from tkinter import filedialog, messagebox

import compare_excel as ce

# 文件选择器支持的文件类型
_FILE_TYPES = [
    ("Excel/CSV 文件", "*.xlsx *.xls *.csv"),
    ("Excel 文件", "*.xlsx *.xls"),
    ("CSV 文件", "*.csv"),
    ("所有文件", "*.*"),
]


class CompareApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Excel 单列相似度比对工具")
        self.root.geometry("660x460")
        self.root.minsize(500, 340)
        # 允许自由拉伸
        self.root.resizable(True, True)

        # 配置列权重：标签列固定，输入框列随窗口拉伸，按钮列固定
        root.columnconfigure(0, weight=0)
        root.columnconfigure(1, weight=1)
        root.columnconfigure(2, weight=0)

        # 文件 A
        tk.Label(root, text="Excel A（基准文件）:").grid(row=0, column=0, sticky="w", padx=10, pady=8)
        self.entry_a = tk.Entry(root)
        self.entry_a.grid(row=0, column=1, sticky="ew", padx=5, pady=8)
        tk.Button(root, text="浏览...", command=self.browse_a).grid(row=0, column=2, padx=5, pady=8)

        # 文件 B
        tk.Label(root, text="Excel B（对比文件）:").grid(row=1, column=0, sticky="w", padx=10, pady=8)
        self.entry_b = tk.Entry(root)
        self.entry_b.grid(row=1, column=1, sticky="ew", padx=5, pady=8)
        tk.Button(root, text="浏览...", command=self.browse_b).grid(row=1, column=2, padx=5, pady=8)

        # 输出 C
        tk.Label(root, text="生成报告 C:").grid(row=2, column=0, sticky="w", padx=10, pady=8)
        self.entry_out = tk.Entry(root)
        self.entry_out.insert(0, os.path.abspath("output/compare_result.xlsx"))
        self.entry_out.grid(row=2, column=1, sticky="ew", padx=5, pady=8)
        tk.Button(root, text="浏览...", command=self.browse_out).grid(row=2, column=2, padx=5, pady=8)

        # 选项区（复选框放一行，水平排列）
        opt_frame = tk.Frame(root)
        opt_frame.grid(row=3, column=1, sticky="w", padx=5, pady=5)

        # 首行是表头
        self.var_has_header = tk.BooleanVar(value=True)
        tk.Checkbutton(
            opt_frame,
            text="首行是表头",
            variable=self.var_has_header
        ).pack(side="left", padx=(0, 15))

        # 比较前先去重
        self.var_dedup = tk.BooleanVar(value=True)
        tk.Checkbutton(
            opt_frame,
            text="比较前先去重（按匹配列）",
            variable=self.var_dedup
        ).pack(side="left", padx=(0, 15))

        # 相似度匹配列
        tk.Label(root, text="相似度匹配列（如 D）:").grid(row=4, column=0, sticky="w", padx=10, pady=8)
        self.entry_sim_col = tk.Entry(root, width=10)
        self.entry_sim_col.insert(0, "D")
        self.entry_sim_col.grid(row=4, column=1, sticky="w", padx=5, pady=8)

        # 相似度阈值
        tk.Label(root, text="相似度阈值（留空则比较全部）:").grid(row=5, column=0, sticky="w", padx=10, pady=8)
        self.entry_threshold = tk.Entry(root, width=10)
        self.entry_threshold.insert(0, "0.8")
        self.entry_threshold.grid(row=5, column=1, sticky="w", padx=5, pady=8)

        # 开始按钮
        self.btn_run = tk.Button(
            root,
            text="开始比对并生成报告",
            command=self.run_compare,
            bg="#4472C4",
            fg="white",
            width=25,
            height=2
        )
        self.btn_run.grid(row=6, column=1, pady=20)

        # 状态栏
        self.status = tk.Label(root, text="就绪", anchor="w", relief="sunken")
        self.status.grid(row=7, column=0, columnspan=3, sticky="ew", padx=10, pady=5)

    def browse_a(self):
        path = filedialog.askopenfilename(title="选择 Excel A", filetypes=_FILE_TYPES)
        if path:
            self.entry_a.delete(0, tk.END)
            self.entry_a.insert(0, path)

    def browse_b(self):
        path = filedialog.askopenfilename(title="选择 Excel B", filetypes=_FILE_TYPES)
        if path:
            self.entry_b.delete(0, tk.END)
            self.entry_b.insert(0, path)

    def browse_out(self):
        path = filedialog.asksaveasfilename(
            title="保存报告 C",
            defaultextension=".xlsx",
            filetypes=[("Excel 文件", "*.xlsx")]
        )
        if path:
            self.entry_out.delete(0, tk.END)
            self.entry_out.insert(0, path)

    def set_status(self, text: str):
        self.status.config(text=text)
        self.root.update_idletasks()

    @staticmethod
    def _prepare_headers_data(raw_headers, raw_data, has_header):
        """根据是否有表头，构造 headers 和 data。"""
        if has_header:
            return raw_headers, raw_data
        # 无表头：第一行也是数据，表头用 A、B、C... 自动生成
        data = [raw_headers] + raw_data
        col_count = len(raw_headers)
        headers = [ce.get_column_letter(i + 1) for i in range(col_count)]
        return headers, data

    @staticmethod
    def _parse_column_index(col_input: str, col_count: int) -> int:
        """把 A/B/C/D... 转成 0 开始的列索引。"""
        col = col_input.strip().upper()
        if not col:
            raise ValueError("请输入列字母，例如 D")
        try:
            idx = ce.column_index_from_string(col) - 1
        except Exception as exc:
            raise ValueError(f"列字母格式错误: {col_input}") from exc
        if not (0 <= idx < col_count):
            raise ValueError(f"列 {col_input} 超出范围，文件共有 {col_count} 列")
        return idx

    def run_compare(self):
        file_a = self.entry_a.get().strip()
        file_b = self.entry_b.get().strip()
        output = self.entry_out.get().strip()
        col_input = self.entry_sim_col.get().strip()
        threshold_str = self.entry_threshold.get().strip()
        has_header = self.var_has_header.get()
        do_dedup = self.var_dedup.get()

        if not file_a or not os.path.isfile(file_a):
            messagebox.showerror("错误", "请选择有效的 Excel/CSV A 文件")
            return
        if not file_b or not os.path.isfile(file_b):
            messagebox.showerror("错误", "请选择有效的 Excel/CSV B 文件")
            return
        if not output:
            messagebox.showerror("错误", "请指定生成报告 C 的路径")
            return

        if threshold_str == "":
            threshold = 0.0
        else:
            try:
                threshold = float(threshold_str)
                if not 0.0 <= threshold <= 1.0:
                    raise ValueError
            except ValueError:
                messagebox.showerror("错误", "相似度阈值必须是 0.0 ~ 1.0 之间的数字，或留空")
                return

        self.btn_run.config(state="disabled")
        self.set_status("正在读取文件...")

        try:
            raw_headers1, raw_data1 = ce.load_excel_data(file_a, 0)
            raw_headers2, raw_data2 = ce.load_excel_data(file_b, 0)

            if not raw_headers1 or not raw_headers2:
                messagebox.showerror("错误", "文件为空")
                return

            headers1, data1 = self._prepare_headers_data(raw_headers1, raw_data1, has_header)
            headers2, data2 = self._prepare_headers_data(raw_headers2, raw_data2, has_header)

            if not data1 or not data2:
                messagebox.showerror("错误", "文件中没有可用于对比的数据行")
                return

            col_idx = self._parse_column_index(col_input, len(headers1))
            # 同时校验文件 B 的列范围
            self._parse_column_index(col_input, len(headers2))

            # 去重（按匹配列）
            dedup_msg = ""
            if do_dedup:
                self.set_status("正在对数据去重...")
                _, data1, removed1 = ce.deduplicate_data(headers1, data1, col_idx)
                _, data2, removed2 = ce.deduplicate_data(headers2, data2, col_idx)
                parts = []
                if removed1:
                    parts.append(f"文件1去除 {removed1} 条重复")
                if removed2:
                    parts.append(f"文件2去除 {removed2} 条重复")
                if parts:
                    dedup_msg = "去重：" + "；".join(parts) + "\n"

            if not data1 or not data2:
                messagebox.showerror("错误", "去重后文件中没有可用于对比的数据行")
                return

            self.set_status("正在进行相似度匹配...")
            sim_result = ce.similarity_match(headers1, data1, headers2, data2, col_idx, threshold)

            self.set_status("正在生成报告...")
            ce.generate_report(None, output, sim_result, headers1, headers2)

            self.set_status(f"报告已生成: {output}")
            messagebox.showinfo(
                "完成",
                f"报告已生成:\n{output}\n\n"
                f"{dedup_msg}"
                f"相似度匹配（≥{threshold}）: 成功 {sim_result['matched_count']} 条\n"
                f"文件1未匹配: {len(sim_result['unmatched1'])} 条，文件2未匹配: {len(sim_result['unmatched2'])} 条"
            )
        except Exception as e:
            messagebox.showerror("运行错误", str(e))
            self.set_status("运行出错")
        finally:
            self.btn_run.config(state="normal")


def main():
    root = tk.Tk()
    app = CompareApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
