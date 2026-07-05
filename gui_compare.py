#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Excel 单列相似度比对桌面端
功能：选择 A、B 两个 Excel/CSV 文件，按各自指定列的文本相似度生成 C 报告。
依赖：openpyxl、xlrd、tkinter（tkinter 为 Python 标准库）
"""

import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import compare_excel as ce

# 文件选择器支持的文件类型
_FILE_TYPES = [
    ("Excel/CSV 文件", "*.xlsx *.xls *.csv"),
    ("Excel 文件", "*.xlsx *.xls"),
    ("CSV 文件", "*.csv"),
    ("所有文件", "*.*"),
]

# ── 配色方案 ──
_BG_MAIN = "#F5F7FA"
_BG_SECTION = "#FFFFFF"
_FG_TITLE = "#1A1A2E"
_FG_LABEL = "#4A4A6A"
_ACCENT = "#4361EE"
_ACCENT_HOVER = "#3A56D4"
_SUCCESS = "#2EC4B6"
_BORDER = "#E0E4EC"


class CompareApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Excel 相似度比对工具")
        self.root.geometry("820x520")
        self.root.minsize(640, 400)
        self.root.resizable(True, True)
        self.root.configure(bg=_BG_MAIN)

        self._setup_styles()
        self._build_ui()

    def _setup_styles(self):
        style = ttk.Style()
        style.theme_use("clam")

        # 全局
        style.configure(".", background=_BG_MAIN, font=("Microsoft YaHei UI", 9))

        # LabelFrame（分组框）
        style.configure("Section.TLabelframe", background=_BG_SECTION, borderwidth=1,
                        relief="solid")
        style.configure("Section.TLabelframe.Label", background=_BG_MAIN,
                        font=("Microsoft YaHei UI", 10, "bold"), foreground=_FG_TITLE)

        # Label
        style.configure("Section.TLabel", background=_BG_SECTION, foreground=_FG_LABEL)
        style.configure("Title.TLabel", background=_BG_MAIN, foreground=_FG_TITLE,
                        font=("Microsoft YaHei UI", 14, "bold"))
        style.configure("Sub.TLabel", background=_BG_MAIN, foreground="#8888AA",
                        font=("Microsoft YaHei UI", 8))

        # Entry
        style.configure("TEntry", borderwidth=1, relief="solid")

        # Checkbutton
        style.configure("TCheckbutton", background=_BG_SECTION, foreground=_FG_LABEL)

        # 按钮
        style.configure("Browse.TButton", font=("Microsoft YaHei UI", 8))
        style.configure("Run.TButton", font=("Microsoft YaHei UI", 11, "bold"),
                        foreground="white", background=_ACCENT)
        style.map("Run.TButton",
                  background=[("active", _ACCENT_HOVER), ("disabled", "#B0B8C8")])

        # Status
        style.configure("Status.TLabel", background="#E8EAF0", foreground="#666680",
                        font=("Microsoft YaHei UI", 8), relief="sunken", anchor="w")

    def _build_ui(self):
        root = self.root

        # ── 顶部标题 ──
        header = tk.Frame(root, bg=_BG_MAIN)
        header.pack(fill="x", padx=20, pady=(15, 5))
        ttk.Label(header, text="Excel 相似度比对工具", style="Title.TLabel").pack(side="left")
        ttk.Label(header, text="按指定列的文本相似度进行模糊匹配", style="Sub.TLabel").pack(
            side="left", padx=(12, 0), pady=(6, 0))

        # ── 文件选择区 ──
        file_frame = ttk.LabelFrame(root, text=" 文件选择 ", style="Section.TLabelframe",
                                    padding=12)
        file_frame.pack(fill="x", padx=20, pady=8)

        for col in (1,):
            file_frame.columnconfigure(col, weight=1)

        # 文件 A
        ttk.Label(file_frame, text="基准文件 A:", style="Section.TLabel").grid(
            row=0, column=0, sticky="w", padx=(0, 8), pady=4)
        self.entry_a = ttk.Entry(file_frame)
        self.entry_a.grid(row=0, column=1, sticky="ew", padx=4, pady=4)
        ttk.Button(file_frame, text="浏览", style="Browse.TButton",
                   command=self.browse_a, width=6).grid(row=0, column=2, padx=(4, 12), pady=4)
        ttk.Label(file_frame, text="匹配列:", style="Section.TLabel").grid(
            row=0, column=3, sticky="w", padx=(0, 2), pady=4)
        self.entry_col_a = ttk.Entry(file_frame, width=5)
        self.entry_col_a.insert(0, "D")
        self.entry_col_a.grid(row=0, column=4, padx=(0, 4), pady=4)

        # 文件 B
        ttk.Label(file_frame, text="对比文件 B:", style="Section.TLabel").grid(
            row=1, column=0, sticky="w", padx=(0, 8), pady=4)
        self.entry_b = ttk.Entry(file_frame)
        self.entry_b.grid(row=1, column=1, sticky="ew", padx=4, pady=4)
        ttk.Button(file_frame, text="浏览", style="Browse.TButton",
                   command=self.browse_b, width=6).grid(row=1, column=2, padx=(4, 12), pady=4)
        ttk.Label(file_frame, text="匹配列:", style="Section.TLabel").grid(
            row=1, column=3, sticky="w", padx=(0, 2), pady=4)
        self.entry_col_b = ttk.Entry(file_frame, width=5)
        self.entry_col_b.insert(0, "D")
        self.entry_col_b.grid(row=1, column=4, padx=(0, 4), pady=4)

        # 输出路径
        ttk.Label(file_frame, text="输出报告:", style="Section.TLabel").grid(
            row=2, column=0, sticky="w", padx=(0, 8), pady=4)
        self.entry_out = ttk.Entry(file_frame)
        self.entry_out.insert(0, os.path.abspath("output/compare_result.xlsx"))
        self.entry_out.grid(row=2, column=1, sticky="ew", padx=4, pady=4)
        ttk.Button(file_frame, text="浏览", style="Browse.TButton",
                   command=self.browse_out, width=6).grid(row=2, column=2, padx=(4, 12), pady=4)

        # ── 选项区 ──
        opt_frame = ttk.LabelFrame(root, text=" 比对选项 ", style="Section.TLabelframe",
                                   padding=12)
        opt_frame.pack(fill="x", padx=20, pady=8)

        self.var_has_header = tk.BooleanVar(value=True)
        ttk.Checkbutton(opt_frame, text="首行是表头",
                        variable=self.var_has_header).pack(side="left", padx=(0, 20))

        self.var_dedup = tk.BooleanVar(value=True)
        ttk.Checkbutton(opt_frame, text="比较前先去重（按匹配列）",
                        variable=self.var_dedup).pack(side="left", padx=(0, 20))

        ttk.Label(opt_frame, text="相似度阈值:", style="Section.TLabel").pack(
            side="left", padx=(10, 4))
        self.entry_threshold = ttk.Entry(opt_frame, width=8)
        self.entry_threshold.pack(side="left")
        ttk.Label(opt_frame, text="（留空则比较全部）", style="Section.TLabel").pack(
            side="left", padx=(4, 0))

        # ── 操作区 ──
        btn_frame = tk.Frame(root, bg=_BG_MAIN)
        btn_frame.pack(fill="x", padx=20, pady=(12, 8))

        self.btn_run = tk.Button(
            btn_frame, text="开始比对并生成报告", command=self.run_compare,
            bg=_ACCENT, fg="white", activebackground=_ACCENT_HOVER, activeforeground="white",
            font=("Microsoft YaHei UI", 12, "bold"),
            relief="flat", cursor="hand2", bd=0, padx=30, pady=8
        )
        self.btn_run.pack(fill="x", ipady=2)

        # ── 状态栏 ──
        status_frame = tk.Frame(root, bg="#E8EAF0", height=28)
        status_frame.pack(fill="x", side="bottom", padx=0, pady=0)
        status_frame.pack_propagate(False)
        self.status = tk.Label(status_frame, text="  就绪", bg="#E8EAF0", fg="#666680",
                               font=("Microsoft YaHei UI", 8), anchor="w")
        self.status.pack(fill="both", expand=True, padx=10, pady=4)

    # ── 文件浏览 ──
    def browse_a(self):
        path = filedialog.askopenfilename(title="选择基准文件 A", filetypes=_FILE_TYPES)
        if path:
            self.entry_a.delete(0, tk.END)
            self.entry_a.insert(0, path)

    def browse_b(self):
        path = filedialog.askopenfilename(title="选择对比文件 B", filetypes=_FILE_TYPES)
        if path:
            self.entry_b.delete(0, tk.END)
            self.entry_b.insert(0, path)

    def browse_out(self):
        path = filedialog.asksaveasfilename(
            title="保存报告",
            defaultextension=".xlsx",
            filetypes=[("Excel 文件", "*.xlsx")]
        )
        if path:
            self.entry_out.delete(0, tk.END)
            self.entry_out.insert(0, path)

    def set_status(self, text: str):
        self.status.config(text=f"  {text}")
        self.root.update_idletasks()

    # ── 工具方法 ──
    @staticmethod
    def _prepare_headers_data(raw_headers, raw_data, has_header):
        if has_header:
            return raw_headers, raw_data
        data = [raw_headers] + raw_data
        col_count = len(raw_headers)
        headers = [ce.get_column_letter(i + 1) for i in range(col_count)]
        return headers, data

    @staticmethod
    def _parse_column_index(col_input: str, col_count: int, file_label: str) -> int:
        col = col_input.strip().upper()
        if not col:
            raise ValueError(f"{file_label}：请输入列字母，例如 D")
        try:
            idx = ce.column_index_from_string(col) - 1
        except Exception as exc:
            raise ValueError(f"{file_label}：列字母格式错误: {col_input}") from exc
        if not (0 <= idx < col_count):
            raise ValueError(f"{file_label}：列 {col_input} 超出范围，文件共有 {col_count} 列")
        return idx

    # ── 核心比对 ──
    def run_compare(self):
        file_a = self.entry_a.get().strip()
        file_b = self.entry_b.get().strip()
        output = self.entry_out.get().strip()
        col_a_input = self.entry_col_a.get().strip()
        col_b_input = self.entry_col_b.get().strip()
        threshold_str = self.entry_threshold.get().strip()
        has_header = self.var_has_header.get()
        do_dedup = self.var_dedup.get()

        if not file_a or not os.path.isfile(file_a):
            messagebox.showerror("错误", "请选择有效的基准文件 A")
            return
        if not file_b or not os.path.isfile(file_b):
            messagebox.showerror("错误", "请选择有效的对比文件 B")
            return
        if not output:
            messagebox.showerror("错误", "请指定输出报告的路径")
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

            col_idx_a = self._parse_column_index(col_a_input, len(headers1), "文件A")
            col_idx_b = self._parse_column_index(col_b_input, len(headers2), "文件B")

            dedup_msg = ""
            if do_dedup:
                self.set_status("正在对数据去重...")
                _, data1, removed1 = ce.deduplicate_data(headers1, data1, col_idx_a)
                _, data2, removed2 = ce.deduplicate_data(headers2, data2, col_idx_b)
                parts = []
                if removed1:
                    parts.append(f"文件A去除 {removed1} 条重复")
                if removed2:
                    parts.append(f"文件B去除 {removed2} 条重复")
                if parts:
                    dedup_msg = "去重：" + "；".join(parts) + "\n"

            if not data1 or not data2:
                messagebox.showerror("错误", "去重后文件中没有可用于对比的数据行")
                return

            self.set_status("正在进行相似度匹配...")
            sim_result = ce.similarity_match(
                headers1, data1, headers2, data2,
                col_idx_a, threshold, similarity_column2=col_idx_b
            )

            self.set_status("正在生成报告...")
            ce.generate_report(None, output, sim_result, headers1, headers2)

            self.set_status(f"报告已生成: {output}")
            messagebox.showinfo(
                "完成",
                f"报告已生成:\n{output}\n\n"
                f"{dedup_msg}"
                f"相似度匹配（≥{threshold}）: 成功 {sim_result['matched_count']} 条\n"
                f"文件A未匹配: {len(sim_result['unmatched1'])} 条\n"
                f"文件B未匹配: {len(sim_result['unmatched2'])} 条"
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
