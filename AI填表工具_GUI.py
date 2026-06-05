# -*- coding: utf-8 -*-
"""
AI 智能填表工具 - 专业版
"""

import os
import sys
import json
import re
import shutil
import tkinter as tk
from tkinter import filedialog, ttk, messagebox
from datetime import datetime
import threading

import pandas as pd
import openpyxl
from zhipuai import ZhipuAI

# ── 配置 ──────────────────────────────────────────────────────────────
API_KEY = "eb454453ddbd4d96a0ab885fa2a3ff4e.GxKV3aSvh2hMc8B9"
MODEL = "glm-4-flash"

# ── Excel 读取工具 ────────────────────────────────────────────────────

def read_headers(filepath, max_rows=5):
    wb = openpyxl.load_workbook(filepath, read_only=False)
    ws = wb.active
    headers = []
    for row in ws.iter_rows(min_row=1, max_row=max_rows, values_only=True):
        row_vals = [str(c) if c is not None else "" for c in row]
        if any(v for v in row_vals):
            headers.append(row_vals)
    wb.close()
    return headers

def read_sample_data(filepath, nrows=3):
    try:
        df = pd.read_excel(filepath, nrows=nrows)
        return df.columns.tolist(), df.head(nrows).values.tolist()
    except Exception:
        return [], []

def find_template_data_rows(ws):
    data_rows = []
    for row in range(1, ws.max_row + 1):
        for col in range(1, ws.max_column + 1):
            val = ws.cell(row=row, column=col).value
            if val == '抖音':
                row_vals = [ws.cell(row=row, column=c).value for c in range(1, ws.max_column + 1)]
                non_empty = [v for v in row_vals if v is not None and v != '抖音']
                if non_empty or row > 3:
                    data_rows.append((row, col))
                break
    if data_rows:
        return data_rows
    start_row = 3
    return [(r, None) for r in range(start_row, ws.max_row + 1)]

# ── AI 字段映射 ───────────────────────────────────────────────────────

def ai_analyze_mapping(template_headers, template_sample, source_headers, source_sample, template_path, source_path):
    client = ZhipuAI(api_key=API_KEY)

    prompt = f"""你是一个 Excel 数据映射专家。请分析以下两张表格，判断数据源的哪些列应该填入模板的哪些列。

=== 模板文件（{os.path.basename(template_path)}）表头 ===
{json.dumps(template_headers, ensure_ascii=False, indent=2)}

模板样本数据（前几行）：
{json.dumps(template_sample, ensure_ascii=False, indent=2)}

=== 数据源文件（{os.path.basename(source_path)}）列名 ===
{json.dumps(source_headers, ensure_ascii=False, indent=2)}

数据源样本数据（前几行）：
{json.dumps(source_sample, ensure_ascii=False, indent=2)}

请分析语义对应关系，输出 JSON 数组，格式如下（只输出 JSON，不要其他文字）：
[
  {{
    "source_col": "数据源的列名（原文）",
    "target_col": "模板中对应的列名（原文，去掉换行符）",
    "note": "一句话说明对应理由"
  }},
  ...
]

注意：
- 只列出有明确对应关系的字段
- 模板中已有固定值的列不需要从数据源填入，不要列出
- 如果数据源有某列需要处理后再填入，在 note 中说明
- 列名以模板实际显示文字为准（忽略换行符 \\n）
"""

    response = client.chat.completions.create(
        model=MODEL,
        messages=[{"role": "user", "content": prompt}]
    )

    raw = response.choices[0].message.content.strip()
    raw = re.sub(r'^```(?:json)?\s*', '', raw, flags=re.MULTILINE)
    raw = re.sub(r'\s*```$', '', raw, flags=re.MULTILINE)

    mapping = json.loads(raw.strip())
    return mapping

def build_col_index(ws, mapping):
    header_map = {}
    for row in range(1, min(6, ws.max_row + 1)):
        for col in range(1, ws.max_column + 1):
            val = ws.cell(row=row, column=col).value
            if val:
                clean = str(val).replace('\n', '').strip()
                header_map[clean] = col

    col_index = {}
    unmatched = []
    for item in mapping:
        src = item["source_col"]
        tgt = item["target_col"].replace('\n', '').strip()
        if tgt in header_map:
            col_index[src] = header_map[tgt]
        else:
            found = None
            for k, v in header_map.items():
                if tgt in k or k in tgt:
                    found = v
                    break
            if found:
                col_index[src] = found
            else:
                unmatched.append(tgt)

    return col_index, unmatched

# ── 数据写入 ──────────────────────────────────────────────────────────

def write_data(template_path, source_path, col_index, output_path):
    shutil.copy(template_path, output_path)

    df = pd.read_excel(source_path)
    wb = openpyxl.load_workbook(output_path)
    ws = wb.active

    data_row_info = find_template_data_rows(ws)

    main_rows = []
    if data_row_info and data_row_info[0][1] is not None:
        platform_col = data_row_info[0][1]
        for (r, c) in data_row_info:
            if ws.cell(row=r, column=c).value == '抖音':
                main_rows.append(r)
    else:
        main_rows = [r for (r, _) in data_row_info]

    filled = min(len(main_rows), len(df))

    for i in range(filled):
        row_num = main_rows[i]
        src_row = df.iloc[i]

        for src_col, tgt_col_num in col_index.items():
            if src_col not in df.columns:
                continue
            val = src_row[src_col]
            if pd.isna(val):
                continue

            val_str = str(val)
            if re.search(r'[\d.]+秒', val_str):
                m = re.search(r'([\d.]+)秒', val_str)
                val = round(float(m.group(1)), 2) if m else val
            elif isinstance(val, float) and val == int(val):
                val = int(val)

            ws.cell(row=row_num, column=tgt_col_num).value = val

    wb.save(output_path)
    return filled

# ── GUI 应用 ──────────────────────────────────────────────────────────

class App:
    def __init__(self, root):
        self.root = root
        self.root.title("AI 智能填表工具")
        self.root.geometry("720x650")
        self.root.resizable(False, False)

        # 设置窗口图标（如果有）
        try:
            self.root.iconbitmap("icon.ico")
        except:
            pass

        self.template_path = None
        self.source_paths = []

        # 设置样式
        self.setup_styles()
        self.create_widgets()

    def setup_styles(self):
        style = ttk.Style()
        style.theme_use('clam')

        # 配置样式
        style.configure('Title.TLabel', font=('微软雅黑', 20, 'bold'), foreground='#2c3e50')
        style.configure('Subtitle.TLabel', font=('微软雅黑', 10), foreground='#7f8c8d')
        style.configure('Section.TLabelframe.Label', font=('微软雅黑', 11, 'bold'), foreground='#34495e')
        style.configure('Action.TButton', font=('微软雅黑', 11), padding=(20, 10))
        style.configure('File.TButton', font=('微软雅黑', 9), padding=(10, 5))

    def create_widgets(self):
        # 主容器
        main_frame = ttk.Frame(self.root, padding="20")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 标题区域
        title_frame = ttk.Frame(main_frame)
        title_frame.pack(fill=tk.X, pady=(0, 15))

        ttk.Label(title_frame, text="📋 AI 智能填表工具", style='Title.TLabel').pack(side=tk.LEFT)
        ttk.Label(title_frame, text="Powered by 智谱AI", style='Subtitle.TLabel').pack(side=tk.RIGHT)

        # 分隔线
        ttk.Separator(main_frame, orient='horizontal').pack(fill=tk.X, pady=(0, 15))

        # 第一步：选择模板
        step1_frame = ttk.LabelFrame(main_frame, text=" 第一步：选择模板文件 ", style='Section.TLabelframe', padding="15")
        step1_frame.pack(fill=tk.X, pady=(0, 15))

        self.template_var = tk.StringVar(value="❌ 未选择模板文件")
        template_label = ttk.Label(step1_frame, textvariable=self.template_var, font=('微软雅黑', 10))
        template_label.pack(side=tk.LEFT, padx=(0, 10))

        ttk.Button(step1_frame, text="📁 选择文件", style='File.TButton', command=self.select_template).pack(side=tk.RIGHT)

        # 第二步：添加数据源
        step2_frame = ttk.LabelFrame(main_frame, text=" 第二步：添加数据源文件（支持多选）", style='Section.TLabelframe', padding="15")
        step2_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 15))

        # 列表区域
        list_frame = ttk.Frame(step2_frame)
        list_frame.pack(fill=tk.BOTH, expand=True)

        # 列表框和滚动条
        scrollbar = ttk.Scrollbar(list_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.source_listbox = tk.Listbox(
            list_frame,
            height=6,
            font=('微软雅黑', 10),
            selectmode=tk.EXTENDED,
            yscrollcommand=scrollbar.set,
            bg='#f8f9fa',
            selectbackground='#3498db',
            selectforeground='white'
        )
        self.source_listbox.pack(fill=tk.BOTH, expand=True, side=tk.LEFT)
        scrollbar.config(command=self.source_listbox.yview)

        # 按钮区域
        btn_frame = ttk.Frame(step2_frame)
        btn_frame.pack(fill=tk.X, pady=(10, 0))

        ttk.Button(btn_frame, text="➕ 添加文件", style='File.TButton', command=self.add_sources).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(btn_frame, text="🗑️ 移除选中", style='File.TButton', command=self.remove_selected).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(btn_frame, text="🧹 清空列表", style='File.TButton', command=self.clear_sources).pack(side=tk.LEFT)

        # 文件计数
        self.count_var = tk.StringVar(value="共 0 个文件")
        ttk.Label(btn_frame, textvariable=self.count_var, font=('微软雅黑', 9), foreground='#7f8c8d').pack(side=tk.RIGHT)

        # 第三步：导出
        step3_frame = ttk.LabelFrame(main_frame, text=" 第三步：开始处理 ", style='Section.TLabelframe', padding="15")
        step3_frame.pack(fill=tk.X, pady=(0, 15))

        # 进度条
        self.progress_bar = ttk.Progressbar(step3_frame, mode='determinate', length=400)
        self.progress_bar.pack(fill=tk.X, pady=(0, 10))

        # 状态信息
        self.status_var = tk.StringVar(value="准备就绪，请选择文件")
        status_label = ttk.Label(step3_frame, textvariable=self.status_var, font=('微软雅黑', 10))
        status_label.pack()

        # 导出按钮
        self.export_btn = tk.Button(
            step3_frame,
            text="🚀 开始导出",
            font=('微软雅黑', 11),
            bg='#3498db',
            fg='white',
            activebackground='#2980b9',
            activeforeground='white',
            cursor='hand2',
            width=15,
            height=1,
            command=self.start_export
        )
        self.export_btn.pack(pady=(15, 0))

        # 底部信息
        footer_frame = ttk.Frame(main_frame)
        footer_frame.pack(fill=tk.X, side=tk.BOTTOM)

        ttk.Label(
            footer_frame,
            text="提示：导出的文件将保存在模板文件所在目录",
            font=('微软雅黑', 8),
            foreground='#95a5a6'
        ).pack(side=tk.LEFT)

    def select_template(self):
        file_path = filedialog.askopenfilename(
            title="选择模板文件",
            filetypes=[("Excel 文件", "*.xlsx *.xls")]
        )
        if file_path:
            self.template_path = file_path
            self.template_var.set(f"✅ {os.path.basename(file_path)}")

    def add_sources(self):
        file_paths = filedialog.askopenfilenames(
            title="选择数据源文件",
            filetypes=[("Excel 文件", "*.xlsx *.xls")]
        )
        if file_paths:
            for path in file_paths:
                if path not in self.source_paths and path != self.template_path:
                    self.source_paths.append(path)
                    self.source_listbox.insert(tk.END, os.path.basename(path))
            self.update_count()

    def remove_selected(self):
        selection = self.source_listbox.curselection()
        if selection:
            for idx in reversed(selection):
                self.source_paths.pop(idx)
                self.source_listbox.delete(idx)
            self.update_count()

    def clear_sources(self):
        self.source_paths = []
        self.source_listbox.delete(0, tk.END)
        self.update_count()

    def update_count(self):
        self.count_var.set(f"共 {len(self.source_paths)} 个文件")

    def start_export(self):
        # 验证
        if not self.template_path:
            messagebox.showwarning("提示", "请先选择模板文件！")
            return
        if not self.source_paths:
            messagebox.showwarning("提示", "请先添加数据源文件！")
            return

        # 禁用按钮
        self.export_btn.config(state=tk.DISABLED)
        self.status_var.set("正在处理...")

        # 在新线程中执行
        thread = threading.Thread(target=self.export_thread)
        thread.daemon = True
        thread.start()

    def export_thread(self):
        try:
            output_dir = os.path.dirname(self.template_path)
            total_files = len(self.source_paths)
            success_count = 0
            total_records = 0
            errors = []

            for idx, source_path in enumerate(self.source_paths):
                # 更新进度
                progress = (idx / total_files) * 100
                self.root.after(0, lambda p=progress, n=os.path.basename(source_path):
                    self.update_progress(p, f"处理中 ({idx+1}/{total_files}): {n}"))

                try:
                    # 读取数据
                    template_headers = read_headers(self.template_path)
                    t_cols, t_sample = read_sample_data(self.template_path)
                    s_cols, s_sample = read_sample_data(source_path)

                    # AI 分析
                    self.root.after(0, lambda n=os.path.basename(source_path):
                        self.status_var.set(f"🤖 AI分析中: {n}"))

                    mapping = ai_analyze_mapping(
                        template_headers, t_sample,
                        s_cols, s_sample,
                        self.template_path, source_path
                    )

                    # 构建列索引
                    wb_tmp = openpyxl.load_workbook(self.template_path)
                    ws_tmp = wb_tmp.active
                    col_index, unmatched = build_col_index(ws_tmp, mapping)
                    wb_tmp.close()

                    # 生成输出文件名
                    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                    source_name = os.path.splitext(os.path.basename(source_path))[0]
                    output_name = f"{source_name}_已填写_{timestamp}.xlsx"
                    output_path = os.path.join(output_dir, output_name)

                    # 写入数据
                    filled = write_data(self.template_path, source_path, col_index, output_path)
                    success_count += 1
                    total_records += filled

                except Exception as e:
                    errors.append(f"{os.path.basename(source_path)}: {str(e)}")

            # 完成
            self.root.after(0, lambda: self.update_progress(100, "✅ 处理完成！"))

            # 显示结果
            result_msg = f"处理完成！\n\n"
            result_msg += f"✅ 成功: {success_count} 个文件\n"
            result_msg += f"📝 共填写: {total_records} 条记录\n"
            result_msg += f"📁 保存位置: {output_dir}"

            if errors:
                result_msg += f"\n\n❌ 失败: {len(errors)} 个文件\n" + "\n".join(errors[:5])

            self.root.after(0, lambda: messagebox.showinfo("处理结果", result_msg))

        except Exception as e:
            self.root.after(0, lambda: messagebox.showerror("错误", f"处理失败：{str(e)}"))
            self.root.after(0, lambda: self.status_var.set("❌ 处理失败"))

        finally:
            self.root.after(0, lambda: self.export_btn.config(state=tk.NORMAL))

    def update_progress(self, value, status):
        self.progress_bar['value'] = value
        self.status_var.set(status)

# ── 主程序 ────────────────────────────────────────────────────────────

def main():
    root = tk.Tk()
    app = App(root)
    root.mainloop()

if __name__ == "__main__":
    main()
