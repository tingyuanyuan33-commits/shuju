# -*- coding: utf-8 -*-
"""
AI 通用填表工具
====================================
功能：
  · 自动分析任意两张 Excel 表格的字段对应关系
  · 由 Claude AI 智能判断哪列数据填到哪列
  · 支持合并单元格、多行表头、跨表结构差异

使用方法：
  1. 首次运行会引导你填写 API Key（只需一次）
  2. 将「模板文件」和「数据源文件」放到与脚本相同的文件夹
  3. 双击运行，按提示操作即可

依赖安装（首次运行前执行）：
  pip install openpyxl pandas zhipuai
"""

import os
import re
import sys
import json
import glob
import shutil
from datetime import datetime

# ── 依赖检查 ─────────────────────────────────────────────────────────
missing_libs = []
try:
    import pandas as pd
except ImportError:
    missing_libs.append("pandas")
try:
    import openpyxl
except ImportError:
    missing_libs.append("openpyxl")
try:
    from zhipuai import ZhipuAI
except ImportError:
    missing_libs.append("zhipuai")

if missing_libs:
    print("=" * 55)
    print("❌ 缺少必要的库，请先安装！")
    print()
    print("请打开「命令提示符」或「终端」，输入：")
    print()
    print(f"    pip install {' '.join(missing_libs)}")
    print()
    print("安装完成后重新运行本脚本。")
    print("=" * 55)
    input("\n按 Enter 键退出...")
    sys.exit(1)


# ── 配置文件（存 API Key）────────────────────────────────────────────
SCRIPT_DIR  = os.path.dirname(os.path.abspath(__file__))
CONFIG_FILE = os.path.join(SCRIPT_DIR, ".ai_tool_config.json")

def load_config():
    if os.path.exists(CONFIG_FILE):
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}

def save_config(cfg):
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)

def get_api_key():
    # 智谱 API Key（已内置）
    return "eb454453ddbd4d96a0ab885fa2a3ff4e.GxKV3aSvh2hMc8B9"


# ── Excel 读取工具 ────────────────────────────────────────────────────

def read_headers(filepath, max_rows=5):
    """读取表格前几行，获取表头信息（含合并单元格）"""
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
    """读取样本数据行"""
    try:
        df = pd.read_excel(filepath, nrows=nrows)
        return df.columns.tolist(), df.head(nrows).values.tolist()
    except Exception:
        return [], []

def find_data_start_row(ws):
    """找到模板中实际数据开始填写的行（表头之后第一行有内容的行）"""
    for row_idx in range(1, min(10, ws.max_row + 1)):
        row_vals = [ws.cell(row=row_idx, column=c).value for c in range(1, ws.max_column + 1)]
        non_empty = [v for v in row_vals if v is not None]
        if len(non_empty) >= 3:
            last_header_row = row_idx
    return last_header_row + 1  # 数据从表头下一行开始

def find_template_data_rows(ws):
    """找出模板中所有待填写的主数据行（识别固定平台标记如"抖音"）"""
    # 先找有"抖音"标记的行作为主行
    data_rows = []
    for row in range(1, ws.max_row + 1):
        for col in range(1, ws.max_column + 1):
            val = ws.cell(row=row, column=col).value
            if val == '抖音':
                # 检查同行是否有其他内容（非纯平台列）
                row_vals = [ws.cell(row=row, column=c).value for c in range(1, ws.max_column + 1)]
                non_empty = [v for v in row_vals if v is not None and v != '抖音']
                if non_empty or row > 3:
                    data_rows.append((row, col))  # (行号, 平台列号)
                break

    if data_rows:
        return data_rows

    # fallback：从第3行开始，每行都是数据行
    start_row = 3
    return [(r, None) for r in range(start_row, ws.max_row + 1)]


# ── AI 字段映射 ───────────────────────────────────────────────────────

def ai_analyze_mapping(api_key, template_headers, template_sample,
                        source_headers, source_sample, template_path, source_path):
    """
    调用智谱 AI 分析两张表的字段对应关系。
    返回映射列表：[{"source_col": "播放量", "target_col": "阅读/播放", "note": "..."}, ...]
    """
    client = ZhipuAI(api_key=api_key)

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
- 模板中已有固定值的列（如机构昵称、是否为长视频作者等）不需要从数据源填入，不要列出
- 如果数据源有某列需要处理后再填入（如时间格式转换、单位转换），在 note 中说明
- 列名以模板实际显示文字为准（忽略换行符 \\n）
"""

    response = client.chat.completions.create(
        model="glm-4-flash",
        messages=[{"role": "user", "content": prompt}]
    )

    raw = response.choices[0].message.content.strip()
    # 清理可能的 markdown 代码块
    raw = re.sub(r'^```(?:json)?\s*', '', raw, flags=re.MULTILINE)
    raw = re.sub(r'\s*```$', '', raw, flags=re.MULTILINE)

    mapping = json.loads(raw.strip())
    return mapping


def build_col_index(ws, mapping):
    """
    根据 AI 给出的映射，找到模板中每个目标列名对应的实际列号。
    返回：{source_col: target_col_number}
    """
    # 收集表头行中所有单元格的值和列号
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
        src  = item["source_col"]
        tgt  = item["target_col"].replace('\n', '').strip()
        # 精确匹配
        if tgt in header_map:
            col_index[src] = header_map[tgt]
        else:
            # 模糊匹配（包含关系）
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
    """按字段映射将数据写入模板"""
    shutil.copy(template_path, output_path)

    df = pd.read_excel(source_path)
    wb = openpyxl.load_workbook(output_path)
    ws = wb.active

    # 找出所有可写入的行
    data_row_info = find_template_data_rows(ws)

    # 如果模板有多平台行结构，只取抖音行（第一行）
    main_rows = []
    if data_row_info and data_row_info[0][1] is not None:
        # 有平台列标记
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

            # 特殊处理：时长字段（"X.xx秒" → 数值）
            val_str = str(val)
            if re.search(r'[\d.]+秒', val_str):
                m = re.search(r'([\d.]+)秒', val_str)
                val = round(float(m.group(1)), 2) if m else val
            # 数值类型整理
            elif isinstance(val, float) and val == int(val):
                val = int(val)

            ws.cell(row=row_num, column=tgt_col_num).value = val

    wb.save(output_path)
    return filled, main_rows[:filled]


# ── 文件选择 ──────────────────────────────────────────────────────────

def find_xlsx_files():
    return glob.glob(os.path.join(SCRIPT_DIR, "*.xlsx"))

def choose_file(files, prompt):
    print(prompt)
    for i, f in enumerate(files, 1):
        print(f"  [{i}] {os.path.basename(f)}")
    print()
    while True:
        try:
            idx = int(input("请输入序号：").strip()) - 1
            if 0 <= idx < len(files):
                return files[idx]
            print(f"  请输入 1 到 {len(files)} 之间的数字")
        except ValueError:
            print("  请输入有效数字")


# ── 主程序 ────────────────────────────────────────────────────────────

def main():
    print()
    print("=" * 55)
    print("     🤖 AI 通用填表工具（智谱 AI 驱动）")
    print("=" * 55)
    print()

    # 1. 获取 API Key
    api_key = get_api_key()
    print()

    # 2. 选择文件
    xlsx_files = find_xlsx_files()
    if len(xlsx_files) < 2:
        print("❌ 请将「模板文件」和「数据源文件」放到与脚本相同的文件夹后重试。")
        print(f"   当前文件夹：{SCRIPT_DIR}")
        input("\n按 Enter 键退出...")
        return

    template_path = choose_file(xlsx_files, "📋 请选择「模板文件」（要填入数据的那张表）：")
    print()
    remaining = [f for f in xlsx_files if f != template_path]
    source_path = choose_file(remaining, "📊 请选择「数据源文件」（原始数据来源）：")
    print()

    # 3. 读取表头和样本
    print("🔍 正在读取表格结构...")
    template_headers = read_headers(template_path)
    t_cols, t_sample = read_sample_data(template_path)
    s_cols, s_sample = read_sample_data(source_path)

    # 4. AI 分析字段映射
    print("🤖 正在调用 AI 分析字段对应关系...")
    try:
        mapping = ai_analyze_mapping(
            api_key,
            template_headers, t_sample,
            s_cols, s_sample,
            template_path, source_path
        )
    except Exception as e:
        error_msg = str(e)
        if "401" in error_msg or "Unauthorized" in error_msg or "api_key" in error_msg.lower():
            print()
            print("❌ API Key 无效，请重新配置。")
            cfg = load_config()
            cfg["api_key"] = ""
            save_config(cfg)
            print("   已清除旧 Key，下次运行时重新输入。")
            input("\n按 Enter 键退出...")
            return
        print(f"❌ AI 分析失败：{e}")
        input("\n按 Enter 键退出...")
        return

    # 5. 展示映射结果，让用户确认
    print()
    print("─" * 55)
    print("📋 AI 识别到以下字段对应关系：")
    print("─" * 55)
    for item in mapping:
        src  = item.get("source_col", "?")
        tgt  = item.get("target_col", "?").replace('\n', '')
        note = item.get("note", "")
        print(f"  {src:<20} → {tgt:<20}  ({note})")
    print("─" * 55)
    print()

    confirm = input("是否按以上映射执行填写？(直接回车=是 / 输入 n=退出)：").strip().lower()
    if confirm == 'n':
        print("已取消。")
        input("\n按 Enter 键退出...")
        return

    # 6. 构建列号索引
    wb_tmp = openpyxl.load_workbook(template_path)
    ws_tmp = wb_tmp.active
    col_index, unmatched = build_col_index(ws_tmp, mapping)
    wb_tmp.close()

    if unmatched:
        print(f"\n⚠️  以下模板列未能自动定位，将跳过：{unmatched}")

    # 7. 写入数据
    timestamp   = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_name = f"填写完成_{timestamp}.xlsx"
    output_path = os.path.join(SCRIPT_DIR, output_name)

    print()
    print("⏳ 正在填写数据...")
    try:
        filled, _ = write_data(template_path, source_path, col_index, output_path)
        print()
        print("=" * 55)
        print(f"✅ 完成！共填写了 {filled} 条记录。")
        print(f"   输出文件：{output_name}")
        print(f"   保存位置：{SCRIPT_DIR}")
        print("=" * 55)
    except Exception as e:
        print(f"\n❌ 写入失败：{e}")
        print("请确认文件未被 Excel 打开，然后重试。")

    print()
    input("按 Enter 键退出...")


if __name__ == "__main__":
    main()
