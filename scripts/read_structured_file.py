#!/usr/bin/env python3
"""
read_structured_file.py
-----------------------
辅助脚本：读取结构化数据文件（Excel / CSV / JSON）并按关键词搜索内容。
供 document-data-validator Skill 调用，用于核查数字和条款数据。

用法:
    python scripts/read_structured_file.py <文件路径> [--sheet <工作表名>] [--search <关键词>]
                                            [--format {text|markdown}] [--max-rows <行数>]

示例:
    python scripts/read_structured_file.py data.xlsx --sheet "合同清单" --search "违约金"
    python scripts/read_structured_file.py data.csv --search "100万" --format markdown
    python scripts/read_structured_file.py data.json --search "amount" --max-rows 50
"""

import sys
import json
import argparse
import csv
import os
from pathlib import Path


# ── CSV ──────────────────────────────────────────────────────────────────


def _open_csv(filepath):
    """尝试多种编码打开 CSV 文件，按优先级 fallback。"""
    encodings = ["utf-8-sig", "gbk", "gb2312", "latin-1"]
    last_err = None
    for enc in encodings:
        try:
            f = open(filepath, encoding=enc, newline="")
            # 读第一行确认不是乱码（简单检测）
            peek = f.read(1024)
            if peek and enc.startswith("latin-1"):
                # latin-1 从不抛异常，通过检测是否有常见中文字符的
                # 错误解码特征（连续的高位字节）来推测是否编码错误
                pass
            f.seek(0)
            return f, enc
        except UnicodeDecodeError as e:
            last_err = e
            continue
    raise UnicodeDecodeError(
        f"无法解码文件，已尝试编码：{encodings}") from last_err


def _detect_dialect(filepath):
    """自动检测 CSV 分隔符和方言。"""
    with open(filepath, encoding="utf-8-sig", newline="") as f:
        sample = f.read(8192)
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
        return dialect
    except csv.Error:
        return csv.excel  # 默认逗号分隔


def read_csv(filepath, search=None, fmt="text", max_rows=None):
    dialect = _detect_dialect(filepath)
    f, encoding = _open_csv(filepath)
    reader = csv.DictReader(f, dialect=dialect)

    headers = reader.fieldnames or []
    rows = []
    for i, row in enumerate(reader):
        if max_rows is not None and i >= max_rows:
            rows.append({"__truncated__": True})
            break
        rows.append(row)

    f.close()

    if fmt == "markdown":
        print(f"**CSV 列名**: {headers}")
        if not rows:
            return
        has_truncated = any("__truncated__" in r for r in rows)
        rows_display = [r for r in rows if "__truncated__" not in r]

        # Markdown 表头
        header_line = "| " + " | ".join(str(h) for h in headers) + " |"
        sep_line = "| " + " | ".join("---" for _ in headers) + " |"
        print(header_line)
        print(sep_line)

        for row in rows_display:
            values = [str(row.get(h, "")) for h in headers]
            print("| " + " | ".join(values) + " |")

        if has_truncated:
            print(f"\n> ⚠️ 达到最大行数限制 ({max_rows})，输出已截断。")
    else:
        print(f"[CSV 列名] {headers}  (编码: {encoding}, 分隔符: {dialect.delimiter})")
        if not rows:
            return
        has_truncated = any("__truncated__" in r for r in rows)
        rows_display = [r for r in rows if "__truncated__" not in r]

        for i, row in enumerate(rows_display):
            print(f"[行 {i+1}] {json.dumps(row, ensure_ascii=False)}")

        if has_truncated:
            print(f"[截断提示] 达到最大行数限制 ({max_rows})，输出已截断。")

    # 搜索过滤
    if search:
        matched = [r for r in rows if "__truncated__" not in r and search in str(r)]
        if not matched:
            if fmt == "markdown":
                print(f"\n> ❌ 未找到匹配「{search}」的行。")
            else:
                print(f"[未找到] 在文件中搜索「{search}」，无匹配行。")

    return rows


# ── Excel ────────────────────────────────────────────────────────────────


def _load_workbook_safe(filepath):
    """尝试用 openpyxl (.xlsx) 或 xlrd (.xls) 打开工作簿。"""
    from openpyxl import load_workbook
    return load_workbook(filepath, data_only=True)


def read_excel(filepath, sheet=None, search=None, fmt="text", max_rows=None):
    try:
        wb = _load_workbook_safe(filepath)
    except ImportError:
        print("[错误] 需要安装 openpyxl：pip install openpyxl")
        sys.exit(1)
    except Exception as e:
        # 可能是 .xls 旧格式
        if "zipfile" in str(e).lower() or "bad magic" in str(e).lower():
            try:
                import xlrd
            except ImportError:
                print("[错误] .xls 文件需要 xlrd：pip install xlrd")
                sys.exit(1)
            return _read_excel_xlrd(filepath, sheet, search, fmt, max_rows)
        print(f"[错误] 无法打开文件：{e}")
        sys.exit(1)

    sheet_names = wb.sheetnames
    if fmt == "markdown":
        print(f"**Excel 工作表**: {', '.join(sheet_names)}")
    else:
        print(f"[Excel 工作表] {sheet_names}")

    if sheet:
        if sheet not in sheet_names:
            msg = f"指定的工作表「{sheet}」不存在，可用：{sheet_names}"
            if fmt == "markdown":
                print(f"> ❌ {msg}")
            else:
                print(f"[未找到工作表] {msg}")
            return
        ws = wb[sheet]
    else:
        ws = wb.active
        sname = ws.title if hasattr(ws, "title") else "(active)"
        if fmt == "markdown":
            print(f"**当前工作表**: {sname}")
        else:
            print(f"[当前工作表] {sname}")

    headers = [cell.value for cell in next(ws.iter_rows(min_row=1, max_row=1))]
    if fmt == "markdown":
        print(f"**列名**: {headers}")
    else:
        print(f"[列名] {headers}")

    rows = []
    for i, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if max_rows is not None and (i - 2) >= max_rows:
            print(f"[截断提示] 达到最大行数限制 ({max_rows})，输出已截断。")
            break
        rows.append((i, dict(zip(headers, row))))

    if search:
        matched = [(i, r) for i, r in rows if search in str(r)]
    else:
        matched = rows

    if fmt == "markdown":
        if not matched:
            print(f"\n> ❌ 未找到匹配「{search}」的行。" if search else "\n（空工作表）")
            return
        header_line = "| 行号 | " + " | ".join(str(h) for h in headers) + " |"
        sep_line = "| --- | " + " | ".join("---" for _ in headers) + " |"
        print(header_line)
        print(sep_line)
        for i, row_dict in matched:
            values = [str(row_dict.get(h, "")) for h in headers]
            print(f"| {i} | " + " | ".join(values) + " |")
    else:
        for i, row_dict in matched:
            print(f"[行 {i}] {json.dumps(row_dict, ensure_ascii=False, default=str)}")

    if not matched and search:
        if fmt == "markdown":
            print(f"\n> ❌ 未找到匹配「{search}」的行。")
        else:
            print(f"[未找到] 在工作表中搜索「{search}」，无匹配行。")


def _read_excel_xlrd(filepath, sheet=None, search=None, fmt="text", max_rows=None):
    """使用 xlrd 读取 .xls 文件。"""
    import xlrd
    wb = xlrd.open_workbook(filepath)
    sheet_names = wb.sheet_names()
    if fmt == "markdown":
        print(f"**Excel 工作表 (.xls)**: {', '.join(sheet_names)}")
    else:
        print(f"[Excel 工作表 (.xls)] {sheet_names}")

    if sheet:
        if sheet not in sheet_names:
            msg = f"指定的工作表「{sheet}」不存在，可用：{sheet_names}"
            if fmt == "markdown":
                print(f"> ❌ {msg}")
            else:
                print(f"[未找到工作表] {msg}")
            return
        ws = wb.sheet_by_name(sheet)
    else:
        ws = wb.sheet_by_index(0)
        if fmt == "markdown":
            print(f"**当前工作表**: {ws.name}")
        else:
            print(f"[当前工作表] {ws.name}")

    headers = [ws.cell_value(0, c) for c in range(ws.ncols)]
    if fmt == "markdown":
        print(f"**列名**: {headers}")
    else:
        print(f"[列名] {headers}")

    rows = []
    for r in range(1, ws.nrows):
        if max_rows is not None and (r - 1) >= max_rows:
            if fmt == "text":
                print(f"[截断提示] 达到最大行数限制 ({max_rows})，输出已截断。")
            break
        row_dict = {headers[c]: ws.cell_value(r, c) for c in range(ws.ncols)}
        rows.append((r + 1, row_dict))

    if search:
        matched = [(i, r) for i, r in rows if search in str(r)]
    else:
        matched = rows

    if fmt == "markdown":
        if not matched:
            print(f"\n> ❌ 未找到匹配「{search}」的行。" if search else "\n（空工作表）")
            return
        header_line = "| 行号 | " + " | ".join(str(h) for h in headers) + " |"
        sep_line = "| --- | " + " | ".join("---" for _ in headers) + " |"
        print(header_line)
        print(sep_line)
        for i, row_dict in matched:
            values = [str(row_dict.get(h, "")) for h in headers]
            print(f"| {i} | " + " | ".join(values) + " |")
    else:
        for i, row_dict in matched:
            print(f"[行 {i}] {json.dumps(row_dict, ensure_ascii=False, default=str)}")

    if not matched and search:
        if fmt == "markdown":
            print(f"\n> ❌ 未找到匹配「{search}」的行。")
        else:
            print(f"[未找到] 在工作表中搜索「{search}」，无匹配行。")


# ── JSON ─────────────────────────────────────────────────────────────────


def read_json(filepath, search=None, fmt="text", max_rows=None):
    with open(filepath, encoding="utf-8") as f:
        data = json.load(f)

    if fmt == "markdown":
        print(f"**JSON 类型**: {'数组' if isinstance(data, list) else '对象' if isinstance(data, dict) else '标量'}")
    else:
        if isinstance(data, list):
            print(f"[JSON 数组] 共 {len(data)} 条记录")
        elif isinstance(data, dict):
            print(f"[JSON 对象] 顶层键: {list(data.keys())}")
        else:
            print(f"[JSON 内容] {json.dumps(data, ensure_ascii=False)[:3000]}")
            return

    if isinstance(data, list):
        items = data[:max_rows] if max_rows else data
        truncated = max_rows is not None and len(data) > max_rows

        if fmt == "markdown":
            if not items:
                return
            # 从第一条记录推断列名
            if items and isinstance(items[0], dict):
                headers = list(items[0].keys())
                header_line = "| 索引 | " + " | ".join(str(h) for h in headers) + " |"
                sep_line = "| --- | " + " | ".join("---" for _ in headers) + " |"
                print(header_line)
                print(sep_line)
                for i, item in enumerate(items):
                    if search and search not in str(item):
                        continue
                    values = [str(item.get(h, "")) for h in headers]
                    print(f"| {i} | " + " | ".join(values) + " |")
            else:
                for i, item in enumerate(items):
                    if search and search not in str(item):
                        continue
                    print(f"- `{i}`: {json.dumps(item, ensure_ascii=False)}")
        else:
            for i, item in enumerate(items):
                item_str = json.dumps(item, ensure_ascii=False)
                if search is None or search in item_str:
                    print(f"[索引 {i}] {item_str}")

        if truncated:
            msg = f"达到最大行数限制 ({max_rows})，{len(data)} 条记录中仅显示前 {max_rows} 条。"
            if fmt == "markdown":
                print(f"\n> ⚠️ {msg}")
            else:
                print(f"[截断提示] {msg}")

        if search and not any(search in str(item) for item in items):
            if fmt == "markdown":
                print(f"\n> ❌ 未找到匹配「{search}」的记录。")
            else:
                print(f"[未找到] 在 JSON 中搜索「{search}」，无匹配记录。")

    elif isinstance(data, dict):
        data_str = json.dumps(data, ensure_ascii=False, indent=2)
        if search:
            lines = data_str.split("\n")
            matched_any = False
            for j, line in enumerate(lines):
                if search in line:
                    start = max(0, j - 2)
                    end = min(len(lines), j + 3)
                    matched_any = True
                    if fmt == "markdown":
                        print(f"```\n" + "\n".join(lines[start:end]) + "\n```\n")
                    else:
                        print(f"[匹配上下文 行{j+1}]")
                        print("\n".join(lines[start:end]))
                        print("---")
            if not matched_any:
                if fmt == "markdown":
                    print(f"> ❌ 未找到匹配「{search}」的内容。")
                else:
                    print(f"[未找到] 在 JSON 中搜索「{search}」，无匹配。")
        else:
            if fmt == "markdown":
                print(f"```json\n{data_str[:3000]}\n```")
            else:
                print(data_str[:3000])


# ── CLI ──────────────────────────────────────────────────────────────────


def main():
    parser = argparse.ArgumentParser(description="读取结构化数据文件并搜索内容")
    parser.add_argument("filepath", help="文件路径（支持 .csv / .xlsx / .xls / .json）")
    parser.add_argument("--sheet", help="Excel 工作表名（可选）", default=None)
    parser.add_argument("--search", help="搜索关键词（可选，不提供则输出全部）", default=None)
    parser.add_argument(
        "--format", choices=["text", "markdown"], default="text",
        help="输出格式：text（默认，带标记）或 markdown（表格格式，可粘贴到报告中）"
    )
    parser.add_argument(
        "--max-rows", type=int, default=None,
        help="最大读取行数，防止大文件导致输出过长"
    )
    args = parser.parse_args()

    path = Path(args.filepath)
    if not path.exists():
        print(f"[错误] 文件不存在：{args.filepath}")
        sys.exit(1)

    # 检查文件大小
    file_size = os.path.getsize(path)
    if file_size > 100 * 1024 * 1024:  # 100MB
        print(f"[错误] 文件过大 ({file_size / 1024 / 1024:.1f} MB)，当前限制为 100 MB。")
        sys.exit(1)

    suffix = path.suffix.lower()

    if args.format == "markdown":
        print(f"### 结构化数据文件：`{path.name}`\n")
        print(f"**搜索关键词**: {args.search or '（全部输出）'}")
        print(f"**文件大小**: {file_size / 1024:.1f} KB\n")
        print("---\n")
    else:
        print(f"\n{'='*50}")
        print(f"文件：{path.name}")
        print(f"搜索关键词：{args.search or '（全部输出）'}")
        print(f"文件大小：{file_size / 1024:.1f} KB")
        print(f"{'='*50}\n")

    try:
        if suffix == ".csv":
            read_csv(path, args.search, args.format, args.max_rows)
        elif suffix in (".xlsx", ".xls"):
            read_excel(path, args.sheet, args.search, args.format, args.max_rows)
        elif suffix == ".json":
            read_json(path, args.search, args.format, args.max_rows)
        else:
            print(f"[不支持的格式] {suffix}。支持：.csv / .xlsx / .xls / .json")
            sys.exit(1)
    except Exception as e:
        print(f"[错误] 处理文件时发生异常：{e}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
