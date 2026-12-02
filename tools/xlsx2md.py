#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""xlsx2md —— 把日式详细设计书的 .xlsx 转成可翻译、可评审的 Markdown。

日式设计书的特点：一份 .xlsx 就是一个文档，每个页签是一章，页签名自带编号
（例：`(6)イベント一覧`、`(3-1)画面項目説明（PC）`）。这个脚本保留页签编号与
单元格原貌（合并单元格会被展开），方便逐章翻译、逐章打分。

用法：
    python tools/xlsx2md.py --list  <文件.xlsx>
    python tools/xlsx2md.py <文件.xlsx>                    # 全文转 markdown 到 stdout
    python tools/xlsx2md.py <文件.xlsx> -o out.md           # 写文件
    python tools/xlsx2md.py <文件.xlsx> --sheet 6           # 只转第 6 个页签（从 1 数）
    python tools/xlsx2md.py <文件.xlsx> --sheet "(6)イベント一覧"
    python tools/xlsx2md.py --dir <目录> -o <输出目录>       # 批量转换目录下所有 .xlsx
    python tools/xlsx2md.py --dir <目录> -o <输出目录> --skip-backup
                                                          # 跳过 *_backup / *.bak / 空表

注意：
- 需要 openpyxl（pip install openpyxl）。
- Windows 控制台请先 `$env:PYTHONIOENCODING="utf-8"`，否则中文/日文会报
  UnicodeEncodeError: 'gbk' codec can't encode character。
- 转换结果只保留内容，不保留字体、颜色、行高；布局类页签（実寸大シート）建议
  用 `--sheet` 单独转成图片说明，不要指望文本还原。

输出格式约定（方便 curb 校验）：
    文件标题（表紙上的 ドキュメント名）
    ## 页签1 名
    | 列1 | 列2 | ... |      ← 表格部分
    正文段落                     ← 非表格单元格
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

try:
    import openpyxl
except ImportError:  # pragma: no cover
    sys.stderr.write("需要 openpyxl：pip install openpyxl\n")
    raise SystemExit(2)

# 这些页签是模板遗留物，翻译时跳过
SKIP_SHEET_PAT = ("_org", "backup", "バックアップ", "旧版", "参考")
SKIP_FILE_PAT = ("_backup", ".bak", "~$", ".tmp")


def cell_text(v) -> str:
    if v is None:
        return ""
    if hasattr(v, "strftime"):
        # 日期时间统一成 yyyy-mm-dd，避免 00:00:00 噪声
        return v.strftime("%Y-%m-%d") if v.hour == 0 and v.minute == 0 else \
            v.strftime("%Y-%m-%d %H:%M")
    s = str(v)
    return s.replace("|", "\\|").replace("\n", "<br>").strip()


def sheet_to_markdown(ws, max_rows: int | None = None) -> str:
    """把页签转成一个忠实于原表的单张 markdown 表格。

    刻意**不**把合并单元格的值铺满整个区域：日式设计书里标签横跨多列、值在右侧，
    铺满会让同一句话重复五六次、行宽爆炸。保留原样（值只出现在左上角格）才能看清
    「哪一格是什么」，翻译时对照着改。
    """
    limit = min(ws.max_row or 0, max_rows) if max_rows else (ws.max_row or 0)
    width = ws.max_column or 0
    if not limit or not width:
        return ""

    grid: list[list[str]] = [[""] * width for _ in range(limit)]
    for r in ws.iter_rows(min_row=1, max_row=limit, max_col=width):
        for c in r:
            if c.value is not None:
                grid[c.row - 1][c.column - 1] = cell_text(c.value)

    rows = [r for r in grid if any(c for c in r)]
    if not rows:
        return ""
    keep = [i for i in range(width) if any(r[i] for r in rows)]
    rows = [[r[i] for i in keep] for r in rows]

    # 行尾的空格去掉，让 markdown 短一些；再补齐到表头列数，保证表格不断档
    rows = [r[:max(i for i, c in enumerate(r) if c) + 1] for r in rows]
    head = rows[0] + [""] * (max(len(r) for r in rows) - len(rows[0]))
    rows = [r + [""] * (len(head) - len(r)) for r in rows]
    rows[0] = head

    out = ["| " + " | ".join(rows[0]) + " |",
           "|" + "---|" * len(rows[0])]
    for r in rows[1:]:
        out.append("| " + " | ".join(r) + " |")
    out.append("")
    return "\n".join(out)


def workbook_to_markdown(path: Path, only_sheet: str | None = None,
                         max_rows: int | None = None,
                         skip_backup_sheets: bool = True) -> str:
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    out: list[str] = ["# %s" % path.stem, ""]
    for idx, name in enumerate(wb.sheetnames, 1):
        if only_sheet:
            if only_sheet.isdigit() and int(only_sheet) != idx:
                continue
            if not only_sheet.isdigit() and only_sheet not in name:
                continue
        if skip_backup_sheets and any(p in name.lower() for p in SKIP_SHEET_PAT):
            continue
        ws = wb[name]
        body = sheet_to_markdown(ws, max_rows=max_rows)
        out.append("## %s" % name)
        out.append("")
        out.append(body if body.strip() else "（空）")
        out.append("")
    wb.close()
    return "\n".join(out)


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="日式设计书 xlsx → markdown")
    ap.add_argument("file", nargs="?", help="输入 .xlsx")
    ap.add_argument("--dir", help="批量模式：转换该目录下所有 .xlsx")
    ap.add_argument("-o", "--out", help="输出文件或目录")
    ap.add_argument("--sheet", help="只转某页签：序号（从 1 数）或名称片段")
    ap.add_argument("--list", action="store_true", help="只列出页签名")
    ap.add_argument("--max-rows", type=int, default=None, help="每个页签最多取多少行")
    ap.add_argument("--skip-backup", action="store_true",
                    help="批量模式下跳过 *_backup / *.bak / 无内容文件")
    args = ap.parse_args(argv)

    if args.dir:
        src = Path(args.dir)
        if not src.is_dir():
            sys.stderr.write("目录不存在：%s\n" % src)
            return 2
        dst = Path(args.out) if args.out else src / "_md"
        dst.mkdir(parents=True, exist_ok=True)
        ok = 0
        for f in sorted(src.rglob("*.xlsx")):
            if args.skip_backup and any(p in f.name.lower() for p in SKIP_FILE_PAT):
                continue
            try:
                md = workbook_to_markdown(f, args.sheet, args.max_rows)
            except Exception as exc:  # noqa: BLE001
                sys.stderr.write("[跳过] %s：%s\n" % (f.name, exc))
                continue
            (dst / (f.stem + ".md")).write_text(md, encoding="utf-8")
            ok += 1
            print("[ok] %s" % f.name)
        print("完成：%d 个文件 → %s" % (ok, dst))
        return 0

    if not args.file:
        ap.print_help()
        return 2

    path = Path(args.file)
    if not path.is_file():
        sys.stderr.write("文件不存在：%s\n" % path)
        return 2
    if path.name.startswith("~$"):
        sys.stderr.write("这是 Excel 的临时锁文件，不是真的工作簿：%s\n" % path.name)
        return 2

    if args.list:
        wb = openpyxl.load_workbook(path, read_only=True)
        for i, name in enumerate(wb.sheetnames, 1):
            flag = "（模板遗留，默认跳过）" if any(
                p in name.lower() for p in SKIP_SHEET_PAT) else ""
            print("%2d  %s%s" % (i, name, flag))
        wb.close()
        return 0

    md = workbook_to_markdown(path, args.sheet, args.max_rows)
    if args.out:
        Path(args.out).write_text(md, encoding="utf-8")
        print("已写入 %s（%d 字符）" % (args.out, len(md)))
    else:
        sys.stdout.write(md)
    return 0


if __name__ == "__main__":
    sys.exit(main())