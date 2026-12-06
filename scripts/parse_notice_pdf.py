# -*- coding: utf-8 -*-
"""通用版：把政府公示 PDF 附件里的名单表格解析成 Excel
用法：python parse_notice_pdf.py <pdf路径> [输出xlsx] [公示原文URL]
特点：列名取自 PDF 表头，不硬编码字段；适配同版式不同字段的公示

已知边界：扫描件（图片型 PDF，无文本层）无法处理，需 OCR；本脚本未包含 OCR。
"""
import os
import re
import sys
from datetime import datetime

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


def clean(c):
    return re.sub(r"\s+", "", str(c)) if c is not None else ""


def is_header(cells):
    """表头判定：第一列不是纯数字，且该行至少有 2 个非空单元格。

    早期写法要求表头必须出现「编号 / 日期 / 类型」，遇到「序号 / 申报单位 /
    名称」这类表头会漏判，导致列名丢失、输出成「列1 / 列2」。
    现在按结构判断，不按词判断。（2026-12-07 由广州市科技局公示实测发现并修复）
    """
    if not cells:
        return False
    if cells[0].isdigit():
        return False
    return sum(1 for c in cells if c) >= 2


def parse_pdf(path):
    pages, header, rows = 0, None, []
    with pdfplumber.open(path) as pdf:
        pages = len(pdf.pages)
        for pg in pdf.pages:
            for table in pg.extract_tables() or []:
                for raw in table:
                    cells = [clean(c) for c in raw]
                    if not any(cells):
                        continue
                    if header is None and is_header(cells):
                        header = cells
                        continue
                    if not cells[0].isdigit():
                        continue
                    rows.append(cells)
    return pages, header or [], rows


def build(pdf_path, out_path, source_url=""):
    pages, header, rows = parse_pdf(pdf_path)
    if not rows:
        print("没有解析到数据行:", pdf_path)
        return 1
    ncol = max(len(header), max(len(r) for r in rows))
    header = (header + [f"列{i+1}" for i in range(ncol)])[:ncol] if header else [f"列{i+1}" for i in range(ncol)]

    wb = Workbook()
    ws = wb.active
    ws.title = "名单"
    ws.append(header)
    fill = PatternFill("solid", fgColor="1F4E79")
    for c in range(1, ncol + 1):
        cell = ws.cell(row=1, column=c)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center")
    for r in rows:
        ws.append((r + [""] * ncol)[:ncol])
    for i, h in enumerate(header, 1):
        w = 8
        if "名称" in h:
            w = 40
        elif "编号" in h:
            w = 20
        elif "地" in h or "日期" in h:
            w = 16
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(ncol)}{ws.max_row}"
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")

    meta = wb.create_sheet("来源与说明")
    for k, v in [
        ("附件文件", os.path.basename(pdf_path)),
        ("PDF 页数", pages),
        ("本表记录数", len(rows)),
        ("字段来源", "取自 PDF 表头，未硬编码"),
        ("公示原文", source_url or "（未提供）"),
        ("解析方式", "pdfplumber 表格提取，已去除单元格内换行"),
        ("采集/解析时间", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("", ""),
        ("【已做到】", "附件内名单结构化，字段与 PDF 表头一致"),
        ("【需人工核对】", "原 PDF 排版异常处需抽查；未做企业名称与工商登记一致性校验"),
        ("【不适用】", "扫描件（图片型 PDF）无文本层，本脚本不能处理"),
        ("【数据性质】", "政府公开公示信息，非个人信息"),
        ("【使用限制】", "公开可访问不等于可无限制再发布，请自行核对原站条款"),
    ]:
        meta.append([k, v])
    meta.column_dimensions["A"].width = 18
    meta.column_dimensions["B"].width = 74
    for row in meta.iter_rows(min_row=1):
        row[0].font = Font(bold=True)
        row[1].alignment = Alignment(wrap_text=True, vertical="top")

    wb.save(out_path)
    print(f"OK 文件={os.path.basename(pdf_path)} 页={pages} 行={len(rows)} 列={ncol}")
    print("  表头:", header)
    print(f"  输出: {out_path}")
    return 0


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("用法: parse_notice_pdf.py <pdf> [out.xlsx] [源URL]")
        sys.exit(2)
    p = sys.argv[1]
    o = sys.argv[2] if len(sys.argv) > 2 else os.path.splitext(p)[0] + "_解析.xlsx"
    u = sys.argv[3] if len(sys.argv) > 3 else ""
    sys.exit(build(p, o, u))
