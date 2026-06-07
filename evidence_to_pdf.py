#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
证据分析报告 / 卷宗生成器  evidence_to_pdf.py
================================================

从 evidence.json 生成一份 PDF：
  封面 → 证据总览表 → 按分类分章 → 每条证据分节（元信息/标签/缺陷/争点/关键认定/行号脚注）
若某条证据填了 files，则在该条下附原件扫描件（整页插图）。

evidence.json 结构（本工具兼容）::

    {
      "title": "证据材料清单",
      "subtitle": "Case No. (20XX) X-Court-No.XX …",
      "evidence": [
        {
          "category": "一、……",
          "description": "……",
          "items": [
            {
              "id": "E-A01",
              "name": "现场检查照片",
              "source": "被告（被申请人）",
              "type": "视听资料……",
              "status": "已提交（复印件）",
              "defect": "1. ……；2. ……；3. ……",   // 自动按 1. 2. 3. 拆条
              "issue": "……",                          // 可选
              "key_finding": "……",                    // 可选
              "ref_v7": "第29, 37…行",                 // 脚注灰字
              "cited_in_penalty": true,                // 标签
              "files": ["E-A01现场照片.pdf"],          // 可选；有则附原件
              "as_image": true,                        // 可选，默认 true
              "pages": "1-"                            // 可选
            }
          ]
        }
      ]
    }

用法::

    uv run --with fpdf2 --with pdf2image python evidence_to_pdf.py evidence.json \
        --evidence-dir ./证据原件 --output 证据分析报告.pdf

依赖：fpdf2（必需）；pdf2image + poppler（仅在某条带 files 且为 PDF 时需要）。
本脚本复用 law_to_pdf.py 的字体/图片/清洗等底层，请与 law_to_pdf.py 放同一目录。
"""

import argparse
import json
import os
import re
import sys
from datetime import date

# 复用 law_to_pdf 的底层组件
try:
    from law_to_pdf import (prepare_font, _clean_text, _parse_page_spec,
                            _pdf_pages_to_images, _render_images)
except ImportError:
    print("错误：需与 law_to_pdf.py 放在同一目录（本脚本复用其字体/图片等底层）。",
          file=sys.stderr)
    sys.exit(1)

__version__ = "evidence 0.13"

# 颜色
NAVY = (12, 35, 64)
ACCENT = (31, 58, 95)
GREY = (110, 110, 110)
META_GREY = (90, 90, 90)
CITE_BG = (224, 235, 224)      # 被处罚援引：绿底
CITE_FG = (20, 90, 40)
NOCITE_BG = (238, 238, 238)
DEFECT_RED = (150, 30, 30)
HEAD_BG = (224, 231, 240)


# ----------------------------------------------------------------------------
# 1. 读取与归一
# ----------------------------------------------------------------------------
def load_evidence(path):
    """读取证据 JSON，自动识别两种结构：
      - 分析报告型：顶层 'evidence' 数组，分类含 'items'，条目带 defect/issue/status…
      - 卷宗型：     顶层 'spec' 数组，分类含 'evidences'，条目带 desc + txt/pdf 源
    返回 (kind, title, subtitle, groups)。kind ∈ {'report','dossier'}。"""
    with open(path, encoding="utf-8-sig") as f:
        data = json.load(f)
    if not isinstance(data, dict):
        raise ValueError("证据 JSON 顶层必须是对象")
    title = data.get("title", "证据材料")
    subtitle = data.get("subtitle", "")
    if "evidence" in data and isinstance(data["evidence"], list):
        return "report", title, subtitle, data["evidence"]
    if "spec" in data and isinstance(data["spec"], list):
        return "dossier", title, subtitle, data["spec"]
    raise ValueError("无法识别：需含 'evidence' 数组（分析报告）或 'spec' 数组（卷宗）")


def split_defect(text):
    """把『1. … ；2. … ；3. …』这种一段含编号的长文拆成多条。
    只在『数字.』编号处断开；分号保留在条内（避免把并列分句切碎）。
    没有编号则原样返回单条。"""
    if not text:
        return []
    t = text.strip()
    # 在 “数字.” 或 “数字、” 编号处切分（编号需在句首或紧跟分隔符）
    parts = re.split(r"(?:^|(?<=[；;。\s]))(\d+)[.、](?=\s*\S)", t)
    # re.split 带捕获组会把编号也放进结果，重组成 [编号+内容,…]
    if len(parts) <= 1:
        return [t]
    out = []
    # parts 形如 ['', '1', '内容1；', '2', '内容2；', '3', '内容3']
    i = 1
    lead = parts[0].strip()
    if lead:
        out.append(lead)
    while i < len(parts) - 1:
        num = parts[i]
        body = parts[i + 1].strip().rstrip("；;")
        out.append(f"{num}. {body}")
        i += 2
    return out or [t]


# ----------------------------------------------------------------------------
# 2. 原件解析（可选）
# ----------------------------------------------------------------------------
def resolve_files(files, evidence_dir):
    """把 files 列表解析成可用的绝对路径列表（保序，跳过不存在的）。"""
    out = []
    for fn in (files or []):
        p = fn if os.path.isabs(fn) else os.path.join(evidence_dir or ".", fn)
        if os.path.isfile(p):
            out.append(p)
        else:
            print(f"  · 原件缺失，跳过：{p}", file=sys.stderr)
    return out


_IMG_EXT = (".png", ".jpg", ".jpeg", ".webp", ".gif", ".bmp")


def load_originals(files, evidence_dir, pages=None):
    """把某条证据的 files 解析成图片列表 [{path,w,h}]（PDF→转图，图片→直接量尺寸）。
    需要 pdf2image（PDF）/ Pillow（图片）。返回 [] 表示无原件或无法处理。"""
    paths = resolve_files(files, evidence_dir)
    if not paths:
        return []
    try:
        from PIL import Image
    except ImportError:
        Image = None
    imgs = []
    for p in paths:
        ext = os.path.splitext(p)[1].lower()
        if ext == ".pdf":
            got = _pdf_pages_to_images(p, pages)
            if got:
                imgs.extend(got)
        elif ext in _IMG_EXT:
            if Image is not None:
                with Image.open(p) as im:
                    imgs.append({"path": p, "w": im.width, "h": im.height})
            else:
                imgs.append({"path": p, "w": 1000, "h": 1400})
        else:
            print(f"  · 不支持的原件类型，跳过：{p}", file=sys.stderr)
    return imgs


# ----------------------------------------------------------------------------
# 3. PDF 构建（两遍式：先渲分节记录页码，再回填总览表）
# ----------------------------------------------------------------------------
def build(out_path, title, subtitle, groups, evidence_dir, font_path):
    from fpdf import FPDF
    from fpdf.fonts import FontFace
    from fpdf.enums import Align

    FONT = "CJK"

    class PDF(FPDF):
        def footer(self):
            self.set_y(-14)
            self.set_font(FONT, size=8)
            self.set_text_color(*GREY)
            self.cell(0, 8, f"— {self.page_no()} —", align="C")

    pdf = PDF(format="A4")
    pdf.add_font(FONT, "", font_path)
    pdf.set_title(title)
    pdf.set_auto_page_break(True, margin=18)
    pdf.set_margins(20, 18, 18)
    epw = pdf.epw

    def block(s, size, color, h, align="L", indent=0, lead="", fill=None,
              top=0, bottom=0, bold_box=False):
        if top:
            pdf.ln(top)
        if fill:
            pdf.set_fill_color(*fill)
        pdf.set_font(FONT, size=size)
        pdf.set_text_color(*color)
        pdf.set_x(pdf.l_margin + indent)
        pdf.multi_cell(epw - indent, h, _clean_text(lead + s), align=align,
                       fill=bool(fill), new_x="LMARGIN", new_y="NEXT",
                       wrapmode="CHAR")
        if bottom:
            pdf.ln(bottom)

    def label_chip(text, fg, bg):
        pdf.set_font(FONT, size=8.5)
        w = pdf.get_string_width(text) + 6
        pdf.set_fill_color(*bg)
        pdf.set_text_color(*fg)
        pdf.cell(w, 6, text, fill=True, align="C", new_x="RIGHT", new_y="TOP")
        pdf.ln(7)

    # 全局编号 + 页码记录
    # 第一遍真正渲染正文，记录每条证据的起始页；总览表用占位回填。
    overview_rows = []   # (证据N, id, name, type, status, cited, page)
    counter = {"n": 0}

    # ---------- 封面 ----------
    pdf.add_page()
    pdf.ln(60)
    block(title, 25, ACCENT, 13, align="C")
    if subtitle:
        pdf.ln(2)
        block(subtitle, 12, GREY, 8, align="C")
    pdf.ln(3)
    block(f"生成日期：{date.today():%Y 年 %m 月 %d 日}", 10, GREY, 7, align="C")

    # ---------- 总览表占位 ----------
    pdf.add_page()
    pdf.start_section("证据总览表", level=0)

    def render_overview(pdf_, outline):
        pdf_.set_font(FONT, size=15)
        pdf_.set_text_color(*ACCENT)
        pdf_.cell(0, 11, "证据总览表", new_x="LMARGIN", new_y="NEXT")
        pdf_.ln(2)
        cols = [("编号", 9, True), ("原始号", 12, True), ("证据名称", 34, False),
                ("证据种类", 20, False), ("状态", 18, False),
                ("被处罚\n援引", 9, True), ("页", 8, True)]
        head_style = FontFace(color=NAVY, fill_color=HEAD_BG)
        pdf_.set_font(FONT, size=8)
        with pdf_.table(col_widths=[c[1] for c in cols], text_align="LEFT",
                        line_height=4.6, first_row_as_headings=True,
                        headings_style=head_style, repeat_headings=1,
                        borders_layout="ALL") as table:
            pdf_.set_text_color(*NAVY)
            hr = table.row()
            for t, _w, _c in cols:
                hr.cell(t.replace("\n", " "))
            pdf_.set_text_color(20, 20, 20)
            for row in overview_rows:
                tr = table.row()
                vals = [f"证据{row[0]}", row[1], row[2], row[3], row[4],
                        "✓" if row[5] else "—", str(row[6])]
                for (t, _w, c), v in zip(cols, vals):
                    tr.cell(_clean_text(v), align=Align.C if c else Align.L)

    pdf.insert_toc_placeholder(render_overview, allow_extra_pages=True)

    # ---------- 正文：分类章 + 证据分节 ----------
    for g in groups:
        pdf.add_page()
        cat = g.get("category", "")
        pdf.start_section(cat, level=0)
        block(cat, 16, ACCENT, 10)
        if g.get("description"):
            block(g["description"], 9.5, GREY, 6, bottom=1)
        pdf.set_draw_color(*ACCENT)
        pdf.set_line_width(1.0)
        y = pdf.get_y()
        pdf.line(pdf.l_margin, y, pdf.l_margin + epw, y)
        pdf.ln(2)

        items = g.get("items", [])
        for it in items:
            counter["n"] += 1
            n = counter["n"]
            # 每条证据强制另起一页（分类下第一条紧随章标题，不另起）
            if it is not items[0]:
                pdf.add_page()
            start_page = pdf.page_no()

            head = f"证据{n} · {it.get('id','')} {it.get('name','')}".strip()
            pdf.start_section(head, level=1)
            block(head, 12.5, NAVY, 8, top=2)

            meta = " · ".join(x for x in [
                f"来源：{it.get('source','')}" if it.get("source") else "",
                f"种类：{it.get('type','')}" if it.get("type") else "",
                f"状态：{it.get('status','')}" if it.get("status") else "",
            ] if x)
            if meta:
                block(meta, 9.5, META_GREY, 6, bottom=1)

            cited = it.get("cited_in_penalty")
            if cited is True:
                label_chip("被处罚决定援引", CITE_FG, CITE_BG)
            elif cited is False:
                label_chip("未被处罚决定援引", (90, 90, 90), NOCITE_BG)

            if it.get("defect"):
                block("缺陷 / 质证意见：", 10.5, DEFECT_RED, 6, top=1)
                for piece in split_defect(it["defect"]):
                    block(piece, 10, (30, 30, 30), 6, indent=6)

            if it.get("issue"):
                block("争点：", 10.5, ACCENT, 6, top=1)
                block(it["issue"], 10, (30, 30, 30), 6, indent=6)

            if it.get("key_finding"):
                block("关键认定：", 10.5, ACCENT, 6, top=1)
                block(it["key_finding"], 10, (30, 30, 30), 6, indent=6)

            if it.get("ref_v7"):
                block(f"引用：{it['ref_v7']}", 8.5, GREY, 5, top=1)

            # 原件（可选）
            files = it.get("files")
            if files:
                imgs = load_originals(files, evidence_dir, it.get("pages"))
                if imgs:
                    block("证据原件：", 10, ACCENT, 6, top=1)
                    _render_images(pdf, imgs)

            overview_rows.append((n, it.get("id", ""), it.get("name", ""),
                                  it.get("type", ""), it.get("status", ""),
                                  bool(cited), start_page))

    pdf.output(out_path)
    return counter["n"]


# ----------------------------------------------------------------------------
# 3b. 卷宗型（spec/evidences，带 txt/pdf 正文）
# ----------------------------------------------------------------------------
def read_txt(path):
    """读取纯文本证据正文。多种编码兜底。返回字符串或 None。"""
    for enc in ("utf-8-sig", "utf-8", "gb18030", "gbk"):
        try:
            with open(path, encoding=enc) as f:
                return f.read()
        except UnicodeDecodeError:
            continue
        except OSError:
            return None
    return None


def read_docx(path):
    """提取 .docx 段落文字（含表格单元格）。需 python-docx。返回字符串或 None。"""
    try:
        from docx import Document
    except ImportError:
        print("  · 读 .docx 需要 python-docx（pip install python-docx）",
              file=sys.stderr)
        return None
    try:
        doc = Document(path)
    except Exception as e:  # noqa: BLE001
        print(f"  · 解析 docx 失败：{path}（{e}）", file=sys.stderr)
        return None
    lines = [p.text for p in doc.paragraphs]
    # 顺带把表格内容也抽出来
    for tbl in doc.tables:
        for row in tbl.rows:
            cells = [c.text.strip() for c in row.cells]
            if any(cells):
                lines.append("\t".join(cells))
    return "\n".join(lines)


def read_textfile(path):
    """按扩展名读取文本：.docx 走 python-docx，其余按纯文本。"""
    if path and path.lower().endswith(".docx"):
        return read_docx(path)
    return read_txt(path)


def _natural_key(s):
    """自然排序键：把字符串里的数字段当整数比较，使 '2-' < '10-'。"""
    return [int(t) if t.isdigit() else t.lower()
            for t in re.split(r"(\d+)", s)]


def _lastnum_key(s):
    """按文件名中最后一个数字排序（次序在前缀、主序号在后缀时用）。"""
    nums = re.findall(r"\d+", s)
    return (int(nums[-1]) if nums else 0, s.lower())


def _firstnum_key(s):
    """按文件名中第一个数字排序。"""
    nums = re.findall(r"\d+", s)
    return (int(nums[0]) if nums else 0, s.lower())


def _afterdash_key(s):
    """按第一个 '-' 之后的数字排序（你的目录统一规律：- 后面是主序号）。
    无 '-' 或无数字时回退到自然序。"""
    after = s.split("-", 1)[1] if "-" in s else s
    m = re.search(r"\d+", after)
    return (0, int(m.group()), s.lower()) if m else (1, 0, s.lower())


def _sort_files(files, dir_path, sort):
    if sort == "afterdash":
        files.sort(key=_afterdash_key)
    elif sort == "name":
        files.sort()
    elif sort == "lastnum":
        files.sort(key=_lastnum_key)
    elif sort == "firstnum":
        files.sort(key=_firstnum_key)
    elif sort == "mtime":
        files.sort(key=lambda f: os.path.getmtime(os.path.join(dir_path, f)))
    else:  # natural
        files.sort(key=_natural_key)
    return files


def collect_dir(dir_path, exts, sort="afterdash"):
    """收集目录下指定扩展名的文件并排序，返回绝对路径列表。
    sort: 'afterdash'（默认，按第一个 '-' 之后的数字，如 0-149→149）、
          'natural'、'name'（ls 序）、'lastnum'、'firstnum'、'mtime'。"""
    if not dir_path or not os.path.isdir(dir_path):
        return []
    fs = [f for f in os.listdir(dir_path)
          if os.path.splitext(f)[1].lower() in exts]
    _sort_files(fs, dir_path, sort)
    return [os.path.join(dir_path, f) for f in fs]


def collect_pdf_dir(dir_path, sort="afterdash"):
    """收集目录下所有 PDF（排序见 collect_dir）。"""
    return collect_dir(dir_path, (".pdf",), sort)


def collect_img_dir(dir_path, sort="afterdash"):
    """收集目录下所有图片（排序见 collect_dir）。"""
    return collect_dir(dir_path, _IMG_EXT, sort)


def write_directory_docx(out_path, title, subtitle, rows, party=""):
    """生成「证据目录及说明」docx，套用上传模板的版式：
    抬头标题 → 诉讼地位/名称 → 5列表格(序号/证据名称/证明内容/页码/备注)
    → 复印件注脚 + 签名/时间。rows 为 build_dossier 返回的字典列表。"""
    try:
        from docx import Document
        from docx.shared import Pt, Cm
        from docx.oxml.ns import qn
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.enum.table import WD_TABLE_ALIGNMENT
    except ImportError:
        print("  · 生成 docx 目录需要 python-docx（pip install python-docx）",
              file=sys.stderr)
        return False

    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "宋体"
    style.font.size = Pt(10.5)
    try:
        style.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    except Exception:  # noqa: BLE001
        pass

    h = doc.add_paragraph()
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = h.add_run(title or "证据目录及说明")
    run.bold = True
    run.font.size = Pt(15)
    if subtitle:
        sub = doc.add_paragraph()
        sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
        sub.add_run(subtitle).font.size = Pt(10.5)
    doc.add_paragraph("")

    doc.add_paragraph("提交人诉讼地位：□原告（申请人）　□被告（被申请人）　□第三人")
    doc.add_paragraph(f"名称/姓名：{party}")
    doc.add_paragraph("")

    headers = ["序号", "证据名称", "证明内容", "页码", "备注"]
    # 列宽（cm）：页码、备注缩小，空间让给名称/证明内容。总宽约 16.5cm（A4 版心）
    col_w = [Cm(1.2), Cm(5.7), Cm(7.2), Cm(1.2), Cm(1.2)]
    table = doc.add_table(rows=1, cols=5)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    table.allow_autofit = False
    hdr = table.rows[0].cells
    for i, t in enumerate(headers):
        hdr[i].width = col_w[i]
        p = hdr[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(t)
        r.bold = True
    for r in rows:
        cells = table.add_row().cells
        cells[0].text = str(r["n"])
        cells[1].text = _clean_text(r["label"])
        cells[2].text = _clean_text(r.get("desc", "") or "")
        cells[3].text = r["page"]
        cells[4].text = _clean_text(r.get("note", "") or "")
        for i in range(5):
            cells[i].width = col_w[i]
        cells[0].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        cells[3].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph("")
    doc.add_paragraph("注：以上证据均为复印件（原件请特别注明，未填写完时可用续页）。")
    doc.add_paragraph("提交人签名及电话：　　　　　　　　　　　　　签收人：")
    doc.add_paragraph("提交时间：　　　　　　　　　　　　　　　　　签收时间：")

    doc.save(out_path)
    return True


def build_dossier(out_path, title, subtitle, groups, base_dir, font_path,
                  body_mode="image"):
    """卷宗型：每条证据 = 标题 + 说明 + 正文（txt 文字 / pdf 图片）。
    body_mode: 'txt' 优先文字，'image' 优先把 pdf 整页插图。"""
    from fpdf import FPDF
    from fpdf.fonts import FontFace
    from fpdf.enums import Align

    FONT = "CJK"

    class PDF(FPDF):
        def footer(self):
            self.set_y(-14)
            self.set_font(FONT, size=8)
            self.set_text_color(*GREY)
            self.cell(0, 8, f"— {self.page_no()} —", align="C")

    pdf = PDF(format="A4")
    pdf.add_font(FONT, "", font_path)
    pdf.set_title(title)
    pdf.set_auto_page_break(True, margin=18)
    pdf.set_margins(20, 18, 18)
    epw = pdf.epw

    def block(s, size, color, h, align="L", indent=0, lead="", top=0, bottom=0):
        if top:
            pdf.ln(top)
        pdf.set_font(FONT, size=size)
        pdf.set_text_color(*color)
        pdf.set_x(pdf.l_margin + indent)
        pdf.multi_cell(epw - indent, h, _clean_text(lead + s), align=align,
                       new_x="LMARGIN", new_y="NEXT", wrapmode="CHAR")
        if bottom:
            pdf.ln(bottom)

    overview_rows = []   # (证据N, label, 来源类型, 起始页)
    counter = {"n": 0}
    missing_files = []   # (n, label, kind, path)
    no_body = []         # (n, label)

    def resolve(p):
        if not p:
            return None
        return p if os.path.isabs(p) else os.path.join(base_dir or ".", p)

    # 封面
    pdf.add_page()
    pdf.ln(60)
    block(title, 25, ACCENT, 13, align="C")
    if subtitle:
        pdf.ln(2)
        block(subtitle, 12, GREY, 8, align="C")
    pdf.ln(3)
    block(f"生成日期：{date.today():%Y 年 %m 月 %d 日}", 10, GREY, 7, align="C")

    # 总览表占位
    pdf.add_page()
    pdf.start_section("证据目录", level=0)

    def render_overview(pdf_, outline):
        pdf_.set_font(FONT, size=15)
        pdf_.set_text_color(*ACCENT)
        pdf_.cell(0, 11, "证据目录", new_x="LMARGIN", new_y="NEXT")
        pdf_.ln(2)
        cols = [("编号", 10, True), ("证据名称", 66, False), ("页", 10, True)]
        head_style = FontFace(color=NAVY, fill_color=HEAD_BG)
        pdf_.set_font(FONT, size=8.5)
        with pdf_.table(col_widths=[c[1] for c in cols], text_align="LEFT",
                        line_height=4.8, first_row_as_headings=True,
                        headings_style=head_style, repeat_headings=1,
                        borders_layout="ALL") as table:
            pdf_.set_text_color(*NAVY)
            hr = table.row()
            for t, _w, _c in cols:
                hr.cell(t)
            pdf_.set_text_color(20, 20, 20)
            for r in overview_rows:
                tr = table.row()
                vals = [f"证据{r['n']}", r["label"], r["page"]]
                for (t, _w, c), v in zip(cols, vals):
                    tr.cell(_clean_text(v), align=Align.C if c else Align.L)

    pdf.insert_toc_placeholder(render_overview, allow_extra_pages=True)

    # 正文
    for g in groups:
        pdf.add_page()
        cat = g.get("category", "")
        pdf.start_section(cat, level=0)
        block(cat, 16, ACCENT, 10)
        pdf.set_draw_color(*ACCENT)
        pdf.set_line_width(1.0)
        y = pdf.get_y()
        pdf.line(pdf.l_margin, y, pdf.l_margin + epw, y)
        pdf.ln(2)

        evs = g.get("evidences", []) or g.get("items", [])
        for ev in evs:
            counter["n"] += 1
            n = counter["n"]
            if ev is not evs[0]:
                pdf.add_page()
            start_page = pdf.page_no()

            label = ev.get("label", ev.get("name", ""))
            head = f"证据{n} · {label}"
            pdf.start_section(head, level=1)
            block(head, 12.5, NAVY, 8, top=2)
            if ev.get("desc"):
                block(ev["desc"], 9.5, META_GREY, 6, bottom=1)

            # 文本类来源：txt 或 docx（统一当“文字正文”）。docx 字段优先，
            # 否则若 txt 字段本身指向 .docx 也能正确处理。
            raw_txt = ev.get("docx") or ev.get("txt")
            raw_pdf = ev.get("pdf")
            raw_pdfdir = ev.get("pdf_dir") or ev.get("pdfdir")
            raw_jpgdir = ev.get("jpg_dir") or ev.get("image_dir") or ev.get("img_dir")
            # jpg/image 字段：可为字符串或字符串数组
            raw_jpg = ev.get("jpg") or ev.get("image") or ev.get("images")
            jpg_list = ([raw_jpg] if isinstance(raw_jpg, str)
                        else list(raw_jpg) if raw_jpg else [])

            txt_path = resolve(raw_txt)
            pdf_path = resolve(raw_pdf)
            pdfdir_path = resolve(raw_pdfdir)
            jpgdir_path = resolve(raw_jpgdir)
            jpg_paths = [resolve(j) for j in jpg_list]
            src_tag = "—"
            note = ""
            txt_kind = "docx" if (txt_path and txt_path.lower().endswith(".docx")) else "txt"

            txt_exists = bool(txt_path) and os.path.isfile(txt_path)
            pdf_exists = bool(pdf_path) and os.path.isfile(pdf_path)
            pdfdir_files = collect_pdf_dir(pdfdir_path,
                                           ev.get("dir_sort", "afterdash"))
            jpgdir_files = collect_img_dir(jpgdir_path,
                                           ev.get("dir_sort", "afterdash"))
            # 手写数组在前、目录收集在后，合并去重
            jpg_exists = [p for p in jpg_paths if p and os.path.isfile(p)]
            for p in jpgdir_files:
                if p not in jpg_exists:
                    jpg_exists.append(p)
            if raw_txt and not txt_exists:
                missing_files.append((n, label, txt_kind, raw_txt))
            if raw_pdf and not pdf_exists:
                missing_files.append((n, label, "pdf", raw_pdf))
            if raw_pdfdir and not pdfdir_files:
                missing_files.append((n, label, "pdf_dir", raw_pdfdir))
            if raw_jpgdir and not jpgdir_files:
                missing_files.append((n, label, "jpg_dir", raw_jpgdir))
            for orig, rp in zip(jpg_list, jpg_paths):
                if not (rp and os.path.isfile(rp)):
                    missing_files.append((n, label, "jpg", orig))

            def put_txt():
                body = read_textfile(txt_path) if txt_exists else None
                if body and body.strip():
                    block("【正文】", 10, ACCENT, 6, top=1)
                    for para in body.splitlines():
                        para = para.rstrip()
                        if para.strip():
                            block(para, 10, (30, 30, 30), 5.6)
                        else:
                            pdf.ln(2)
                    return len(body)
                return None

            def put_pdf():
                imgs = _pdf_pages_to_images(pdf_path, ev.get("pages"))
                if imgs:
                    block("【正文（原件影印）】", 10, ACCENT, 6, top=1)
                    _render_images(pdf, imgs)
                    return len(imgs)
                return None

            def put_pdf_dir():
                # 目录下多个 PDF，按自然序依次整页影印拼接
                all_imgs, n_pdf_ok = [], 0
                for fp in pdfdir_files:
                    got = _pdf_pages_to_images(fp, ev.get("pages"))
                    if got:
                        all_imgs.extend(got)
                        n_pdf_ok += 1
                if all_imgs:
                    block(f"【正文（原件影印 · {n_pdf_ok} 个分册）】",
                          10, ACCENT, 6, top=1)
                    _render_images(pdf, all_imgs)
                    return (n_pdf_ok, len(all_imgs))
                return None

            def put_jpg():
                imgs = []
                try:
                    from PIL import Image
                    for p in jpg_exists:
                        with Image.open(p) as im:
                            imgs.append({"path": p, "w": im.width, "h": im.height})
                except ImportError:
                    imgs = [{"path": p, "w": 1000, "h": 1400} for p in jpg_exists]
                if imgs:
                    block("【正文（图片原件）】", 10, ACCENT, 6, top=1)
                    _render_images(pdf, imgs)
                    return len(imgs)
                return None

            # 取材优先级：PDF → PDF目录 → JPG → TXT（body_mode=txt 时 TXT 最前）
            order = (["txt", "pdf", "pdf_dir", "jpg"] if body_mode == "txt"
                     else ["pdf", "pdf_dir", "jpg", "txt"])
            done = False
            for src in order:
                if src == "pdf" and pdf_exists:
                    k = put_pdf()
                    if k:
                        src_tag, note, done = f"PDF图×{k}", f"PDF影印 {k} 页", True
                        break
                elif src == "pdf_dir" and pdfdir_files:
                    r = put_pdf_dir()
                    if r:
                        nf, npg = r
                        src_tag = f"PDF目录×{nf}"
                        note = f"PDF目录影印 {nf} 个分册 / {npg} 页"
                        done = True
                        break
                elif src == "jpg" and jpg_exists:
                    k = put_jpg()
                    if k:
                        src_tag, note, done = f"JPG×{k}", f"图片原件 {k} 张", True
                        break
                elif src == "txt" and txt_exists:
                    k = put_txt()
                    if k is not None:
                        tagname = "DOCX" if txt_kind == "docx" else "TXT"
                        src_tag, note, done = tagname, f"{tagname} {k} 字", True
                        break
            if not done:
                # 全部失败/不存在
                spec_any = bool(raw_txt or raw_pdf or raw_pdfdir or jpg_list)
                if pdf_exists and not jpg_exists and not txt_exists and not pdfdir_files:
                    note = "PDF转图失败（缺pdf2image/poppler？）且无其它来源"
                elif not spec_any:
                    note = "未指定 txt/docx/pdf/pdf_dir/jpg"
                else:
                    note = "指定的 txt/pdf/jpg 均不可用"
                block("注意：未读到正文。请确认路径，或在本机运行以读取。",
                      10, DEFECT_RED, 6, top=1)
                no_body.append((n, label))

            mark = "√" if done else "缺"
            print(f"  [{mark}] 证据{n} {label[:28]}  → {note or src_tag}")

            end_page = pdf.page_no()
            pg = (str(start_page) if end_page <= start_page
                  else f"{start_page}–{end_page}")
            overview_rows.append({"n": n, "label": label, "src": src_tag,
                                  "start": start_page, "end": end_page,
                                  "page": pg, "desc": ev.get("desc", ""),
                                  "note": ev.get("note", "")})

    pdf.output(out_path)
    # 汇总
    if missing_files:
        print("\n以下文件路径不存在：")
        for n, label, kind, p in missing_files:
            print(f"  · 证据{n} {label[:24]} 的 {kind}：{p}")
    if no_body:
        print("\n以下证据未能附上正文（无可用 txt/pdf）：")
        for n, label in no_body:
            print(f"  · 证据{n} {label[:30]}")
    return counter["n"], overview_rows


# ----------------------------------------------------------------------------
# 4. CLI
# ----------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description="从证据 JSON 生成分析报告/卷宗 PDF")
    ap.add_argument("evidence_json", nargs="?", default="evidence.json",
                    help="证据 JSON（位置参数；默认 ./evidence.json）")
    ap.add_argument("--evidence-dir", default=None,
                    help="原件/正文文件相对路径基准目录")
    ap.add_argument("--output", default="证据分析报告.pdf", help="输出 PDF 路径")
    ap.add_argument("--title", default=None, help="封面标题（覆盖 JSON）")
    ap.add_argument("--subtitle", default=None, help="封面副标题（覆盖 JSON）")
    ap.add_argument("--font", default=None, help="指定中文 TTF/OTF/TTC 字体路径")
    ap.add_argument("--body", choices=["txt", "image"], default="image",
                    help="卷宗型正文优先：image=PDF整页影印优先（默认），txt=文字优先")
    ap.add_argument("--dir-docx", default=None,
                    help="另存证据目录 docx 路径（默认与 PDF 同名 .目录.docx；--no-dir-docx 关闭）")
    ap.add_argument("--no-dir-docx", action="store_true",
                    help="不生成 docx 证据目录")
    ap.add_argument("--party", default="", help="docx 目录里的「名称/姓名」")
    args = ap.parse_args()

    print(f"evidence_to_pdf {__version__}")
    if not os.path.isfile(args.evidence_json):
        print(f"错误：找不到 {args.evidence_json}", file=sys.stderr)
        sys.exit(1)
    try:
        kind, title, subtitle, groups = load_evidence(args.evidence_json)
    except Exception as e:  # noqa: BLE001
        print(f"错误：解析失败（{e}）", file=sys.stderr)
        sys.exit(1)
    title = args.title or title
    subtitle = args.subtitle if args.subtitle is not None else subtitle

    n_items = sum(len(g.get("items", g.get("evidences", []))) for g in groups)
    print(f"读取证据：{args.evidence_json}（{'分析报告' if kind=='report' else '卷宗'}型）")
    print(f"  {len(groups)} 个分类，{n_items} 条证据")

    font_path, _tmp = prepare_font(args.font)
    if not font_path:
        print("错误：找不到可用中文字体，请用 --font 指定。", file=sys.stderr)
        sys.exit(1)
    print(f"  字体：{font_path}")

    print(f"生成 PDF：{args.output}")
    rows = None
    if kind == "report":
        total = build(args.output, title, subtitle, groups,
                      args.evidence_dir, font_path)
    else:
        total, rows = build_dossier(args.output, title, subtitle, groups,
                                    args.evidence_dir, font_path,
                                    body_mode=args.body)
    print(f"完成 ✅  共 {total} 条证据")

    # 另存 docx 证据目录（卷宗型）
    if rows is not None and not args.no_dir_docx:
        docx_path = args.dir_docx
        if not docx_path:
            base = os.path.splitext(args.output)[0]
            docx_path = base + ".目录.docx"
        ok = write_directory_docx(docx_path, title, subtitle, rows, args.party)
        if ok:
            print(f"生成证据目录：{docx_path}")


if __name__ == "__main__":
    main()
