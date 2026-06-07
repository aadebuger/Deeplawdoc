#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
法律法规条款汇编 PDF 生成器
================================

从 law JSON 语料库（`law-docx-to-json` 输出格式）中抽取指定法律的指定条款，
按「程序法 / 实体法」分类，生成一份带封面、目录、页码、PDF 书签的 PDF。

语料格式（每个法律一个 .json 文件）::

    {
      "name": "中华人民共和国节约能源法",
      "articles": [
        {"arabic_number": 16, "chinese_number": "第十六条",
         "chapter": "...", "section": null, "content": "...第一款\n...第二款"}
      ]
    }

若目录下没有 .json，会回退直接解析 .docx（内置解析器，规则同 law-docx-to-json）。

spec.json 里某条还可直接指定 PDF 页码、整段原样照搬（不拆条，适合目录/清单/
裁量表）::

    {"label": "四川省……裁量实施标准",
     "pdf": "四川省……规定.pdf",   # 相对 --law-dir 或绝对路径
     "pages": "2-3,5"}            # 1-based；支持 "3-8" "15-" "-4" "全部省略=全文"

    # 复杂版式（分栏/表格/目录）抽文字会乱版 → 强制按图片整页插入：
    {"label": "...", "pdf": "xxx.pdf", "pages": "1-", "as_image": true}
    # （as_image 或 mode:"image" 任一即可；需 pdf2image + poppler）

用法::

    uv run --with fpdf2 python law_to_pdf.py
    # 或
    python law_to_pdf.py --law-dir ./law \
                         --output compilation.pdf --subtitle "Case No. (20XX) X-Court-No.XX"

依赖：fpdf2（必需，自带 fontTools）；python-docx（解析 .docx 兜底）；
      pypdf 或 pdfplumber（解析 .pdf 兜底，二选一即可）。一次装齐：
      uv run --with fpdf2 --with python-docx --with pypdf python law_to_pdf.py ...
"""

import argparse
import glob
import json
import os
import re
import sys
import tempfile
from datetime import date
import logging

# pypdf 解析部分 PDF 时会刷大量无害告警（FontBBox 等），静音
logging.getLogger("pypdf").setLevel(logging.ERROR)
for _n in ("pypdf.generic", "pypdf._cmap", "fontTools", "fontTools.ttLib"):
    logging.getLogger(_n).setLevel(logging.ERROR)

__version__ = "0.12"

# ----------------------------------------------------------------------------
# 1. 抽取规格。articles 取值：
#       [10, 34, (50, 2)]  -> 第十条、第三十四条、第五十条(重点第二款)
#       "ALL"              -> 整部法规全文
#    match  : 法律名里必须全部出现的关键词
#    exclude: 法律名里不允许出现的关键词（把"行政诉讼法"和它的"解释"等区分开）
#
#    这只是「内置默认」。实际抽取规格优先从 --spec 指定的 JSON 文件读取
#    （默认同目录下的 spec.json）。JSON 里 (50, 2) 这种「条+款」写成 [50, 2]。
# ----------------------------------------------------------------------------
DEFAULT_SPEC = [
    {
        "category": "一、程序法",
        "laws": [
            {"label": "中华人民共和国行政诉讼法",
             "match": ["行政诉讼法"], "exclude": ["解释", "证据", "适用"],
             "articles": [90, 91, 10, 34, 71]},
            {"label": "最高人民法院关于适用《行政诉讼法》的解释",
             "match": ["适用", "行政诉讼法", "解释"],
             "articles": [90]},
            {"label": "最高人民法院关于行政诉讼证据若干问题的规定",
             "match": ["行政诉讼证据若干问题"],
             "articles": "ALL"},
            {"label": "中华人民共和国行政处罚法",
             "match": ["行政处罚法"], "exclude": ["裁量", "四川"],
             "articles": [4, 16, 58]},
        ],
    },
    {
        "category": "二、实体法",
        "laws": [
            {"label": "中华人民共和国循环经济促进法",
             "match": ["循环经济促进法"],
             "articles": [10, 18, (50, 2)]},
            {"label": "中华人民共和国节约能源法",
             "match": ["节约能源法"],
             "articles": [16, 17, 71]},
            {"label": "中华人民共和国立法法",
             "match": ["立法法"],
             "articles": [92]},
            {"label": "中华人民共和国个人信息保护法",
             "match": ["个人信息保护法"],
             "articles": [10]},
            {"label": "节能监察办法",
             "match": ["节能监察办法"],
             "articles": [2]},
            {"label": "产业结构调整指导目录（2019年本）",
             "match": ["产业结构调整指导目录", "2019"],
             "articles": "ALL"},
            {"label": "产业结构调整指导目录（2024年本）",
             "match": ["产业结构调整指导目录", "2024"],
             "articles": "ALL"},
            {"label": "国务院关于发布实施《促进产业结构调整暂行规定》的决定（国发〔2005〕40号）",
             "match": ["促进产业结构调整暂行规定"],
             "articles": [12]},
            {"label": "四川省发展和改革委员会权责清单（2021年本）",
             "match": ["四川省", "权责清单"],
             "articles": "ALL"},
            {"label": "四川省发展改革系统行政处罚裁量实施标准",
             "match": ["四川省", "裁量"],
             "articles": "ALL"},
        ],
    },
]

ALL_WARN_THRESHOLD = 200
_CN_DIGITS = "零一二三四五六七八九"


def arabic_to_chinese(n: int) -> str:
    if n <= 0:
        return str(n)
    if n < 10:
        return _CN_DIGITS[n]
    if n == 10:
        return "十"
    if n < 20:
        return "十" + _CN_DIGITS[n % 10]
    if n < 100:
        return _CN_DIGITS[n // 10] + "十" + (_CN_DIGITS[n % 10] if n % 10 else "")
    return str(n)


# ----------------------------------------------------------------------------
# 2. 语料加载与匹配
# ----------------------------------------------------------------------------
def _normalize(name: str) -> str:
    return re.sub(r"[《》〈〉()（）\s]", "", name or "")


# 各种异常空白 → 普通空格；删除私用区(PUA)与零宽字符，避免字体缺字形告警
_WS_MAP = {
    "\u2002": " ", "\u2003": " ", "\u2004": " ", "\u2005": " ",
    "\u2006": " ", "\u2007": " ", "\u2008": " ", "\u2009": " ",
    "\u200a": " ", "\u202f": " ", "\u205f": " ", "\u00a0": " ",
    "\u3000": "　",  # 全角空格保留（CJK 字体通常有）
    "\u200b": "", "\u200c": "", "\u200d": "", "\ufeff": "",
}
_WS_RE = re.compile("|".join(map(re.escape, _WS_MAP)))
# 私用区：BMP 的 E000–F8FF，及补充私用区
_PUA_RE = re.compile(r"[\ue000-\uf8ff\U000f0000-\U000ffffd\U00100000-\U0010fffd]")


def _clean_text(s):
    """渲染前规整：异常空白→空格，删私用区/零宽/控制字符。"""
    if not s:
        return s
    s = _WS_RE.sub(lambda m: _WS_MAP[m.group()], s)
    s = _PUA_RE.sub("", s)
    s = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", s)
    return s


_ART_RE = re.compile(r"^第([一二三四五六七八九十百千两零\d]+)条(之[一二三四五六七八九十])?")
_CHAP_RE = re.compile(r"^第[一二三四五六七八九十百千两零\d]+章")
_SEC_RE = re.compile(r"^第[一二三四五六七八九十百千两零\d]+节")
_CN_MAP = {c: i for i, c in enumerate("零一二三四五六七八九")}
_CN_MAP["两"] = 2


def _cn_num_to_int(s: str) -> int:
    if s.isdigit():
        return int(s)
    total, num = 0, 0
    units = {"十": 10, "百": 100, "千": 1000}
    for ch in s:
        if ch in _CN_MAP:
            num = _CN_MAP[ch]
        elif ch in units:
            total += (num if num else 1) * units[ch]
            num = 0
    return total + num


# 不同批次 JSON 可能用的字段名，按优先级匹配
_NAME_KEYS = ["name", "法律名称", "法规名称", "title", "law_name", "标题", "法律"]
_ARTS_KEYS = ["articles", "条文", "items", "正文", "article_list", "list", "条款"]
_ANUM_KEYS = ["arabic_number", "number", "num", "arabic", "条号", "article_no", "no"]
_CNUM_KEYS = ["chinese_number", "article_number", "条", "article", "序号", "cn_number"]
_CONTENT_KEYS = ["content", "内容", "text", "正文", "body", "条文内容"]
_CHAP_KEYS = ["chapter", "章", "chapter_title"]
_SEC_KEYS = ["section", "节", "section_title"]


def _first(d, keys, default=None):
    for k in keys:
        v = d.get(k)
        if v not in (None, "", []):
            return v
    return default


def _coerce_num(an, cn):
    """把各种形态的条号统一成 int（无法识别返回 None）。
    依次尝试：int/float、纯数字串、串中数字、串中中文数字、从 chinese_number 解析。"""
    if isinstance(an, bool):
        return None
    if isinstance(an, int):
        return an
    if isinstance(an, float):
        return int(an)
    if isinstance(an, str):
        s = an.strip()
        if s.isdigit():
            return int(s)
        m = re.search(r"\d+", s)
        if m:
            return int(m.group())
        m = re.search(r"[一二三四五六七八九十百千两零]+", s)
        if m:
            try:
                return _cn_num_to_int(m.group())
            except Exception:  # noqa: BLE001
                pass
    if cn:
        m = re.search(r"第([一二三四五六七八九十百千两零\d]+)条", str(cn))
        if m:
            try:
                return _cn_num_to_int(m.group(1))
            except Exception:  # noqa: BLE001
                pass
    return None


def _normalize_law(data, fallback_name):
    """把任意常见 schema 归一成 {name, articles:[{arabic_number, chinese_number,
    chapter, section, content}]}。返回 (law_dict, None) 或 (None, 原因)。"""
    if isinstance(data, list):
        arts_raw, name = data, fallback_name
    elif isinstance(data, dict):
        name = _first(data, _NAME_KEYS, fallback_name)
        arts_raw = _first(data, _ARTS_KEYS)
        if arts_raw is None:
            return None, "无 articles 字段"
    else:
        return None, "顶层非 dict/list"
    if not isinstance(arts_raw, list):
        return None, "articles 不是数组"

    arts = []
    for a in arts_raw:
        if not isinstance(a, dict):
            continue
        cn = _first(a, _CNUM_KEYS)
        an = _coerce_num(_first(a, _ANUM_KEYS), cn)  # 永远是 int 或 None
        content = _first(a, _CONTENT_KEYS, "")
        if isinstance(content, list):  # 款 以列表存储时
            content = "\n".join(str(x) for x in content)
        arts.append({
            "arabic_number": an,
            "chinese_number": cn or (f"第{arabic_to_chinese(an)}条" if an else ""),
            "chapter": _first(a, _CHAP_KEYS),
            "section": _first(a, _SEC_KEYS),
            "content": content,
        })
    if not arts:
        return None, "解析后 0 条"
    return {"name": name, "articles": arts}, None


def _merge(by_name, law, source):
    """按法律名去重；保留条数更多的版本。"""
    law["_source"] = source
    key = _normalize(law.get("name", "")) or source
    old = by_name.get(key)
    if old is None or len(law.get("articles", [])) > len(old.get("articles", [])):
        by_name[key] = law


def _merge_fill(by_name, law, source):
    """仅当该法律名尚未出现时才补充（用于不太可靠的来源，如 PDF）。"""
    law["_source"] = source
    key = _normalize(law.get("name", "")) or source
    if key not in by_name and law.get("articles"):
        by_name[key] = law


def load_corpus(law_dir: str, recursive: bool = False) -> list:
    by_name = {}

    # 允许直接传入一个 .json 文件（单部法规对象，或多部法规的数组）
    single = os.path.isfile(law_dir) and law_dir.lower().endswith(".json")
    if single:
        json_files, docx_files, pdf_files = [law_dir], [], []
    else:
        pat = "**/*" if recursive else "*"
        json_files = sorted(glob.glob(os.path.join(law_dir, pat + ".json"),
                                      recursive=recursive))
        docx_files = sorted(glob.glob(os.path.join(law_dir, pat + ".docx"),
                                      recursive=recursive))
        pdf_files = sorted(glob.glob(os.path.join(law_dir, pat + ".pdf"),
                                     recursive=recursive))

    # ---- JSON（容错） ----
    n_json = 0
    for fp in json_files:
        base = os.path.basename(fp)
        try:
            with open(fp, encoding="utf-8-sig") as f:   # 容忍 BOM
                data = json.load(f)
        except Exception as e:  # noqa: BLE001
            print(f"  · 跳过 JSON {base}：解析失败 ({e})", file=sys.stderr)
            continue
        stem = os.path.splitext(base)[0]
        items = data if (isinstance(data, list) and data
                         and isinstance(data[0], dict) and not _first(data[0], _CNUM_KEYS)
                         and not _first(data[0], _CONTENT_KEYS)) else [data]
        # 上面：若 data 是“多部法规的数组”则逐部处理；否则当作单部（含 articles 列表）
        for d in items:
            law, reason = _normalize_law(d, stem)
            if law is None:
                keys = list(d.keys()) if isinstance(d, dict) else f"list[{len(d)}]"
                print(f"  · 跳过 JSON {base}：{reason}（顶层键={keys}）",
                      file=sys.stderr)
                continue
            _merge(by_name, law, base)
            n_json += 1

    # ---- DOCX（兜底/补充） ----
    real_docx = [fp for fp in docx_files
                 if not os.path.basename(fp).startswith("~$")]
    n_docx = 0
    if real_docx:
        try:
            from docx import Document  # type: ignore
            for fp in real_docx:
                base = os.path.basename(fp)
                try:
                    law = _parse_docx(Document, fp)
                    if law.get("articles"):
                        _merge(by_name, law, base)
                        n_docx += 1
                    else:
                        print(f"  · DOCX {base}：未解析出条文，忽略", file=sys.stderr)
                except Exception as e:  # noqa: BLE001
                    print(f"  · 解析 DOCX 失败 {base}：{e}", file=sys.stderr)
        except ImportError:
            print("  · 提示：装上 python-docx 可让 .docx 作为兜底语料"
                  "（pip install python-docx）", file=sys.stderr)

    # ---- PDF（最后兜底，仅补充缺失法律；解析为近似） ----
    n_pdf = 0
    pdf_lib_missing = False
    for fp in [f for f in pdf_files if not os.path.basename(f).startswith("~$")]:
        base = os.path.basename(fp)
        law = _parse_pdf(fp)
        if law is None:
            pdf_lib_missing = True
            break
        if law.get("articles"):
            before = len(by_name)
            _merge_fill(by_name, law, base)
            if len(by_name) > before:
                n_pdf += 1
    if pdf_lib_missing:
        print("  · 提示：装上 pypdf 可让 PDF 作为兜底语料（pip install pypdf）",
              file=sys.stderr)

    print(f"  来源：JSON {n_json} 个、DOCX {n_docx} 个、PDF 补充 {n_pdf} 个，"
          f"去重后 {len(by_name)} 部法规。")
    return list(by_name.values())


def _parse_docx(Document, fp):
    doc = Document(fp)
    name, articles = None, []
    chapter = section = None
    started, cur = False, None
    for p in doc.paragraphs:
        t = (p.text or "").strip()
        if not t:
            continue
        if name is None:
            name = t
        if _CHAP_RE.match(t):
            chapter, section = t, None
            continue
        if _SEC_RE.match(t):
            section = t
            continue
        m = _ART_RE.match(t)
        if m:
            started = True
            cur = {"arabic_number": _cn_num_to_int(m.group(1)),
                   "chinese_number": m.group(0).rstrip("　 "),
                   "chapter": chapter, "section": section,
                   "content": t[m.end():].lstrip("　 ：:")}
            articles.append(cur)
        elif started and cur is not None:
            cur["content"] += "\n" + t
    return {"name": name or os.path.basename(fp), "articles": articles,
            "_source": os.path.basename(fp)}


def _parse_page_spec(spec, n_pages):
    """把 "3-8,12,15-" 这样的 1-based 页码串解析成 0-based 页索引列表。
    支持：单页 '5'、闭区间 '3-8'、开区间 '15-'（到末页）、'-4'（从首页）。
    None/空 表示全部。超界自动裁剪。"""
    if spec in (None, "", "ALL", "all"):
        return list(range(n_pages))
    out = []
    for part in str(spec).replace("，", ",").split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, _, b = part.partition("-")
            start = int(a) if a.strip() else 1
            stop = int(b) if b.strip() else n_pages
        else:
            start = stop = int(part)
        for p in range(start, stop + 1):
            if 1 <= p <= n_pages:
                out.append(p - 1)
    # 去重保序
    seen, uniq = set(), []
    for p in out:
        if p not in seen:
            seen.add(p)
            uniq.append(p)
    return uniq


def _ocr_pdf(fp, pages=None):
    """对扫描件/图片型 PDF 做 OCR。需要 pdf2image + pytesseract + Tesseract（含中文包
    chi_sim）。无库或失败返回 ""。pages 为 1-based 页码串。"""
    try:
        from pdf2image import convert_from_path
        import pytesseract
    except ImportError:
        print("  · 该 PDF 无文字层（疑似扫描件）。如需 OCR，请安装："
              "pip install pdf2image pytesseract，并装 Tesseract（含 chi_sim 语言包）"
              "与 poppler。", file=sys.stderr)
        return ""
    try:
        images = convert_from_path(fp, dpi=300)
    except Exception as e:  # noqa: BLE001
        print(f"  · OCR 渲染 PDF 失败（可能缺 poppler）：{e}", file=sys.stderr)
        return ""
    idxs = _parse_page_spec(pages, len(images))
    langs = "chi_sim+chi_tra+eng"
    parts = []
    for i in idxs:
        try:
            parts.append(pytesseract.image_to_string(images[i], lang=langs))
        except Exception as e:  # noqa: BLE001
            print(f"  · OCR 第 {i+1} 页失败：{e}", file=sys.stderr)
    return "\n".join(parts)


def _pdf_text(fp, pages=None, ocr=True):
    """提取 PDF 文本；pages 为 1-based 页码串（如 "3-8,12"），None=全部。
    优先 pypdf，其次 pdfplumber。文字层基本为空且 ocr=True 时自动 OCR。
    无任何 PDF 库返回 None。"""
    raw = None
    try:
        from pypdf import PdfReader
        all_pages = PdfReader(fp).pages
        idxs = _parse_page_spec(pages, len(all_pages))
        raw = "\n".join((all_pages[i].extract_text() or "") for i in idxs)
    except ImportError:
        try:
            import pdfplumber
            with pdfplumber.open(fp) as pdf:
                idxs = _parse_page_spec(pages, len(pdf.pages))
                raw = "\n".join((pdf.pages[i].extract_text() or "") for i in idxs)
        except ImportError:
            return None
        except Exception:  # noqa: BLE001
            raw = ""
    except Exception:  # noqa: BLE001
        raw = ""
    if raw is None:
        return None
    cleaned = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", raw)
    # 文字层基本为空（扫描件）→ 尝试 OCR
    if ocr and len(cleaned.strip()) < 20:
        print(f"  · {os.path.basename(fp)} 文字层近乎为空，尝试 OCR …",
              file=sys.stderr)
        ocr_text = _ocr_pdf(fp, pages)
        if len(ocr_text.strip()) > len(cleaned.strip()):
            cleaned = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", ocr_text)
    return cleaned


def _pdf_pages_to_images(fp, pages=None, dpi=150):
    """把 PDF 指定页渲染成 PNG 图片，返回图片路径列表。
    需要 pdf2image + poppler。无库或失败返回 None。"""
    try:
        from pdf2image import convert_from_path
    except ImportError:
        print("  · 扫描件转图片需要 pdf2image + poppler："
              "pip install pdf2image，并安装 poppler。", file=sys.stderr)
        return None
    try:
        images = convert_from_path(fp, dpi=dpi)
    except Exception as e:  # noqa: BLE001
        print(f"  · 渲染 PDF 为图片失败（可能缺 poppler）：{e}", file=sys.stderr)
        return None
    idxs = _parse_page_spec(pages, len(images))
    out = []
    base = os.path.splitext(os.path.basename(fp))[0]
    tmpdir = tempfile.mkdtemp(prefix="law_pdfimg_")
    for i in idxs:
        p = os.path.join(tmpdir, f"{base}_{i+1:04d}.png")
        images[i].save(p, "PNG")
        out.append({"path": p, "w": images[i].width, "h": images[i].height})
    return out


def _pdf_pages_raw(fp, pages=None, name=None, force_image=False):
    """读取 PDF 指定页，返回 law。
    force_image=True → 不抽文字，直接整页转图片（适合复杂版式/分栏/表格）。
    否则：有文字层 → 整段原样文本（_raw）；无文字层 → 整页插图（_images）。"""
    name = name or os.path.splitext(os.path.basename(fp))[0]
    if force_image:
        imgs = _pdf_pages_to_images(fp, pages)
        if not imgs:
            return {"name": name, "articles": [], "_scanned_failed": True}
        return {"name": name, "_images": imgs, "articles": [
            {"arabic_number": None, "chinese_number": "", "chapter": None,
             "section": None, "content": "", "_images": imgs}]}
    text = _pdf_text(fp, pages, ocr=False)   # 不做 OCR
    if text is None:
        return None  # 没装 PDF 文本库
    if len(text.strip()) >= 20:
        paras = [ln.rstrip() for ln in text.splitlines()]
        body = "\n".join(paras).strip()
        return {"name": name, "articles": [
            {"arabic_number": None, "chinese_number": "", "chapter": None,
             "section": None, "content": body, "_raw": True}]}
    # 文字层为空 → 扫描件：逐页转图片整页放进去
    imgs = _pdf_pages_to_images(fp, pages)
    if not imgs:
        # 转图也失败：返回空内容（外层会标注）
        return {"name": name, "articles": [], "_scanned_failed": True}
    return {"name": name, "_images": imgs, "articles": [
        {"arabic_number": None, "chinese_number": "", "chapter": None,
         "section": None, "content": "", "_images": imgs}]}


def _parse_pdf(fp):
    """PDF 兜底解析（近似）：按行首「第X条」切分。返回 law 或 None。"""
    text = _pdf_text(fp)
    if text is None:
        return None  # 没装 PDF 库
    if not text.strip():
        return {"name": os.path.splitext(os.path.basename(fp))[0],
                "articles": []}
    name = os.path.splitext(os.path.basename(fp))[0]
    art_pat = re.compile(r"第([一二三四五六七八九十百千两零\d]+)条(之[一二三四五六七八九十])?")
    # 行首锚定优先，假阳性更少
    anchored = list(re.finditer(r"(?m)^\s*" + art_pat.pattern, text))
    matches = anchored if len(anchored) >= 3 else list(art_pat.finditer(text))
    arts = []
    for i, m in enumerate(matches):
        end = matches[i + 1].start() if i + 1 < len(matches) else len(text)
        body = re.sub(r"\s*\n\s*", "", text[m.end():end]).strip().lstrip("　 ：:")
        arts.append({"arabic_number": _cn_num_to_int(m.group(1)),
                     "chinese_number": m.group(0),
                     "chapter": None, "section": None, "content": body})
    return {"name": name, "articles": arts}


# ---- Excel 整表读取（spec 的 xlsx 源；整表原样、表格渲染） ----
# 统一输出列：(标题, 取数列号 1-based, 相对宽度, 是否居中)
_XLSX_COLS = [("对应市级部门", 1, 20, False), ("序号", 2, 7, True),
              ("权力类型", 3, 14, False), ("权力名称", 4, 36, False),
              ("市", 5, 6, True), ("县", 6, 6, True), ("备注", 7, 14, False)]


def _xlsx_detect(ws):
    """探测表头行：含『序号』且含『行使层级』的那一行。返回数据起始行(1-based)。"""
    for r in range(1, 7):
        rowvals = [str(ws.cell(r, c).value or "") for c in range(1, 8)]
        if any("序号" in v for v in rowvals) and any("行使层级" in v for v in rowvals):
            return r + 2  # 下一行是 市/县 子表头，再下一行起是数据
    return 4


def _wanted_sheet_names(sheets, all_names):
    """把 spec 的 sheets 归一成「要渲染的 sheet 名列表」。
    支持三种写法：
      - None / 缺省          → 全部
      - ["行政许可", ...]     → 字符串数组（老写法）
      - [{"name":..., "rows":.., "include":true}, ...] → 对象数组，
        include=false 跳过；缺 include 视为 true。
    """
    if not sheets:
        return list(all_names)
    out = []
    for item in sheets:
        if isinstance(item, str):
            out.append(item)
        elif isinstance(item, dict):
            if item.get("include", True) and item.get("name"):
                out.append(item["name"])
    return out


def _sheet_limits(sheets):
    """从对象数组里取每个 sheet 的「最多输出行数」。
    优先 'limit'，其次 'rows'（你把 rows 当上限用，就生效）。返回 {name: limit}。
    rows/limit 缺省或 <=0 表示不限。"""
    limits = {}
    for item in (sheets or []):
        if isinstance(item, dict) and item.get("name"):
            lim = item.get("limit", item.get("rows"))
            if isinstance(lim, int) and lim > 0:
                limits[item["name"]] = lim
    return limits


def read_xlsx_tables(fp, sheets=None):
    """读取 Excel，返回 [{'sheet', 'columns':[(标题,居中)], 'col_widths',
    'col_src', 'rows':[[7列文本]], 'total':总行数, 'truncated':bool}]。
    每个 sheet 的输出行数受 spec 里 limit/rows 限制。需 openpyxl。"""
    try:
        import openpyxl
    except ImportError:
        return None
    wb = openpyxl.load_workbook(fp, data_only=True)
    want = _wanted_sheet_names(sheets, wb.sheetnames)
    limits = _sheet_limits(sheets)
    out = []
    for name in want:
        if name not in wb.sheetnames:
            print(f"  · Excel 无此 sheet：{name}", file=sys.stderr)
            continue
        ws = wb[name]
        start = _xlsx_detect(ws)
        rows = []
        for r in range(start, ws.max_row + 1):
            vals = [ws.cell(r, c).value for c in range(1, 8)]
            if all(v in (None, "") for v in (vals[0], vals[1], vals[3])):
                continue
            rows.append([("" if v is None else str(v)).strip() for v in vals])
        if not rows:
            continue
        total = len(rows)
        lim = limits.get(name)
        truncated = bool(lim and total > lim)
        if truncated:
            rows = rows[:lim]
        out.append({"sheet": name,
                    "columns": [(c[0], c[3]) for c in _XLSX_COLS],
                    "col_widths": [c[2] for c in _XLSX_COLS],
                    "col_src": [c[1] for c in _XLSX_COLS],
                    "rows": rows, "total": total, "truncated": truncated})
    return out


def count_xlsx_rows(fp, sheet):
    """数某 sheet 的有效数据行数（与 read_xlsx_tables 同口径）。"""
    import openpyxl
    wb = openpyxl.load_workbook(fp, data_only=True, read_only=True)
    ws = wb[sheet]
    # read_only 下没法随机访问，逐行扫
    rows_iter = ws.iter_rows(values_only=True)
    allrows = list(rows_iter)
    # 探测表头：含『序号』且含『行使层级』
    start = 3
    for i, rv in enumerate(allrows[:6]):
        cells = [str(x or "") for x in (rv or [])]
        if any("序号" in c for c in cells) and any("行使层级" in c for c in cells):
            start = i + 2  # 0-based 的下两行起是数据
            break
    n = 0
    for rv in allrows[start:]:
        rv = list(rv) + [None] * (7 - len(rv)) if rv else [None] * 7
        if not all(v in (None, "") for v in (rv[0], rv[1], rv[3])):
            n += 1
    return n


def find_law(corpus, match, exclude):
    exclude = exclude or []
    hits = [law for law in corpus
            if all(_normalize(k) in _normalize(law.get("name", "")) for k in match)
            and not any(_normalize(x) in _normalize(law.get("name", "")) for x in exclude)]
    if not hits:
        return None
    return min(hits, key=lambda l: len(l.get("name", "")))


def pick_articles(law, wanted):
    by_num = {a.get("arabic_number"): a for a in law.get("articles", [])}
    if wanted == "ALL":
        def _key(x):
            n = x.get("arabic_number")
            return n if isinstance(n, int) else 10 ** 9  # 未知条号排最后
        return [(a, None) for a in sorted(law.get("articles", []), key=_key)]
    out = []
    for item in wanted:
        num, kuan = (item if isinstance(item, (list, tuple)) else (item, None))
        if num in by_num:
            out.append((by_num[num], kuan))
        else:
            out.append(({"arabic_number": num,
                         "chinese_number": f"第{arabic_to_chinese(num)}条",
                         "content": None, "_missing": True}, kuan))
    return out


def load_spec(path):
    """读取抽取规格 JSON。

    支持两种顶层结构：
      1) 直接是一个数组（与内置 DEFAULT_SPEC 同构）；
      2) 一个对象 {"title": ..., "subtitle": ..., "spec": [...]}。

    返回 (spec_list, title_or_None, subtitle_or_None)。
    """
    with open(path, encoding="utf-8") as f:
        data = json.load(f)
    if isinstance(data, list):
        spec, title, subtitle = data, None, None
    elif isinstance(data, dict) and isinstance(data.get("spec"), list):
        spec = data["spec"]
        title = data.get("title")
        subtitle = data.get("subtitle")
    else:
        raise ValueError("spec JSON 顶层必须是数组，或含 'spec' 数组的对象")

    # 轻量校验
    for block in spec:
        if "category" not in block or "laws" not in block:
            raise ValueError("每个分类需要 'category' 和 'laws' 字段")
        for law in block["laws"]:
            if law.get("pdf") or law.get("xlsx"):
                continue  # PDF/Excel 直引：只需 pdf/xlsx（+ 可选 pages/sheets/label）
            if "match" not in law or "articles" not in law:
                raise ValueError(
                    f"法律条目需要 'match'+'articles'（或改用 'pdf'/'xlsx' 直引）：{law}")
    return spec, title, subtitle


# ----------------------------------------------------------------------------
# 3. 字体准备：返回一个可被 fpdf2 嵌入的单字体文件路径（.ttf/.otf）
#    macOS 系统字体多为 .ttc 字体集合，用 fontTools 拆出 subfont。
# ----------------------------------------------------------------------------
def prepare_font(explicit_path=None):
    from fontTools.ttLib import TTFont, TTLibError

    candidates = []
    if explicit_path:
        candidates.append((explicit_path, 0))
    candidates += [
        ("/System/Library/Fonts/Songti.ttc", 0),
        ("/System/Library/Fonts/STHeiti Medium.ttc", 0),
        ("/System/Library/Fonts/STHeiti Light.ttc", 0),
        ("/System/Library/Fonts/PingFang.ttc", 0),
        ("/System/Library/Fonts/Supplemental/Songti.ttc", 0),
        ("/System/Library/Fonts/Hiragino Sans GB.ttc", 0),
        # Linux 常见
        ("/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc", 0),
        ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", 0),
        ("/usr/share/fonts/truetype/arphic/uming.ttc", 0),
    ]
    for path, idx in candidates:
        if not path or not os.path.exists(path):
            continue
        try:
            if path.lower().endswith(".ttc"):
                tt = TTFont(path, fontNumber=idx, lazy=True)
                tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".otf")
                tmp.close()
                tt.save(tmp.name)
                tt.close()
                return tmp.name, True   # (路径, 是否临时文件需清理)
            return path, False
        except (TTLibError, Exception) as e:  # noqa: BLE001
            print(f"  ! 字体 {path} 加载失败（{e}），尝试下一个", file=sys.stderr)
            continue
    return None, False


# ----------------------------------------------------------------------------
# 4. PDF 构建（fpdf2）
# ----------------------------------------------------------------------------
NAVY = (12, 35, 64)
ACCENT = (31, 58, 95)
GREY = (110, 110, 110)
KUAN_BG = (255, 246, 214)
KUAN_BORDER = (210, 170, 0)


def _render_tables(pdf, FONT, law_title, source, tables):
    """在横向页里渲染若干整表（带网格、续表头）。每个表各起横向新页。
    pdf 需为 fpdf2 实例；tables 来自 read_xlsx_tables。"""
    from fpdf.fonts import FontFace
    from fpdf.enums import Align

    HEAD_BG = (224, 231, 240)
    for ti, t in enumerate(tables):
        # 切到横向新页
        pdf.add_page(orientation="L")
        if ti == 0:
            pdf.set_font(FONT, size=13.5)
            pdf.set_text_color(*NAVY)
            pdf.multi_cell(0, 9, law_title, new_x="LMARGIN", new_y="NEXT")
            if source:
                pdf.set_font(FONT, size=9)
                pdf.set_text_color(*GREY)
                pdf.multi_cell(0, 5, f"来源文件：{source}", new_x="LMARGIN",
                               new_y="NEXT")
            pdf.ln(1)
        pdf.set_font(FONT, size=12.5)
        pdf.set_text_color(*ACCENT)
        pdf.multi_cell(0, 8, f"附表 · {t['sheet']}", new_x="LMARGIN",
                       new_y="NEXT")
        total = t.get("total", len(t["rows"]))
        shown = len(t["rows"])
        if t.get("truncated"):
            note = f"共 {total} 行，按设置仅显示前 {shown} 行"
        else:
            note = f"共 {total} 行"
        pdf.set_font(FONT, size=8.5)
        pdf.set_text_color(*GREY)
        pdf.multi_cell(0, 5, note, new_x="LMARGIN", new_y="NEXT")
        pdf.ln(1)

        cols = t["columns"]            # [(标题, 居中)]
        widths = t["col_widths"]
        src = t["col_src"]             # 各列取数下标(1-based)
        center = {i for i, (_, c) in enumerate(cols) if c}

        head_style = FontFace(color=NAVY, fill_color=HEAD_BG)
        pdf.set_font(FONT, size=8)
        with pdf.table(col_widths=widths, text_align="LEFT", line_height=4.8,
                       first_row_as_headings=True, headings_style=head_style,
                       repeat_headings=1, borders_layout="ALL") as table:
            pdf.set_text_color(*NAVY)
            hr = table.row()
            for title, _c in cols:
                hr.cell(title)
            pdf.set_text_color(20, 20, 20)
            for rv in t["rows"]:
                row = table.row()
                for i, s in enumerate(src):
                    al = Align.C if i in center else Align.L
                    row.cell(_clean_text(rv[s - 1]), align=al)
    # 不在此处补页：每个法律由外层统一另起新页


def _render_images(pdf, images):
    """把扫描页图片逐页放入：每页一张，按比例缩放铺满版心（保持纵横比）。
    第一张紧跟标题放当前页（放得下就放，放不下另起页）；其余各自起新页。"""
    avail_w = pdf.epw
    for idx, im in enumerate(images):
        iw, ih = im.get("w", 1), im.get("h", 1)
        ratio = ih / iw if iw else 1.0
        draw_w = avail_w
        draw_h = draw_w * ratio
        # 版心可用高度
        max_h = pdf.h - pdf.t_margin - pdf.b_margin
        cur_y = pdf.get_y()
        room = pdf.h - pdf.b_margin - cur_y
        if idx == 0 and draw_h <= room:
            y = cur_y + 2
        else:
            # 高度超过整页 → 按高缩放；否则新页顶部
            if draw_h > max_h:
                draw_h = max_h
                draw_w = draw_h / ratio if ratio else avail_w
            if idx > 0 or draw_h > room:
                pdf.add_page()
            y = pdf.get_y()
        x = pdf.l_margin + (avail_w - draw_w) / 2  # 居中
        pdf.image(im["path"], x=x, y=y, w=draw_w, h=draw_h)
        pdf.set_y(y + draw_h + 2)


def build_pdf(out_path, title, subtitle, sections, font_path):
    from fpdf import FPDF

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
    pdf.set_auto_page_break(True, margin=20)
    pdf.set_margins(20, 18, 20)
    epw = pdf.epw  # 可用页宽

    def text_block(s, size, color, h, align="L", indent=0, first_indent="",
                   fill=None, border=0, top=0, bottom=0):
        if top:
            pdf.ln(top)
        if fill:
            pdf.set_fill_color(*fill)
        if border:
            pdf.set_draw_color(*KUAN_BORDER)
            pdf.set_line_width(0.4)
        pdf.set_font(FONT, size=size)
        pdf.set_text_color(*color)
        x0 = pdf.l_margin + indent
        pdf.set_x(x0)
        pdf.multi_cell(epw - indent, h, _clean_text(first_indent + s), align=align,
                       fill=bool(fill), border=border, new_x="LMARGIN",
                       new_y="NEXT", wrapmode="CHAR")
        if bottom:
            pdf.ln(bottom)

    def rule(width_frac=1.0, thickness=0.8, color=ACCENT, gap=2):
        pdf.ln(gap)
        pdf.set_draw_color(*color)
        pdf.set_line_width(thickness)
        y = pdf.get_y()
        pdf.line(pdf.l_margin, y, pdf.l_margin + epw * width_frac, y)
        pdf.ln(gap)

    # ---------- 封面 ----------
    pdf.add_page()
    pdf.ln(70)
    text_block(title, 26, ACCENT, 14, align="C")
    if subtitle:
        pdf.ln(3)
        text_block(subtitle, 13, GREY, 9, align="C")
    pdf.ln(4)
    text_block(f"生成日期：{date.today():%Y 年 %m 月 %d 日}", 10, GREY, 7, align="C")
    pdf.ln(2)
    rule(0.35, 0.8, ACCENT, gap=3)

    # ---------- 目录占位 ----------
    pdf.add_page()
    pdf.insert_toc_placeholder(render_toc, allow_extra_pages=True)

    # ---------- 正文 ----------
    for sec in sections:
        pdf.add_page()
        pdf.start_section(sec["category"], level=0)
        text_block(sec["category"], 17, ACCENT, 11)
        rule(1.0, 1.2, ACCENT, gap=1)
        first_in_cat = True
        for law in sec["laws"]:
            is_table = bool(law.get("tables"))
            # 每个法律单独起一页（分类下第一条紧随分类标题，不另起）。
            # 表格类由 _render_tables 自己起横向页，这里不另加纵向空页。
            if not first_in_cat and not is_table:
                pdf.add_page()
            first_in_cat = False
            full_title = law["title"] if is_table else ("《" + law["title"] + "》")
            pdf.start_section(full_title, level=1)
            if not is_table:
                text_block(full_title, 13.5, NAVY, 9, top=4)
                if law.get("source"):
                    text_block(f"来源文件：{law['source']}", 9, GREY, 6)
            if not law["found"]:
                if is_table:  # 表格未找到也需起新页，避免叠在上一条后面
                    pdf.add_page()
                    text_block(full_title, 13.5, NAVY, 9, top=4)
                text_block("注意：未找到该来源，请确认对应 JSON/DOCX/PDF/Excel 是否存在。",
                           10, (176, 0, 32), 7)
                continue
            if is_table:
                _render_tables(pdf, FONT, law["title"], law.get("source"),
                               law["tables"])
                continue
            if law.get("images"):
                _render_images(pdf, law["images"])
                continue
            last_ctx = None
            for art, kuan in law["articles"]:
                if art.get("_missing"):
                    text_block(f"注意：{art['chinese_number']}：未在语料中找到，请检查源文件。",
                               10, (176, 0, 32), 7)
                    continue
                # 原样照搬的 PDF 段落：不打「第X条」标题，逐段输出
                if art.get("_raw"):
                    paras = [p.rstrip() for p in (art.get("content") or "").split("\n")]
                    for line in paras:
                        if line.strip():
                            text_block(line, 10.5, (20, 20, 20), 6, align="L")
                        else:
                            pdf.ln(2)  # 空行作为段落间距
                    continue
                ctx = " · ".join(x for x in (art.get("chapter"),
                                             art.get("section")) if x)
                if ctx and ctx != last_ctx:
                    text_block(ctx, 9, GREY, 6, top=2)
                    last_ctx = ctx
                text_block(art["chinese_number"], 11.5, ACCENT, 7, top=2)
                paras = [p.strip() for p in (art.get("content") or "").split("\n")
                         if p.strip()]
                for line in paras:
                    text_block("　　" + line, 11, (20, 20, 20), 6.5, align="J")
                if kuan is not None:
                    idx = kuan - 1
                    txt = paras[idx] if 0 <= idx < len(paras) else ""
                    label = f"【重点引用：第{arabic_to_chinese(kuan)}款】 "
                    text_block(label + txt, 11, (60, 45, 0), 6.5, align="J",
                               fill=KUAN_BG, border=1, top=1, bottom=1)

    pdf.output(out_path)


def render_toc(pdf, outline):
    """目录页渲染回调。"""
    FONT = "CJK"
    epw = pdf.epw
    pdf.set_font(FONT, size=16)
    pdf.set_text_color(*ACCENT)
    pdf.cell(0, 12, "目　录", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(3)
    for e in outline:
        level = e.level
        size = 12 if level == 0 else 10.5
        indent = 0 if level == 0 else 8
        page_str = str(e.page_number)
        pdf.set_font(FONT, size=size)
        pdf.set_text_color(*(ACCENT if level == 0 else (34, 34, 34)))
        label = e.name
        page_w = pdf.get_string_width(page_str) + 2
        avail = epw - indent - page_w - 2
        # 过长标题截断
        while pdf.get_string_width(label) > avail and len(label) > 4:
            label = label[:-2]
        if label != e.name:
            label = label[:-1] + "…"
        h = 8.5 if level == 0 else 7.5
        pdf.set_x(pdf.l_margin + indent)
        pdf.cell(avail + 2, h, label, align="L")
        pdf.cell(page_w, h, page_str, align="R", new_x="LMARGIN", new_y="NEXT")


# ----------------------------------------------------------------------------
# 5. CLI
# ----------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description="从 law 语料库抽取指定法律条款生成 PDF")
    ap.add_argument("--law-dir",
                    default=os.environ.get("LAW_DIR", "./law"),
                    help="法律语料目录（含 *.json，或回退 *.docx），也可直接传单个 .json")
    ap.add_argument("--spec", default=None,
                    help="抽取规格 JSON 文件（默认同目录下 spec.json；缺省则用内置默认）")
    ap.add_argument("--output", default="法律条款汇编.pdf", help="输出 PDF 路径")
    ap.add_argument("--title", default=None, help="封面标题（覆盖 spec 文件里的设置）")
    ap.add_argument("--subtitle", default=None, help="封面副标题，如案号（覆盖 spec 文件）")
    ap.add_argument("--font", default=None, help="指定中文 TTF/OTF/TTC 字体路径")
    ap.add_argument("--recursive", action="store_true",
                    help="递归扫描子目录（如 law/json、law/txt 下也有语料）")
    ap.add_argument("spec_pos", nargs="?", default=None,
                    help="抽取规格 JSON（位置参数，等价于 --spec；如 law_to_pdf.py my.json）")
    args = ap.parse_args()

    print(f"law_to_pdf v{__version__}")
    spec, file_title, file_subtitle = DEFAULT_SPEC, None, None
    # 优先级：位置参数 > --spec > 同目录 spec.json > 内置默认
    spec_path = args.spec_pos or args.spec
    if spec_path is None:
        cand = os.path.join(os.path.dirname(os.path.abspath(__file__)), "spec.json")
        if os.path.isfile(cand):
            spec_path = cand
    if spec_path:
        if not os.path.isfile(spec_path):
            print(f"错误：找不到规格文件 {spec_path}", file=sys.stderr)
            sys.exit(1)
        try:
            spec, file_title, file_subtitle = load_spec(spec_path)
            print(f"抽取规格：{spec_path}")
        except Exception as e:  # noqa: BLE001
            print(f"错误：规格文件解析失败（{e}）", file=sys.stderr)
            sys.exit(1)
    else:
        print("抽取规格：内置默认（未找到 spec.json）")

    title = args.title or file_title or "法律法规条款汇编"
    subtitle = args.subtitle if args.subtitle is not None else (file_subtitle or "")

    if not os.path.exists(args.law_dir):
        print(f"错误：找不到路径 {args.law_dir}", file=sys.stderr)
        sys.exit(1)

    print(f"读取语料：{args.law_dir}")
    corpus = load_corpus(args.law_dir, recursive=args.recursive)
    if not corpus:
        print("错误：目录下没有可用的 .json 或 .docx 语料。", file=sys.stderr)
        print("提示：可先用 law-docx-to-json 把 docx 转成 json。", file=sys.stderr)
        sys.exit(1)
    print(f"  载入 {len(corpus)} 部法规。\n")

    sections, missing = [], []
    for block in spec:
        laws_out = []
        for req in block["laws"]:
            label = (req.get("label") or "／".join(req.get("match", []))
                     or os.path.splitext(os.path.basename(req.get("pdf", "")))[0]
                     or os.path.splitext(os.path.basename(req.get("xlsx", "")))[0]
                     or "(未命名)")

            # ---- 直接指定 Excel：整表渲染（带网格、续表头），不走语料匹配 ----
            if req.get("xlsx"):
                xn = req["xlsx"]
                xp = xn if os.path.isabs(xn) else os.path.join(args.law_dir, xn)
                if not os.path.isfile(xp):
                    missing.append(label)
                    print(f"  [缺] {label}（找不到 Excel：{xp}）")
                    laws_out.append({"title": label, "found": False,
                                     "articles": [], "source": None})
                    continue
                tables = read_xlsx_tables(xp, req.get("sheets"))
                if tables is None:
                    print("  · 提示：读 Excel 需要 openpyxl（pip install openpyxl）",
                          file=sys.stderr)
                    missing.append(label)
                    laws_out.append({"title": label, "found": False,
                                     "articles": [], "source": None})
                    continue
                if not tables:
                    missing.append(label)
                    print(f"  [缺] {label}（Excel 未读到有效数据行）")
                    laws_out.append({"title": label, "found": False,
                                     "articles": [], "source": None})
                    continue
                shown = sum(len(t["rows"]) for t in tables)
                total = sum(t.get("total", len(t["rows"])) for t in tables)
                snames = "、".join(t["sheet"] for t in tables)
                trunc = [f"{t['sheet']}(前{len(t['rows'])}/{t['total']})"
                         for t in tables if t.get("truncated")]
                extra = ("，截断：" + "、".join(trunc)) if trunc else ""
                print(f"  [√] {label}  ← Excel {len(tables)} 表（{snames}），"
                      f"显示 {shown}/{total} 行{extra}")
                laws_out.append({"title": label, "found": True, "articles": [],
                                 "tables": tables,
                                 "source": f"{os.path.basename(xp)}（{snames}）"})
                continue

            # ---- 直接指定 PDF + 页码：整段原样照搬，不拆条，不走语料匹配 ----
            if req.get("pdf"):
                pdf_name = req["pdf"]
                pdf_path = pdf_name if os.path.isabs(pdf_name) else \
                    os.path.join(args.law_dir, pdf_name)
                if not os.path.isfile(pdf_path):
                    missing.append(label)
                    print(f"  [缺] {label}（找不到 PDF：{pdf_path}）")
                    laws_out.append({"title": label, "found": False,
                                     "articles": [], "source": None})
                    continue
                force_image = bool(req.get("as_image")
                                   or req.get("mode") == "image")
                law = _pdf_pages_raw(pdf_path, req.get("pages"),
                                     name=req.get("label"),
                                     force_image=force_image)
                if law is None:
                    print("  · 提示：直接读 PDF 需要 pypdf（pip install pypdf）",
                          file=sys.stderr)
                    missing.append(label)
                    laws_out.append({"title": label, "found": False,
                                     "articles": [], "source": None})
                    continue
                pages_desc = req.get("pages") or "全部页"
                if law.get("_scanned_failed"):
                    why = ("指定按图片处理" if force_image else "扫描件")
                    print(f"  [缺] {label}（{why}，但无法转图片：需 pdf2image+poppler）")
                    missing.append(label)
                    laws_out.append({"title": label, "found": False,
                                     "articles": [], "source": None})
                    continue
                if law.get("_images"):
                    n = len(law["_images"])
                    tag = "按图片" if force_image else "扫描件"
                    print(f"  [√] {label}  ← PDF {tag} {n} 页（整页插图）")
                    laws_out.append({
                        "title": law["name"], "found": True, "articles": [],
                        "images": law["_images"],
                        "source": f"{os.path.basename(pdf_path)} p.{pages_desc}（{tag}·图片）"})
                    continue
                print(f"  [√] {label}  ← PDF 第 {pages_desc} 页（原样照搬）")
                laws_out.append({"title": law["name"], "found": True,
                                 "articles": [(a, None) for a in law["articles"]],
                                 "source": f"{os.path.basename(pdf_path)} p.{pages_desc}"})
                continue

            law = find_law(corpus, req["match"], req.get("exclude"))
            if law is None:
                missing.append(label)
                print(f"  [缺] {label}")
                laws_out.append({"title": label, "found": False,
                                 "articles": [], "source": None})
                continue
            picks = pick_articles(law, req["articles"])
            if req["articles"] == "ALL" and len(picks) > ALL_WARN_THRESHOLD:
                print(f"  [大] {law['name']} 全文 {len(picks)} 条")
            miss = [p[0]["chinese_number"] for p in picks if p[0].get("_missing")]
            tag = f"  缺条款 {','.join(miss)}" if miss else ""
            print(f"  [√] {law['name']}  共 {len(picks)} 条{tag}")
            laws_out.append({"title": law["name"], "found": True,
                             "articles": picks, "source": law.get("_source")})
        sections.append({"category": block["category"], "laws": laws_out})

    print("\n注册中文字体 …")
    try:
        import fpdf  # noqa: F401
    except ImportError:
        print("错误：未安装 fpdf2。请执行 pip install fpdf2", file=sys.stderr)
        sys.exit(1)
    font_path, is_tmp = prepare_font(args.font)
    if not font_path:
        print("错误：找不到可用的中文字体。请用 --font 指定一个 .ttf/.otf/.ttc。",
              file=sys.stderr)
        sys.exit(1)
    print(f"  使用字体：{font_path}")

    print(f"生成 PDF：{args.output}")
    try:
        build_pdf(args.output, title, subtitle, sections, font_path)
    finally:
        if is_tmp:
            try:
                os.unlink(font_path)
            except OSError:
                pass
    print("完成 ✅")
    if missing:
        print("\n以下法规未在语料中找到，请补充对应文件：")
        for m in missing:
            print(f"  · {m}")


if __name__ == "__main__":
    main()
