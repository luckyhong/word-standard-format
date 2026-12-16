#!/usr/bin/env python3
"""按总编室《文档编写规范》V2.0 生成或重排 .docx。

输入（按扩展名判断）：
  .json        结构化内容：meta、cover、body（有序块）、appendices
  .md / .txt   纯文本或 Markdown：自动识别标题层级（中文编号或小数编号）、步骤编号、图注表注、表格、图片
  .docx        重排模式：保留全部文字、图片、表格内容，只改版式

文种（--doc-type）：general 通用文档（默认，中文编号）、manual 功能类文档（小数编号）、article 对外文稿（公众号版式）。

用法示例：
  build_docx.py 内容.json --out-dir 输出目录
  build_docx.py 草稿.md --doc-type manual --title "承包商培训功能操作手册" --subtitle "（企业管理员）" \
      --scope 企业管理员 --version 7 --date 2026-12-16
  build_docx.py 文稿.md --doc-type article --seq 135 --date 2026-12-15
  build_docx.py 旧文档.docx --out-dir 输出目录 --version 3

版式数值全部取自 references/format-spec.md；生成后重新打开文件做结构化断言，不合格则不落盘并以非 0 退出。
缺少 python-docx、lxml 时，导入 check_docx 会自动安装到独立虚拟环境并重新执行本命令。
"""
import argparse
import datetime as dt
import io
import json
import os
import re
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.dont_write_bytecode = True  # 不在技能目录留下 __pycache__
sys.path.insert(0, str(HERE))
import check_docx as ck  # noqa: E402

from docx import Document  # noqa: E402
from docx.enum.section import WD_SECTION  # noqa: E402
from docx.image.exceptions import UnrecognizedImageError  # noqa: E402
from docx.opc.constants import RELATIONSHIP_TYPE as RT  # noqa: E402
from docx.opc.packuri import PackURI  # noqa: E402
from docx.opc.part import Part  # noqa: E402
from docx.oxml.shape import CT_Inline  # noqa: E402
from docx.shared import Emu  # noqa: E402
from lxml import etree  # noqa: E402

w = ck.w
wval = ck.wval
EMU_PER_TWIP = 635


def sid(name):
    return name.replace(" ", "")


def sub(parent, tag, **attrs):
    el = etree.SubElement(parent, w(tag))
    for k, v in attrs.items():
        el.set(w(k), str(v))
    return el


class BuildError(Exception):
    pass


# ====================================================================== 内容模型
# 块：{"t":"h","level":n,"segs":[...]} / {"t":"p","segs":[...]} / {"t":"cap","text":s}
#     {"t":"img","img":ImageSpec} / {"t":"tbl","rows":[[cell]],"header_rows":n}
# 单元格：{"items":[("p",segs)|("img",ImageSpec)],"span":n,"vmerge":None|"restart"|"continue"}
class ImageSpec:
    def __init__(self, blob, cx=None, cy=None, content_type=None, ext=None, width_cm=None):
        self.blob, self.cx, self.cy = blob, cx, cy
        self.content_type, self.ext, self.width_cm = content_type, ext, width_cm


XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def segs_of(text):
    return [(text, False)]


def seg_text(segs):
    return "".join(t for t, _ in segs)


def norm_caption(text, kind=None, counter=None):
    """图注/表题：规范“图N 图题”的空格；无编号时按计数器补号。"""
    t = text.strip()
    m = re.match(r"^([图表])\s*(\d+)\s*(.*)$", t)
    if m:
        return f"{m.group(1)}{m.group(2)} {m.group(3).strip()}".strip()
    if kind and counter is not None:
        return f"{kind}{counter} {t}".strip()
    return t


# ====================================================================== 读取：JSON
def read_json(path):
    data = json.loads(Path(path).read_text(encoding="utf-8"))
    base = Path(path).parent
    meta = data.get("meta", {})
    cover = dict(data.get("cover", {}))
    counters = {"图": 0, "表": 0}
    blocks = []

    def conv(items):
        out = []
        for b in items:
            if isinstance(b, str):
                out.append({"t": "p", "segs": segs_of(b)})
                continue
            t = b.get("type", "paragraph")
            if t == "heading":
                out.append({"t": "h", "level": int(b["level"]), "segs": segs_of(b["text"])})
            elif t == "paragraph":
                segs = [(r["text"], bool(r.get("bold"))) for r in b["runs"]] if "runs" in b else segs_of(b["text"])
                out.append({"t": "p", "segs": segs})
            elif t == "image":
                counters["图"] += 1
                blob = (base / b["path"]).read_bytes()
                out.append({"t": "img", "img": ImageSpec(blob, width_cm=b.get("width_cm"))})
                if b.get("caption"):
                    out.append({"t": "cap", "text": norm_caption(b["caption"], "图", counters["图"])})
            elif t == "table":
                counters["表"] += 1
                if b.get("caption"):
                    out.append({"t": "cap", "text": norm_caption(b["caption"], "表", counters["表"])})
                rows = [b["header"]] + b["rows"] if b.get("header") else b["rows"]
                out.append({"t": "tbl", "rows": [[_cell(c) for c in r] for r in rows],
                            "header_rows": 1})
            elif t == "caption":
                out.append({"t": "cap", "text": norm_caption(b["text"])})
            else:
                raise BuildError(f"未知块类型：{t}")
        return out

    blocks += conv(data.get("body", []))
    for i, ap in enumerate(data.get("appendices", [])):
        title = ap["title"]
        if not re.match(r"^附录[A-Z]", title):
            title = f"附录{chr(65 + i)} {title}"
        blocks.append({"t": "h", "level": 1, "segs": segs_of(title)})
        blocks += conv(ap.get("body", []))
    return cover, blocks, meta, []


def _cell(c):
    if isinstance(c, dict):
        text = str(c.get("text", ""))
        span = int(c.get("span", 1))
    else:
        text, span = ("" if c is None else str(c)), 1
    return {"items": [("p", segs_of(line)) for line in text.split("\n")], "span": span, "vmerge": None}


# ====================================================================== 读取：Markdown / 纯文本
def cjk_hint(r_el, text):
    """“”‘’—…· 是中西文共用字符，Word/WPS 默认按西文字体（Times New Roman）显示成半角英文样式；
    与 Word 中文输入法的做法一致，在 run 上标 w:hint="eastAsia"，让这些字符按中文字体显示。
    hint 只作用于共用字符，同一 run 里的字母、数字仍用西文字体。"""
    if not ck.has_cjk_ambiguous(text):
        return
    rpr = r_el.get_or_add_rPr() if hasattr(r_el, "get_or_add_rPr") else _rpr_of(r_el)
    rf = rpr.find(w("rFonts"))
    if rf is None:
        rf = etree.Element(w("rFonts"))
        rs = rpr.find(w("rStyle"))
        if rs is not None:
            rs.addnext(rf)
        else:
            rpr.insert(0, rf)
    rf.set(w("hint"), "eastAsia")


NOBREAK_HYPHEN_RE = re.compile(r"(?<=[A-Za-z0-9])-(?=[A-Za-z0-9])")


def nobreak_hyphens(r_el):
    """字母、数字之间的连字符（如 Objective-C、2026-12-14）换成 Word 的不间断连字符 w:noBreakHyphen，
    避免在行尾折成“Objective-”和“C”两行；显示和复制出来仍是“-”。"""
    for t in list(r_el.findall(w("t"))):
        text = t.text or ""
        parts = NOBREAK_HYPHEN_RE.split(text)
        if len(parts) == 1:
            continue
        anchor = t
        t.text = parts[0]
        t.set(XML_SPACE, "preserve")
        for part in parts[1:]:
            hy = etree.Element(w("noBreakHyphen"))
            anchor.addnext(hy)
            anchor = hy
            if part:
                nt = etree.Element(w("t"))
                nt.set(XML_SPACE, "preserve")
                nt.text = part
                anchor.addnext(nt)
                anchor = nt
        if not parts[0]:
            r_el.remove(t)


def _rpr_of(r_el):
    rpr = r_el.find(w("rPr"))
    if rpr is None:
        rpr = etree.Element(w("rPr"))
        r_el.insert(0, rpr)
    return rpr


def heading_level_by_number(t, numbering=None):
    """按编号判断级别。中文编号：一、（一）1.（1）；小数编号：1. 1.1 1.1.1（节号最多两位，“3.2027年”按一级“3.”）。
    在本体系里认不出时再按另一套认，混用的编号照样成为标题，由检查报“编号体系混用”。"""
    return ck.heading_number_level(t, numbering) or (ck.heading_number_level(t) if numbering else 0)


def md_inline(text):
    segs = []
    for part in re.split(r"(\*\*[^*]+\*\*)", text):
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            segs.append((part[2:-2], True))
        else:
            segs.append((part.replace("`", ""), False))
    return segs or [("", False)]


def read_text(path, cli_title=None):
    raw = Path(path).read_text(encoding="utf-8")
    is_md = Path(path).suffix.lower() in (".md", ".markdown")
    base = Path(path).parent
    cover, meta = {}, {}
    m = re.match(r"^---\s*\n(.*?)\n---\s*\n", raw, re.S)
    if m:
        for line in m.group(1).splitlines():
            if ":" in line:
                k, v = line.split(":", 1)
                k, v = k.strip(), v.strip().strip('"')
                (meta if k in META_KEYS else cover)[k] = v
        raw = raw[m.end():]
    lines = raw.splitlines()
    # 先认编号体系：“1.标题”在中文编号里是三级，在小数编号里是一级
    cands = [re.sub(r"^#{1,6}\s+", "", x.strip()) for x in lines]
    numbering = meta.get("numbering") or ck.detect_numbering([c for c in cands if ck.looks_like_heading(c)])
    blocks, notes = [], []
    raw_heads = []  # (block, hashes)
    i = 0
    in_fence = False
    while i < len(lines):
        s = lines[i].strip()
        i += 1
        if is_md and s.startswith("```"):
            in_fence = not in_fence
            continue
        if not s:
            continue
        if in_fence:
            blocks.append({"t": "p", "segs": segs_of(s)})
            continue
        if is_md and s.startswith("|") and i < len(lines) and re.match(r"^\|?\s*:?-{2,}", lines[i].strip()):
            rows = [_md_row(s)]
            i += 1
            while i < len(lines) and lines[i].strip().startswith("|"):
                rows.append(_md_row(lines[i].strip()))
                i += 1
            blocks.append({"t": "tbl", "rows": [[_cell(c) for c in r] for r in rows], "header_rows": 1})
            continue
        mi = re.match(r"^!\[(.*?)\]\((.+?)\)$", s)
        if mi:
            blocks.append({"t": "img", "img": ImageSpec((base / mi.group(2)).read_bytes())})
            nxt = lines[i].strip() if i < len(lines) else ""
            if ck.is_caption_text(nxt):
                blocks.append({"t": "cap", "text": norm_caption(nxt)})
                i += 1
            elif mi.group(1):
                n = sum(1 for b in blocks if b["t"] == "img")
                blocks.append({"t": "cap", "text": norm_caption(mi.group(1), "图", n)})
            continue
        mh = re.match(r"^(#{1,6})\s+(.*)$", s) if is_md else None
        if mh:
            b = {"t": "h", "level": 0, "segs": md_inline(mh.group(2).strip())}
            raw_heads.append((b, len(mh.group(1))))
            blocks.append(b)
            continue
        if ck.is_caption_text(s):
            blocks.append({"t": "cap", "text": norm_caption(s)})
            continue
        mo = re.match(r"^(\d+)[.)]\s+(.*)$", s) if is_md else None
        if mo and not ck.looks_like_heading(s):
            blocks.append({"t": "p", "segs": [(f"（{mo.group(1)}）", False)] + md_inline(mo.group(2))})
            continue
        mu = re.match(r"^[-*+]\s+(.*)$", s) if is_md else None
        if mu:
            blocks.append({"t": "p", "segs": md_inline(mu.group(1))})
            continue
        if ck.looks_like_heading(s) and heading_level_by_number(s, numbering):
            blocks.append({"t": "h", "level": heading_level_by_number(s, numbering), "segs": md_inline(s)})
            continue
        blocks.append({"t": "p", "segs": md_inline(s) if is_md else segs_of(s)})
    # 文档名称：front matter / 命令行 / 首个无编号标题或首行
    if not cover.get("title") and not cli_title:
        first = blocks[0] if blocks else None
        if first and first["t"] in ("h", "p"):
            t = seg_text(first["segs"]).strip()
            if not heading_level_by_number(t, numbering) and len(t) <= 40 and "。" not in t:
                cover["title"] = t
                blocks.pop(0)
                raw_heads = [(b, n) for b, n in raw_heads if b is not first]
                notes.append(f"首行“{t}”作为封面文档名称")
    if raw_heads:
        min_h = min(n for _, n in raw_heads)
        for b, n in raw_heads:
            t = seg_text(b["segs"])
            b["level"] = heading_level_by_number(t, numbering) or min(4, n - min_h + 1)
    # 表题与表格配对
    return cover, blocks, meta, notes


META_KEYS = ("seq", "version", "date", "doc_type", "numbering", "toc", "toc_levels", "bold_data", "author")


def _md_row(s):
    s = s.strip().strip("|")
    return [c.strip() for c in s.split("|")]


# ====================================================================== 读取：已有 docx（重排）
TOC_TITLES = {"目录", "目次", "contents"}


def read_docx(path):
    src = Document(path)
    d = ck.Doc(path)
    notes = []
    stats = {"empty": 0, "page_break": 0, "toc": 0, "trim": 0, "fake_heading": 0, "txbx": 0}
    items = []  # 未分类的顺序项
    body_sz = d.resolve(d.default_para_style()).get("sz")

    def image_spec(img_el, ext_el):
        rid = img_el.get("{%s}embed" % ck.R_NS) or img_el.get("{%s}id" % ck.R_NS)
        part = src.part.related_parts.get(rid)
        if part is None:
            raise BuildError(f"图片关系 {rid} 无法解析，停止以免丢图")
        cx = cy = None
        if ext_el is not None:
            cx, cy = int(ext_el.get("cx")), int(ext_el.get("cy"))
        return ImageSpec(part.blob, cx, cy, part.content_type, str(part.partname).rsplit(".", 1)[-1])

    def extent_for(img_el):
        for anc in img_el.iterancestors():
            if anc.tag in ("{%s}inline" % ck.WP_NS, "{%s}anchor" % ck.WP_NS):
                return anc.find("{%s}extent" % ck.WP_NS)
        return None

    def para_item(p):
        info = ck.extract(p)
        stats["page_break"] += info["page_breaks"]
        text = info["text"]
        segs = list(info["segs"])
        stripped = text.strip()
        if stripped != text and stripped:
            stats["trim"] += 1
        segs = _trim_segs(segs)
        imgs = [image_spec(x, extent_for(x)) for x in info["images"]]
        sid_ = d.para_style_id(p)
        props = d.resolve(sid_, p.find(w("pPr")))
        run_sz = None
        for r in p.iter(w("r")):
            sz = r.find("%s/%s" % (w("rPr"), w("sz")))
            if sz is not None and (r.findtext(w("t")) or "").strip():
                run_sz = int(wval(sz))
                break
        return {"el": p, "text": stripped, "segs": segs, "images": imgs, "level": d.heading_level(p),
                "style": d.style_name(sid_), "jc": props.get("jc"), "sz": run_sz or props.get("sz"),
                "bold_all": bool([s for s in segs if s[0].strip()]) and all(b for t, b in segs if t.strip()) or bool(props.get("bold")),
                "page_breaks": info["page_breaks"], "pbb": props.get("page_break_before"),
                "has_sect": p.find("%s/%s" % (w("pPr"), w("sectPr"))) is not None, "txbx": info["txbx"]}

    for kind, el in d.blocks():
        if kind == "p":
            if el in d.toc_paras:
                stats["toc"] += 1
                continue
            it = para_item(el)
            items.append(("p", it))
            for tp in it["txbx"]:
                stats["txbx"] += 1
                items.append(("p", para_item(tp)))
        else:
            items.append(("tbl", read_table(el, d, image_spec, extent_for)))

    # 封面识别：首个目录/标题/分页之前的段落
    cover_lines, start = [], 0
    has_toc = stats["toc"] > 0
    boundary = None
    for idx, (k, it) in enumerate(items):
        if k == "tbl":
            break
        if it["level"] or it["text"].replace(" ", "").lower() in TOC_TITLES:
            boundary = idx
            break
        if it["page_breaks"] or it["has_sect"]:
            boundary = idx + 1
            break
        if idx > 0 and it["pbb"]:
            boundary = idx
            break
    n_lines = sum(1 for j in range(boundary or 0) if items[j][0] == "p" and items[j][1]["text"])
    if boundary is not None and boundary <= 40 and n_lines <= 10 and (has_toc or any(items[j][1]["page_breaks"] or items[j][1]["has_sect"] for j in range(boundary)) or (boundary < len(items) and items[boundary][1].get("pbb"))):
        cover_lines = [items[j][1] for j in range(boundary) if items[j][1]["text"]]
        cover_imgs = sum(len(items[j][1]["images"]) for j in range(boundary))
        start = boundary
    else:
        cover_imgs = 0
    cover = map_cover(cover_lines, notes)
    if cover_imgs:
        notes.append(f"封面上的图片 {cover_imgs} 张未保留：封面只排单位、名称、副标题、版本、编制单位、适用对象、日期七项文字（规范二（二））")

    numbering = ck.detect_numbering([it["text"] for k, it in items[start:]
                                     if k == "p" and (it["level"] or ck.looks_like_heading(it["text"]))])
    blocks = []
    for k, it in items[start:]:
        if k == "tbl":
            blocks.append(it)
            continue
        t = it["text"]
        if not t and not it["images"]:
            stats["empty"] += 1
            continue
        if t.replace(" ", "").lower() in TOC_TITLES and not it["level"]:
            stats["toc"] += 1
            continue
        if t:
            level = it["level"]
            if not level and ck.looks_like_heading(t) and (it["bold_all"] or (it["sz"] and body_sz and it["sz"] > body_sz)):
                level = heading_level_by_number(t, numbering)
                stats["fake_heading"] += 1 if level else 0
            if level:
                blocks.append({"t": "h", "level": min(level, 4), "segs": it["segs"]})
            elif it["style"] == "caption" or ck.is_caption_text(t):
                blocks.append({"t": "cap", "text": t})
            else:
                blocks.append({"t": "p", "segs": it["segs"]})
        for im in it["images"]:
            blocks.append({"t": "img", "img": im})
    for k, msg in (("empty", "删除空段落 {} 个"), ("page_break", "删除手工分页符 {} 个"), ("toc", "移除旧目录段落 {} 个（重新生成目录域）"),
                   ("trim", "去除段首段尾空格 {} 段"), ("fake_heading", "手工标题改套标题样式 {} 个"), ("txbx", "文本框内段落转为正文 {} 段")):
        if stats[k]:
            notes.append(msg.format(stats[k]))
    return cover, blocks, {"cover_images": cover_imgs}, notes


def _trim_segs(segs):
    segs = [list(s) for s in segs]
    while segs and not segs[0][0].strip():
        segs.pop(0)
    while segs and not segs[-1][0].strip():
        segs.pop()
    if segs:
        segs[0][0] = segs[0][0].lstrip()
        segs[-1][0] = segs[-1][0].rstrip()
    return [tuple(s) for s in segs if s[0]]


def read_table(tbl, d, image_spec, extent_for):
    rows = []
    header_rows = 0
    counting = True
    for tr in tbl.findall(w("tr")):
        trpr = tr.find(w("trPr"))
        is_head = trpr is not None and trpr.find(w("tblHeader")) is not None
        if counting and is_head:
            header_rows += 1
        else:
            counting = False
        row = []
        for tc in tr.findall(w("tc")):
            tcpr = tc.find(w("tcPr"))
            span = 1
            vmerge = None
            if tcpr is not None:
                gs = tcpr.find(w("gridSpan"))
                if gs is not None:
                    span = int(wval(gs))
                vm = tcpr.find(w("vMerge"))
                if vm is not None:
                    vmerge = "restart" if wval(vm) == "restart" else "continue"
            cell_items = []
            for p in tc.iter(w("p")):
                info = ck.extract(p)
                segs = _trim_segs(info["segs"])
                if seg_text(segs).strip():
                    cell_items.append(("p", segs))
                for x in info["images"]:
                    cell_items.append(("img", image_spec(x, extent_for(x))))
            row.append({"items": cell_items or [("p", [])], "span": span, "vmerge": vmerge})
        rows.append(row)
    return {"t": "tbl", "rows": rows, "header_rows": max(1, header_rows)}


COVER_LABELS = (("version", r"^(版本[:：]|（?\(?[Vv]\d)"), ("dept", r"^(编制单位|编制部门|部门)[:：]"),
                ("scope", r"^(适用对象|适用范围|适用角色)[:：]"), ("date", r"^日期[:：]|^\d{4}年\d{1,2}月(\d{1,2}日)?$"))


UNIT_RE = r"(公司|协会|集团|中心|研究院|研究所|学院|大学|委员会|局|厅|办公室)$"


def map_cover(lines, notes):
    """封面行：字号最大的是文档名称，之前一行是单位；之后带“版本：”“编制单位：”“适用对象：”“日期：”的按标签认，
    第一行不带标签的是副标题。"""
    if not lines:
        return {}
    texts = [x["text"] for x in lines]
    ti = max(range(len(lines)), key=lambda j: (lines[j]["sz"] or 0, -j))
    cover = {"title": texts[ti]}
    before = texts[:ti]
    extra = []
    if before:
        cover["unit"] = before[0]
        extra += before[1:]
    for t in texts[ti + 1:]:
        key = next((k for k, pat in COVER_LABELS if re.match(pat, t)), None)
        if key is None and "unit" not in cover and re.search(UNIT_RE, t):
            key = "unit"  # 单位名称写在文档名称下方的封面
        if key and key not in cover:
            cover[key] = t
        elif key is None and "subtitle" not in cover:
            cover["subtitle"] = t
        else:
            extra.append(t)
    if extra:
        raise BuildError("封面行无法一一对应：" + "、".join(extra) + "；请用 --cover-json 指定封面")
    notes.append("识别封面：" + "；".join(f"{k}={v}" for k, v in cover.items()))
    return cover


# ====================================================================== 写出
SETTINGS_ORDER = (
    "writeProtection view zoom removePersonalInformation removeDateAndTime doNotDisplayPageBoundaries displayBackgroundShape "
    "printPostScriptOverText printFractionalCharacterWidth printFormsData embedTrueTypeFonts embedSystemFonts saveSubsetFonts "
    "saveFormsData mirrorMargins alignBordersAndEdges bordersDoNotSurroundHeader bordersDoNotSurroundFooter gutterAtTop "
    "hideSpellingErrors hideGrammaticalErrors activeWritingStyle proofState formsDesign attachedTemplate linkStyles "
    "stylePaneFormatFilter stylePaneSortMethod documentType mailMerge revisionView trackRevisions doNotTrackMoves "
    "doNotTrackFormatting documentProtection autoFormatOverride styleLockTheme styleLockQFSet defaultTabStop autoHyphenation "
    "consecutiveHyphenLimit hyphenationZone doNotHyphenateCaps showEnvelope summaryLength clickAndTypeStyle defaultTableStyle "
    "evenAndOddHeaders bookFoldRevPrinting bookFoldPrinting bookFoldPrintingSheets drawingGridHorizontalSpacing "
    "drawingGridVerticalSpacing displayHorizontalDrawingGridEvery displayVerticalDrawingGridEvery "
    "doNotUseMarginsForDrawingGridOrigin drawingGridHorizontalOrigin drawingGridVerticalOrigin doNotShadeFormData "
    "noPunctuationKerning characterSpacingControl printTwoOnOne strictFirstAndLastChars noLineBreaksAfter noLineBreaksBefore "
    "savePreviewPicture doNotValidateAgainstSchema saveInvalidXml ignoreMixedContent alwaysShowPlaceholderText "
    "doNotDemarcateInvalidXml saveXmlDataOnly useXSLTWhenSaving saveThroughXslt showXMLTags alwaysMergeEmptyNamespace "
    "updateFields hdrShapeDefaults footnotePr endnotePr compat docVars rsids mathPr attachedSchema themeFontLang "
    "clrSchemeMapping doNotIncludeSubdocsInStats doNotAutoCompressPictures forceUpgrade captions readModeInkLockDown "
    "smartTagType schemaLibrary shapeDefaults doNotEmbedSmartTags decimalSymbol listSeparator").split()


class Writer:
    def __init__(self, spec, image_width_cm=None):
        self.spec = spec
        self.doc = Document()
        self.body = self.doc.element.body
        self.image_width_cm = image_width_cm
        self._img_seq = 0
        self._setup_styles()
        self._setup_settings()
        self._setup_page(self.doc.sections[0])

    # --- 样式
    def _fonts(self, east):
        return {"ascii": self.spec["latin_font"], "hAnsi": self.spec["latin_font"], "eastAsia": east, "cs": self.spec["latin_font"]}

    def _rpr(self, parent, east, sz, bold):
        r = sub(parent, "rPr")
        sub(r, "rFonts", **self._fonts(east))
        sub(r, "b", val=1 if bold else 0)
        sub(r, "bCs", val=1 if bold else 0)
        sub(r, "color", val=self.spec["color"])
        sub(r, "sz", val=sz)
        sub(r, "szCs", val=sz)
        return r

    @staticmethod
    def _ppr(parent, keep_next=False, keep_lines=False, pbb=False, tabs=None, spacing=None, ind=None, jc=None, outline=None):
        p = sub(parent, "pPr")
        if keep_next:
            sub(p, "keepNext")
        if keep_lines:
            sub(p, "keepLines")
        if pbb:
            sub(p, "pageBreakBefore")
        if tabs:
            t = sub(p, "tabs")
            for val, pos, leader in tabs:
                sub(t, "tab", val=val, pos=pos, leader=leader)
        if spacing:
            sub(p, "spacing", **spacing)
        if ind is not None:
            sub(p, "ind", **ind)
        if jc:
            sub(p, "jc", val=jc)
        if outline is not None:
            sub(p, "outlineLvl", val=outline)
        return p

    def _style(self, style_id, name, stype="paragraph", based="Normal", nxt=None, ui=None, semi=False):
        styles = self.doc.styles.element
        found = None
        for st in list(styles.findall(w("style"))):
            n = st.find(w("name"))
            if st.get(w("styleId")) == style_id or (n is not None and wval(n) == name and st.get(w("type")) == stype):
                if found is None:
                    found = st
                else:
                    styles.remove(st)
        el = found if found is not None else sub(styles, "style")
        for ch in list(el):
            el.remove(ch)
        for a in list(el.attrib):
            del el.attrib[a]
        el.set(w("type"), stype)
        if style_id == "Normal":
            el.set(w("default"), "1")
        el.set(w("styleId"), style_id)
        sub(el, "name", val=name)
        if based and style_id != "Normal":
            sub(el, "basedOn", val=based)
        if nxt:
            sub(el, "next", val=nxt)
        if ui is not None:
            sub(el, "uiPriority", val=ui)
        if semi:
            sub(el, "semiHidden")
            sub(el, "unhideWhenUsed")
        sub(el, "qFormat")
        return el

    @staticmethod
    def _sp(line=None, before=None, after=None, before_lines=None, after_lines=None):
        d = {}
        if before is not None or before_lines is not None:
            d["before"] = before or 0
        if before_lines is not None:
            d["beforeLines"] = before_lines
        if after is not None or after_lines is not None:
            d["after"] = after or 0
        if after_lines is not None:
            d["afterLines"] = after_lines
        if line is not None:
            d["line"] = line
            d["lineRule"] = "auto"
        return d

    def _spx(self, x):
        """按参数里出现的键生成 spacing：line、before/after（twips）或 before_lines/after_lines（百分之一行）。"""
        return self._sp(x.get("line"), x.get("before"), x.get("after"), x.get("before_lines"), x.get("after_lines"))

    NOIND = {"left": 0, "leftChars": 0, "firstLine": 0, "firstLineChars": 0}

    def _setup_styles(self):
        s = self.spec
        styles = self.doc.styles.element
        # docDefaults：去掉主题字体
        dd = styles.find(w("docDefaults"))
        for ch in list(dd):
            dd.remove(ch)
        rpd = sub(sub(dd, "rPrDefault"), "rPr")
        sub(rpd, "rFonts", **self._fonts(s["body"]["east_asia"]))
        sub(rpd, "sz", val=s["body"]["sz"])
        sub(rpd, "szCs", val=s["body"]["sz"])
        sub(rpd, "lang", val="en-US", eastAsia="zh-CN", bidi="ar-SA")
        ppd = sub(sub(dd, "pPrDefault"), "pPr")
        sub(ppd, "spacing", after=0, line=240, lineRule="auto")

        b = s["body"]
        st = self._style("Normal", "Normal", based=None)
        self._ppr(st, spacing=self._spx(b), ind={"firstLine": 0, "firstLineChars": b["first_line_chars"]}, jc=b["jc"])
        self._rpr(st, b["east_asia"], b["sz"], b["bold"])

        for lvl, h in s["headings"].items():
            st = self._style(h["style_id"], h["name"], nxt="Normal", ui=9)
            self._ppr(st, keep_next=True, keep_lines=True, spacing=self._spx(h), ind=self.NOIND, jc="left", outline=h["outline"])
            self._rpr(st, h["east_asia"], h["sz"], h["bold"])

        c = s["caption"]
        st = self._style(c["style_id"], c["name"], nxt="Normal", ui=35, semi=True)
        self._ppr(st, spacing=self._spx(c), ind=self.NOIND, jc=c["jc"])
        self._rpr(st, c["east_asia"], c["sz"], c["bold"])
        tc_ = s["table_caption"]
        st = self._style(sid(tc_["style"]), tc_["style"], based=c["style_id"], nxt="Normal")
        self._ppr(st, keep_next=True, spacing=self._spx(tc_))

        im = s["image"]
        st = self._style(sid(im["style"]), im["style"], nxt="Normal")
        self._ppr(st, keep_next=True, spacing=self._spx(im), ind=self.NOIND, jc=im["jc"])

        bat = s["body_after_table"]
        st = self._style(sid(bat["style"]), bat["style"], nxt="Normal")
        self._ppr(st, spacing=self._sp(None, 0, None, bat["before_lines"]))

        tb = s["table"]
        for role, name in tb["styles"].items():
            jc = {"header": "center", "left": "left", "right": "right", "center": "center"}[role]
            st = self._style(sid(name), name)
            self._ppr(st, spacing=self._spx(tb), ind=self.NOIND, jc=jc)
            self._rpr(st, tb["east_asia"], tb["sz"], role == "header")

        ts = self._style(sid(tb["style"]), tb["style"], stype="table", based="TableNormal", ui=59)
        tpr = sub(ts, "tblPr")
        bd = sub(tpr, "tblBorders")
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            sub(bd, side, val="single", sz=tb["border_sz"], space=0, color=tb["border_color"])
        mar = sub(tpr, "tblCellMar")
        sub(mar, "left", w=tb["cell_margin_lr"], type="dxa")
        sub(mar, "right", w=tb["cell_margin_lr"], type="dxa")

        kd = self._style(sid(s["key_data"]["style"]), s["key_data"]["style"], stype="character", based=None, ui=22)
        r = sub(kd, "rPr")
        sub(r, "b")
        sub(r, "bCs")

        if s["layout"] == "article":
            at = s["title"]
            st = self._style(sid(at["style"]), at["style"], nxt="Normal")
            self._ppr(st, keep_next=True, spacing=self._spx(at), ind=self.NOIND, jc=at["jc"])
            self._rpr(st, at["east_asia"], at["sz"], at["bold"])
            return

        tab = s["toc_tab"]
        for key in ("toc1", "toc2"):
            t = s[key]
            st = self._style(t["style_id"], t["name"], nxt="Normal", ui=39, semi=True)
            ind = dict(self.NOIND)
            ind["leftChars"] = t["left_chars"]
            self._ppr(st, tabs=[("right", tab["pos"], tab["leader"])], spacing=self._sp(t["line"], 0, 0), ind=ind, jc="left")
            self._rpr(st, t["east_asia"], t["sz"], t["bold"])

        for cv in s["cover"]:
            st = self._style(sid(cv["style"]), cv["style"])
            self._ppr(st, spacing=self._sp(s["cover_line"], cv["before"], cv["after"]), ind=self.NOIND, jc="center")
            self._rpr(st, cv["east_asia"], cv["sz"], cv["bold"])

        tt = s["toc_title"]
        st = self._style(sid(tt["style"]), tt["style"], nxt="Normal")
        self._ppr(st, pbb=tt["page_break_before"], spacing=self._sp(tt["line"], tt["before"], tt["after"]), ind=self.NOIND, jc=tt["jc"])
        self._rpr(st, tt["east_asia"], tt["sz"], tt["bold"])

        for key, style_id in (("header", "Header"), ("footer", "Footer")):
            hf = s[key]
            st = self._style(style_id, style_id.lower(), ui=99, semi=True)
            ppr = self._ppr(st, spacing=self._sp(240, 0, 0), ind=self.NOIND, jc=hf["jc"])
            if hf.get("border"):
                bdr = etree.Element(w("pBdr"))
                sub(bdr, "bottom", **hf["border"])
                ppr.find(w("spacing")).addprevious(bdr)
            self._rpr(st, hf["east_asia"], hf["sz"], hf["bold"])

    def _setup_settings(self):
        """不压缩图像（规范五（三））；有目录时另设 updateFields（finalize_package 在无目录时删掉）。按 CT_Settings 顺序插入。"""
        st = self.doc.settings.element
        for tag in ("updateFields", "trackRevisions", "doNotAutoCompressPictures"):
            for el in st.findall(w(tag)):
                st.remove(el)
        for tag in ("updateFields", "doNotAutoCompressPictures"):
            el = etree.Element(w(tag))
            if tag == "updateFields":
                el.set(w("val"), "true")
            idx = SETTINGS_ORDER.index(tag)
            for ch in st:
                name = etree.QName(ch).localname
                if name in SETTINGS_ORDER and SETTINGS_ORDER.index(name) > idx:
                    ch.addprevious(el)
                    break
            else:
                st.append(el)

    def _setup_page(self, sec):
        pg = self.spec["page"]
        sec.page_width, sec.page_height = Emu(pg["width"] * EMU_PER_TWIP), Emu(pg["height"] * EMU_PER_TWIP)
        sec.top_margin, sec.bottom_margin = Emu(pg["top"] * EMU_PER_TWIP), Emu(pg["bottom"] * EMU_PER_TWIP)
        sec.left_margin, sec.right_margin = Emu(pg["left"] * EMU_PER_TWIP), Emu(pg["right"] * EMU_PER_TWIP)
        sec.header_distance, sec.footer_distance = Emu(pg["header"] * EMU_PER_TWIP), Emu(pg["footer"] * EMU_PER_TWIP)
        sec.gutter = Emu(pg["gutter"])

    # --- 段落
    def para(self, style_id, segs=None):
        """segs 元素为 (文字, 是否加粗) 或 (文字, 是否加粗, 字符样式ID)。"""
        p = self.doc.add_paragraph()
        p._p.get_or_add_pPr().style = style_id
        for seg in segs or []:
            text, bold = seg[0], seg[1]
            if not text:
                continue
            r = p.add_run(text)
            cjk_hint(r._r, text)
            nobreak_hyphens(r._r)
            if len(seg) > 2 and seg[2]:
                sub(r._r.get_or_add_rPr(), "rStyle", val=seg[2])
            elif bold:
                r.bold = True
        return p

    def cover(self, cover):
        """封面 7 行，缺项由 render 预先报错；带标签的行（版本、编制单位、适用对象、日期）自动补标签。"""
        last = None
        for cv in self.spec["cover"]:
            last = self.para(sid(cv["style"]), segs_of(cover_line(cv, cover[cv["key"]])))
        return last

    def article_title(self, title):
        return self.para(sid(self.spec["title"]["style"]), segs_of(title))

    def toc(self, levels=1):
        """目录标题＋TOC 域。域结果只写提示语，不手工敲条目和页码；打开 Word 时按 updateFields 自动更新。返回目录最后一段。"""
        tt = self.spec["toc_title"]
        self.para(sid(tt["style"]), segs_of(tt["text"]))
        p = self.para(self.spec["toc1"]["style_id"])
        self._fld(p, "begin", dirty=True)
        it = sub(sub(p._p, "r"), "instrText")
        it.set(XML_SPACE, "preserve")
        it.text = " %s " % self.spec["toc_instr"].format(levels=levels)
        self._fld(p, "separate")
        r = sub(p._p, "r")
        t = sub(r, "t")
        t.set(XML_SPACE, "preserve")
        t.text = self.spec["toc_placeholder"]
        cjk_hint(r, t.text)
        self._fld(p, "end")
        return p

    @staticmethod
    def _fld(p, kind, dirty=False):
        fc = sub(sub(p._p, "r"), "fldChar", fldCharType=kind)
        if dirty:
            fc.set(w("dirty"), "true")

    def image(self, im, style_id=None, max_emu=None):
        p = self.para(style_id or sid(self.spec["image"]["style"]))
        self._add_picture(p, im, max_emu)
        return p

    def _add_picture(self, p, im, max_emu=None):
        max_emu = max_emu or self.spec["image"]["max_width"] * EMU_PER_TWIP
        run = p.add_run()
        try:
            pic = run.add_picture(io.BytesIO(im.blob))
            cx, cy = (im.cx, im.cy) if im.cx else (pic.width, pic.height)
            inline = pic._inline
        except UnrecognizedImageError:
            if not im.cx:
                raise BuildError("无法识别的图片格式且无原始尺寸，停止以免丢图")
            self._img_seq += 1
            pn = PackURI(f"/word/media/wsf_img{self._img_seq}.{im.ext or 'bin'}")
            part = Part(pn, im.content_type or "application/octet-stream", im.blob, self.doc.part.package)
            rid = self.doc.part.relate_to(part, RT.IMAGE)
            inline = CT_Inline.new_pic_inline(9000 + self._img_seq, rid, pn.filename, Emu(im.cx), Emu(im.cy))
            run._r.add_drawing(inline)
            cx, cy = im.cx, im.cy
        want = int(self.image_width_cm * 360000) if self.image_width_cm else None
        if im.width_cm:
            want = int(im.width_cm * 360000)
        if want:
            cy, cx = int(cy * want / cx), want
        if cx > max_emu:
            cy, cx = int(cy * max_emu / cx), max_emu
        ext = inline.find("{%s}extent" % ck.WP_NS)
        ext.set("cx", str(int(cx)))
        ext.set("cy", str(int(cy)))
        for e in inline.iter("{%s}ext" % ck.A_NS):
            e.set("cx", str(int(cx)))
            e.set("cy", str(int(cy)))

    def table(self, blk):
        tb = self.spec["table"]
        rows = blk["rows"]
        ncols = max(sum(c["span"] for c in r) for r in rows)
        hdr = blk.get("header_rows", 1)
        widths = self._col_widths(rows, ncols, tb["width"])
        aligns = self._col_aligns(rows[hdr:], ncols, tb["short_value_max_chars"])
        tbl = etree.Element(w("tbl"))
        tpr = sub(tbl, "tblPr")
        sub(tpr, "tblStyle", val=sid(tb["style"]))
        sub(tpr, "tblW", w=tb["width"], type="dxa")
        sub(tpr, "jc", val="center")
        sub(tpr, "tblLayout", type="fixed")
        sub(tpr, "tblLook", val="04A0", firstRow=1, lastRow=0, firstColumn=0, lastColumn=0, noHBand=1, noVBand=1)
        grid = sub(tbl, "tblGrid")
        for wd in widths:
            sub(grid, "gridCol", w=wd)
        self.body.sectPr.addprevious(tbl) if self.body.sectPr is not None else self.body.append(tbl)
        for ri, row in enumerate(rows):
            tr = sub(tbl, "tr")
            trpr = sub(tr, "trPr")
            sub(trpr, "cantSplit")
            if ri < hdr:
                sub(trpr, "tblHeader")
            gi = 0
            for cell in row:
                span = cell["span"]
                tc = sub(tr, "tc")
                tcpr = sub(tc, "tcPr")
                sub(tcpr, "tcW", w=sum(widths[gi:gi + span]), type="dxa")
                if span > 1:
                    sub(tcpr, "gridSpan", val=span)
                if cell.get("vmerge") == "restart":
                    sub(tcpr, "vMerge", val="restart")
                elif cell.get("vmerge") == "continue":
                    sub(tcpr, "vMerge")
                sub(tcpr, "vAlign", val="center")
                role = "header" if ri < hdr else (aligns[gi] if span == 1 else "left")
                style_id = sid(tb["styles"][role])
                cell_w = sum(widths[gi:gi + span]) - 2 * tb["cell_margin_lr"]
                for kind, val in cell["items"]:
                    segs = ([(t, False) for t, _ in val] if ri < hdr else val) if kind == "p" else None
                    tmp = self.para(style_id, segs)
                    if kind == "img":
                        self._add_picture(tmp, val, cell_w * EMU_PER_TWIP)
                    tc.append(tmp._p)
                gi += span
        return tbl

    @staticmethod
    def _disp_len(s):
        return sum(1 if ord(ch) > 0x2e80 else 0.55 for ch in s)

    def _col_widths(self, rows, ncols, total):
        need = [2.0] * ncols
        for r in rows:
            gi = 0
            for c in r:
                if c["span"] == 1 and gi < ncols:
                    for kind, val in c["items"]:
                        if kind == "p":
                            need[gi] = max(need[gi], min(24.0, self._disp_len(seg_text(val))))
                gi += c["span"]
        weights = [n + 1 for n in need]
        tot = sum(weights)
        widths = [int(total * x / tot) for x in weights]
        widths[-1] += total - sum(widths)
        return widths

    @staticmethod
    def _col_aligns(rows, ncols, short_max):
        num = re.compile(r"^[-+−]?\d[\d,]*(\.\d+)?%?$")
        date = re.compile(r"^(\d{4}[.\-/年]\d{1,2}([.\-/月]\d{1,2}日?)?|\d{1,2}[-/]\d{1,2}(\s\d{1,2}:\d{2})?|\d{1,2}:\d{2})$")
        cols = [[] for _ in range(ncols)]
        for r in rows:
            gi = 0
            for c in r:
                if c["span"] == 1 and c.get("vmerge") != "continue" and gi < ncols:
                    t = "\n".join(seg_text(v) for k, v in c["items"] if k == "p").strip()
                    if t:
                        cols[gi].append(t)
                gi += c["span"]
        out = []
        for vals in cols:
            if vals and all(num.match(v) for v in vals):
                out.append("right")
            elif vals and all(date.match(v) or len(v) <= short_max for v in vals):
                out.append("center")
            else:
                out.append("left")
        return out

    # --- 页眉页脚与分节
    def finish_sections(self, toc_para):
        """封面＋目录为第 1 节，正文为第 2 节（下一页分节）。"""
        anchor = toc_para
        self.doc.add_section(WD_SECTION.NEW_PAGE)
        # add_section 在末尾新增了一个只含 sectPr 的空段，把 sectPr 移到封面/目录最后一段
        holder = self.body.findall(w("p"))[-1]
        sp = holder.find("%s/%s" % (w("pPr"), w("sectPr")))
        anchor._p.get_or_add_pPr().append(sp)
        self.body.remove(holder)
        return anchor

    def headers(self, header_text):
        """第1节（封面＋目录）页眉页脚为空；第2节（正文）页眉写“文档名称（V版本）”，页脚 PAGE 域，页码从 1 起。
        header_text 为空：委托人要求不显示页眉，页眉段落保留样式但不写文字。"""
        s = self.spec
        s1, s2 = self.doc.sections[0], self.doc.sections[1]
        s1.different_first_page_header_footer = False
        s2.different_first_page_header_footer = False
        for part, style in ((s1.header, "Header"), (s1.footer, "Footer"), (s2.header, "Header")):
            part.is_linked_to_previous = False
            part.paragraphs[0]._p.get_or_add_pPr().style = style
        if header_text:
            r = s2.header.paragraphs[0].add_run(header_text)
            cjk_hint(r._r, header_text)
        f = s2.footer
        f.is_linked_to_previous = False
        p = f.paragraphs[0]
        p._p.get_or_add_pPr().style = "Footer"
        for kind in ("begin", None, "separate", "1", "end"):
            r = sub(p._p, "r")
            if kind in ("begin", "separate", "end"):
                sub(r, "fldChar", fldCharType=kind)
            elif kind is None:
                it = sub(r, "instrText")
                it.set(XML_SPACE, "preserve")
                it.text = " %s " % s["footer"]["field"]
            else:
                sub(r, "t").text = kind
        sp2 = s2._sectPr
        pn = etree.Element(w("pgNumType"))
        pn.set(w("fmt"), "decimal")
        pn.set(w("start"), "1")
        for tag in ("cols", "formProt", "vAlign", "noEndnote", "titlePg", "textDirection", "bidi", "rtlGutter", "docGrid"):
            el = sp2.find(w(tag))
            if el is not None:
                el.addprevious(pn)
                break
        else:
            sp2.append(pn)


def cover_line(cv, value):
    """封面行文字：有标签的补上标签（“版本：”“编制单位：”“适用对象：”“日期：”），已带标签或同类前缀的不重复加。"""
    v = str(value).strip()
    label = cv["label"]
    if not label:
        return v
    if cv["key"] == "version":
        m = re.search(r"[Vv]?(\d+(?:\.\d+)*)", v)
        return f"{label}V{m.group(1)}" if m else v
    if re.match(r"^[^：:]{2,6}[：:]", v):
        return v
    return label + v


# ---------------------------------------------------------------------- 关键数据
def _key_data_re(spec):
    units = "|".join(re.escape(u) for u in sorted(spec["key_data"]["units"], key=len, reverse=True))
    return re.compile(r"(?<![A-Za-z0-9.第])(\d+(?:\.\d+)?)((?:多|余)?(?:[万亿])?(?:%s)?)" % units)


NOT_DATA_AFTER = "年月日号时点版级期"


def data_numbers(text, kd_re):
    """标题中的数据值（去掉标题编号，跳过日期、版本号）。"""
    text = ck.strip_number(text)
    out = set()
    for m in kd_re.finditer(text):
        after = text[m.end():m.end() + 1]
        if not m.group(2) and after and after in NOT_DATA_AFTER:
            continue
        if m.start() and text[m.start() - 1] in "Vv":
            continue
        out.add(m.group(1))
    return out


def mark_key_data(segs, kd_re, style_id, mode, nums):
    """把正文中的数据拆成独立片段并标记字符样式。core：只标与所在章节标题同值的数据；all：全部“数字＋单位”。"""
    out, n = [], 0
    for seg in segs:
        text, bold = seg[0], seg[1]
        if bold or not text:
            out.append(seg)
            continue
        pos = 0
        for m in kd_re.finditer(text):
            after = text[m.end():m.end() + 1]
            has_unit = bool(m.group(2))
            if not has_unit and after and (after in NOT_DATA_AFTER or after.isdigit()):
                continue
            if mode == "all" and not has_unit:
                continue
            if mode == "core" and m.group(1) not in nums:
                continue
            if m.start() > pos:
                out.append((text[pos:m.start()], False))
            out.append((m.group(0), False, style_id))
            n += 1
            pos = m.end()
        if pos < len(text):
            out.append((text[pos:], False))
    return out, n


def finalize_package(doc, title, author, toc):
    """交付前清理：文件属性写成本文档的标题、作者和当前时间，去掉 python-docx 模板留下的
    “python-docx”作者、2013 年时间和缩略图；不配目录时不设 updateFields，免得打开时弹出更新域提示。"""
    cp = doc.core_properties
    now = dt.datetime.now(dt.timezone.utc).replace(microsecond=0, tzinfo=None)
    cp.title = title or ""
    cp.author = author or ""
    cp.last_modified_by = author or ""
    cp.comments = ""
    cp.subject = cp.keywords = cp.category = ""
    cp.created = cp.modified = now
    cp.revision = 1
    rels = doc.part.package.rels
    for rid, rel in list(rels.items()):
        if rel.reltype.endswith("/metadata/thumbnail"):
            rels.pop(rid)
    if not toc:
        st = doc.settings.element
        for el in st.findall(w("updateFields")):
            st.remove(el)


COVER_NAMES = {"unit": "单位名称", "title": "文档名称", "subtitle": "副标题", "version": "版本号", "dept": "编制单位",
               "scope": "适用对象", "date": "日期"}


def full_cover(spec, cover, version, date):
    """合并缺省值、版本号与日期，返回封面 7 项；缺项报错（规范二（二）首页信息不得缺项，版本号不得留空）。"""
    out = dict(spec.get("cover_defaults", {}))
    out.update({k: v for k, v in cover.items() if v})
    if version:
        out["version"] = f"V{str(version).lstrip('Vv')}"
    if date and not out.get("date"):
        out["date"] = f"{date.year}年{date.month}月{date.day}日"
    if spec["layout"] == "standard":
        missing = [COVER_NAMES[cv["key"]] for cv in spec["cover"] if not out.get(cv["key"])]
        if missing:
            raise BuildError("封面缺少" + "、".join(missing) + "（规范二（二）首页信息不得缺项）；"
                             "用 --subtitle、--scope、--version 等参数或 JSON 的 cover/meta 补上")
    elif not out.get("title"):
        raise BuildError("缺少文章标题：用 --title、JSON 的 cover.title 或 front matter 的 title 指定")
    return out


def render(spec, cover, blocks, image_width_cm=None, toc=True, bold_data="off", show_header=True, author="", toc_levels=1):
    """返回 (Document, 统计)。cover 为 full_cover 的结果。标准版式：封面＋目录一节、正文一节；公众号版式：标题＋正文一节。"""
    wr = Writer(spec, image_width_cm)
    std = spec["layout"] == "standard"
    toc = toc and std
    finalize_package(wr.doc, cover["title"], author, toc)
    if std:
        last_cover = wr.cover(cover)
        wr.finish_sections(wr.toc(toc_levels) if toc else last_cover)
    else:
        wr.article_title(cover["title"])
    stats = {"toc_levels": toc_levels if toc else 0, "key_data": 0}
    kd_re, kd_style = _key_data_re(spec), sid(spec["key_data"]["style"])
    head_nums = {}
    after_table = False
    max_level = max(int(k) for k in spec["headings"])
    for b in blocks:
        t = b["t"]
        if t == "tbl":
            wr.table(b)
            after_table = True
            continue
        if t == "h":
            # 标题字形完全由标题样式决定，不保留手工加粗
            text = seg_text(b["segs"])
            level = min(b["level"], max_level)
            head_nums = {lv: v for lv, v in head_nums.items() if lv < level}
            head_nums[level] = data_numbers(text, kd_re)
            p = wr.para(spec["headings"][str(level)]["style_id"], [(text, False)])
        elif t == "p":
            segs = b["segs"]
            if bold_data != "off":
                nums = set().union(*head_nums.values()) if head_nums else set()
                segs, n = mark_key_data(segs, kd_re, kd_style, bold_data, nums)
                stats["key_data"] += n
            p = wr.para(sid(spec["body_after_table"]["style"]) if after_table else "Normal", segs)
            after_table = False
            continue
        elif t == "cap":
            is_table_cap = b["text"].startswith("表")
            style_id = sid(spec["table_caption"]["style"]) if is_table_cap else spec["caption"]["style_id"]
            p = wr.para(style_id, segs_of(b["text"]))
            if is_table_cap:
                after_table = False
                continue
        elif t == "img":
            p = wr.image(b["img"])
        if after_table:
            sp = etree.Element(w("spacing"))
            sp.set(w("beforeLines"), str(spec["body_after_table"]["before_lines"]))
            p._p.get_or_add_pPr().append(sp)
        after_table = False
    if std:
        header_text = spec["header"]["template"].format(title=cover["title"], version=cover["version"].lstrip("Vv")) if show_header else ""
        wr.headers(header_text)
    return wr.doc, stats


# ====================================================================== 命名、落盘、自检
def output_name(spec, title, seq, version, date):
    """标准版式：名称-YYMMDD-V版本；对外文稿：编号. 月日-标题（规范六（一））。名称中的空格去掉，“/”改全角。"""
    safe = re.sub(r"\s+", "", title).replace("/", "／") if spec["layout"] == "standard" else title.replace("/", "／")
    if spec["layout"] == "standard":
        v = str(version).lstrip("Vv")
        return spec["naming"]["standard"].format(title=safe, yymmdd=date.strftime("%y%m%d"), version=v)
    name = spec["naming"]["article"].format(seq=seq, month=date.month, day=date.day, title=safe)
    if seq in (None, ""):
        name = name.split(". ", 1)[1]
    return name


def body_texts(path):
    """用于内容保全比对：正文文字序列、图片数、表格单元格文字。"""
    d = ck.Doc(path)
    texts, imgs, tables = [], 0, []
    for kind, el in d.blocks():
        if kind == "p":
            if el in d.toc_paras:
                continue
            info = ck.extract(el)
            t = info["text"].strip()
            imgs += len(info["images"])
            if t and t.replace(" ", "").lower() not in TOC_TITLES:
                texts.append(t)
            for tp in info["txbx"]:
                tt = ck.plain(tp).strip()
                if tt:
                    texts.append(tt)
        else:
            grid = []
            for tr in el.findall(w("tr")):
                row = []
                for tc in tr.findall(w("tc")):
                    cell = [ck.plain(p).strip() for p in tc.iter(w("p"))]
                    row.append([c for c in cell if c])
                    imgs += sum(len(ck.extract(p)["images"]) for p in tc.iter(w("p")))
                grid.append(row)
            tables.append(grid)
    return texts, imgs, tables


def main(argv=None):
    ap = argparse.ArgumentParser(description="按总编室《文档编写规范》生成/重排 Word 文档")
    ap.add_argument("input", help=".json / .md / .txt / .docx")
    ap.add_argument("--out-dir", default=".", help="输出目录（默认当前目录）")
    ap.add_argument("--doc-type", choices=("general", "manual", "article"),
                    help="文种：general 通用文档（默认，中文编号）；manual 功能类文档（小数编号）；article 对外文稿（公众号版式）")
    ap.add_argument("--title", help="文档名称（封面、页眉、文件名）")
    ap.add_argument("--subtitle", help="封面副标题")
    ap.add_argument("--unit", help="封面单位名称，默认安星达（西安）科技有限公司")
    ap.add_argument("--dept", help="封面编制单位，默认总编室")
    ap.add_argument("--scope", help="封面适用对象，如“企业管理员”")
    ap.add_argument("--date-line", help="封面日期行，默认按 --date 写成“日期：YYYY年M月D日”")
    ap.add_argument("--cover-json", help="封面 JSON 文件（键 unit、title、subtitle、dept、scope、date），覆盖自动识别结果")
    ap.add_argument("--version", help="版本号（通用文档、功能类文档必填），如 2 或 2.0")
    ap.add_argument("--seq", help="对外文稿编号，如 135")
    ap.add_argument("--date", help="发送日期 YYYY-MM-DD，默认今天")
    ap.add_argument("--author", help="文件属性中的作者，默认留空；JSON 可写 meta.author")
    ap.add_argument("--image-width-cm", type=float, help="同组图片统一宽度（厘米），不超过版心")
    ap.add_argument("--toc", choices=("auto", "on", "off"),
                    help="目录：auto（默认）正文超过5页时生成；on 强制生成；off 不生成")
    ap.add_argument("--toc-levels", type=int, choices=(1, 2), help="目录列几级标题，默认 1")
    ap.add_argument("--bold-data", choices=("off", "core", "all"),
                    help="关键数据加粗：off（默认）；core 只加粗与章节标题同值的数据；all 加粗全部“数字＋单位”")
    ap.add_argument("--no-toc", action="store_true", help="委托人要求不配目录，不受5页规则限制；JSON 可写 meta.toc=\"none\"")
    ap.add_argument("--no-header", action="store_true", help="委托人要求不显示页眉；默认正文页眉写“文档名称（V版本）”")
    a = ap.parse_args(argv)

    src = Path(a.input)
    ext = src.suffix.lower()
    try:
        if ext == ".json":
            cover, blocks, meta, notes = read_json(src)
        elif ext in (".md", ".markdown", ".txt"):
            cover, blocks, meta, notes = read_text(src, a.title)
        elif ext == ".docx":
            cover, blocks, meta, notes = read_docx(src)
        else:
            raise BuildError(f"不支持的输入类型：{ext}")
        doc_type = a.doc_type or meta.get("doc_type") or "general"
        spec = ck.spec_for_type(doc_type)
        detected_cover = [v for v in cover.values() if v]
        if a.cover_json:
            cover = json.loads(Path(a.cover_json).read_text(encoding="utf-8"))
            notes.append("封面按 --cover-json 指定")
        for k, v in (("title", a.title), ("subtitle", a.subtitle), ("unit", a.unit), ("dept", a.dept),
                     ("scope", a.scope), ("date", a.date_line)):
            if v:
                cover[k] = v
        seq = a.seq or meta.get("seq")
        version = a.version or meta.get("version")
        if not version and cover.get("version"):
            m = re.search(r"[Vv](\d+(?:\.\d+)*)", cover["version"])
            version = m.group(1) if m else None
        date = dt.date.fromisoformat(a.date or meta.get("date") or dt.date.today().isoformat())
        std = spec["layout"] == "standard"
        if std and not version:
            raise BuildError("缺少版本号：用 --version 或 JSON 的 meta.version 指定（规范二（二）版本号不得留空）")
        cover = full_cover(spec, cover, version, date)
        toc_mode = a.toc or meta.get("toc") or "auto"
        client_no_toc = a.no_toc or toc_mode == "none"
        if client_no_toc or not std:
            toc_mode = "off"
        toc_levels = int(a.toc_levels or meta.get("toc_levels") or 1)
        bold_mode = a.bold_data or meta.get("bold_data") or "off"
        if toc_mode not in ("auto", "on", "off") or bold_mode not in ("off", "core", "all") or toc_levels not in (1, 2):
            raise BuildError(f"toc 只能是 auto/on/off，toc_levels 只能是 1/2，bold_data 只能是 off/core/all：{toc_mode}/{toc_levels}/{bold_mode}")
        show_header = not a.no_header and meta.get("header", True) is not False
        author = a.author or meta.get("author") or ""
        heads = [seg_text(b["segs"]) for b in blocks if b["t"] == "h"]
        numbering = ck.detect_numbering(heads)
        if numbering and numbering != spec["doc_types"][doc_type]["numbering"]:
            notes.append(f"提示：{spec['doc_types'][doc_type]['label']}默认用"
                         f"{'中文编号“一、（一）”' if spec['doc_types'][doc_type]['numbering'] == 'cn' else '小数编号“1.／1.1”'}，"
                         f"本稿标题用的是{'中文编号' if numbering == 'cn' else '小数编号'}；全文统一一套即可（规范三（二））")
        doc, stats = render(spec, cover, blocks, a.image_width_cm, toc_mode != "off", bold_mode, show_header, author, toc_levels)
        title = cover["title"]
        name = output_name(spec, title, seq, version, date)
        if not std and not seq:
            notes.append("警告：未给编号，文件名省略“编号. ”前缀（规范六（一））")
        if std and re.search(r"\s", title):
            notes.append("文件名中去掉了文档名称里的空格（规范六（一））")
        out_dir = Path(a.out_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        final = out_dir / name
        fd, tmp = tempfile.mkstemp(prefix=".wsf-", suffix=".docx", dir=str(out_dir))
        os.close(fd)
        try:
            doc.save(tmp)
            need = spec["toc_min_pages"]
            if std:
                est = ck.Doc(tmp)
                pages = ck.estimate_pages(est, spec)
                est.z.close()
                if toc_mode == "auto" and pages <= need - spec["page_estimate"]["toc_auto_margin"]:
                    doc, stats = render(spec, cover, blocks, a.image_width_cm, False, bold_mode, show_header, author, toc_levels)
                    doc.save(tmp)
                    notes.append(f"正文估算约{pages:.1f}页，内容较少，不设目录（规范二（三））；需要目录时加 --toc on")
                elif client_no_toc:
                    notes.append(f"正文估算约{pages:.1f}页，按委托人要求不配目录；检查时加 --no-toc")
                elif toc_mode == "off" and pages > need:
                    raise BuildError(f"正文估算约{pages:.1f}页，超过{need}页须设目录（规范二（三）），不能用 --toc off")
                elif toc_mode != "off":
                    notes.append(f"正文估算约{pages:.1f}页，已生成目录域（列{toc_levels}级标题）："
                                 "打开 Word 时会提示更新域，选“是”生成条目和页码；WPS 中右键目录选“更新域”。交付前确认目录带页码")
            if bold_mode != "off":
                how = "与章节标题同值的数据" if bold_mode == "core" else "全部“数字＋单位”"
                notes.append(f"关键数据加粗 {stats['key_data']} 处（{how}，字符样式 {spec['key_data']['style']}）")
            if std and not show_header:
                notes.append("按委托人要求不显示页眉；检查时加 --no-header")
            errs = ck.format_errors(tmp, spec, header=show_header, toc_required=not client_no_toc)
            if ext == ".docx":
                errs += preserve_errors(src, tmp, detected_cover + [v for v in cover.values() if v]
                                        + [cover_line(cv, cover[cv["key"]]) for cv in spec.get("cover", [])],
                                        meta.get("cover_images", 0))
            if errs:
                raise BuildError("自检未通过：\n  - " + "\n  - ".join(errs))
            um = os.umask(0)
            os.umask(um)
            os.chmod(tmp, 0o666 & ~um)
            os.replace(tmp, final)
        finally:
            if os.path.exists(tmp):
                os.remove(tmp)
    except BuildError as ex:
        print(f"失败：{ex}", file=sys.stderr)
        return 1
    print(f"已生成：{final}")
    print(f"  · 文种：{spec['doc_types'][doc_type]['label']}（{'标准版式' if std else '公众号版式'}）")
    for n in notes:
        print(f"  · {n}")
    n_h = sum(1 for b in blocks if b["t"] == "h")
    n_i = sum(1 for b in blocks if b["t"] == "img")
    n_t = sum(1 for b in blocks if b["t"] == "tbl")
    print(f"  · 标题 {n_h} 个，图片 {n_i} 张，表格 {n_t} 张；版式自检通过")
    print("  · 文字质量与交付前自检请再运行 check_docx.py")
    return 0


def preserve_errors(src, out, cover_vals, cover_imgs=0):
    s_texts, s_imgs, s_tbls = body_texts(src)
    o_texts, o_imgs, o_tbls = body_texts(out)
    errs = []
    s_body = [t for t in s_texts if t not in cover_vals]
    o_body = [t for t in o_texts if t not in cover_vals]
    if s_body != o_body:
        import difflib
        diff = [x for x in difflib.unified_diff(s_body, o_body, lineterm="", n=0) if x[:1] in "+-" and x[:3] not in ("+++", "---")]
        errs.append("正文文字与原文不一致（漏段或改字）：" + " / ".join(diff[:6]))
    if s_imgs - cover_imgs != o_imgs:
        errs.append(f"图片数量不一致：原文 {s_imgs} 张（其中封面 {cover_imgs} 张不保留），输出 {o_imgs} 张")
    if s_tbls != o_tbls:
        errs.append(f"表格内容不一致：原文 {len(s_tbls)} 张，输出 {len(o_tbls)} 张")
    return errs


if __name__ == "__main__":
    sys.exit(main())
