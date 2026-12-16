#!/usr/bin/env python3
"""检查 .docx 是否符合总编室《文档编写规范》V2.0，输出分级问题清单和交付前自检（规范表2）。

用法：
  check_docx.py 文件.docx [--format] [--json] [--alias 旧称=新称 ...] [--no-header] [--no-toc]

  --format   追加版式断言（页面、样式、域代码、表格、图片），参数取自 references/format-spec.md
  --json     以 JSON 输出问题清单
  --alias    追加需检查的新旧名称对，可多次使用
  --no-header  委托人要求不显示页眉时使用，--format 改为断言页眉为空
  --no-toc     委托人要求不配目录时使用，不再按页数报缺少目录

版式（标准版式／公众号版式）按文件内的样式自动识别；标题编号体系（中文／小数）按标题文字自动识别。

退出码：0 = 无错误（可有警告）；1 = 有错误；2 = 文件无法读取。
本模块的解析与断言函数同时供 build_docx.py 自检使用。

依赖 python-docx、lxml：当前解释器缺少时，首次运行自动在 ~/.cache/word-standard-format/venv
（可用环境变量 WSF_VENV 改位置）建虚拟环境安装，再用它重新执行本命令。
"""
import argparse
import datetime as dt
import importlib.util
import json
import math
import os
import re
import subprocess
import sys
import zipfile
from pathlib import Path


def ensure_deps():
    """缺少 python-docx / lxml 时自动装进独立虚拟环境，并用该环境重新执行当前命令。"""
    if all(importlib.util.find_spec(m) for m in ("docx", "lxml")):
        return
    if os.environ.get("WSF_BOOTSTRAPPED"):
        raise SystemExit("已自动安装依赖但仍无法导入 python-docx/lxml，请检查网络或手动执行："
                         "python3 -m pip install python-docx lxml")
    venv = Path(os.environ.get("WSF_VENV") or Path.home() / ".cache" / "word-standard-format" / "venv")
    py = venv / ("Scripts/python.exe" if os.name == "nt" else "bin/python")
    if not py.exists():
        print(f"首次运行：在 {venv} 创建虚拟环境……", file=sys.stderr)
        subprocess.check_call([sys.executable, "-m", "venv", str(venv)])
    ok = subprocess.call([str(py), "-c", "import docx, lxml"], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL) == 0
    if not ok:
        print("首次运行：安装 python-docx、lxml……", file=sys.stderr)
        subprocess.check_call([str(py), "-m", "pip", "install", "-q", "--disable-pip-version-check",
                               "python-docx>=1.1", "lxml>=5"])
    os.environ["WSF_BOOTSTRAPPED"] = "1"
    main_script = os.path.abspath(sys.argv[0])
    os.execv(str(py), [str(py), main_script, *sys.argv[1:]])


ensure_deps()
from lxml import etree  # noqa: E402

SKILL_DIR = Path(__file__).resolve().parent.parent
SPEC_PATH = SKILL_DIR / "references" / "format-spec.md"
RULES_PATH = SKILL_DIR / "references" / "text-rules.md"

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
V_NS = "urn:schemas-microsoft-com:vml"
NS = {"w": W_NS, "r": R_NS, "wp": WP_NS, "a": A_NS, "mc": MC_NS, "v": V_NS}


def w(tag):
    return "{%s}%s" % (W_NS, tag)


def wval(el, attr="val"):
    return None if el is None else el.get(w(attr))


CJK = "\u3400-\u4dbf\u4e00-\u9fff"
CN_PUNCT = "，。；：？！、（）《》“”‘’【】——…"
EMPTY_HINT = "删除空段落，间距用段落设置控制"
BOLD_CHAR_STYLES = {"WSFKeyData", "Strong"}  # 仅加粗的字符样式，读取时视同加粗


# ---------------------------------------------------------------- 参数读取
def _json_block(md_path):
    text = Path(md_path).read_text(encoding="utf-8")
    m = re.search(r"```json\s*\n(.*?)\n```", text, re.S)
    if not m:
        raise SystemExit(f"未在 {md_path} 中找到 JSON 参数块")
    return json.loads(m.group(1))


def load_spec(layout="standard"):
    """读取参数并展开指定版式：公共键＋layouts[layout] 的键，另加 spec["layout"]。"""
    raw = _json_block(SPEC_PATH)
    if layout not in raw["layouts"]:
        raise SystemExit(f"未知版式 {layout}，可选：{'、'.join(raw['layouts'])}")
    spec = {k: v for k, v in raw.items() if k != "layouts"}
    spec.update(raw["layouts"][layout])
    spec["layout"] = layout
    return spec


def spec_for_type(doc_type):
    raw = _json_block(SPEC_PATH)
    if doc_type not in raw["doc_types"]:
        raise SystemExit(f"未知文种 {doc_type}，可选：{'、'.join(raw['doc_types'])}")
    return load_spec(raw["doc_types"][doc_type]["layout"])


# ---------------------------------------------------------------- 标题编号体系
CN_D = "一二三四五六七八九十"
# 中文编号：一、 （一） 1. （1）；小数编号：1. 1.1 1.1.1（节号最多两位，“3.2027年”按一级“3.”识别）
NUM_RULES = {
    "cn": [(1, rf"^[{CN_D}]+、"), (2, rf"^（[{CN_D}]+）"), (3, r"^\d+\.(?!\d{1,2}(?!\d))"), (4, r"^（\d+）")],
    "decimal": [(3, r"^\d+\.\d{1,2}\.\d{1,2}(?![.\d])"), (2, r"^\d+\.\d{1,2}(?![.\d])"), (1, r"^\d+\.(?!\d{1,2}(?!\d))")],
}
APPENDIX_RE = rf"^(附录[A-Z]|第[{CN_D}]+章)"
NUM_PREFIX_RE = re.compile(rf"^([{CN_D}]+、|（[{CN_D}\d]+）|\d+(?:\.\d+)*\.?|附录[A-Z]\s*)")


def numbering_family(text):
    """标题编号属于哪套：cn（一、（一））、decimal（1.1、1.1.1）、either（单独的“1.”两套都可能）、None。"""
    t = text.strip()
    if re.match(rf"^([{CN_D}]+、|（[{CN_D}]+）)", t):
        return "cn"
    if re.match(r"^\d+\.\d{1,2}(?![\d])", t) and not re.match(r"^\d+\.\d{3,}", t):
        return "decimal"
    if re.match(r"^\d+\.", t):
        return "either"
    return None


def detect_numbering(texts):
    fams = [numbering_family(t) for t in texts]
    n_cn, n_dec = fams.count("cn"), fams.count("decimal")
    if n_cn or n_dec:
        return "cn" if n_cn >= n_dec else "decimal"
    return "decimal" if "either" in fams else None


def heading_number_level(text, numbering=None):
    """按编号判断标题级别；numbering 为 None 时先认中文编号再认小数编号。0 = 无编号。"""
    t = text.strip()
    if re.match(APPENDIX_RE, t):
        return 1
    for sys_ in ([numbering] if numbering else ["cn", "decimal"]):
        for lvl, pat in NUM_RULES[sys_]:
            if numbering is None and sys_ == "cn" and lvl in (3, 4):
                continue  # 未知体系时“1.”“（1）”交给小数编号判断
            if re.match(pat, t):
                return lvl
    return 0


def strip_number(text):
    return NUM_PREFIX_RE.sub("", text.strip(), count=1).strip()


def detect_layout(doc):
    """有公众号标题样式的为 article，否则 standard。"""
    for p in doc.body.iter(w("p")):
        if wval(p.find("%s/%s" % (w("pPr"), w("pStyle")))) == "WSFArticleTitle":
            return "article"
    return "standard"


def load_rules():
    return _json_block(RULES_PATH)


# ---------------------------------------------------------------- 文字抽取
_SKIP_CONTAINERS = {w("del"), w("moveFrom"), w("instrText"), w("delText"),
                    "{%s}Fallback" % MC_NS, w("txbxContent"), w("fldData")}


def extract(p_el):
    """抽取段落文字。返回 dict：text、segs[(文字, 是否加粗)]、images[blip元素或imagedata]、
    page_breaks（手工分页符个数）、txbx（文本框内段落元素列表）。
    跳过已删除修订、域代码、文本框（文本框段落另行返回）。"""
    segs, images, txbx = [], [], []
    page_breaks = 0

    def run_bold(r):
        rpr = r.find(w("rPr"))
        if rpr is None:
            return False
        if wval(rpr.find(w("rStyle"))) in BOLD_CHAR_STYLES:
            return True
        b = rpr.find(w("b"))
        return b is not None and wval(b) not in ("0", "false", "off")

    def walk(el):
        nonlocal page_breaks
        for ch in el:
            tag = ch.tag
            if tag in _SKIP_CONTAINERS:
                if tag == w("txbxContent"):
                    txbx.extend(ch.iter(w("p")))
                continue
            if tag == w("r"):
                bold = run_bold(ch)
                for rc in ch:
                    t = rc.tag
                    if t == w("t"):
                        segs.append((rc.text or "", bold))
                    elif t == w("tab"):
                        segs.append(("\t", bold))
                    elif t in (w("br"), w("cr")):
                        if wval(rc, "type") == "page":
                            page_breaks += 1
                        elif wval(rc, "type") != "column":
                            segs.append(("\n", bold))
                    elif t == w("noBreakHyphen"):
                        segs.append(("-", bold))
                    elif t in (w("drawing"), w("pict"), "{%s}AlternateContent" % MC_NS, w("object")):
                        blips = [x for x in rc.iter("{%s}blip" % A_NS) if not _in_fallback(x)]
                        images.extend(blips)
                        if not blips:
                            images.extend(x for x in rc.iter("{%s}imagedata" % V_NS) if not _in_fallback(x))
                        for tb in rc.iter(w("txbxContent")):
                            if not any(a.tag == "{%s}Fallback" % MC_NS for a in tb.iterancestors()):
                                txbx.extend(tb.iter(w("p")))
                continue
            if tag in (w("pPr"), w("rPr")):
                continue
            walk(ch)

    walk(p_el)
    text = "".join(s for s, _ in segs)
    return {"text": text, "segs": segs, "images": images,
            "page_breaks": page_breaks, "txbx": txbx}


def _in_fallback(el):
    return any(a.tag == "{%s}Fallback" % MC_NS for a in el.iterancestors())


# 中西文共用字符：未标 w:hint="eastAsia" 时 Word/WPS 按西文字体显示，“”会变成半角英文引号的样子
CJK_AMBIGUOUS = "“”‘’—…·"


def has_cjk_ambiguous(text):
    return any(c in CJK_AMBIGUOUS for c in text or "")


def plain(p_el):
    return extract(p_el)["text"]


def estimate_pages(doc, spec=None):
    """不渲染，粗估正文页数（仅用于判断是否配目录）：从第一个标题起，段落按字数折行，
    表格按行数、图片按高度折算行数。参数取自 format-spec.md 的 page_estimate。"""
    spec = spec or load_spec()
    pe, pg = spec["page_estimate"], spec["page"]
    line_twips = (pg["height"] - pg["top"] - pg["bottom"]) / pe["lines_per_page"]
    blocks = list(doc.blocks())
    started = not any(k == "p" and doc.heading_level(el) for k, el in blocks)
    lines = 0.0
    for kind, el in blocks:
        if kind == "tbl":
            if started:
                lines += len(el.findall(w("tr"))) * pe["table_row_lines"]
            continue
        if not started and doc.heading_level(el):
            started = True
        if not started or el in doc.toc_paras:
            continue
        t = extract(el)["text"].strip()
        if t:
            lines += math.ceil((len(t) + 2) / pe["chars_per_line"])
        for e in el.iter("{%s}extent" % WP_NS):
            lines += int(e.get("cy")) / 635 / line_twips
    return lines / pe["lines_per_page"]


# ---------------------------------------------------------------- 文档读取
class Doc:
    """直接读 zip 内 XML 的轻量文档模型（不依赖渲染）。"""

    def __init__(self, path):
        self.path = str(path)
        self.z = zipfile.ZipFile(self.path)
        self.document = etree.fromstring(self.z.read("word/document.xml"))
        self.body = self.document.find(w("body"))
        self.styles = etree.fromstring(self.z.read("word/styles.xml")) if "word/styles.xml" in self.z.namelist() else None
        self.settings = etree.fromstring(self.z.read("word/settings.xml")) if "word/settings.xml" in self.z.namelist() else None
        rel_path = "word/_rels/document.xml.rels"
        self.rels = {}
        if rel_path in self.z.namelist():
            for rel in etree.fromstring(self.z.read(rel_path)):
                self.rels[rel.get("Id")] = (rel.get("Type"), rel.get("Target"))
        self._style_map = {}
        if self.styles is not None:
            for st in self.styles.findall(w("style")):
                self._style_map[st.get(w("styleId"))] = st
        self.toc_paras = self._find_toc_paras()

    # --- 样式解析
    def style_el(self, sid):
        return self._style_map.get(sid)

    def style_name(self, sid):
        st = self.style_el(sid)
        if st is None:
            return (sid or "").lower()
        n = st.find(w("name"))
        return (wval(n) or sid or "").lower()

    def style_chain(self, sid):
        chain, seen = [], set()
        while sid and sid not in seen:
            seen.add(sid)
            st = self.style_el(sid)
            if st is None:
                break
            chain.append(st)
            sid = wval(st.find(w("basedOn")))
        return chain  # 从自身到最底层

    def default_para_style(self):
        if self.styles is None:
            return None
        for st in self.styles.findall(w("style")):
            if st.get(w("type")) == "paragraph" and st.get(w("default")) in ("1", "true"):
                return st.get(w("styleId"))
        return None

    def resolve(self, sid, ppr=None, rpr=None):
        """合并 docDefaults → 样式链 → 段落直接格式 → 段落首个文字 run 的直接格式。"""
        props = {}
        layers = []
        if self.styles is not None:
            dd = self.styles.find(w("docDefaults"))
            if dd is not None:
                layers.append((dd.find("%s/%s" % (w("pPrDefault"), w("pPr"))), dd.find("%s/%s" % (w("rPrDefault"), w("rPr")))))
        for st in reversed(self.style_chain(sid or self.default_para_style())):
            layers.append((st.find(w("pPr")), st.find(w("rPr"))))
        layers.append((ppr, rpr))
        for p, r in layers:
            if p is not None:
                _merge_ppr(props, p)
            if r is not None:
                _merge_rpr(props, r)
        return props

    def para_style_id(self, p_el):
        ps = p_el.find("%s/%s" % (w("pPr"), w("pStyle")))
        return wval(ps) or self.default_para_style()

    def heading_level(self, p_el):
        sid = self.para_style_id(p_el)
        name = self.style_name(sid)
        m = re.match(r"(heading|标题)\s*(\d)$", name)
        if m:
            return int(m.group(2))
        props = self.resolve(sid, p_el.find(w("pPr")))
        if props.get("outline") is not None and props["outline"] < 9:
            return props["outline"] + 1
        return 0

    # --- 目录域
    def _find_toc_paras(self):
        toc = set()
        stack, cur_p = [], None
        for el in self.body.iter(w("p"), w("fldChar"), w("instrText"), w("fldSimple")):
            if el.tag == w("p"):
                cur_p = el
                if any(stack):
                    toc.add(el)
            elif el.tag == w("fldChar"):
                t = wval(el, "fldCharType")
                if t == "begin":
                    stack.append(False)
                elif t == "end" and stack:
                    if stack[-1] and cur_p is not None:
                        toc.add(cur_p)
                    stack.pop()
            elif el.tag == w("instrText"):
                if stack and (el.text or "").strip().upper().startswith("TOC"):
                    stack[-1] = True
                    if cur_p is not None:
                        toc.add(cur_p)
            elif el.tag == w("fldSimple"):
                if (wval(el, "instr") or "").strip().upper().startswith("TOC") and cur_p is not None:
                    toc.add(cur_p)
        # SDT 目录块
        for sdt in self.body.iter(w("sdt")):
            g = sdt.find(".//w:docPartGallery", NS)
            if g is not None and "Table of Contents" in (wval(g) or ""):
                for p in sdt.iter(w("p")):
                    toc.add(p)
        return toc

    def toc_instrs(self):
        out = []
        for it in self.body.iter(w("instrText")):
            if (it.text or "").strip().upper().startswith("TOC"):
                out.append(it.text)
        for fs in self.body.iter(w("fldSimple")):
            if (wval(fs, "instr") or "").strip().upper().startswith("TOC"):
                out.append(wval(fs, "instr"))
        return out

    # --- 块遍历
    def blocks(self):
        """按顺序产出 ('p', 元素) / ('tbl', 元素)，展开非目录 SDT。"""
        def gen(parent):
            for ch in parent:
                if ch.tag == w("p"):
                    yield ("p", ch)
                elif ch.tag == w("tbl"):
                    yield ("tbl", ch)
                elif ch.tag == w("sdt"):
                    c = ch.find(w("sdtContent"))
                    if c is not None:
                        yield from gen(c)
        yield from gen(self.body)

    def sections(self):
        out = []
        for sp in self.body.iter(w("sectPr")):
            out.append(sp)
        return out

    def part_xml(self, rid):
        target = self.rels.get(rid, (None, None))[1]
        if not target:
            return None
        return etree.fromstring(self.z.read("word/" + target.lstrip("/").replace("word/", "", 1)))


def _on(el):
    return el is not None and wval(el) not in ("0", "false", "off")


def _merge_ppr(props, p):
    for tag, key in (("keepNext", "keep_next"), ("keepLines", "keep_lines"), ("pageBreakBefore", "page_break_before")):
        el = p.find(w(tag))
        if el is not None:
            props[key] = _on(el)
    sp = p.find(w("spacing"))
    if sp is not None:
        for a, k in (("line", "line"), ("lineRule", "line_rule"), ("before", "before"), ("after", "after"),
                     ("beforeLines", "before_lines"), ("afterLines", "after_lines")):
            v = sp.get(w(a))
            if v is not None:
                props[k] = v if a == "lineRule" else int(v)
        if sp.get(w("before")) is not None and sp.get(w("beforeLines")) is None:
            props.pop("before_lines", None)
        if sp.get(w("after")) is not None and sp.get(w("afterLines")) is None:
            props.pop("after_lines", None)
    ind = p.find(w("ind"))
    if ind is not None:
        for a, k in (("firstLine", "first_line"), ("firstLineChars", "first_line_chars"), ("left", "left"),
                     ("leftChars", "left_chars"), ("hanging", "hanging"), ("start", "left")):
            v = ind.get(w(a))
            if v is not None:
                props[k] = int(v)
    jc = p.find(w("jc"))
    if jc is not None:
        props["jc"] = wval(jc)
    ol = p.find(w("outlineLvl"))
    if ol is not None:
        props["outline"] = int(wval(ol))
    tabs = p.find(w("tabs"))
    if tabs is not None:
        props["tabs"] = [(wval(t), int(wval(t, "pos")), wval(t, "leader")) for t in tabs.findall(w("tab"))]


def _merge_rpr(props, r):
    rf = r.find(w("rFonts"))
    if rf is not None:
        for a, k in (("ascii", "ascii"), ("hAnsi", "hansi"), ("eastAsia", "east_asia")):
            v = rf.get(w(a))
            if v is not None:
                props[k] = v
        themes = [a for a in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme") if rf.get(w(a)) is not None]
        props["theme_fonts"] = themes
    b = r.find(w("b"))
    if b is not None:
        props["bold"] = _on(b)
    sz = r.find(w("sz"))
    if sz is not None:
        props["sz"] = int(wval(sz))
    c = r.find(w("color"))
    if c is not None:
        props["color"] = (wval(c) or "").upper()
        if c.get(w("themeColor")):
            props["theme_color"] = c.get(w("themeColor"))


# ---------------------------------------------------------------- 问题记录
class Report:
    def __init__(self):
        self.items = []

    def add(self, level, check, kind, where, snippet, advice):
        self.items.append({"level": level, "check": check, "type": kind, "where": where,
                           "snippet": snippet, "advice": advice})

    def error(self, *a):
        self.add("错误", *a)

    def warn(self, *a):
        self.add("警告", *a)

    @property
    def errors(self):
        return [i for i in self.items if i["level"] == "错误"]


def snip(text, start, end, pad=8):
    s = max(0, start - pad)
    e = min(len(text), end + pad)
    frag = text[s:e].replace(" ", "␣").replace("\u3000", "□").replace("\t", "→").replace("\n", "↵")
    return ("…" if s > 0 else "") + frag + ("…" if e < len(text) else "")


def mask_quotes(text):
    """把引号、书名号内的内容替换为占位符（保持位置），避免把引用的示例当成错误。"""
    out = list(text)
    for pat in (r"“[^“”]*”", r"‘[^‘’]*’", r"《[^《》]*》", r"「[^「」]*」"):
        for m in re.finditer(pat, text):
            for i in range(m.start() + 1, m.end() - 1):
                out[i] = "\x00"
    return "".join(out)


# ---------------------------------------------------------------- 文字单元
class Unit:
    def __init__(self, where, text, kind, el=None, style="", level=0, bold_all=False, pidx=None, is_caption=False):
        self.where, self.text, self.kind, self.el = where, text, kind, el
        self.style, self.level, self.bold_all, self.pidx = style, level, bold_all, pidx
        self.is_caption = is_caption
        self.centered = False


HEADING_NUM = re.compile(r"^(\d+\.\d+\.\d+|\d+\.\d+|\d+\.|附录[A-Z]|第[一二三四五六七八九十]+[章节]|[一二三四五六七八九十]+、|（[一二三四五六七八九十]+）)")
ENUM_RE = re.compile(r"^\s*(（[一二三四五六七八九十]+）|（\d+）|\d+\.(?!\d)|[①-⑳]|[一二三四五六七八九十]+、)")


def is_caption_text(text):
    t = text.strip()
    return bool(re.match(r"^[图表]\s*\d+", t)) and len(t) <= 40 and not re.search(r"[。，；！？]", t)


def looks_like_heading(text):
    t = text.strip()
    if not t or len(t) > 40 or not HEADING_NUM.match(t):
        return False
    if re.search(r"[。；，！？：:]$", t) or "。" in t:
        return False
    return True


def collect_units(doc):
    units = []
    pidx = 0
    tidx = 0
    for kind, el in doc.blocks():
        if kind == "p":
            pidx += 1
            if el in doc.toc_paras:
                continue
            info = extract(el)
            sid = doc.para_style_id(el)
            segs = [s for s in info["segs"] if s[0].strip()]
            units.append(Unit(f"第{pidx}段", info["text"], "p", el, doc.style_name(sid), doc.heading_level(el),
                              bool(segs) and all(b for _, b in segs), pidx,
                              doc.style_name(sid) == "caption" or is_caption_text(info["text"])))
            units[-1].centered = doc.resolve(sid, el.find(w("pPr"))).get("jc") == "center"
        else:
            tidx += 1
            rows = el.findall(w("tr"))
            skip_cols = set()
            if rows:
                for ci, tc in enumerate(rows[0].findall(w("tc"))):
                    if "错误" in "".join(plain(p) for p in tc.iter(w("p"))):
                        skip_cols.add(ci)
            for ri, tr in enumerate(rows, 1):
                for ci, tc in enumerate(tr.findall(w("tc")), 1):
                    if (ci - 1) in skip_cols and ri > 1:
                        continue
                    for p in tc.iter(w("p")):
                        units.append(Unit(f"表{tidx}第{ri}行第{ci}列", plain(p), "cell", p))
    return units


# ---------------------------------------------------------------- 十项检查
SP = "[ \u00a0\u3000]"


def check_spaces_between(units, rep):  # 检查 1
    pat_cl = re.compile(f"(?<=[{CJK}]){SP}+(?=[A-Za-z0-9])|(?<=[A-Za-z0-9%]){SP}+(?=[{CJK}])")
    pat_cc = re.compile(f"(?<=[{CJK}]){SP}+(?=[{CJK}])")
    for u in units:
        t = mask_quotes(u.text)
        if u.text.strip() == "目  录":
            continue
        exempt = set()
        m = re.match(r"^\s*(附录[A-Z]|[图表]\d+)( )", u.text)
        if m:
            exempt.add(m.start(2))
        for pat, msg in ((pat_cl, "中文与英文、数字之间不加空格"), (pat_cc, "中文与中文之间不加空格")):
            for mm in pat.finditer(t):
                if mm.start() in exempt:
                    continue
                rep.error(1, "多余空格", u.where, snip(u.text, mm.start(), mm.end()), msg + "（3.3（一））")


def check_punct(units, rep):  # 检查 2
    half = re.compile(f"(?<=[{CJK}{CN_PUNCT}])[,;?!:]|[,;?!:](?=[{CJK}])")
    for u in units:
        t = mask_quotes(u.text)
        for m in half.finditer(t):
            ch = t[m.start()]
            if ch == ":" and m.start() > 0 and t[m.start() - 1].isdigit() and t[m.start() + 1:m.start() + 2].isdigit():
                continue
            full = {",": "，", ";": "；", "?": "？", "!": "！", ":": "："}[ch]
            rep.error(2, "半角标点", u.where, snip(u.text, m.start(), m.end()), f"中文语境用全角“{full}”（3.1（一））")
        for m in re.finditer(r"\(([^()]*)\)", t):
            inner = m.group(1)
            before = t[m.start() - 1] if m.start() else ""
            if re.search(f"[{CJK}]", inner) or re.match(f"[{CJK}]", before):
                rep.error(2, "半角标点", u.where, snip(u.text, m.start(), m.end()), "中文语境用全角括号“（）”（3.3（六））")
        for m in re.finditer(f'(?<=[{CJK}])"|"(?=[{CJK}])', t):
            rep.error(2, "半角标点", u.where, snip(u.text, m.start(), m.end()), "中文语境用全角引号“”（3.1（一））")
        for m in re.finditer(r"‘", t):
            rep.warn(2, "单引号", u.where, snip(u.text, m.start(), m.end() + 1), "引号统一用双引号“”（规范四（二））")
        for m in re.finditer(f"(?<=[{CJK}])\\.(?=$|[{CJK}\\s])", t):
            rep.error(2, "半角标点", u.where, snip(u.text, m.start(), m.end()), "句末用“。”（3.1（二））")
        for m in re.finditer(r"。{3,}|\.{3,}", t):
            rep.error(2, "省略号", u.where, snip(u.text, m.start(), m.end()), "省略号用“……”（3.1（二））")
        for m in re.finditer(r"[，。；：、！？]{2,}", t):
            if len(m.group()) >= 4:
                continue  # 罗列标点符号本身
            rep.error(2, "连用标点", u.where, snip(u.text, m.start(), m.end()), "删除多余标点（3.1（六））")
        for m in re.finditer(r"(\d{4}\.\d{1,2}\.\d{1,2})\s*[-~～]\s*(\d{4}\.\d{1,2}\.\d{1,2})|第\d+\s*[-~～]\s*\d+页", t):
            rep.error(2, "区间符号", u.where, snip(u.text, m.start(), m.end()), "数值区间用一字线“—”（3.2（三））")
        for a, b in (("（", "）"), ("(", ")"), ("《", "》"), ("“", "”"), ("【", "】")):
            if u.text.count(a) != u.text.count(b):
                rep.error(2, "括号不配对", u.where, snip(u.text, 0, min(len(u.text), 30)), f"“{a}{b}”数量不一致，补齐或删除（3.1（八））")
        for m in re.finditer(r"[。！？]）[。！？，；]", t):
            rep.error(2, "括号内外标点", u.where, snip(u.text, m.start(), m.end()), "括号内外不能同时用句末标点（3.1（八））")
        for m in re.finditer(r"[^。！？\s（]（[^（）]*。）", t):
            if m.start() == 0:
                continue
            rep.error(2, "括号内外标点", u.where, snip(u.text, m.start(), m.end()), "括号内不是独立句子，句号移到括号外（3.1（八））")


def check_space_layout(units, rep):  # 检查 3
    for u in units:
        if not u.text:
            continue
        if u.text.strip() == "目  录":
            continue
        m = re.match(r"^[ \u3000\t\u00a0]+", u.text)
        if m and u.text.strip():
            rep.error(3, "空格代替缩进", u.where, snip(u.text, 0, m.end()), "删除段首空格，用首行缩进2字符（规范四（一））")
        m = re.search(r"[ \u3000\t\u00a0]+$", u.text)
        if m and u.text.strip():
            rep.error(3, "行末空格", u.where, snip(u.text, m.start(), m.end()), "删除段末空格（3.3（四））")
        masked = mask_quotes(u.text)
        core = masked.strip()
        off = len(masked) - len(masked.lstrip())
        for mm in re.finditer(r"[ \u3000\u00a0]{2,}", core):
            rep.error(3, "连续空格", u.where, snip(u.text, mm.start() + off, mm.end() + off), "不得用连续空格凑位置，改用段落设置、制表位或表格（3.3（三））")


def check_empty_and_breaks(doc, rep):  # 检查 4
    pidx = 0
    run_empty = []
    prev_break = False
    blocks = list(doc.blocks())

    def flush():
        if len(run_empty) >= 2:
            rep.error(4, "连续空段落", f"第{run_empty[0]}—{run_empty[-1]}段", "¶" * len(run_empty), EMPTY_HINT + "（规范二（四））")
        elif len(run_empty) == 1:
            rep.warn(4, "空段落", f"第{run_empty[0]}段", "¶", EMPTY_HINT)
        run_empty.clear()

    for i, (kind, el) in enumerate(blocks):
        if kind != "p":
            flush()
            prev_break = False
            continue
        pidx += 1
        if el in doc.toc_paras:
            flush()
            continue
        info = extract(el)
        ppr = el.find(w("pPr"))
        has_sect = ppr is not None and ppr.find(w("sectPr")) is not None
        empty = not info["text"].strip() and not info["images"]
        if info["page_breaks"]:
            rep.error(4, "手工分页符", f"第{pidx}段", snip(info["text"], 0, min(20, len(info["text"]))) or "（仅分页符）",
                      "删除分页符，换页用标题段前分页或分节（规范二（四）），避免空白页")
        pbb = doc.resolve(doc.para_style_id(el), ppr).get("page_break_before")
        if pbb and prev_break:
            rep.error(4, "重复分页", f"第{pidx}段", snip(info["text"], 0, min(20, len(info["text"]))),
                      "前一段已分页/分节，本段又设段前分页，会产生空白页")
        if empty and not has_sect and not info["page_breaks"]:
            run_empty.append(pidx)
        else:
            flush()
        if has_sect and empty:
            rep.warn(4, "分节符空段落", f"第{pidx}段", "¶§", "分节符放在上一段段尾，避免多出空行")
        prev_break = bool(info["page_breaks"]) or has_sect or (empty and prev_break)
    flush()


YEAR_END_TITLES = ["本年度主要工作成果与重点工作完成情况", "工作履职存在的不足和短板", "下一年度工作目标与实施计划"]
YEAR_END_KEYS = ["本年度", "不足", "工作目标"]


def check_headings(doc, units, rep, spec=None):  # 检查 5
    spec = spec or load_spec()
    heads = [u for u in units if u.kind == "p" and u.level]
    numbering = detect_numbering([u.text for u in heads])
    fams = [(u, numbering_family(u.text)) for u in heads]
    if numbering and any(f == ("decimal" if numbering == "cn" else "cn") for _, f in fams):
        for u, f in fams:
            if f in ("cn", "decimal") and f != numbering:
                rep.error(5, "编号体系混用", u.where, u.text.strip()[:30],
                          f"全文以{'中文编号“一、（一）”' if numbering == 'cn' else '小数编号“1.1”'}为主，"
                          "两套编号不得混用（规范三（二））")
    max_level = spec["numbering"][numbering or "cn"]["max_level"]
    last = 0
    for u in units:
        if u.kind != "p":
            continue
        t = u.text.strip()
        if u.level:
            if not t or re.fullmatch(r"[\d.、（）()一二三四五六七八九十A-Z]+", t):
                rep.error(5, "空标题", u.where, u.text or "（空）", "删除空编号或补全标题内容（规范三（三））")
            elif re.search(r"[。：:；;]$", t):
                rep.error(5, "标题末尾标点", u.where, snip(t, len(t) - 6, len(t)), "标题末不加句号、冒号（规范三（三））")
            if last and u.level > last + 1:
                rep.warn(5, "标题跳级", u.where, t[:30], f"由{last}级直接跳到{u.level}级")
            last = u.level
            if u.level > max_level:
                rep.error(5, "标题层级过多", u.where, t[:30],
                          f"{'中文' if numbering != 'decimal' else '小数'}编号最多{max_level}级，合并内容，不新增层级（规范三（一））")
            if (re.match(r"^\d+(\.\d+)*\.?\s+\S", t) or re.match(r"^\d+(\.\d+)*、", t)
                    or re.match(rf"^([{CN_D}]+、|（[{CN_D}\d]+）)\s+", t)):
                rep.error(5, "标题编号格式", u.where, t[:30], "编号与标题文字紧接，不加空格；小数编号后不加顿号（规范三（二））")
            want = heading_number_level(t, numbering)
            if want and want != u.level:
                rep.error(5, "编号与层级不符", u.where, t[:30],
                          f"编号是第{want}级，却套用了“标题{u.level}”样式；按表1改为“标题{want}”样式（规范三（一））")
            check_number_glue(u, t, rep, numbering)
            continue
        if u.is_caption:
            continue
        if looks_like_heading(t):
            rep.error(5, "标题未套样式", u.where, t[:30], "改为套用“标题1—4”样式，否则进不了导航窗格与目录（规范三（一））")
        elif u.bold_all and 0 < len(t) <= 30 and not re.search(r"[。；，]$", t) and not u.centered:
            rep.warn(5, "疑似手工标题", u.where, t[:30], "若为标题，套用标题样式；若为强调，保持正文样式")
    check_year_end(heads, rep)


def check_number_glue(u, t, rep, numbering=None):
    """编号后紧跟英文字母或数字（如“2.4iOS端”“3.2027年”），读起来粘连。编号后不许加空格，只能改写标题。
    中文编号“一、”“（一）”后接字母数字不会误读，只查“1.”这一级。"""
    if numbering == "cn":
        m = re.match(r"^(\d+\.)([A-Za-z]+|\d+)", t) if u.level == 3 else None
    elif u.level == 1:
        m = re.match(r"^(\d+\.)([A-Za-z]+|\d+)", t)
    else:
        m = re.match(r"^(\d+(?:\.\d+){%d})([A-Za-z]+)" % (u.level - 1), t)
    if not m:
        return
    num, nxt = m.group(1), m.group(2)
    what = "数字" if nxt[0].isdigit() else "英文字母"
    advice = (f"编号“{num}”后紧跟{what}，易读成“{num}{nxt}”；编号后不许加空格（规范三（二）），"
              f"请改写标题，让编号后先接中文，如把“{nxt}”移到中文词之后")
    rep.warn(5, "编号粘连", u.where, t[:30], advice)


def check_year_end(heads, rep):
    """年度履职总结的三个一级标题按规范八（一）固定写法。"""
    tops = [u for u in heads if u.level == 1]
    if not any("本年度主要工作成果" in u.text for u in tops):
        return
    for u in tops:
        core = strip_number(u.text)
        for key, want in zip(YEAR_END_KEYS, YEAR_END_TITLES):
            if key in core and core != want and not (key == "工作目标" and "本年度" in core):
                rep.warn(5, "总结标题写法", u.where, core[:30], f"年度履职总结三部分标题固定写作“{want}”（规范八（一））")


def toc_levels_of(instr):
    m = re.search(r'\\o\s+"1-(\d)"', instr or "")
    return int(m.group(1)) if m else None


def check_toc(doc, units, rep, spec=None, toc_required=True):  # 检查 6
    spec = spec or load_spec()
    instrs = doc.toc_instrs()
    if spec["layout"] == "article":
        if instrs:
            rep.error(6, "多余目录", "目录域", instrs[0].strip(), "对外文稿不设目录（规范九（三））")
        return
    if not instrs:
        pages = estimate_pages(doc, spec)
        if toc_required and pages > spec["toc_min_pages"]:
            rep.error(6, "缺少目录", "全文", f"正文估算约{pages:.0f}页",
                      f"正文超过{spec['toc_min_pages']}页且需要导航的，用可更新的目录域生成目录（规范二（三））")
        return
    levels = toc_levels_of(instrs[0])
    if levels not in (1, 2):
        rep.error(6, "目录级别", "目录域", instrs[0].strip(), '目录列一级或一、二级标题：TOC \\o "1-1"（或 "1-2"） \\h \\z \\u')
        levels = 2
    entries, no_page = [], 0
    for p in doc.body.iter(w("p")):
        if p in doc.toc_paras:
            t = plain(p)
            if "\t" in t:
                head, page = t.rsplit("\t", 1)
                entries.append(re.sub(r"\s+$", "", head).strip())
                no_page += not page.strip()
    heads = [u.text.strip() for u in units if u.kind == "p" and 1 <= u.level <= levels]
    update = "在Word中右键目录选择“更新域”→“更新整个目录”（或全选后按F9），生成条目与页码后再交付（规范二（三））"
    if not entries:
        rep.warn(6, "目录未更新", "目录域", "目录尚未生成条目和页码", update)
        return
    if no_page:
        rep.error(6, "目录无页码", "目录域", f"{no_page}条目录没有页码", "目录必须带页码，不得只列条目标题；" + update)
    for h in heads:
        if h not in entries:
            rep.error(6, "目录漏章", "目录域", h[:30], "正文标题不在目录中，更新目录或改为标题样式")
    for e in entries:
        if e not in heads:
            rep.error(6, "目录与正文不一致", "目录域", e[:30], "目录条目与正文标题逐字不一致，更新整个目录")


def check_captions(units, rep):  # 检查 7
    seq = {"图": 0, "表": 0}
    nums = {"图": set(), "表": set()}
    for u in units:
        if u.kind != "p" or u.level:
            continue
        t = u.text
        m = re.match(r"^\s*([图表])\s*(\d+)(\s*)(.*)$", t)
        if not m or not u.is_caption:
            continue
        kind, n, title = m.group(1), int(m.group(2)), m.group(4)
        nums[kind].add(n)
        if not re.match(r"^[图表]\d+ \S", t):
            rep.error(7, "图注表注格式", u.where, snip(t, 0, min(len(t), 16)),
                      f"写作“{kind}{n} {title.strip()}”：{kind}与序号紧接，序号后空一个半角空格（规范五（四））")
        if re.search(r"[。.]$", t.strip()):
            rep.error(7, "图注表注格式", u.where, snip(t, len(t) - 8, len(t)), "图题、表题末尾不加句号（3.1（五））")
        seq[kind] += 1
        if n != seq[kind]:
            rep.error(7, "编号不连续", u.where, t[:20], f"应为“{kind}{seq[kind]}”，全文连续编号")
            seq[kind] = n
    for u in units:
        for m in re.finditer(r"如([图表])(\d+)所示", mask_quotes(u.text)):
            if int(m.group(2)) not in nums[m.group(1)]:
                rep.warn(7, "引用无对应", u.where, m.group(), f"文中没有“{m.group(1)}{m.group(2)}”")


def check_terms(units, rules, aliases, rep):  # 检查 8
    terms = rules["address_terms"]
    hits = {t: [] for t in terms}
    for u in units:
        t = mask_quotes(u.text).replace("客户端", "\x00\x00\x00")
        for term in terms:
            if term in t:
                hits[term].append(u)
    present = [t for t in terms if hits[t]]
    if len(present) >= 2:
        major = max(present, key=lambda t: len(hits[t]))
        for term in present:
            if term == major:
                continue
            for u in hits[term]:
                i = mask_quotes(u.text).find(term)
                rep.error(8, "称谓混用", u.where, snip(u.text, i, i + len(term)),
                          f"全文同时出现{'、'.join(present)}；统一为“{major}”（3.4（四））")
    for group in rules.get("same_concept", []):
        found = {}
        for u in units:
            for term in group:
                if re.search(re.escape(term) + r"\s*[\d一二三四五六七八九十①-⑳]", mask_quotes(u.text)):
                    found.setdefault(term, u)
        if len(found) >= 2:
            first, *others = sorted(found, key=lambda k: units.index(found[k]))
            for term in others:
                u = found[term]
                i = u.text.find(term)
                rep.error(8, "口径不统一", u.where, snip(u.text, i, i + len(term) + 1),
                          f"前文用“{first}”，此处用“{term}”；同一概念全文只用一个称呼（规范七（四））")
    pairs = [tuple(p) for p in rules.get("name_pairs", [])] + aliases
    for old, new in pairs:
        o = [u for u in units if old in mask_quotes(u.text)]
        n = [u for u in units if new in mask_quotes(u.text)]
        if o and (n or (old, new) in aliases):
            for u in o:
                i = u.text.find(old)
                rep.error(8, "新旧名称并存", u.where, snip(u.text, i, i + len(old)),
                          f"“{old}”与“{new}”并存，全文统一为“{new}”（3.4（七））")


CN_NUM = {"一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}


def cn2int(s):
    if s.isdigit():
        return int(s)
    if s == "十":
        return 10
    if "十" in s:
        a, _, b = s.partition("十")
        return (CN_NUM.get(a, 1) if a else 1) * 10 + (CN_NUM.get(b, 0) if b else 0)
    return CN_NUM.get(s)


def split_top(text, sep):
    parts, depth, cur = [], 0, ""
    for ch in text:
        if ch in "（(“《【":
            depth += 1
        elif ch in "）)”》】":
            depth = max(0, depth - 1)
        if ch == sep and depth == 0:
            parts.append(cur)
            cur = ""
        else:
            cur += ch
    parts.append(cur)
    return [p for p in parts if p.strip()]


QTY = "个|项|类|条|种|点|段|处|步|件|遍|部分|方面"
NUMS = "[一二两三四五六七八九十\\d]+"


def check_counts(units, rep):  # 检查 9
    paras = [u for u in units if u.kind == "p"]
    for i, u in enumerate(paras):
        t = mask_quotes(u.text)
        for m in re.finditer(f"(以下|如下|下列)?({NUMS})({QTY})([{CJK}]{{0,6}}?)(：|:)", t):
            n = cn2int(m.group(2))
            if not n or n < 2:
                continue
            rest = t[m.end():]
            rest = re.split(r"[。！？]", rest)[0]
            if rest.strip():
                sep = "；" if "；" in rest else ("、" if "、" in rest else "，")
                got = len(split_top(rest, sep))
            else:
                got = count_following(paras, i)
            report_count(rep, u, m, n, got)
        for m in re.finditer(f"(以下|如下|下列)({NUMS})({QTY})", t):
            if t[m.end():m.end() + 8].find("：") >= 0 and re.match(f"[{CJK}]{{0,6}}：", t[m.end():]):
                continue  # 已由上一规则处理
            n = cn2int(m.group(2))
            if n and n >= 2:
                report_count(rep, u, m, n, count_following(paras, i))


def count_following(paras, i):
    got, fam = 0, None
    for v in paras[i + 1:]:
        if v.level:
            break
        mm = ENUM_RE.match(v.text)
        if not mm:
            if got:
                break
            continue
        f = re.sub(r"[\d一二三四五六七八九十①-⑳]+", "N", mm.group(1))
        if fam is None:
            fam = f
        elif f != fam:
            continue
        got += 1
    return got


def report_count(rep, u, m, n, got):
    if got >= 2 and got != n:
        rep.error(9, "数量与列举不符", u.where, snip(u.text, m.start(), m.end()),
                  f"写“{m.group(2)}{m.group(3)}{m.group(4) if m.lastindex >= 4 and m.group(4) else ''}”，实际列出{got}项；改为实际项数或补齐内容（3.2（六））")


def check_typos(units, rules, rep):  # 检查 10
    compiled = [(re.compile(r["pattern"]), r) for r in rules["typos"]]
    for u in units:
        t = mask_quotes(u.text)
        for pat, r in compiled:
            for m in pat.finditer(t):
                fix = m.expand(r["fix"])
                (rep.error if r["level"] == "error" else rep.warn)(
                    10, f"错别字（{r['group']}）", u.where, snip(u.text, m.start(), m.end()), f"“{m.group()}”改为“{fix}”")
        for adv in rules.get("advisories", []):
            for m in re.finditer(adv["pattern"], t):
                rep.warn(10, adv["type"], u.where, snip(u.text, m.start(), m.end()), adv["advice"])
        for ph in rules.get("placeholders", []):
            i = t.find(ph)
            if i >= 0:
                rep.warn(10, "占位文字", u.where, snip(u.text, i, i + len(ph)), "交付前补全或删除占位文字（规范十（一））")


def check_cjk_punct_font(doc, rep):  # 检查 2（续）
    """中文引号、破折号、省略号所在 run 须标 w:hint="eastAsia" 或显式指定中文 ascii 字体，
    否则按西文字体显示，看上去是英文标点（2026-12-14 领导审阅指出）。"""
    for i, p in enumerate(doc.body.iter(w("p")), 1):
        if _in_fallback(p):
            continue
        for r in p.iter(w("r")):
            text = "".join(t.text or "" for t in r.iter(w("t")))
            if not has_cjk_ambiguous(text):
                continue
            rf = r.find("%s/%s" % (w("rPr"), w("rFonts")))
            hint = rf.get(w("hint")) if rf is not None else None
            ascii_font = rf.get(w("ascii")) if rf is not None else None
            if hint == "eastAsia" or (ascii_font and re.search(f"[{CJK}]", ascii_font)):
                continue
            k = next(j for j, c in enumerate(text) if c in CJK_AMBIGUOUS)
            rep.error(2, "标点显示为西文", f"第{i}段", snip(text, k, k + 1),
                      "中文引号、破折号、省略号会按西文字体显示成英文标点；用 build_docx.py 重新生成，"
                      "或在 Word 中选中该标点改为中文字体（3.1（一））")


def cover_info(doc):
    """按封面样式读封面各行：{unit, title, subtitle, version, dept, scope, date: 文本}；公众号版式读文章标题。"""
    out = {}
    for p in doc.body.iter(w("p")):
        sid = wval(p.find("%s/%s" % (w("pPr"), w("pStyle")))) or ""
        if sid.startswith("WSFCover"):
            out.setdefault(sid[len("WSFCover"):].lower(), plain(p).strip())
        elif sid == "WSFArticleTitle":
            out.setdefault("title", plain(p).strip())
    return out


def body_header_texts(doc):
    secs = doc.sections()
    out = []
    for ref in (secs[-1].findall(w("headerReference")) if secs else []):
        x = doc.part_xml(ref.get("{%s}id" % R_NS))
        out.append("".join(x.itertext()).strip() if x is not None else "")
    return [t for t in out if t]


def norm_ver(v):
    parts = str(v).lstrip("Vv").split(".")
    while len(parts) > 1 and parts[-1] == "0":
        parts.pop()
    return ".".join(parts)


def check_naming(path, doc, rep, spec):  # 检查 11
    name = Path(path).name
    for x in spec["naming"]["forbidden"]:
        if x in name:
            rep.error(11, "文件名禁用词", "文件名", name, f"文件名不加“{x}”，改一次升一个版本号（规范六（一））")
    if spec["layout"] == "article":
        m = re.match(r"^(?:(\d+)\. )?(\d{1,2})月(\d{1,2})日-(\S.*)\.docx$", name)
        if not m:
            rep.error(11, "文件名格式", "文件名", name, "对外文稿按“编号. 月日-标题”命名，如“135. 12月15日-标题.docx”（规范六（一））")
        elif not m.group(1):
            rep.warn(11, "文件名缺编号", "文件名", name, "对外文稿文件名前加编号，如“135. 12月15日-标题.docx”（规范六（一））")
        return
    m = re.match(r"^(?P<title>.+)-(?P<d>\d{6})-V(?P<v>\d+(?:\.\d+)*)\.docx$", name)
    if not m:
        rep.error(11, "文件名格式", "文件名", name, "按“名称-YYMMDD-V版本号”命名，如“承包商培训功能操作手册-261216-V2.docx”（规范六（一））")
        return
    if re.match(r"^\d+\.\s*", m.group("title")):
        rep.error(11, "文件名格式", "文件名", name, "手册、总结类文件名前不加序号，按“名称-YYMMDD-V版本号”命名（规范六（一））")
    elif re.search(r"\s", m.group("title")):
        rep.error(11, "文件名含空格", "文件名", name, "文件名不用空格和特殊符号（规范六（一））")
    try:
        dt.datetime.strptime(m.group("d"), "%y%m%d")
    except ValueError:
        rep.error(11, "文件名日期", "文件名", name, "日期写作实际发送当日的YYMMDD，如261216（规范六（一））")
    ver = norm_ver(m.group("v"))
    cover = cover_info(doc)
    cv = re.search(r"V(\d+(?:\.\d+)*)", cover.get("version", ""))
    if cv and norm_ver(cv.group(1)) != ver:
        rep.error(11, "版本号不一致", "封面", cover["version"], f"文件名为V{m.group('v')}，封面、页眉、文件名版本号一致（规范六（二））")
    for h in body_header_texts(doc):
        hv = re.search(r"（V(\d+(?:\.\d+)*)）$", h)
        if hv and norm_ver(hv.group(1)) != ver:
            rep.error(11, "版本号不一致", "页眉", h, f"文件名为V{m.group('v')}，封面、页眉、文件名版本号一致（规范六（二））")


def run_text_checks(path, aliases=(), toc_required=True):
    doc = Doc(path)
    spec = load_spec(detect_layout(doc))
    rules = load_rules()
    rep = Report()
    units = collect_units(doc)
    check_spaces_between(units, rep)
    check_punct(units, rep)
    check_cjk_punct_font(doc, rep)
    check_space_layout(units, rep)
    check_empty_and_breaks(doc, rep)
    check_headings(doc, units, rep, spec)
    check_toc(doc, units, rep, spec, toc_required=toc_required)
    check_captions(units, rep)
    check_terms(units, rules, list(aliases), rep)
    check_counts(units, rep)
    check_typos(units, rules, rep)
    check_naming(path, doc, rep, spec)
    return rep


# ---------------------------------------------------------------- 版式断言
def format_errors(path, spec=None, header=True, toc_required=True):
    """对照 format-spec.md 断言版式，返回错误描述列表（空列表 = 合格）。版式按文件样式自动识别。
    header=False：委托人要求不显示页眉，改为断言页眉为空。"""
    d = Doc(path)
    layout = detect_layout(d)
    if spec is None or spec.get("layout") != layout:
        spec = load_spec(layout)
    errs = []
    E = errs.append
    latin = spec["latin_font"]
    std = layout == "standard"

    def expect_style(sid, label, east, sz, bold, **want):
        st = d.style_el(sid)
        if st is None:
            E(f"缺少样式 {label}（{sid}）")
            return
        p = d.resolve(sid)
        names = {"line": "行距", "before": "段前", "after": "段后", "before_lines": "段前行数", "after_lines": "段后行数",
                 "jc": "对齐", "first_line_chars": "首行缩进字符", "outline": "大纲级别", "keep_next": "与下段同页",
                 "left_chars": "左缩进字符", "page_break_before": "段前分页"}
        chk = [("中文字体", p.get("east_asia"), east), ("西文字体", p.get("ascii"), latin), ("西文字体hAnsi", p.get("hansi"), latin),
               ("字号", p.get("sz"), sz), ("加粗", bool(p.get("bold")), bold)]
        for k, v in want.items():
            if v is None:
                continue
            got = p.get(k)
            if k in ("before", "after", "first_line_chars", "left_chars"):
                got = got or 0
            elif k in ("keep_next", "page_break_before"):
                got = bool(got)
            chk.append((names[k], got, v))
        for name, got, w_ in chk:
            if got != w_:
                E(f"样式 {label} 的{name}为 {got!r}，应为 {w_!r}")
        own = st.find("%s/%s" % (w("rPr"), w("rFonts")))
        if own is not None and any(own.get(w(a)) for a in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme")):
            E(f"样式 {label} 残留主题字体属性，会覆盖指定字体")
        if p.get("theme_fonts"):
            E(f"样式 {label} 继承了主题字体属性 {p['theme_fonts']}")
        if p.get("color") not in (None, "000000", "AUTO") or p.get("theme_color"):
            E(f"样式 {label} 颜色为 {p.get('color')}/{p.get('theme_color')}，应为黑色")

    def spacing(x):
        return {k: x.get(k) for k in ("line", "before", "after", "before_lines", "after_lines")}

    b = spec["body"]
    expect_style("Normal", "正文", b["east_asia"], b["sz"], b["bold"], jc=b["jc"], first_line_chars=b["first_line_chars"], **spacing(b))
    for lvl, h in spec["headings"].items():
        expect_style(h["style_id"], f"标题{lvl}", h["east_asia"], h["sz"], h["bold"], first_line_chars=0, outline=h["outline"],
                     keep_next=True, **spacing(h))
    c = spec["caption"]
    expect_style(c["style_id"], "图注", c["east_asia"], c["sz"], c["bold"], jc=c["jc"], first_line_chars=0, **spacing(c))
    tcap = spec["table_caption"]
    expect_style(_sid(tcap["style"]), "表题", c["east_asia"], c["sz"], c["bold"], jc=c["jc"], first_line_chars=0, keep_next=True,
                 **spacing(tcap))
    tb = spec["table"]
    for role, sname in tb["styles"].items():
        jc = {"header": "center", "left": "left", "right": "right", "center": "center"}[role]
        expect_style(_sid(sname), f"表格{role}", tb["east_asia"], tb["sz"], role == "header", jc=jc, first_line_chars=0, **spacing(tb))
    im = spec["image"]
    expect_style(_sid(im["style"]), "图片段落", b["east_asia"], b["sz"], False, jc=im["jc"], first_line_chars=0, keep_next=True,
                 **spacing(im))
    if std:
        for key in ("toc1", "toc2"):
            t = spec[key]
            expect_style(t["style_id"], t["name"], t["east_asia"], t["sz"], t["bold"], line=t["line"], before=0, after=0,
                         first_line_chars=0, left_chars=t["left_chars"])
        for cv in spec["cover"]:
            expect_style(_sid(cv["style"]), f"封面{cv['key']}", cv["east_asia"], cv["sz"], cv["bold"], line=spec["cover_line"],
                         before=cv["before"], after=cv["after"], jc="center", first_line_chars=0)
        tt = spec["toc_title"]
        expect_style(_sid(tt["style"]), "目录标题", tt["east_asia"], tt["sz"], tt["bold"], line=tt["line"], before=tt["before"],
                     after=tt["after"], jc=tt["jc"], first_line_chars=0, page_break_before=True)
        hd, ft = spec["header"], spec["footer"]
        expect_style("Header", "页眉", hd["east_asia"], hd["sz"], hd["bold"], jc=hd["jc"], first_line_chars=0)
        expect_style("Footer", "页脚", ft["east_asia"], ft["sz"], ft["bold"], jc=ft["jc"], first_line_chars=0)
        hst = d.style_el("Header")
        bot = hst.find("%s/%s/%s" % (w("pPr"), w("pBdr"), w("bottom"))) if hst is not None else None
        bd = hd["border"]
        if bot is None or wval(bot) != bd["val"] or bot.get(w("sz")) != str(bd["sz"]):
            E("页眉样式缺少下框线（0.75磅单线）")
    else:
        at = spec["title"]
        expect_style(_sid(at["style"]), "文章标题", at["east_asia"], at["sz"], at["bold"], jc=at["jc"], first_line_chars=0, **spacing(at))

    # 表格样式边框
    ts = d.style_el(_sid(tb["style"]))
    if ts is None:
        E("缺少表格样式")
    else:
        bd = ts.find("%s/%s" % (w("tblPr"), w("tblBorders")))
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            el = bd.find(w(side)) if bd is not None else None
            if el is None or wval(el) != "single" or el.get(w("sz")) != str(tb["border_sz"]) or (el.get(w("color")) or "").upper() != tb["border_color"]:
                E(f"表格样式边框 {side} 不是 {tb['border_sz'] / 8}磅单线黑色")

    # 页面与分节
    pg = spec["page"]
    secs = d.sections()
    want_secs = 2 if std else 1
    if len(secs) != want_secs:
        E(f"分节数为 {len(secs)}，应为 {want_secs}" + ("（封面目录一节、正文一节）" if std else "（对外文稿不分节）"))
    for i, sp in enumerate(secs, 1):
        sz = sp.find(w("pgSz"))
        mar = sp.find(w("pgMar"))
        if sz is None or int(wval(sz, "w")) != pg["width"] or int(wval(sz, "h")) != pg["height"]:
            E(f"第{i}节纸张不是A4")
        for k in ("top", "bottom", "left", "right", "header", "footer"):
            if mar is None or int(mar.get(w(k), -1)) != pg[k]:
                E(f"第{i}节页边距 {k} 为 {None if mar is None else mar.get(w(k))}，应为 {pg[k]}")

    def part_text(ref):
        part = d.part_xml(ref.get("{%s}id" % R_NS))
        if part is None:
            return "", ""
        instr = " ".join(x.text or "" for x in part.iter(w("instrText"))) + " ".join(wval(x, "instr") or "" for x in part.iter(w("fldSimple")))
        return "".join(part.itertext()).strip(), instr.upper()

    cover = cover_info(d)
    if not std:
        for i, sp in enumerate(secs, 1):
            for ref in sp.findall(w("headerReference")) + sp.findall(w("footerReference")):
                txt, instr = part_text(ref)
                if txt or "PAGE" in instr:
                    E("对外文稿不加页眉页码")
        if not cover.get("title"):
            E("对外文稿缺少文章标题段（WSF Article Title）")
    elif len(secs) == 2:
        s1, s2 = secs
        for ref in s1.findall(w("headerReference")) + s1.findall(w("footerReference")):
            txt, instr = part_text(ref)
            if txt or "PAGE" in instr:
                E("封面和目录页不加页眉、不加页码（规范二（四））")
        if s1.find(w("type")) is not None and wval(s1.find(w("type"))) not in ("nextPage",):
            E("第1节分节类型应为下一页")
        pn = s2.find(w("pgNumType"))
        if pn is None or pn.get(w("start")) != "1":
            E("正文节页码未设为从1起")
        if s2.find(w("titlePg")) is not None and _on(s2.find(w("titlePg"))):
            E("正文节不应启用首页不同")
        refs = {(r.tag, wval(r, "type")): r for r in s2.findall(w("headerReference")) + s2.findall(w("footerReference"))}
        h = refs.get((w("headerReference"), "default"))
        f = refs.get((w("footerReference"), "default"))
        ver = re.sub(r"^版本[:：]\s*", "", cover.get("version", ""))
        want_hd = spec["header"]["template"].format(title=cover.get("title", ""), version=ver.lstrip("Vv"))
        if h is None:
            if header:
                E("正文节缺少页眉")
        else:
            got, _ = part_text(h)
            if header and got != want_hd:
                E(f"页眉文字应为“{want_hd}”（文档名称及版本）" + ("；委托人要求不显示时检查加 --no-header" if not got else ""))
            elif not header and got:
                E(f"已指定不显示页眉，页眉仍有文字“{got}”")
            hx = d.part_xml(h.get("{%s}id" % R_NS))
            for p in hx.iter(w("p")):
                if wval(p.find("%s/%s" % (w("pPr"), w("pStyle")))) != "Header":
                    E("页眉段落未套用页眉样式")
        if f is None:
            E("正文节缺少页脚")
        elif spec["footer"]["field"] not in part_text(f)[1]:
            E("页脚缺少 PAGE 域")

    # 封面：7 项不得缺项，版本号不得留空
    if std:
        for cv in spec["cover"]:
            txt = cover.get(cv["key"])
            if not txt:
                E(f"封面缺少{cv['label'].rstrip('：') or {'unit': '单位名称', 'title': '文档名称', 'subtitle': '副标题'}[cv['key']]}（规范二（二）首页信息不得缺项）")
            elif cv["label"] and not txt[len(cv["label"]):].strip():
                E(f"封面“{cv['label']}”后为空（规范二（二））")

    # 目录域
    instrs = d.toc_instrs()
    if not std:
        if instrs:
            E("对外文稿不设目录")
    elif not instrs:
        pages = estimate_pages(d, spec)
        if toc_required and pages > spec["toc_min_pages"]:
            E(f"正文估算约{pages:.0f}页，缺少目录域（规范二（三））")
    else:
        lv = toc_levels_of(instrs[0])
        if lv not in (1, 2) or instrs[0].strip() != spec["toc_instr"].format(levels=lv):
            E(f"TOC 域代码为 {instrs[0].strip()}，应为 {spec['toc_instr'].format(levels=1)}（或列两级）")
        dirty = [fc for fc in d.body.iter(w("fldChar")) if wval(fc, "fldCharType") == "begin" and fc.get(w("dirty")) in ("true", "1")]
        if not dirty:
            E("TOC 域未设置 dirty 标记")
        upd = d.settings.find(w("updateFields")) if d.settings is not None else None
        if upd is None or not _on(upd):
            E("settings.xml 未设置 updateFields")
    if d.settings is None or d.settings.find(w("doNotAutoCompressPictures")) is None:
        E("未设置“不压缩文件中的图像”（规范五（三））")

    # 文件属性：不留生成工具痕迹
    names = d.z.namelist()
    if "docProps/core.xml" in names:
        core = d.z.read("docProps/core.xml").decode("utf-8", "replace")
        if "python-docx" in core:
            E("文件属性仍是 python-docx 默认值（作者或备注为 python-docx），用 build_docx.py 重新生成")
        if "2013-12-23" in core:
            E("文件属性的创建时间仍是模板默认的 2013-12-23")
    if any(n.startswith("docProps/thumbnail") for n in names):
        E("文件内残留模板缩略图 docProps/thumbnail")
    if not instrs and d.settings is not None and d.settings.find(w("updateFields")) is not None:
        E("没有目录却设置了 updateFields，打开文档时会弹出更新域提示")

    # 正文段落
    allowed_ppr = {w("pStyle"), w("sectPr"), w("rPr")}
    heading_ids = {h["style_id"] for h in spec["headings"].values()}
    pidx = 0
    seen_body = False
    for kind, el in d.blocks():
        if kind == "tbl":
            _check_table(d, el, spec, E)
            continue
        pidx += 1
        info = extract(el)
        if info["page_breaks"]:
            E(f"第{pidx}段含手工分页符")
        ppr = el.find(w("pPr"))
        sid = d.para_style_id(el)
        if sid in heading_ids or sid == "WSFArticleTitle":
            seen_body = True
        if ppr is not None:
            for ch in ppr:
                if ch.tag in allowed_ppr:
                    continue
                if ch.tag == w("spacing") and set(ch.attrib) == {w("beforeLines")}:
                    continue  # 表格后首段的半行间距
                E(f"第{pidx}段有直接段落格式 {etree.QName(ch).localname}")
        for r in el.iter(w("r")):
            rpr = r.find(w("rPr"))
            if rpr is None:
                continue
            for ch in rpr:
                if ch.tag == w("rFonts") and set(ch.attrib) == {w("hint")}:
                    continue  # 只标中文共用字符按中文字体显示，不改字体
                if ch.tag not in (w("b"), w("bCs"), w("i"), w("iCs"), w("noProof"), w("rStyle")):
                    E(f"第{pidx}段有直接字符格式 {etree.QName(ch).localname}")
        if seen_body and el not in d.toc_paras and not info["text"].strip() and not info["images"]:
            E(f"第{pidx}段为空段落")
        if info["images"]:
            if sid != _sid(spec["image"]["style"]):
                E(f"第{pidx}段图片未套用图片段落样式（图片单独成行）")
            elif info["text"].strip():
                E(f"第{pidx}段图片与文字同段，图片须单独成行（规范五（五））")
        if is_caption_text(info["text"]) and sid not in heading_ids:
            want = "Caption" if info["text"].lstrip().startswith("图") else _sid(spec["table_caption"]["style"])
            if sid != want:
                E(f"第{pidx}段图注/表题未套用 {want} 样式")
    for _ in d.body.iter("{%s}anchor" % WP_NS):
        E("存在浮动（非嵌入型）图片，图片须嵌入、单独成行（规范五（三））")
    max_emu = spec["image"]["max_width"] * 635
    for ext in d.body.iter("{%s}extent" % WP_NS):
        if int(ext.get("cx")) > max_emu + 1:
            E(f"图片宽度 {int(ext.get('cx')) / 360000:.2f}厘米 超出版心")
    kd = d.style_el(_sid(spec["key_data"]["style"]))
    if kd is not None:
        kr = kd.find(w("rPr"))
        kids = {etree.QName(ch).localname for ch in kr} if kr is not None else set()
        if not {"b"} <= kids or kids - {"b", "bCs"}:
            E("关键数据字符样式只应设置加粗")
    # 颜色
    for c in d.body.iter(w("color")):
        if (wval(c) or "").upper() not in ("000000", "AUTO"):
            E(f"正文出现非黑色文字 {wval(c)}（规范四（一）不改色）")
    for h in d.body.iter(w("highlight")):
        if (wval(h) or "none") != "none":
            E(f"正文出现{wval(h)}高亮（规范四（一）不改色）")
    return errs


def _sid(style_name):
    return style_name.replace(" ", "")


def _check_table(d, tbl, spec, E):
    tb = spec["table"]
    tpr = tbl.find(w("tblPr"))
    lay = tpr.find(w("tblLayout")) if tpr is not None else None
    if lay is None or wval(lay, "type") != "fixed":
        E("表格未设置固定布局")
    tw = tpr.find(w("tblW")) if tpr is not None else None
    if tw is None or wval(tw, "type") != "dxa" or int(wval(tw, "w")) != tb["width"]:
        E(f"表格宽度不是版心宽度 {tb['width']}")
    ts = tpr.find(w("tblStyle")) if tpr is not None else None
    if wval(ts) != _sid(tb["style"]):
        E("表格未套用标准表格样式")
    grid = [int(wval(g, "w")) for g in tbl.find(w("tblGrid")).findall(w("gridCol"))]
    if sum(grid) != tb["width"]:
        E(f"表格列宽合计 {sum(grid)} ≠ 版心 {tb['width']}")
    rows = tbl.findall(w("tr"))
    for ri, tr in enumerate(rows):
        trpr = tr.find(w("trPr"))
        if trpr is None or trpr.find(w("cantSplit")) is None:
            E(f"表格第{ri + 1}行未设置行不跨页")
        if ri == 0 and (trpr is None or trpr.find(w("tblHeader")) is None):
            E("表格首行未设置跨页重复表头")
        is_head = trpr is not None and trpr.find(w("tblHeader")) is not None
        gi = 0
        for tc in tr.findall(w("tc")):
            tcpr = tc.find(w("tcPr"))
            span = int(wval(tcpr.find(w("gridSpan"))) or 1) if tcpr is not None and tcpr.find(w("gridSpan")) is not None else 1
            want_w = sum(grid[gi:gi + span])
            tcw = tcpr.find(w("tcW")) if tcpr is not None else None
            if tcw is None or int(wval(tcw, "w")) != want_w:
                E(f"表格第{ri + 1}行单元格宽度与网格不一致")
            gi += span
            va = tcpr.find(w("vAlign")) if tcpr is not None else None
            if wval(va) != "center":
                E(f"表格第{ri + 1}行单元格未垂直居中")
            shd = tcpr.find(w("shd")) if tcpr is not None else None
            if shd is not None and (wval(shd, "fill") or "auto").upper() not in ("AUTO", "FFFFFF"):
                E(f"表格第{ri + 1}行有底纹 {wval(shd, 'fill')}，表格不加底纹（规范五（一））")
            for p in tc.iter(w("p")):
                sid = wval(p.find("%s/%s" % (w("pPr"), w("pStyle"))))
                if sid not in {_sid(s) for s in tb["styles"].values()}:
                    E(f"表格第{ri + 1}行段落未套用表格文字样式")
                elif is_head and sid != _sid(tb["styles"]["header"]):
                    E("表头段落未套用表头样式")


# ---------------------------------------------------------------- 交付前自检（规范表2）
SELF_CHECK = [
    ("格式", "首页无页眉页码；行距1.5倍；标题层级与字体符合表1；目录由域生成并带页码", {4, 5, 6},
     "在Word中更新目录，确认目录带页码、与正文标题一致"),
    ("文本", "空格、错别字、标点、重复语句已清除；已用校对功能过一遍", {1, 2, 3, 10},
     "打开格式标记逐段通读；删除重复描述和不通顺的句子；再用Word校对功能过一遍"),
    ("表格", "单倍行距、有框线、字号比正文小一号、表头加粗、跨页重复表头", set(), ""),
    ("图片", "图片清晰未压缩；图号连续、图名准确；同组尺寸一致；敏感信息已打码", {7},
     "截图清晰、同组尺寸一致；姓名、手机号、身份证已打码；图名与图片内容相符"),
    ("内容", "标题与正文对应；角色与口径统一；只写现有功能；无误导表述", {8, 9},
     "标题与正文逐项对应；只写平台已有功能；必修内容没有写成可选；审批、下发环节写全"),
    ("命名", "名称-YYMMDD-Vn；版本号已更新；PDF与Word同步交付", {11},
     "对外交付转PDF，Word版同步上传知识库并只保留最新版"),
]


def self_check_group(item):
    if item["check"] == 0:
        t = item["snippet"]
        if re.search(r"表格|表头|表题", t):
            return "表格"
        if re.search(r"图片|图注|图像", t):
            return "图片"
        return "格式"
    for name, _, checks, _ in SELF_CHECK:
        if item["check"] in checks:
            return name
    return "格式"


def self_check_lines(items):
    out = ["交付前自检（规范表2）："]
    for name, scope, _, manual in SELF_CHECK:
        mine = [i for i in items if self_check_group(i) == name]
        n_err = sum(1 for i in mine if i["level"] == "错误")
        n_warn = len(mine) - n_err
        state = "不通过" if n_err else ("通过（有警告）" if n_warn else "通过")
        line = f"  □ {name}：{state}" + (f"，错误 {n_err} 条" if n_err else "") + (f"，警告 {n_warn} 条" if n_warn else "")
        out.append(line + f"｜{scope}")
        if manual:
            out.append(f"      人工确认：{manual}")
    return out


# ---------------------------------------------------------------- 入口
def main(argv=None):
    ap = argparse.ArgumentParser(description="按总编室《文档编写规范》检查 Word 文档")
    ap.add_argument("docx")
    ap.add_argument("--format", action="store_true", help="追加版式断言")
    ap.add_argument("--json", action="store_true", help="JSON 输出")
    ap.add_argument("--alias", action="append", default=[], help="旧称=新称")
    ap.add_argument("--no-header", action="store_true", help="委托人要求不显示页眉时，断言页眉为空")
    ap.add_argument("--no-toc", action="store_true", help="委托人要求不配目录时，不再按页数报缺少目录")
    a = ap.parse_args(argv)
    try:
        aliases = [tuple(x.split("=", 1)) for x in a.alias if "=" in x]
        rep = run_text_checks(a.docx, aliases, toc_required=not a.no_toc)
        if a.format:
            for e in format_errors(a.docx, header=not a.no_header, toc_required=not a.no_toc):
                rep.error(0, "版式不符", "版式", e, "按 references/format-spec.md 修正，或用 build_docx.py 重排")
    except (zipfile.BadZipFile, KeyError, etree.XMLSyntaxError, FileNotFoundError) as ex:
        print(f"无法读取 {a.docx}：{ex}", file=sys.stderr)
        return 2
    order = {"错误": 0, "警告": 1}
    items = sorted(rep.items, key=lambda i: (order[i["level"]], i["check"]))
    if a.json:
        print(json.dumps(items, ensure_ascii=False, indent=1))
    else:
        print(f"检查：{Path(a.docx).name}")
        for i in items:
            print(f"[{i['level']}] 检查{i['check']}·{i['type']} | {i['where']} | {i['snippet']} | {i['advice']}")
        n_err = len(rep.errors)
        print(f"合计：错误 {n_err} 条，警告 {len(items) - n_err} 条")
        if not a.format:
            print("（未加 --format：表格、图片、页面版式未断言）")
        print("\n".join(self_check_lines(items)))
    return 1 if rep.errors else 0


if __name__ == "__main__":
    sys.exit(main())
