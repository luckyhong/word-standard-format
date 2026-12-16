#!/usr/bin/env python3
"""五项验收（《文档编写规范》V2.0）：回归重排规范原件、脏稿十一项检查、功能类长文（小数编号、目录域、页眉）、
通用短文（中文编号、目录自动判断、关键数据、页眉开关、封面缺项、编号混用）、对外文稿（公众号版式）。
修改参数或脚本后在仓库根目录运行：

    python3 tests/run_acceptance.py

全部通过退出码为 0。产物写在临时目录，结束后删除（加 --keep 保留并打印路径）。
"""
import json
import math
import shutil
import struct
import subprocess
import sys
import tempfile
import zipfile
import zlib
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SKILL = ROOT / "skills" / "word-standard-format"
SCRIPTS = SKILL / "scripts"
STANDARD = SKILL / "references" / "source-standard.docx"
sys.dont_write_bytecode = True
sys.path.insert(0, str(SCRIPTS))
import check_docx as ck  # noqa: E402  缺依赖时自动安装并重新执行本脚本

w = ck.w
RESULTS = []


def run(*args):
    return subprocess.run([sys.executable, *map(str, args)], capture_output=True, text=True)


def build(*args):
    r = run(SCRIPTS / "build_docx.py", *args)
    if r.returncode:
        raise AssertionError("build_docx 失败：" + r.stderr.strip())
    return r.stdout


def check_json(path, *flags):
    r = run(SCRIPTS / "check_docx.py", path, "--json", *flags)
    return r.returncode, json.loads(r.stdout)


def case(name):
    def deco(fn):
        def wrapper(tmp):
            try:
                detail = fn(tmp)
                RESULTS.append((name, True, detail))
            except AssertionError as ex:
                RESULTS.append((name, False, str(ex)))
        return wrapper
    return deco


def png(path, wd, ht, rgb):
    raw = b"".join(b"\x00" + bytes(rgb) * wd for _ in range(ht))

    def chunk(t, d):
        return struct.pack(">I", len(d)) + t + d + struct.pack(">I", zlib.crc32(t + d) & 0xFFFFFFFF)
    Path(path).write_bytes(b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", wd, ht, 8, 2, 0, 0, 0))
                          + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))


def header_texts(path):
    """[(节号, 类型, 文字, 是否含PAGE域)]"""
    d = ck.Doc(path)
    out = []
    for i, sp in enumerate(d.sections(), 1):
        for ref in sp.findall(w("headerReference")) + sp.findall(w("footerReference")):
            x = d.part_xml(ref.get("{%s}id" % ck.R_NS))
            instr = " ".join(t.text or "" for t in x.iter(w("instrText")))
            out.append((i, ck.etree.QName(ref).localname, "".join(x.itertext()).strip(), "PAGE" in instr))
    return out


# ---------------------------------------------------------------- 1 回归
def para_props(path):
    """逐段有效版式。空段落不计；首行缩进只比正文段落（标题、封面、表格等居中或顶格段落的缩进写法因来源不同而异）。"""
    d = ck.Doc(path)
    out = []
    for kind, el in d.blocks():
        paras = [el] if kind == "p" else list(el.iter(w("p")))
        if kind == "p" and el in d.toc_paras:
            continue
        for p in paras:
            text = ck.plain(p).strip()
            if not text:
                continue
            first = next((r.find(w("rPr")) for r in p.iter(w("r")) if (r.findtext(w("t")) or "").strip()), None)
            pr = d.resolve(d.para_style_id(p), p.find(w("pPr")), first)
            out.append({"cell": kind == "tbl", "text": text, "level": d.heading_level(p) if kind == "p" else 0,
                        "east_asia": pr.get("east_asia"), "ascii": pr.get("ascii"), "sz": pr.get("sz"), "bold": bool(pr.get("bold")),
                        "line": pr.get("line"), "before": pr.get("before") or 0, "after": pr.get("after") or 0,
                        "flc": pr.get("first_line_chars") or 0, "jc": pr.get("jc")})
    return out, d


@case("回归：重排规范原件")
def test_regression(tmp):
    out_dir = tmp / "regress"
    for _ in range(2):  # 重复运行须覆盖同名文件
        build(STANDARD, "--out-dir", out_dir, "--version", "2.0", "--date", "2026-12-16", "--toc", "on")
    files = sorted(p.name for p in out_dir.iterdir())
    assert files == ["文档编写规范-261216-V2.0.docx"], f"输出目录应只有一个按“名称-YYMMDD-V版本”命名的文件：{files}"
    src, sd = para_props(STANDARD)
    out, od = para_props(out_dir / files[0])
    assert len(src) == len(out), f"段落数不一致：原件 {len(src)}，输出 {len(out)}"
    unexpected = []
    for a, b in zip(src, out):
        assert a["text"] == b["text"], f"文字不一致：{a['text'][:20]} / {b['text'][:20]}"
        for k in ("level", "east_asia", "ascii", "sz", "bold", "line", "before", "after", "flc", "jc"):
            if a[k] == b[k]:
                continue
            if k == "jc" and a["cell"]:
                continue  # 原件表格全部居中；输出按文本左、数字右、短值居中
            if k == "flc" and (a["cell"] or a["level"] or a["jc"] == "center"):
                continue  # 原件用 firstLine=0 覆盖，输出用样式 firstLineChars=0，效果相同
            unexpected.append(f"{a['text'][:12]} {k}: {a[k]}→{b[k]}")
    assert not unexpected, "非预期差异：" + "；".join(unexpected[:8])
    for tag in ("pgSz", "pgMar"):
        assert dict(sd.sections()[-1].find(w(tag)).attrib) == dict(od.sections()[-1].find(w(tag)).attrib), f"{tag} 不一致"
    errs = ck.format_errors(out_dir / files[0])
    assert not errs, "版式断言失败：" + "；".join(errs[:5])
    hdr = header_texts(out_dir / files[0])
    assert (2, "headerReference", "文档编写规范（V2.0）", False) in hdr, f"正文页眉应为“文档编写规范（V2.0）”：{hdr}"
    assert not [h for h in hdr if h[0] == 1 and (h[2] or h[3])], "封面和目录页不加页眉页码"
    levels = sorted({p["level"] for p in out if p["level"]})
    return f"{len(src)} 段文字、字体字号、行距段距、标题层级 {levels}、页面设置与原件一致；页眉为文档名称及版本"


# ---------------------------------------------------------------- 2 脏稿
def make_dirty(path, pic):
    from docx import Document
    from docx.enum.text import WD_BREAK
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Pt
    d = Document()

    def para(text, style=None, bold=False, size=None):
        p = d.add_paragraph(style=style)
        r = p.add_run(text)
        r.bold = bold or None
        if size:
            r.font.size = Pt(size)
        return p

    def fld(p, t):
        r = OxmlElement("w:r")
        fc = OxmlElement("w:fldChar")
        fc.set(qn("w:fldCharType"), t)
        r.append(fc)
        p._p.append(r)
    para("安星达（西安）科技有限公司")
    para("用户端操作手册", bold=True, size=26)
    p = d.add_paragraph()
    fld(p, "begin")
    r = OxmlElement("w:r")
    it = OxmlElement("w:instrText")
    it.text = ' TOC \\o "1-2" \\h \\z \\u '
    r.append(it)
    p._p.append(r)
    fld(p, "separate")
    p.add_run("1.功能说明\t1")
    p2 = d.add_paragraph()
    p2.add_run("1.1旧版功能定位\t1")
    fld(p2, "end")
    para("1.功能说明", style="Heading 1")
    para("1.1功能定位", style="Heading 2")
    para("本平台于2026 年 12 月 8 日上线,依据GB/T 9704—2012排版。")
    para("学员登录后进入首页。。，然后查看课程（见附录")
    para("  用户可在个人中心修改帐号  信息。 ")
    para("围绕以下八个方向：课程、考试、证书、积分、排行、消息、设置。")
    para("序号1为填写信息，步骤2为提交审核，该课程可以不学。")
    para("图1 首页总览")
    d.add_paragraph().add_run().add_picture(str(pic))
    para("图2五分钟安全课列表")
    para("图4 课程详情")
    para("企业用户须认真的完成学习，学员既将收到提醒，请安照要求必需按时提交，做为考核依据。")
    para("")
    para("")
    d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    para("2.常见问题", bold=True, size=16)
    para("企业管理员可在后台查看全部用户数据。")
    d.save(path)


@case("脏稿：十一项检查定位到段落")
def test_dirty(tmp):
    pic = tmp / "pic.png"
    png(pic, 400, 240, (200, 210, 230))
    dirty = tmp / "用户端操作手册最终版.docx"
    make_dirty(dirty, pic)
    rc, items = check_json(dirty)
    assert rc == 1, f"有错误时退出码应为 1，实际 {rc}"
    hits = {}
    for i in items:
        hits.setdefault(i["check"], set()).add(i["where"])
    missing = [c for c in range(1, 12) if c not in hits]
    assert not missing, f"未命中的检查项：{missing}"
    for c, wh in hits.items():
        assert all("段" in x or x in ("目录域", "文件名") for x in wh), f"检查{c}位置不具体：{wh}"
    types = {i["type"] for i in items}
    for t in ("口径不统一", "误导表述", "文件名禁用词"):
        assert t in types, f"应报“{t}”：{sorted(types)}"
    out_dir = tmp / "dirty_out"
    build(dirty, "--out-dir", out_dir, "--doc-type", "manual", "--version", "1", "--subtitle", "（企业管理员）", "--scope", "企业管理员")
    out = next(out_dir.glob("*.docx"))
    assert out.name.startswith("用户端操作手册-") and out.name.endswith("-V1.docx"), f"重排后文件名不符：{out.name}"
    _, after = check_json(out, "--format")
    left = {i["check"] for i in after if i["level"] == "错误"}
    assert 0 not in left and 4 not in left and 5 not in left and 11 not in left, f"重排后仍有版式/分页/标题/命名错误：{left}"
    return "十一项全部命中：" + "，".join(f"{c}:{'/'.join(sorted(hits[c]))[:24]}" for c in sorted(hits))


# ---------------------------------------------------------------- 3 功能类长文
@case("功能类长文：小数编号、10 页以上、目录域与页眉")
def test_long(tmp):
    png(tmp / "wide.png", 1600, 900, (210, 220, 235))
    png(tmp / "small.png", 300, 200, (230, 230, 210))
    chap = ["功能权限说明", "课程管理", "考试管理", "证书管理", "学习记录", "消息通知", "数据统计", "系统设置"]
    text = ("本功能面向企业管理员，用于统一维护本单位的{0}数据。企业管理员在平台完成配置后，用户即可在手机端和电脑端同步查看，"
            "系统按2026年12月8日的口径统计，覆盖3家企业、128名用户，完成率95.5%。操作前须确认账号权限已开通，并按照页面提示逐项填写必填字段。")
    body = []
    for i, c in enumerate(chap, 1):
        body.append({"type": "heading", "level": 1, "text": f"{i}.{c}"})
        for j, s in enumerate(["功能说明", "进入路径", "操作步骤"], 1):
            body.append({"type": "heading", "level": 2, "text": f"{i}.{j}{s}"})
            if j == 3:
                body.append({"type": "heading", "level": 3, "text": f"{i}.{j}.1新增{c}"})
            body += [{"type": "paragraph", "text": f"（{k}）" + text.format(c)} for k in range(1, 5)]
        body.append({"type": "paragraph", "text": f"{c}页面如图{i}所示。"})
        body.append({"type": "image", "path": "wide.png" if i % 2 else "small.png", "caption": f"{c}页面"})
        if i % 3 == 0:
            body.append({"type": "table", "caption": f"{c}字段说明", "header": ["字段", "说明", "数量", "更新日期"],
                         "rows": [[f"字段{n}", f"{c}的第{n}个字段，填写时与OA名称保持一致", str(n * 12), f"2026.12.{n}"] for n in range(1, 9)]})
            body.append({"type": "paragraph", "text": f"上表列出了{c}的主要字段，填写完成后点击保存。"})
    body.append({"type": "paragraph", "text": "旧版客户端使用Objective-C编写，新版已全部迁移。"})
    data = {"meta": {"doc_type": "manual", "version": "7", "date": "2026-12-16"},
            "cover": {"title": "承包商培训功能操作手册", "subtitle": "（企业管理员）", "scope": "企业管理员"},
            "body": body, "appendices": [{"title": "常见问题", "body": ["忘记密码时，在登录页点击“忘记密码”，按提示重置。"]}]}
    src = tmp / "manual.json"
    src.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    out_dir = tmp / "long_out"
    build(src, "--out-dir", out_dir)
    out = out_dir / "承包商培训功能操作手册-261216-V7.docx"
    assert out.exists(), f"文件名不符合“名称-YYMMDD-V版本”：{[p.name for p in out_dir.iterdir()]}"
    r = run(SCRIPTS / "check_docx.py", out, "--format")
    assert r.returncode == 0, "检查有错误：" + r.stdout[-600:]
    assert "目录未更新" in r.stdout and "交付前自检" in r.stdout, "应提示目录待更新并输出交付前自检"
    d = ck.Doc(out)
    cover = ck.cover_info(d)
    assert cover == {"unit": "安星达（西安）科技有限公司", "title": "承包商培训功能操作手册", "subtitle": "（企业管理员）",
                     "version": "版本：V7", "dept": "编制单位：总编室", "scope": "适用对象：企业管理员",
                     "date": "日期：2026年12月16日"}, f"封面 7 项不符：{cover}"
    levels = {1: 0, 2: 0, 3: 0, 4: 0}
    lines = breaks = empty = 0
    for kind, el in d.blocks():
        if kind == "tbl":
            lines += len(el.findall(w("tr"))) * 1.3
            continue
        if el in d.toc_paras:
            continue
        info = ck.extract(el)
        breaks += info["page_breaks"]
        lv = d.heading_level(el)
        if lv:
            levels[lv] += 1
        if not info["text"].strip() and not info["images"]:
            empty += 1
        lines += math.ceil((len(info["text"]) + 2) / 31) if info["text"] else 0
        for e in el.iter("{%s}extent" % ck.WP_NS):
            lines += int(e.get("cy")) / 12700 / 28
    assert levels == {1: 9, 2: 24, 3: 8, 4: 0}, f"标题数量不对：{levels}"
    assert d.toc_instrs()[0].strip() == 'TOC \\o "1-1" \\h \\z \\u', f"默认目录只列一级：{d.toc_instrs()}"
    assert breaks == 0 and empty == 0, f"分页符 {breaks}、空段落 {empty}"
    assert len(d.sections()) == 2, "分节数应为 2"
    assert d.settings.find(w("doNotAutoCompressPictures")) is not None, "应设置不压缩图像"
    pages = lines / 25
    assert pages >= 10, f"估算仅 {pages:.1f} 页"
    hdr = header_texts(out)
    assert (2, "headerReference", "承包商培训功能操作手册（V7）", False) in hdr, f"正文页眉应为文档名称及版本：{hdr}"
    assert any(h[0] == 2 and h[3] for h in hdr), "正文页脚应有 PAGE 域"
    assert not [h for h in hdr if h[0] == 1 and (h[2] or h[3])], "封面和目录页不加页眉页码"
    for inl in d.body.iter("{%s}inline" % ck.WP_NS):
        e = inl.find("{%s}extent" % ck.WP_NS)
        cx, cy = int(e.get("cx")), int(e.get("cy"))
        assert cx <= 9072 * 635 + 1, "图片超出版心"
        assert abs(cx / cy - 1600 / 900) < 0.01 or abs(cx / cy - 1.5) < 0.01, "图片宽高比改变"
    hy = [p for p in d.body.iter(w("p")) if "Objective-C" in ck.plain(p)]
    assert hy and any(p.find(".//" + w("noBreakHyphen")) is not None for p in hy), "字母间连字符应写成 w:noBreakHyphen"
    quote_runs = [r for r in d.body.iter(w("r")) if ck.has_cjk_ambiguous("".join(t.text or "" for t in r.iter(w("t"))))]
    assert quote_runs and all(r.find("%s/%s" % (w("rPr"), w("rFonts"))) is not None
                              and r.find("%s/%s" % (w("rPr"), w("rFonts"))).get(w("hint")) == "eastAsia" for r in quote_runs), \
        "中文引号所在 run 应标 w:hint=eastAsia"
    bare = tmp / "承包商培训功能操作手册-261216-V8.docx"
    with zipfile.ZipFile(out) as zi, zipfile.ZipFile(bare, "w", zipfile.ZIP_DEFLATED) as zo:
        for it in zi.infolist():
            data_ = zi.read(it.filename)
            if it.filename == "word/document.xml":
                data_ = data_.replace(b' w:hint="eastAsia"', b"")
            zo.writestr(it, data_)
    _, items = check_json(bare)
    types = {i["type"] for i in items}
    assert "标点显示为西文" in types, "未标 hint 的中文引号应报错"
    assert "版本号不一致" in types, "文件名V8与封面、页眉V7不一致应报错"

    two = tmp / "long_toc2"
    build(src, "--out-dir", two, "--toc-levels", "2")
    assert ck.Doc(next(two.glob("*.docx"))).toc_instrs()[0].strip() == 'TOC \\o "1-2" \\h \\z \\u', "--toc-levels 2 应列两级"
    nt_dir = tmp / "long_notoc"
    note = build(src, "--out-dir", nt_dir, "--no-toc")
    nt = next(nt_dir.glob("*.docx"))
    assert not ck.Doc(nt).toc_instrs() and "委托人要求不配目录" in note, "--no-toc 应不生成目录并提示"
    assert run(SCRIPTS / "check_docx.py", nt, "--format", "--no-toc").returncode == 0, "--no-toc 检查应通过"
    assert run(SCRIPTS / "check_docx.py", nt, "--format").returncode == 1, "不加 --no-toc 应报缺少目录"
    return (f"约 {pages:.0f} 页（估算）；标题 1/2/3 级 {levels[1]}/{levels[2]}/{levels[3]}；封面 7 项；目录域列一级（可选两级）；"
            "页眉“名称（V7）”、封面目录页无页眉页码；版本号不一致可查出；--no-toc 生成与检查一致")


# ---------------------------------------------------------------- 4 通用短文与选项
def key_runs(path):
    d = ck.Doc(path)
    return [r.findtext(w("t")) for r in d.body.iter(w("r"))
            if ck.wval(r.find("%s/%s" % (w("rPr"), w("rStyle")))) == "WSFKeyData"]


SHORT = ("---\ntitle: 2026年度个人履职总结\nsubtitle: 软件服务部\nscope: 部门领导\nversion: 1\ndate: 2026-12-16\n---\n\n"
         "一、本年度主要工作成果与重点工作完成情况\n\n（一）解决缺陷647项\n\n"
         "全年解决缺陷647项，2026年9月上线V2.0版本，覆盖3家企业。\n\n1.2027年完成上线\n\n按季度推进。\n\n"
         "二、工作履职存在的不足和短板\n\n（一）iOS端单人负责\n\n进展同步不够及时。\n\n"
         "三、下一年度工作目标与实施计划\n\n全年按季度推进。\n")


@case("通用短文：中文编号、目录自动判断、关键数据、页眉开关、封面与编号校验")
def test_options(tmp):
    md = tmp / "短文.md"
    md.write_text(SHORT, encoding="utf-8")
    out = tmp / "opt_auto"
    note = build(md, "--out-dir", out)
    f = out / "2026年度个人履职总结-261216-V1.docx"
    assert f.exists(), f"文件名不符：{[p.name for p in out.iterdir()]}"
    d = ck.Doc(f)
    lv = [(d.heading_level(el), ck.plain(el)[:4]) for k, el in d.blocks() if k == "p" and d.heading_level(el)]
    assert lv == [(1, "一、本年"), (2, "（一）解"), (3, "1.20"), (1, "二、工作"), (2, "（一）i"), (1, "三、下一")], f"中文编号层级识别错误：{lv}"
    assert not d.toc_instrs() and len(d.sections()) == 2, "内容较少时 auto 不设目录，且仍为封面、正文两节"
    assert "不设目录" in note, "应提示未配目录"
    rc, items = check_json(f, "--format")
    assert rc == 0, "短文不应有错误：" + json.dumps([i for i in items if i["level"] == "错误"], ensure_ascii=False)[:400]
    glue = sorted(i["snippet"][:6] for i in items if i["type"] == "编号粘连")
    assert glue == ["1.2027"], f"中文编号只查“1.”一级的粘连：{glue}"
    assert key_runs(f) == [], "默认不应加粗数据"
    with zipfile.ZipFile(f) as z:
        core = z.read("docProps/core.xml").decode("utf-8")
        settings = z.read("word/settings.xml").decode("utf-8")
    assert "python-docx" not in core and "2013-12-23" not in core and "2026年度个人履职总结" in core, "文件属性应为本文档标题和当前时间"
    assert "updateFields" not in settings and "doNotAutoCompressPictures" in settings, "无目录时不设 updateFields，始终不压缩图像"

    out = tmp / "opt_on"
    build(md, "--out-dir", out, "--toc", "on", "--bold-data", "core")
    f = next(out.glob("*.docx"))
    assert ck.Doc(f).toc_instrs(), "--toc on 应生成目录域"
    assert key_runs(f) == ["647项"], f"core 只应加粗标题中的 647项：{key_runs(f)}"
    out = tmp / "opt_all"
    build(md, "--out-dir", out, "--bold-data", "all")
    got = key_runs(next(out.glob("*.docx")))
    assert got == ["647项", "3家"], f"all 应加粗 647项、3家，不含年份与版本号：{got}"

    out = tmp / "opt_nohdr"
    note = build(md, "--out-dir", out, "--no-header")
    f = next(out.glob("*.docx"))
    assert "不显示页眉" in note, "应提示已按要求去掉页眉"
    strict = run(SCRIPTS / "check_docx.py", f, "--format")
    loose = run(SCRIPTS / "check_docx.py", f, "--format", "--no-header")
    assert strict.returncode == 1 and "页眉文字应为" in strict.stdout, "默认检查应指出缺少页眉"
    assert loose.returncode == 0, "加 --no-header 检查应通过：" + loose.stdout[-300:]

    bad = tmp / "缺项.md"
    bad.write_text(SHORT.replace("subtitle: 软件服务部\n", ""), encoding="utf-8")
    r = run(SCRIPTS / "build_docx.py", bad, "--out-dir", tmp / "bad")
    assert r.returncode == 1 and "封面缺少副标题" in r.stderr, "缺副标题应拒绝生成：" + r.stderr
    nover = tmp / "无版本.md"
    nover.write_text(SHORT.replace("version: 1\n", ""), encoding="utf-8")
    r = run(SCRIPTS / "build_docx.py", nover, "--out-dir", tmp / "bad")
    assert r.returncode == 1 and "缺少版本号" in r.stderr, "缺版本号应拒绝生成：" + r.stderr

    mixed = tmp / "混用.md"
    mixed.write_text(SHORT.replace("（一）解决缺陷647项", "1.1解决缺陷647项").replace("二、工作履职存在的不足和短板", "二、工作履职存在的不足和短板问题"),
                     encoding="utf-8")
    out = tmp / "mixed"
    build(mixed, "--out-dir", out)
    _, items = check_json(next(out.glob("*.docx")))
    types = {i["type"] for i in items}
    assert "编号体系混用" in types, f"“一、”与“1.1”混用应报错：{sorted(types)}"
    assert "总结标题写法" in types, f"年度总结标题旧写法应提示：{sorted(types)}"
    return "中文编号四级识别；短文不设目录且无错误；粘连只查“1.”；core/all 加粗 1/2 处；--no-header 一致；缺副标题、缺版本号拒绝生成；编号混用与旧标题可查出"


# ---------------------------------------------------------------- 5 对外文稿
@case("对外文稿：公众号版式与命名")
def test_article(tmp):
    md = tmp / "文稿.md"
    md.write_text("你以为的经验：也可能只是重复了很久的侥幸\n\n"
                  "这些年在一线做安全培训，我注意到一个现象：很多人把“没出过事”当成了经验。\n\n"
                  "一、经验和侥幸的区别\n\n经验能说清楚为什么这样做，侥幸只能说“以前一直这样”。\n\n"
                  "二、怎么把侥幸变成经验\n\n把每一次做法写下来，对照标准逐条核对。\n", encoding="utf-8")
    out = tmp / "article"
    note = build(md, "--out-dir", out, "--doc-type", "article", "--seq", "135", "--date", "2026-12-15", "--toc", "on")
    f = out / "135. 12月15日-你以为的经验：也可能只是重复了很久的侥幸.docx"
    assert f.exists(), f"对外文稿应按“编号. 月日-标题”命名：{[p.name for p in out.iterdir()]}"
    assert "公众号版式" in note, "应说明使用公众号版式"
    d = ck.Doc(f)
    assert len(d.sections()) == 1 and not d.toc_instrs(), "对外文稿只有一节、不设目录"
    assert not [h for h in header_texts(f) if h[2] or h[3]], "对外文稿不加页眉页码"
    assert ck.cover_info(d) == {"title": "你以为的经验：也可能只是重复了很久的侥幸"}, "首段应为文章标题"
    body = ck.load_spec("article")["body"]
    pr = d.resolve("Normal")
    assert (pr.get("east_asia"), pr.get("sz"), pr.get("first_line_chars", 0)) == (body["east_asia"], body["sz"], 0), "正文应为三号仿宋、不缩进"
    rc, items = check_json(f, "--format")
    assert rc == 0, "对外文稿检查不应有错误：" + json.dumps([i for i in items if i["level"] == "错误"], ensure_ascii=False)[:400]
    renamed = tmp / "12月15日-侥幸.docx"
    shutil.copy(f, renamed)
    _, items = check_json(renamed)
    assert any(i["type"] == "文件名缺编号" for i in items), "缺编号应警告"
    return "无封面目录页眉、一节；标题小标宋二号、正文三号仿宋不缩进；“编号. 月日-标题”命名；检查无错误"


def main():
    keep = "--keep" in sys.argv
    tmp = Path(tempfile.mkdtemp(prefix="wsf-acceptance-"))
    try:
        for t in (test_regression, test_dirty, test_long, test_options, test_article):
            t(tmp)
    finally:
        if keep:
            print(f"产物保留在：{tmp}")
        else:
            shutil.rmtree(tmp, ignore_errors=True)
    for name, ok, detail in RESULTS:
        print(f"[{'通过' if ok else '未通过'}] {name}：{detail}")
    return 0 if all(ok for _, ok, _ in RESULTS) else 1


if __name__ == "__main__":
    sys.exit(main())
