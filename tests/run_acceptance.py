#!/usr/bin/env python3
"""四项验收：回归重排标准原件、脏稿十项检查、10 页以上长文（含中文引号字体、委托人要求不配目录）、短文目录、关键数据与页眉选项。修改参数或脚本后在仓库根目录运行：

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


# ---------------------------------------------------------------- 1 回归
def para_props(path):
    d = ck.Doc(path)
    out = []
    for kind, el in d.blocks():
        paras = [el] if kind == "p" else list(el.iter(w("p")))
        if kind == "p" and el in d.toc_paras:
            continue
        for p in paras:
            first = next((r.find(w("rPr")) for r in p.iter(w("r")) if (r.findtext(w("t")) or "").strip()), None)
            pr = d.resolve(d.para_style_id(p), p.find(w("pPr")), first)
            out.append({"cell": kind == "tbl", "text": ck.plain(p).strip(), "level": d.heading_level(p) if kind == "p" else 0,
                        "east_asia": pr.get("east_asia"), "ascii": pr.get("ascii"), "sz": pr.get("sz"), "bold": bool(pr.get("bold")),
                        "line": pr.get("line"), "before": pr.get("before") or 0, "after": pr.get("after") or 0,
                        "flc": pr.get("first_line_chars") or 0, "jc": pr.get("jc")})
    return out, d


@case("回归：重排标准原件")
def test_regression(tmp):
    out_dir = tmp / "regress"
    for _ in range(2):  # 重复运行须覆盖同名文件
        build(STANDARD, "--out-dir", out_dir, "--seq", "1", "--version", "1.1", "--date", "2026-12-08")
    files = sorted(p.name for p in out_dir.iterdir())
    assert files == ["1. Word文档写作与排版标准-261208-V1.1.docx"], f"输出目录应只有一个文件：{files}"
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
                continue  # 表格对齐按条文 2.6（三）执行，原件未落实
            if k == "jc" and a["level"] and a[k] is None and b[k] == "left":
                continue  # 原件标题未设对齐（默认左），输出显式左对齐
            unexpected.append(f"{a['text'][:12]} {k}: {a[k]}→{b[k]}")
    assert not unexpected, "非预期差异：" + "；".join(unexpected[:8])
    for tag in ("pgSz", "pgMar"):
        assert dict(sd.sections()[-1].find(w(tag)).attrib) == dict(od.sections()[-1].find(w(tag)).attrib), f"{tag} 不一致"
    errs = ck.format_errors(out_dir / files[0])
    assert not errs, "版式断言失败：" + "；".join(errs[:5])
    return f"{len(src)} 段文字、字体字号、行距缩进、标题层级、页面设置一致"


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


@case("脏稿：十项检查定位到段落")
def test_dirty(tmp):
    pic = tmp / "pic.png"
    png(pic, 400, 240, (200, 210, 230))
    dirty = tmp / "脏稿.docx"
    make_dirty(dirty, pic)
    r = run(SCRIPTS / "check_docx.py", dirty, "--json")
    assert r.returncode == 1, f"有错误时退出码应为 1，实际 {r.returncode}"
    items = json.loads(r.stdout)
    hits = {}
    for i in items:
        hits.setdefault(i["check"], set()).add(i["where"])
    missing = [c for c in range(1, 11) if c not in hits]
    assert not missing, f"未命中的检查项：{missing}"
    for c, wh in hits.items():
        assert all("段" in x or x == "目录域" for x in wh), f"检查{c}位置不具体：{wh}"
    out_dir = tmp / "dirty_out"
    build(dirty, "--out-dir", out_dir, "--seq", "2", "--version", "1")
    after = run(SCRIPTS / "check_docx.py", next(out_dir.glob("*.docx")), "--format", "--json")
    left = {i["check"] for i in json.loads(after.stdout) if i["level"] == "错误"}
    assert 0 not in left and 4 not in left and 5 not in left, f"重排后仍有版式/分页/标题错误：{left}"
    return "十项全部命中：" + "，".join(f"{c}:{'/'.join(sorted(hits[c]))}" for c in sorted(hits))


# ---------------------------------------------------------------- 3 长文
@case("长文：10 页以上、目录与导航完整")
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
    data = {"meta": {"seq": "1", "version": "6", "date": "2026-12-07"},
            "cover": {"title": "承包商培训功能操作手册（企业管理员）", "version": "（V6）", "scope": "适用对象：企业管理员"},
            "body": body, "appendices": [{"title": "常见问题", "body": ["忘记密码时，在登录页点击“忘记密码”，按提示重置。"]}]}
    src = tmp / "manual.json"
    src.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    out_dir = tmp / "long_out"
    build(src, "--out-dir", out_dir)
    out = out_dir / "1. 承包商培训功能操作手册（企业管理员）-261207-V6.docx"
    assert out.exists(), "文件名不符合命名规则"
    r = run(SCRIPTS / "check_docx.py", out, "--format")
    assert r.returncode == 0, "检查有错误：" + r.stdout[-500:]
    d = ck.Doc(out)
    levels = {1: 0, 2: 0, 3: 0}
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
        lines += math.ceil((len(info["text"]) + 2) / 29) if info["text"] else 0
        for e in el.iter("{%s}extent" % ck.WP_NS):
            lines += int(e.get("cy")) / 12700 / 28
    assert levels == {1: 9, 2: 24, 3: 8}, f"标题数量不对：{levels}"
    entries = [ck.plain(p) for p in d.toc_paras if "\t" in ck.plain(p)]
    assert len(entries) == levels[1] + levels[2], f"目录预填条目 {len(entries)} 条，应为一、二级标题 {levels[1] + levels[2]} 条"
    assert breaks == 0 and empty == 0, f"分页符 {breaks}、空段落 {empty}"
    assert len(d.sections()) == 2, "分节数应为 2"
    pages = lines / 25
    assert pages >= 10, f"估算仅 {pages:.1f} 页"
    for inl in d.body.iter("{%s}inline" % ck.WP_NS):
        e = inl.find("{%s}extent" % ck.WP_NS)
        cx, cy = int(e.get("cx")), int(e.get("cy"))
        assert cx <= 9412 * 635 + 1, "图片超出版心"
        assert abs(cx / cy - 1600 / 900) < 0.01 or abs(cx / cy - 1.5) < 0.01, "图片宽高比改变"
    hy = [p for p in d.body.iter(w("p")) if "Objective-C" in ck.plain(p)]
    assert hy and any(p.find(".//" + w("noBreakHyphen")) is not None for p in hy), \
        "字母间连字符应写成 w:noBreakHyphen，避免行尾折成“Objective-”和“C”"
    quote_runs = [r for r in d.body.iter(w("r")) if ck.has_cjk_ambiguous("".join(t.text or "" for t in r.iter(w("t"))))]
    assert quote_runs, "长文应含中文引号"
    assert all(r.find("%s/%s" % (w("rPr"), w("rFonts"))) is not None
               and r.find("%s/%s" % (w("rPr"), w("rFonts"))).get(w("hint")) == "eastAsia" for r in quote_runs), \
        "中文引号所在 run 应标 w:hint=eastAsia，否则按西文字体显示"
    # 去掉 hint 后应报“标点显示为西文”
    bare = tmp / "bare_quote.docx"
    with zipfile.ZipFile(out) as zi, zipfile.ZipFile(bare, "w", zipfile.ZIP_DEFLATED) as zo:
        for it in zi.infolist():
            data = zi.read(it.filename)
            if it.filename == "word/document.xml":
                data = data.replace(b' w:hint="eastAsia"', b"")
            zo.writestr(it, data)
    r = run(SCRIPTS / "check_docx.py", bare, "--json")
    assert any(i["type"] == "标点显示为西文" for i in json.loads(r.stdout)), "未标 hint 的中文引号应报错"

    # 委托人要求不配目录：10 页以上也可不配，检查加 --no-toc 通过，不加仍报缺少目录
    nt_dir = tmp / "long_notoc"
    note = build(src, "--out-dir", nt_dir, "--no-toc")
    nt = next(nt_dir.glob("*.docx"))
    assert not ck.Doc(nt).toc_instrs() and "委托人要求不配目录" in note, "--no-toc 应不生成目录并提示"
    assert run(SCRIPTS / "check_docx.py", nt, "--format", "--no-toc").returncode == 0, "--no-toc 检查应通过"
    assert run(SCRIPTS / "check_docx.py", nt, "--format").returncode == 1, "不加 --no-toc 应报缺少目录"
    return (f"约 {pages:.0f} 页（估算）；标题 1/2/3 级 {levels[1]}/{levels[2]}/{levels[3]}；0 分页符、0 空段落；"
            "中文引号按中文字体；连字符不折行；--no-toc 生成与检查一致；目录页码须在 Word 中更新后核对")


# ---------------------------------------------------------------- 4 选项
def key_runs(path):
    d = ck.Doc(path)
    return [r.findtext(w("t")) for r in d.body.iter(w("r"))
            if ck.wval(r.find("%s/%s" % (w("rPr"), w("rStyle")))) == "WSFKeyData"]


@case("短文：目录自动判断、编号粘连、关键数据加粗、页眉开关")
def test_options(tmp):
    md = tmp / "短文.md"
    md.write_text("---\ntitle: 短文测试\nseq: 3\n---\n\n1.本年度工作成果\n\n1.1解决缺陷647项\n\n"
                  "全年解决缺陷647项，2026年9月上线V2.0版本，覆盖3家企业。\n\n"
                  "2.工作履职存在的不足和短板问题\n\n2.1iOS端单人负责\n\n进展同步不够及时。\n\n"
                  "3.2027年工作目标和目标实施计划\n\n按季度推进。\n", encoding="utf-8")
    out = tmp / "opt_auto"
    note = build(md, "--out-dir", out)
    f = next(out.glob("*.docx"))
    d = ck.Doc(f)
    assert not d.toc_instrs() and len(d.sections()) == 2, "不足5页时 auto 不应生成目录，且仍为封面、正文两节"
    assert "不配目录" in note, "应提示未配目录"
    r = run(SCRIPTS / "check_docx.py", f, "--format", "--json")
    items = json.loads(r.stdout)
    assert r.returncode == 0, "短文不配目录不应报错：" + r.stdout[-300:]
    glue = sorted(i["snippet"][:6] for i in items if i["type"] == "编号粘连")
    assert glue == ["2.1iOS", "3.2027"], f"编号粘连应命中 2.1iOS、3.2027：{glue}"
    assert key_runs(f) == [], "默认不应加粗数据"
    with zipfile.ZipFile(f) as z:
        core = z.read("docProps/core.xml").decode("utf-8")
        names = z.namelist()
        settings = z.read("word/settings.xml").decode("utf-8")
    assert "python-docx" not in core and "2013-12-23" not in core and "短文测试" in core, "文件属性应为本文档标题和当前时间"
    assert not any(n.startswith("docProps/thumbnail") for n in names), "不应残留模板缩略图"
    assert "updateFields" not in settings, "没有目录时不应设置 updateFields（打开会弹提示）"

    out = tmp / "opt_on"
    build(md, "--out-dir", out, "--toc", "on", "--bold-data", "core")
    f = next(out.glob("*.docx"))
    d = ck.Doc(f)
    entries = [ck.plain(p).split("\t")[0] for p in d.body.iter(w("p")) if p in d.toc_paras and "\t" in ck.plain(p)]
    assert entries == ["1.本年度工作成果", "1.1解决缺陷647项", "2.工作履职存在的不足和短板问题", "2.1iOS端单人负责",
                       "3.2027年工作目标和目标实施计划"], f"--toc on 应按顺序预填 5 条一、二级标题：{entries}"
    r = run(SCRIPTS / "check_docx.py", f, "--format", "--json")
    items = json.loads(r.stdout)
    assert r.returncode == 0, "预填目录不应有错误：" + r.stdout[-300:]
    assert any(i["type"] == "目录未更新" and "页码" in i["snippet"] for i in items), "页码为空应提示目录未更新"
    assert key_runs(f) == ["647项"], f"core 只应加粗标题中的 647项：{key_runs(f)}"

    out = tmp / "opt_all"
    build(md, "--out-dir", out, "--bold-data", "all")
    got = key_runs(next(out.glob("*.docx")))
    assert got == ["647项", "3家"], f"all 应加粗 647项、3家，不含年份与版本号：{got}"

    out = tmp / "opt_nohdr"
    note = build(md, "--out-dir", out, "--no-header")
    f = next(out.glob("*.docx"))
    assert "不显示页眉电话" in note, "应提示已按要求去掉页眉电话"
    assert not any("400-900" in ck.plain(p) for p in ck.Doc(f).body.iter(w("p"))), "正文不应出现电话"
    strict = run(SCRIPTS / "check_docx.py", f, "--format")
    loose = run(SCRIPTS / "check_docx.py", f, "--format", "--no-header")
    assert strict.returncode == 1 and "页眉文字应为" in strict.stdout, "默认检查应指出缺少页眉电话"
    assert loose.returncode == 0, "加 --no-header 检查应通过：" + loose.stdout[-300:]
    std = next((tmp / "opt_auto").glob("*.docx"))
    assert run(SCRIPTS / "check_docx.py", std, "--format", "--no-header").returncode == 1, "有电话的文档加 --no-header 应报错"
    return "短文不配目录且无错误、文件属性已清理；编号粘连命中 2；预填目录 5 条并提示页码待更新；core/all 加粗 1/2 处；--no-header 生成与检查一致"


def main():
    keep = "--keep" in sys.argv
    tmp = Path(tempfile.mkdtemp(prefix="wsf-acceptance-"))
    try:
        for t in (test_regression, test_dirty, test_long, test_options):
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
