#!/usr/bin/env python3
"""重新生成示例：示意截图 → 按 demo.json（功能类文档）和 demo-summary.md（通用文档）生成 Word → 检查报告。
在仓库根目录运行：

    python3 examples/make_demo.py

产物：examples/assets/*.png（示意截图，纯色块绘制，不含真实界面）、
examples/output/ 下的两份 .docx 与 check-report-*.txt。示例内容均为虚构。
"""
import struct
import subprocess
import sys
import zlib
from pathlib import Path

HERE = Path(__file__).resolve().parent
SCRIPTS = HERE.parent / "skills" / "word-standard-format" / "scripts"
W, H = 1280, 720

BG, BAR, SIDE, LINE = (245, 247, 250), (47, 59, 76), (255, 255, 255), (228, 231, 236)
TEXT, SOFT, BLUE, PALE, GREEN = (200, 205, 212), (232, 235, 240), (51, 112, 255), (230, 240, 255), (52, 199, 120)


def canvas():
    return [bytearray(bytes(BG) * W) for _ in range(H)]


def rect(img, x, y, w, h, rgb):
    row = bytes(rgb) * w
    for yy in range(max(0, y), min(H, y + h)):
        img[yy][x * 3:(x + w) * 3] = row


def frame(img, active):
    rect(img, 0, 0, W, 56, BAR)
    rect(img, 24, 20, 120, 16, (120, 135, 160))
    rect(img, 0, 56, 200, H - 56, SIDE)
    for i in range(7):
        y = 84 + i * 48
        if i == active:
            rect(img, 0, y - 10, 200, 40, PALE)
            rect(img, 0, y - 10, 4, 40, BLUE)
        rect(img, 32, y + 4, 100 - (i % 3) * 14, 12, BLUE if i == active else TEXT)
    rect(img, 224, 80, W - 248, H - 104, SIDE)


def course_list():
    img = canvas()
    frame(img, 1)
    for x in (248, 448, 648):
        rect(img, x, 104, 176, 32, BG)
    rect(img, 848, 104, 88, 32, BLUE)
    rect(img, W - 152, 104, 104, 32, BLUE)
    rect(img, 248, 160, W - 296, 40, SOFT)
    for r in range(9):
        y = 200 + r * 48
        rect(img, 248, y + 47, W - 296, 1, LINE)
        rect(img, 268, y + 18, 220 - (r % 4) * 30, 12, TEXT)
        rect(img, 560, y + 18, 90, 12, TEXT)
        rect(img, 720, y + 14, 64, 20, PALE if r % 3 else (225, 245, 233))
        rect(img, 880, y + 18, 110, 12, TEXT)
        for k in range(3):
            rect(img, 1060 + k * 56, y + 18, 40, 12, BLUE)
    return img


def course_form():
    img = canvas()
    frame(img, 1)
    for i, wd in enumerate((520, 520, 0, 520)):
        y = 120 + i * 92
        rect(img, 268, y + 10, 96, 14, TEXT)
        if i == 2:
            rect(img, 400, y - 10, 240, 135, SOFT)
            rect(img, 504, y + 48, 32, 20, TEXT)
        else:
            rect(img, 400, y, wd, 36, BG)
            rect(img, 401, y + 1, wd - 2, 34, SIDE)
    rect(img, 400, 520, 520, 96, BG)
    rect(img, 400, H - 72, 104, 36, BLUE)
    rect(img, 520, H - 72, 104, 36, SOFT)
    return img


def course_stats():
    img = canvas()
    frame(img, 3)
    for i in range(4):
        x = 248 + i * 252
        rect(img, x, 104, 228, 96, BG)
        rect(img, x + 20, 124, 80, 12, TEXT)
        rect(img, x + 20, 152, 120, 28, BLUE if i == 0 else (90, 100, 120))
    rect(img, 248, 224, W - 296, 400, BG)
    heights = (180, 220, 160, 250, 300, 270, 330)
    for i, hgt in enumerate(heights):
        x = 300 + i * 130
        rect(img, x, 600 - hgt, 64, hgt, BLUE if i == len(heights) - 1 else (150, 180, 250))
    rect(img, 280, 600, W - 360, 2, LINE)
    rect(img, 1040, 250, 140, 12, GREEN)
    return img


def save_png(img, path):
    raw = b"".join(b"\x00" + bytes(row) for row in img)

    def chunk(t, d):
        return struct.pack(">I", len(d)) + t + d + struct.pack(">I", zlib.crc32(t + d) & 0xFFFFFFFF)
    path.write_bytes(b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", W, H, 8, 2, 0, 0, 0))
                     + chunk(b"IDAT", zlib.compress(raw, 9)) + chunk(b"IEND", b""))


def main():
    assets = HERE / "assets"
    out = HERE / "output"
    assets.mkdir(exist_ok=True)
    out.mkdir(exist_ok=True)
    for name, fn in (("course-list", course_list), ("course-form", course_form), ("course-stats", course_stats)):
        save_png(fn(), assets / f"{name}.png")
    for old in list(out.glob("*.docx")) + list(out.glob("check-report*.txt")):
        old.unlink()
    rc = 0
    for src, report in (("demo.json", "check-report-manual.txt"), ("demo-summary.md", "check-report-summary.txt")):
        r = subprocess.run([sys.executable, str(SCRIPTS / "build_docx.py"), src, "--out-dir", "output"],
                           cwd=HERE, capture_output=True, text=True)
        print(r.stdout + r.stderr)
        if r.returncode:
            return r.returncode
        docx = Path(r.stdout.split("已生成：", 1)[1].splitlines()[0]).name
        # 用相对路径运行检查，报告中不出现本机目录
        c = subprocess.run([sys.executable, str(SCRIPTS / "check_docx.py"), docx, "--format"],
                           cwd=out, capture_output=True, text=True)
        (out / report).write_text(c.stdout, encoding="utf-8")
        print(c.stdout)
        rc = rc or c.returncode
    return rc


if __name__ == "__main__":
    sys.exit(main())
