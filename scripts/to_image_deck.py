#!/usr/bin/env python3
"""兜底：把每页做成一整张图片的 PPTX。两个软件里看起来百分之百一样，但文字不能再编辑、动画没有了。
备注会保留。适合对方只看、只放映的场合。

用法:
    python3 to_image_deck.py 原文件.pptx 渲染好的.pdf -o 输出_图片版.pptx [--dpi 200]
（PDF 用 render_powerpoint.py 从 PowerPoint 导出，保证是 PowerPoint 里看到的样子）
"""
from __future__ import annotations

import argparse
import io
import os
import sys

try:
    import pymupdf as fitz
except ImportError:
    import fitz
from pptx import Presentation
from pptx.util import Emu


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("pdf")
    ap.add_argument("-o", "--out")
    ap.add_argument("--dpi", type=int, default=200)
    a = ap.parse_args()
    out = a.out or os.path.splitext(a.pptx)[0] + "_图片版.pptx"
    src = Presentation(a.pptx)
    doc = fitz.open(a.pdf)
    visible = [s for s in src.slides if s._element.get("show") != "0"]
    if len(doc) != len(visible):
        print(f"提示：PDF {len(doc)} 页，PPT 可见页 {len(visible)} 页，备注可能对不上", file=sys.stderr)
    dst = Presentation()
    dst.slide_width, dst.slide_height = src.slide_width, src.slide_height
    blank = dst.slide_layouts[6]
    for i, page in enumerate(doc):
        pix = page.get_pixmap(dpi=a.dpi, alpha=False)
        slide = dst.slides.add_slide(blank)
        slide.shapes.add_picture(io.BytesIO(pix.tobytes("png")), Emu(0), Emu(0), dst.slide_width, dst.slide_height)
        if i < len(visible) and visible[i].has_notes_slide:
            text = visible[i].notes_slide.notes_text_frame.text if visible[i].notes_slide.notes_text_frame else ""
            if text.strip():
                slide.notes_slide.notes_text_frame.text = text
    dst.save(out)
    print(f"已生成图片版：{out}（{len(doc)} 页，{os.path.getsize(out) / 1e6:.1f} MB）")


if __name__ == "__main__":
    main()
