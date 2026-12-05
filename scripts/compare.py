#!/usr/bin/env python3
"""对比同一份 PPT 在 PowerPoint 和 WPS 里导出的 PDF，逐页找差异。

查三样东西：
  1. 实际用到的字体：PDF 里嵌的是渲染时真正用的字体，一眼看出谁被替换了
  2. 文字位置：逐段比对文字落点，找出换行变了、位置偏了、文字丢了的页
  3. 画面差异：逐页渲染成图片做像素对比，生成并排对比图和差异热力图

用法:
    python3 compare.py PowerPoint.pdf WPS.pdf -o 对比结果目录 [--labels PowerPoint WPS]
输出: 目录里的 report.html（并排对比，按差异从大到小排）和 report.md
"""
from __future__ import annotations

import argparse
import html
import os
import re
import sys
from collections import Counter, defaultdict

try:
    import pymupdf as fitz
except ImportError:
    try:
        import fitz
    except ImportError:
        sys.exit("缺少 pymupdf：pip install pymupdf pillow")
from PIL import Image, ImageChops, ImageFilter

DPI = 80
CMP_WIDTH = 480  # 像素对比统一缩到这个宽度，抹掉抗锯齿和亚像素差异
# Mac 上这些字体只给 Office 自己用，Mac 版 WPS 看不到；Windows 上的 WPS 都有
OFFICE_PRIVATE_ON_MAC = re.compile(r"calibri|cambria|microsoftyahei|msyh|simsun|simhei|dengxian|kaiti|fangsong|"
                                   r"symbolmt|^symbol$|wingdings|webdings|segoe|consolas|candara|corbel|constantia", re.I)


def clean_font(name: str) -> str:
    name = re.sub(r"^[A-Z]{6}\+", "", name or "")  # 去掉子集前缀 ABCDEF+
    return name


def page_fonts(page):
    out = set()
    for f in page.get_fonts(full=True):
        out.add(clean_font(f[3]))
    return out


def page_lines(page):
    """返回 [(文字, (x0,y0,x1,y1))]，坐标归一化到 0~1。"""
    w, h = page.rect.width, page.rect.height
    out = []
    d = page.get_text("dict")
    for b in d["blocks"]:
        for ln in b.get("lines", []):
            t = "".join(s["text"] for s in ln["spans"]).strip()
            if not t:
                continue
            x0, y0, x1, y1 = ln["bbox"]
            out.append((t, (x0 / w, y0 / h, x1 / w, y1 / h)))
    return out


def norm_text(s):
    return re.sub(r"\s+", "", s)


def text_diff(la, lb):
    """按页比较文字：丢失的字符、换行不同的行、位置偏移。
    WPS 导出 PDF 时经常把文字转成曲线，没有文字层；两边文字量差太多时不做文字比对。"""
    ta = norm_text("".join(t for t, _ in la))
    tb = norm_text("".join(t for t, _ in lb))
    usable = bool(ta and tb) and min(len(ta), len(tb)) / max(len(ta), len(tb)) >= 0.97
    if not usable:
        return {"usable": False, "missing_in_b": "", "missing_in_a": "", "rewrap": 0, "lines_a": 0,
                "shifts": [], "out_of_page_b": []}
    ca, cb = Counter(ta), Counter(tb)
    missing_b = "".join(sorted((ca - cb).elements()))
    missing_a = "".join(sorted((cb - ca).elements()))
    lines_a = Counter(norm_text(t) for t, _ in la)
    lines_b = Counter(norm_text(t) for t, _ in lb)
    rewrap = sum((lines_a - lines_b).values())
    # 位置：同一行文字在两边都出现一次时比较左上角
    pos_a = {norm_text(t): bb for t, bb in la if lines_a[norm_text(t)] == 1}
    pos_b = {norm_text(t): bb for t, bb in lb if lines_b[norm_text(t)] == 1}
    shifts = []
    for k in pos_a.keys() & pos_b.keys():
        a, b = pos_a[k], pos_b[k]
        dx, dy = abs(a[0] - b[0]), abs(a[1] - b[1])
        if max(dx, dy) > 0.01:
            shifts.append((k, dx, dy))
    off = lambda lines: {norm_text(t) for t, bb in lines if bb[2] > 1.005 or bb[3] > 1.005 or bb[0] < -0.005 or bb[1] < -0.005}
    out_of_page = sorted(off(lb) - off(la))
    return {"usable": True, "missing_in_b": missing_b, "missing_in_a": missing_a, "rewrap": rewrap,
            "lines_a": sum(lines_a.values()), "shifts": shifts, "out_of_page_b": out_of_page}


def render(page, size=None):
    pix = page.get_pixmap(dpi=DPI, alpha=False)
    img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    if size and img.size != size:
        img = img.resize(size, Image.LANCZOS)
    return img


def pixel_diff(ia, ib):
    h = round(CMP_WIDTH * ia.height / ia.width)
    a = ia.convert("L").resize((CMP_WIDTH, h), Image.LANCZOS).filter(ImageFilter.GaussianBlur(1.5))
    b = ib.convert("L").resize((CMP_WIDTH, h), Image.LANCZOS).filter(ImageFilter.GaussianBlur(1.5))
    d = ImageChops.difference(a, b)
    hist = d.histogram()
    total = sum(hist)
    changed = sum(hist[48:])
    d = d.resize(ia.size, Image.BILINEAR)
    heat = d.point(lambda v: 255 if v >= 48 else int(v * 2))
    over = Image.blend(ia.convert("RGB"), Image.new("RGB", ia.size, (255, 255, 255)), 0.6)
    red = Image.new("RGB", ia.size, (230, 30, 30))
    over.paste(red, mask=heat)
    return changed / total, over


def severity(px, td):
    """画面差异为主（百分比），文字层可用时再加上换行、缺字、出界。"""
    # 文字层只作参考：WPS 会把部分文字（带效果的、公式里的）转成曲线，按文字算会误报
    return px * 100 + len(td["out_of_page_b"]) * 2


def align_pages(na, nb, hidden):
    """隐藏页：PowerPoint 导出 PDF 时跳过，有的软件会带上。返回 [(幻灯片编号, A 的页下标, B 的页下标)]。"""
    hidden = sorted(set(hidden))
    visible_n = min(na, nb)
    with_hidden = lambda n: bool(hidden) and n == visible_n + len([h for h in hidden if h <= visible_n + len(hidden)]) and n != visible_n
    def index_map(n):
        """幻灯片编号 → 该 PDF 的页下标。"""
        out, idx, slide = {}, 0, 0
        inc = with_hidden(n)
        while idx < n:
            slide += 1
            if slide in hidden and not inc:
                continue
            out[slide] = idx
            idx += 1
        return out
    ma, mb = index_map(na), index_map(nb)
    return [(s, ma[s], mb[s]) for s in sorted(ma.keys() & mb.keys()) if s not in hidden]


def compare(pdf_a, pdf_b, out_dir, labels=("PowerPoint", "WPS"), hidden=()):
    """hidden：隐藏页的幻灯片编号。给了它，报告里的页码就是 PPT 里真实的幻灯片编号。"""
    os.makedirs(out_dir, exist_ok=True)
    da, db = fitz.open(pdf_a), fitz.open(pdf_b)
    fonts_a, fonts_b = defaultdict(set), defaultdict(set)
    pages = []
    for slide_no, ia_, ib_ in align_pages(len(da), len(db), hidden):
        i = slide_no - 1
        pa, pb = da[ia_], db[ib_]
        for f in page_fonts(pa):
            fonts_a[f].add(i + 1)
        for f in page_fonts(pb):
            fonts_b[f].add(i + 1)
        ia = render(pa)
        ib = render(pb, ia.size)
        px, heat = pixel_diff(ia, ib)
        td = text_diff(page_lines(pa), page_lines(pb))
        sev = severity(px, td)
        stem = f"p{i + 1:03d}"
        ia.save(os.path.join(out_dir, f"{stem}_a.png"))
        ib.save(os.path.join(out_dir, f"{stem}_b.png"))
        heat.save(os.path.join(out_dir, f"{stem}_diff.png"))
        page = {"page": i + 1, "pixel": px, "text": td, "severity": sev, "stem": stem, "sbs": None,
                "fonts_a": sorted(page_fonts(pa)), "fonts_b": sorted(page_fonts(pb))}
        if verdict(page) != "基本一致":  # 有差异的页拼一张「左 | 右 | 差异」的图，方便一眼看完
            sbs = Image.new("RGB", (ia.width * 3 + 24, ia.height), "white")
            for k, im in enumerate((ia, ib, heat)):
                sbs.paste(im, (k * (ia.width + 12), 0))
            page["sbs"] = os.path.join(out_dir, f"{stem}_sbs.png")
            sbs.save(page["sbs"])
        pages.append(page)
    res = {"a": pdf_a, "b": pdf_b, "labels": labels, "pages_a": len(da), "pages_b": len(db), "pages": pages,
           "fonts_a": {k: sorted(v) for k, v in fonts_a.items()}, "fonts_b": {k: sorted(v) for k, v in fonts_b.items()}}
    write_md(res, os.path.join(out_dir, "report.md"))
    write_html(res, os.path.join(out_dir, "report.html"))
    return res


def base_family(f):
    f = re.sub(r"[-,](Bold|Italic|Regular|Light|BoldItalic|Medium|Semibold|Black|Heavy|Oblique)+$", "", f, flags=re.I)
    return re.sub(r"(MT|PS|PSMT)$", "", f).replace(" ", "").lower()


def font_summary(res):
    fa = {base_family(f) for f in res["fonts_a"]}
    fb = {base_family(f) for f in res["fonts_b"]}
    only_a = sorted(f for f in res["fonts_a"] if base_family(f) not in fb)
    only_b = sorted(f for f in res["fonts_b"] if base_family(f) not in fa)
    return only_a, only_b


def verdict(p):
    if p["severity"] >= 5:
        return "明显不同"
    if p["severity"] >= 1.5:
        return "有差异"
    return "基本一致"


def write_md(res, path):
    la, lb = res["labels"]
    L = [f"# 渲染对比：{la} vs {lb}", ""]
    if res["pages_a"] != res["pages_b"]:
        L.append(f"**页数不同**：{la} {res['pages_a']} 页，{lb} {res['pages_b']} 页（多半有隐藏页的导出设置不同，或某页内容溢出成了新页）")
        L.append("")
    only_a, only_b = font_summary(res)
    L.append("## 实际使用的字体")
    L.append(f"- {la}：{'、'.join(sorted(res['fonts_a'])) or '无'}")
    L.append(f"- {lb}：{'、'.join(sorted(res['fonts_b'])) or '无'}")
    if only_a or only_b:
        L.append(f"- **只在 {la} 出现**：{'、'.join(only_a) or '无'}；**只在 {lb} 出现**：{'、'.join(only_b) or '无'}。"
                 f"这通常说明有字体被替换了，看下面对应页")
        private = [f for f in only_a if OFFICE_PRIVATE_ON_MAC.search(f)]
        if private:
            L.append(f"- 注意：{'、'.join(private)} 在 Mac 上只给 Office 自己用，Mac 版 WPS 读不到，只能替换；"
                     f"Windows 上的 WPS 有这些字体。所以这几个字体造成的差异，在用 Windows 的对方电脑上一般不会出现")
    L.append(f"- WPS 导出的 PDF 常把文字转成曲线，提取不到文字的页只按画面比对")
    L.append("")
    counts = Counter(verdict(p) for p in res["pages"])
    L.append(f"## 逐页结果（明显不同 {counts['明显不同']} 页，有差异 {counts['有差异']} 页，基本一致 {counts['基本一致']} 页）")
    L.append("")
    L.append("| 页 | 结论 | 画面差异 | 换行不同 | 文字缺失 | 说明 |")
    L.append("|---|---|---|---|---|---|")
    for p in sorted(res["pages"], key=lambda x: -x["severity"]):
        td = p["text"]
        notes = []
        if td["missing_in_b"]:
            notes.append(f"{lb} 少了「{td['missing_in_b'][:20]}」")
        if td["missing_in_a"]:
            notes.append(f"{la} 少了「{td['missing_in_a'][:20]}」")
        if td["out_of_page_b"]:
            notes.append(f"{lb} 有文字超出页面")
        fa_, fb_ = set(map(base_family, p["fonts_a"])), set(map(base_family, p["fonts_b"]))
        if fa_ != fb_:
            more = sorted(f for f in p["fonts_b"] if base_family(f) not in fa_)
            less = sorted(f for f in p["fonts_a"] if base_family(f) not in fb_)
            parts = ([f"{lb} 多了 {'、'.join(more)[:60]}"] if more else []) + ([f"{lb} 没有 {'、'.join(less)[:60]}"] if less else [])
            notes.append(f"字体不同（{'；'.join(parts)}）")
        if not td["usable"]:
            rw, ms = "—", "—"
        else:
            rw, ms = f"{td['rewrap']} 行", f"{len(td['missing_in_b']) + len(td['missing_in_a'])} 字"
        L.append(f"| {p['page']} | {verdict(p)} | {p['pixel'] * 100:.1f}% | {rw} | {ms} | {'；'.join(notes)} |")
    L.append("")
    L.append("说明：画面差异是两边明显不一样的面积占比。1.5% 以内基本看不出来；1.5%–5% 是字距、行距或个别元素有偏移；"
             "5% 以上要打开 report.html 看并排图。「—」表示这一页提取不到文字，只按画面比对。")
    open(path, "w", encoding="utf-8").write("\n".join(L))


def write_html(res, path):
    la, lb = map(html.escape, res["labels"])
    rows = []
    for p in sorted(res["pages"], key=lambda x: -x["severity"]):
        td = p["text"]
        v = verdict(p)
        color = {"明显不同": "#c0392b", "有差异": "#d68910", "基本一致": "#1e8449"}[v]
        info = [f"画面差异 {p['pixel'] * 100:.1f}%"]
        if td["usable"]:
            info += [f"换行不同 {td['rewrap']} 行", f"位置偏移 {len(td['shifts'])} 处"]
        if td["missing_in_b"]:
            info.append(f"{lb} 少了：{html.escape(td['missing_in_b'][:40])}")
        if td["missing_in_a"]:
            info.append(f"{la} 少了：{html.escape(td['missing_in_a'][:40])}")
        rows.append(f"""
<section>
  <h2>第 {p['page']} 页 <span class="tag" style="background:{color}">{v}</span></h2>
  <p class="meta">{' · '.join(info)}</p>
  <div class="grid">
    <figure><img src="{p['stem']}_a.png"><figcaption>{la}</figcaption></figure>
    <figure><img src="{p['stem']}_b.png"><figcaption>{lb}</figcaption></figure>
    <figure><img src="{p['stem']}_diff.png"><figcaption>差异（红色）</figcaption></figure>
  </div>
  <p class="meta">字体 · {la}：{html.escape('、'.join(p['fonts_a']))}<br>字体 · {lb}：{html.escape('、'.join(p['fonts_b']))}</p>
</section>""")
    only_a, only_b = font_summary(res)
    doc = f"""<!doctype html><meta charset="utf-8"><title>渲染对比</title>
<style>
body{{font-family:-apple-system,"PingFang SC","Microsoft YaHei",sans-serif;margin:24px;color:#222;background:#fafafa}}
section{{background:#fff;border:1px solid #e5e5e5;border-radius:8px;padding:16px;margin:16px 0}}
.grid{{display:grid;grid-template-columns:repeat(3,1fr);gap:12px}}
figure{{margin:0}} img{{width:100%;border:1px solid #ddd}} figcaption{{font-size:13px;color:#666;text-align:center}}
.tag{{color:#fff;font-size:13px;padding:2px 8px;border-radius:4px;vertical-align:middle}}
.meta{{font-size:13px;color:#555}} h2{{font-size:18px;margin:0 0 6px}}
</style>
<h1>渲染对比：{la} vs {lb}</h1>
<p>按差异从大到小排列。页数：{la} {res['pages_a']} / {lb} {res['pages_b']}。</p>
<p>只在 {la} 出现的字体：{html.escape('、'.join(only_a)) or '无'}；只在 {lb} 出现的字体：{html.escape('、'.join(only_b)) or '无'}</p>
{''.join(rows)}
"""
    open(path, "w", encoding="utf-8").write(doc)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pdf_a")
    ap.add_argument("pdf_b")
    ap.add_argument("-o", "--out", required=True)
    ap.add_argument("--labels", nargs=2, default=["PowerPoint", "WPS"])
    ap.add_argument("--hidden", default="", help="隐藏页的幻灯片编号，逗号分隔（体检报告里有）。给了它页码才对得上")
    a = ap.parse_args()
    hidden = [int(x) for x in a.hidden.split(",") if x.strip().isdigit()]
    res = compare(a.pdf_a, a.pdf_b, a.out, tuple(a.labels), hidden)
    print(open(os.path.join(a.out, "report.md"), encoding="utf-8").read())
    flagged = [p for p in sorted(res["pages"], key=lambda x: -x["severity"]) if p["sbs"]]
    if flagged:
        print("\n有差异的页（每张图从左到右：%s、%s、差异标红），用 Read 直接看：" % tuple(a.labels))
        for p in flagged[:12]:
            print(f"- 第 {p['page']} 页：{p['sbs']}")
    print(f"\n全部并排对比：{os.path.join(os.path.abspath(a.out), 'report.html')}")


if __name__ == "__main__":
    main()
