#!/usr/bin/env python3
"""PPTX 兼容性体检：找出在 PowerPoint 和 WPS 之间互开时会走样的地方。

用法:
    python3 audit.py 文件.pptx [--json 报告.json] [--cjk 微软雅黑] [--latin Arial]
"""
from __future__ import annotations

import argparse
import json
import os
import posixpath
import re
import sys
import zipfile
from collections import defaultdict

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import (NS, ZAPF_RE, Package, classify_font, effective_latin, etree, is_cjk_font,  # noqa: E402
                    is_symbol_font, iter_slide_runs, norm, q, suggest_font)

FONT_TAGS = {q("a:latin"): "latin", q("a:ea"): "ea", q("a:cs"): "cs", q("a:sym"): "sym",
             q("a:buFont"): "bullet"}
FONT_PART_RE = re.compile(r"^ppt/(presentation\.xml$|(slides|slideLayouts|slideMasters|theme|charts|diagrams|notesMasters|notesSlides|handoutMasters)/[^/]+\.xml$)")

# mc:AlternateContent 里 Requires 的命名空间 → 功能
FEATURE_NS = {
    "http://schemas.microsoft.com/office/powerpoint/2015/09/main": ("平滑切换（Morph）", "中", "WPS 2019 起有「平滑」，效果和 PowerPoint 不完全一样；旧版 WPS 会退成淡出"),
    "http://schemas.microsoft.com/office/drawing/2017/model3d": ("3D 模型", "高", "WPS 不支持，只能显示一张静态图"),
    "http://schemas.microsoft.com/office/drawing/2014/chartex": ("新式图表（瀑布/树状/旭日/漏斗/直方/箱线/地图）", "高", "WPS 支持不全，常显示为静态图或空白，数据不可编辑"),
    "http://schemas.microsoft.com/office/powerpoint/2016/slidezoom": ("缩放定位（幻灯片缩放）", "高", "WPS 不支持，变成一张不能点的图"),
    "http://schemas.microsoft.com/office/powerpoint/2016/sectionzoom": ("缩放定位（节缩放）", "高", "WPS 不支持，变成一张不能点的图"),
    "http://schemas.microsoft.com/office/powerpoint/2016/summaryzoom": ("缩放定位（摘要缩放）", "高", "WPS 不支持，变成一张不能点的图"),
    "http://schemas.microsoft.com/office/drawing/2016/ink": ("墨迹（手写笔迹）", "中", "WPS 可能显示为图片或丢失"),
    "http://schemas.microsoft.com/office/powerpoint/2012/main": ("PowerPoint 2013 新特效", "低", "旧版软件会退成简单效果"),
}
P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
A14 = "http://schemas.microsoft.com/office/drawing/2010/main"
MATH = "http://schemas.openxmlformats.org/officeDocument/2006/math"
SVG_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
DGM_URI = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
RISKY_MEDIA = {".mov", ".avi", ".mkv", ".webm", ".flv", ".ogg", ".ogv", ".flac", ".aiff", ".aif", ".mpg", ".mpeg", ".m4v"}
CT_DEFAULTS = {"png": "image/png", "jpeg": "image/jpeg", "jpg": "image/jpeg", "gif": "image/gif",
               "svg": "image/svg+xml", "emf": "image/x-emf", "wmf": "image/x-wmf", "tif": "image/tiff",
               "tiff": "image/tiff", "bmp": "image/bmp", "mp4": "video/mp4", "m4a": "audio/mp4",
               "mp3": "audio/mpeg", "wav": "audio/wav", "wmv": "video/x-ms-wmv", "mov": "video/quicktime",
               "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
               "bin": "application/vnd.openxmlformats-officedocument.oleObject",
               "fntdata": "application/x-fontdata", "rels": "application/vnd.openxmlformats-package.relationships+xml",
               "xml": "application/xml", "jfif": "image/jpeg", "webp": "image/webp"}

LEVEL_ORDER = {"高": 0, "中": 1, "低": 2}


class Report:
    def __init__(self):
        self.items = []

    def add(self, level, category, where, detail, fix="手动"):
        self.items.append({"level": level, "category": category, "where": where, "detail": detail, "fix": fix})


# ---------------------------------------------------------------- 字体
def iter_font_elements(pkg: Package):
    """产出 (part, element, role)。跳过主题引用（+mn-ea 等）和空名字。"""
    for part in pkg.xml_parts():
        if not FONT_PART_RE.match(part):
            continue
        root = pkg.xml(part).getroot()
        for el in root.iter():
            role = FONT_TAGS.get(el.tag)
            if role is None and el.tag == q("a:font") and el.getparent() is not None \
                    and el.getparent().tag in (q("a:majorFont"), q("a:minorFont")):
                if el.get("script") in ("Hans", "Hant"):
                    role = "theme-" + el.get("script")
            if role is None:
                continue
            tf = el.get("typeface", "")
            if not tf or tf.startswith("+"):
                continue
            yield part, el, role


def theme_empty_ea(pkg: Package):
    out = []
    for part in pkg.names:
        if not re.match(r"^ppt/theme/theme\d+\.xml$", part):
            continue
        fs = pkg.xml(part).getroot().find(f".//{q('a:fontScheme')}")
        if fs is None:
            continue
        for which in ("majorFont", "minorFont"):
            f = fs.find(q(f"a:{which}"))
            if f is None:
                continue
            ea = f.find(q("a:ea"))
            if ea is not None and not ea.get("typeface"):
                hans = next((x.get("typeface") for x in f.findall(q("a:font")) if x.get("script") == "Hans"), None)
                out.append((part, which, ea, hans))
    return out


def theme_used(pkg: Package):
    """只检查母版实际引用的主题（备注母版的主题也算）。"""
    used = set()
    for part in pkg.names:
        if re.match(r"^ppt/(slideMasters|notesMasters)/[^/]+\.xml$", part):
            for r in pkg.rels(part):
                if r["type"] == "theme":
                    used.add(r["target"])
    return used


def chars_for_font_el(el, role):
    """符号字体元素实际用来显示的字符。"""
    parent = el.getparent()
    if parent is None:
        return ""
    if role == "bullet":
        bc = parent.find(q("a:buChar"))
        return bc.get("char", "") if bc is not None else ""
    run = parent.getparent()
    if parent.tag == q("a:rPr") and run is not None:
        t = run.find(q("a:t"))
        return (t.text or "") if t is not None else ""
    return ""


def is_pua(ch):
    cp = ord(ch)
    return 0xE000 <= cp <= 0xF8FF or cp >= 0xF0000


def check_fonts(pkg, rep, cjk, latin):
    usage = defaultdict(lambda: {"roles": set(), "where": set(), "chars": set(), "to": set()})
    for part, n, run, sp in iter_slide_runs(pkg):
        name, _ = effective_latin(run, sp)
        if name and classify_font(name)[0] == "symbol":
            t = run.find(q("a:t"))
            if t is not None and t.text:
                usage[name]["chars"].update(t.text.strip())
    for part, el, role in iter_font_elements(pkg):
        u = usage[el.get("typeface")]
        u["roles"].add(role)
        u["where"].add(pkg.label(part))
        u["chars"].update(chars_for_font_el(el, role))
        u["to"].add(suggest_font(el.get("typeface"), cjk, latin, role))
    themes = theme_used(pkg)
    empty = defaultdict(list)
    for part, which, ea, hans in theme_empty_ea(pkg):
        if themes and part not in themes:
            continue
        empty[part].append(("标题" if which == "majorFont" else "正文", hans))
    for part, lst in empty.items():
        which = "和".join(w for w, _ in lst)
        hans = next((h for _, h in lst if h), None)
        if hans and classify_font(hans)[0] == "safe":
            rep.add("中", "字体", pkg.label(part),
                    f"主题的中文{which}字体留空，只在备选表里写了「{hans}」。PowerPoint 按语言去备选表里取，WPS 不一定，中文可能两边用的字体不同", "自动")
        else:
            rep.add("高", "字体", pkg.label(part),
                    f"主题的中文{which}字体留空" + (f"，备选表里是没装的「{hans}」" if hans else "，也没有备选")
                    + "。两个软件会各自挑默认中文字体（常见是等线和宋体），字形、字宽都不一样", "自动")
    fonts = []
    for name, u in sorted(usage.items(), key=lambda kv: kv[0]):
        level, why = classify_font(name)
        fonts.append({"font": name, "status": level, "roles": sorted(u["roles"]), "where": sorted(u["where"])})
        if level == "safe":
            continue
        where = "、".join(sorted(u["where"], key=_where_key)[:8]) + (" 等" if len(u["where"]) > 8 else "")
        if level == "symbol":
            pua = [c for c in u["chars"] if is_pua(c)]
            ascii_ = [c for c in u["chars"] if 0x21 <= ord(c) <= 0x7E]
            if ascii_ and ZAPF_RE.search(name):
                rep.add("高", "乱码", where, f"「{name}」用字母编码符号（如 r 显示成 ❒）。对方没有这个字体时，符号会直接显示成字母"
                        f"「{''.join(sorted(ascii_))[:12]}」。可以自动转成标准 Unicode 符号", "自动")
            elif ascii_:
                rep.add("高", "乱码", where, f"「{name}」用字母编码符号，对方没有这个字体时会显示成字母「{''.join(sorted(ascii_))[:12]}」。需要手动换成图片或标准符号", "手动")
            elif pua:
                rep.add("高", "乱码", where, f"「{name}」是图标/符号字体，里面的 {len(pua)} 个图标是私用区编码，对方没装这个字体就会显示成方框。只能换成图片或形状", "手动")
            else:
                shown = "".join(sorted(u["chars"]))[:12]
                rep.add("低", "字体", where, f"「{name}」是符号字体，用到的符号{('「' + shown + '」') if shown else ''}都是标准字符，对方没装时系统会找别的字体显示，样子略有差别", "手动")
            continue
        if level == "win_only":
            rep.add("低", "字体", where, f"「{name}」{why}（发给 Windows 上的 WPS 没问题）", "可选")
        else:
            rep.add("高", "字体", where, f"「{name}」{why}，会被换成别的字体，换行、溢出、错位多由此引起。建议换成「{'」或「'.join(sorted(u['to'])) or suggest_font(name, cjk, latin)}」", "自动")
    return fonts


def _where_key(s):
    m = re.match(r"第(\d+)页", s)
    return (0, int(m.group(1))) if m else (1, s)


# ---------------------------------------------------------------- 字符覆盖
FONT_DIRS = ["/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts", "/System/Library/Fonts",
             "/System/Library/Fonts/Supplemental", "/Library/Fonts", os.path.expanduser("~/Library/Fonts"),
             "C:/Windows/Fonts"]
FONT_FILES = {"微软雅黑": ["msyh.ttc", "msyh.ttf"], "宋体": ["simsun.ttc"], "黑体": ["simhei.ttf"],
              "楷体": ["kaiti.ttf", "simkai.ttf"], "仿宋": ["fangsong.ttf", "simfang.ttf"], "等线": ["deng.ttf"],
              "arial": ["arial.ttf"], "times new roman": ["times.ttf"], "calibri": ["calibri.ttf"]}


def font_cmap(name):
    try:
        from fontTools.ttLib import TTFont, TTCollection
    except ImportError:
        return None
    files = FONT_FILES.get(name if has_key(name) else norm(name), [])
    for d in FONT_DIRS:
        if not os.path.isdir(d):
            continue
        listing = {f.lower(): f for f in os.listdir(d)}
        for fn in files:
            if fn in listing:
                path = os.path.join(d, listing[fn])
                try:
                    if path.lower().endswith(".ttc"):
                        f = TTCollection(path, lazy=True).fonts[0]
                    else:
                        f = TTFont(path, lazy=True)
                    return set(f.getBestCmap().keys())
                except Exception:
                    continue
    return None


def has_key(name):
    return name in FONT_FILES


SAFE_SYMBOL = {"symbol", "wingdings", "wingdings 2", "wingdings 3", "webdings", "marlett", "segoe ui symbol", "segoe mdl2 assets"}


def check_glyphs(pkg, rep, cjk, latin):
    pua = defaultdict(set)
    allchars = defaultdict(set)
    for part, n, run, sp in iter_slide_runs(pkg):
        t = run.find(q("a:t"))
        if t is None or not t.text:
            continue
        fonts = set()
        rpr = run.find(q("a:rPr"))
        if rpr is not None:
            fonts = {norm(c.get("typeface")) for c in rpr if c.get("typeface")}
        name, _ = effective_latin(run, sp)
        if name:
            fonts.add(norm(name))
        # 用符号字体显示的文字不在这里查：通用符号字体没问题，其余的 check_fonts 已经报过
        if fonts & SAFE_SYMBOL or any(is_symbol_font(f) for f in fonts):
            continue
        for ch in t.text:
            if is_pua(ch):
                pua[ch].add(n)
            elif not ch.isspace():
                allchars[ch].add(n)
    if pua:
        pages = sorted({p for s in pua.values() for p in s})
        rep.add("高", "乱码", "、".join(f"第{p}页" for p in pages[:10]),
                f"有 {len(pua)} 种私用区字符（多为图标字体 iconfont / Font Awesome 里的图标，或特殊符号字体）。对方没有对应字体就会显示成方框。只能改成图片或形状", "手动")
    c1, c2 = font_cmap(cjk), font_cmap(norm(latin))
    if c1 is None and c2 is None:
        return
    cover = (c1 or set()) | (c2 or set())
    miss = {ch: pages for ch, pages in allchars.items() if ord(ch) not in cover and ord(ch) > 0x7f}
    if miss:
        emoji = {ch: p for ch, p in miss.items() if ord(ch) >= 0x1F000 or 0x2600 <= ord(ch) <= 0x27BF}
        other = {ch: p for ch, p in miss.items() if ch not in emoji}
        if emoji:
            pages = sorted({p for s in emoji.values() for p in s})
            rep.add("低", "乱码", "、".join(f"第{p}页" for p in pages[:10]),
                    f"用了 emoji：{''.join(list(emoji)[:15])}。两边会用不同的系统表情字体，样子和大小不一样，旧版 WPS 可能显示成黑白或方框", "手动")
        if other:
            pages = sorted({p for s in other.values() for p in s})
            rep.add("中", "乱码", "、".join(f"第{p}页" for p in pages[:10]),
                    f"{cjk} 和 {latin} 都不含这些字符：{''.join(list(other)[:30])}。要靠系统临时找字体补，两边可能不一样，严重时显示成方框", "手动")


# ---------------------------------------------------------------- 自动缩放
def iter_autofit(pkg):
    """产出 (part, sp, bodyPr, normAutofit)。"""
    parts = pkg.slides() + [n for n in pkg.names if re.match(r"^ppt/slideLayouts/[^/]+\.xml$", n)]
    for part in parts:
        root = pkg.xml(part).getroot()
        for sp in root.iter(q("p:sp")):
            tb = sp.find(q("p:txBody"))
            if tb is None:
                continue
            bp = tb.find(q("a:bodyPr"))
            if bp is None:
                continue
            na = bp.find(q("a:normAutofit"))
            if na is not None:
                yield part, sp, bp, na


def shape_name(sp):
    for el in sp.iter(q("p:cNvPr")):
        return el.get("name", "")
    return ""


def check_autofit(pkg, rep):
    hits = defaultdict(list)
    plain = defaultdict(list)
    for part, sp, bp, na in iter_autofit(pkg):
        fs, lr = na.get("fontScale"), na.get("lnSpcReduction")
        text = "".join(t.text or "" for t in sp.iter(q("a:t"))).strip()
        if not text:
            continue
        if fs or lr:
            hits[pkg.label(part)].append(f"{shape_name(sp)}（缩到 {int(fs or 100000) / 1000:g}%）")
        else:
            plain[pkg.label(part)].append(shape_name(sp))
    for where, names in sorted(hits.items(), key=lambda kv: _where_key(kv[0])):
        rep.add("中", "文字溢出", where,
                f"文本框开了「溢出时缩排文字」并且已经缩过：{'、'.join(names[:4])}。两个软件算出的缩放比例不同，WPS 里常出现文字挤出框或变小", "自动")
    if plain:
        pages = sorted(plain, key=_where_key)
        rep.add("低", "文字溢出", "、".join(pages[:10]) + (" 等" if len(pages) > 10 else ""),
                "这些文本框开了自动缩排但目前没缩。换字体后如果字变宽，可能在一边缩、一边不缩，对比时留意这几页", "留意")


# ---------------------------------------------------------------- 功能
def ns_of(el, prefix):
    return el.nsmap.get(prefix) or {v: k for k, v in el.nsmap.items()}.get(prefix)


def iter_alternate(pkg):
    """产出 (part, AlternateContent, [命名空间 URI], fallback 是否有内容)。"""
    for part in pkg.slides() + [n for n in pkg.names if re.match(r"^ppt/(slideLayouts|slideMasters)/[^/]+\.xml$", n)]:
        root = pkg.xml(part).getroot()
        for ac in root.iter(q("mc:AlternateContent")):
            choice = ac.find(q("mc:Choice"))
            if choice is None:
                continue
            uris = []
            for pfx in (choice.get("Requires") or "").split():
                uri = choice.nsmap.get(pfx)
                if uri:
                    uris.append(uri)
            fb = ac.find(q("mc:Fallback"))
            yield part, ac, uris, fb is not None and len(fb) > 0


def classify_alternate(ac, uris):
    for u in uris:
        if u in FEATURE_NS:
            return u
    choice = ac.find(q("mc:Choice"))
    if A14 in uris and choice is not None and choice.find(f".//{{{MATH}}}oMath") is not None:
        return "math"
    if P14 in uris and choice is not None:
        if choice.find(f".//{{{P14}}}contentPart") is not None:
            return "http://schemas.microsoft.com/office/drawing/2016/ink"
    return None


def check_features(pkg, rep):
    found = defaultdict(lambda: defaultdict(int))
    for part, ac, uris, has_fb in iter_alternate(pkg):
        kind = classify_alternate(ac, uris)
        if kind:
            found[kind][pkg.label(part)] += 1
    for kind, where in found.items():
        pages = "、".join(sorted(where, key=_where_key)[:10])
        if kind == "math":
            rep.add("中", "公式", pages, "用了 PowerPoint 公式编辑器的公式。WPS 能显示但排版、字体常有偏差，对方编辑时可能变形。只看不改的话可以转成图片", "--flatten math")
        else:
            name, level, why = FEATURE_NS[kind]
            flag = {"平滑切换（Morph）": None, "PowerPoint 2013 新特效": None}.get(name, "--flatten")
            rep.add(level, "功能", pages, f"{name}：{why}", flag or "手动")

    svg_pages, smart_bad, smart_ok, ext_links, chart_links = set(), set(), set(), [], set()
    tables_merge, effects, vertical = set(), set(), set()
    for i, part in enumerate(pkg.slides()):
        n = i + 1
        root = pkg.xml(part).getroot()
        rels = pkg.rels(part)
        if root.find(f".//{{{SVG_NS}}}svgBlip") is not None:
            svg_pages.add(n)
        for gd in root.iter(q("a:graphicData")):
            if gd.get("uri") == DGM_URI:
                if any(r["type"] == "diagramDrawing" for r in rels):
                    smart_ok.add(n)
                else:
                    smart_bad.add(n)
        for r in rels:
            if r["external"] and r["type"] not in ("hyperlink",):
                ext_links.append((n, r["type"], r["target"]))
            if r["type"] == "chart":
                for cr in pkg.rels(r["target"]):
                    if cr["external"]:
                        chart_links.add(n)
        for tc in root.iter(q("a:tc")):
            if tc.get("hMerge") == "1" or tc.get("vMerge") == "1":
                if "".join(t.text or "" for t in tc.iter(q("a:t"))).strip():
                    tables_merge.add(n)
        if root.find(f".//{q('a:prstTxWarp')}") is not None or any(
                bp.find(q("a:scene3d")) is not None or bp.find(q("a:sp3d")) is not None for bp in root.iter(q("a:bodyPr"))):
            effects.add(n)
        if any(bp.get("vert") in ("eaVert", "wordArtVert", "wordArtVertRtl", "vert", "vert270", "mongolianVert")
               for bp in root.iter(q("a:bodyPr"))):
            vertical.add(n)

    pg = lambda s: "、".join(f"第{x}页" for x in sorted(s)[:10]) + (" 等" if len(s) > 10 else "")
    if smart_bad:
        rep.add("高", "SmartArt", pg(smart_bad), "SmartArt 缺少预渲染的绘图数据（多见于程序生成或 WPS 存过的文件），对方可能看到空白或重新排版。用 PowerPoint 打开另存一次即可补上", "手动")
    if smart_ok:
        rep.add("低", "SmartArt", pg(smart_ok), "有 SmartArt。两边都能显示，但对方编辑时会按自己的规则重排，样式可能变", "手动")
    if svg_pages:
        rep.add("低", "图片", pg(svg_pages), "用了 SVG 图标。PowerPoint 存了 PNG 备份，旧版 WPS 会显示备份图，放大后略糊", "手动")
    for n, t, target in ext_links[:10]:
        rep.add("高", "外部链接", f"第{n}页", f"链接了本机外部文件（{t}）：{target}。发给别人后这里会空白或报错，要改成嵌入", "手动")
    if chart_links:
        rep.add("中", "图表", pg(chart_links), "图表数据链接到外部 Excel。对方打开看得到图，但改数据或刷新会报错", "手动")
    if tables_merge:
        rep.add("中", "表格", pg(tables_merge), "合并单元格里藏着被合并掉的文字。PowerPoint 不显示，WPS 处理方式不同，可能露出来或在保存时丢掉", "手动")
    if effects:
        rep.add("低", "文字效果", pg(effects), "用了艺术字变形或三维文字效果。两边渲染引擎不同，弯曲、立体效果会有差别", "手动")
    if vertical:
        rep.add("低", "文字方向", pg(vertical), "有竖排文字。标点和数字的旋转方式两边可能不同", "手动")


def check_package(pkg, rep):
    app = pkg.app_name()
    for name, err in pkg.parse_errors.items():
        rep.add("高", "文件结构", name, f"XML 有语法错误（{err[:80]}），对方软件可能提示修复或打不开", "手动")
    # 内容类型
    ct = pkg.xml("[Content_Types].xml").getroot()
    defaults = {d.get("Extension", "").lower() for d in ct.findall(q("ct:Default"))}
    overrides = {o.get("PartName", "").lstrip("/") for o in ct.findall(q("ct:Override"))}
    missing_ext = set()
    for n in pkg.names:
        if n.endswith("/") or n == "[Content_Types].xml":
            continue
        ext = n.rsplit(".", 1)[-1].lower() if "." in posixpath.basename(n) else ""
        if n not in overrides and ext not in defaults:
            missing_ext.add(ext)
    if missing_ext:
        rep.add("高", "文件结构", "[Content_Types].xml", f"这些扩展名没有登记类型：{', '.join(sorted(missing_ext))}。PowerPoint 打开会提示「需要修复」", "自动")
    # 关系指向
    broken = []
    for n in pkg.names:
        if not n.endswith(".rels"):
            continue
        src = posixpath.join(posixpath.dirname(posixpath.dirname(n)), posixpath.basename(n)[:-5])
        for r in pkg.rels(src):
            if not r["external"] and r["target"] not in pkg.nameset and r["type"] not in ("hyperlink",):
                broken.append(f"{pkg.label(src)} → {r['target']}")
    if broken:
        rep.add("高", "文件结构", "；".join(broken[:5]), f"{len(broken)} 处引用指向不存在的文件。PowerPoint 会提示修复，修复时可能删掉对象", "手动")
    # 重复 ID
    dup_pages = []
    for i, part in enumerate(pkg.slides()):
        ids = [el.get("id") for el in pkg.xml(part).getroot().iter(q("p:cNvPr")) if not in_fallback(el)]
        if len(ids) != len(set(ids)):
            dup_pages.append(i + 1)
    if dup_pages:
        rep.add("中", "文件结构", "、".join(f"第{p}页" for p in dup_pages[:10]), "同一页里有重复的形状编号（常见于 WPS 或程序生成的文件）。PowerPoint 可能提示修复，动画可能指错对象", "自动")
    # 宏、媒体、嵌入对象、嵌入字体、新式批注
    exts = defaultdict(list)
    for n in pkg.names:
        if n.startswith("ppt/media/"):
            exts[os.path.splitext(n)[1].lower()].append(posixpath.basename(n))
    new_img = [f for e in (".webp", ".heic", ".heif", ".avif", ".wdp", ".jxr") for f in exts.get(e, [])]
    if new_img:
        rep.add("中", "图片", "、".join(new_img[:6]), "图片是较新的格式（WebP/HEIC 等），旧版 WPS 和旧版 Office 显示不出来，会变成红叉或空白。转成 PNG/JPG 再插入", "手动")
    meta = [f for e in (".emf", ".wmf") for f in exts.get(e, [])]
    if meta:
        rep.add("低", "图片", f"{len(meta)} 张", "有 EMF/WMF 矢量图（多半是从 Windows 软件里粘贴来的图或公式）。Windows 上正常，Mac 上和部分 WPS 里线条、文字位置会有偏差", "手动")
    if any(n.endswith("vbaProject.bin") for n in pkg.names):
        rep.add("高", "宏", "整个文件", "带 VBA 宏。WPS 个人版不运行宏，对方也常被安全提示拦下", "手动")
    media = [n for n in pkg.names if n.startswith("ppt/media/") and os.path.splitext(n)[1].lower() in RISKY_MEDIA]
    if media:
        rep.add("高", "音视频", "、".join(posixpath.basename(m) for m in media[:6]), "音视频格式不通用，WPS 很可能放不出来。转成 MP4（H.264）/MP3 再插入", "手动")
    ole = [n for n in pkg.names if n.startswith("ppt/embeddings/") and not n.endswith(".xlsx")]
    if ole:
        rep.add("低", "嵌入对象", f"{len(ole)} 个", "有嵌入对象（Word、PDF、公式编辑器 3.0 等）。能看到预览图，但双击编辑依赖对方装了对应程序", "手动")
    pres = pkg.xml("ppt/presentation.xml").getroot()
    if pres.find(q("p:embeddedFontLst")) is not None:
        names = [f.get("typeface") for f in pres.iter(q("p:font"))]
        rep.add("低", "字体", "整个文件", f"嵌入了字体：{'、'.join(n for n in names if n)}。新版 PowerPoint 和 WPS 都能读嵌入字体，但子集嵌入时对方改字会变回别的字体", "手动")
    if any(n.startswith("ppt/comments/modernComment") for n in pkg.names):
        rep.add("低", "批注", "整个文件", "用了新式批注（可回复的那种）。WPS 可能看不到或保存时丢掉", "手动")
    return app


def in_fallback(el):
    p = el.getparent()
    while p is not None:
        if p.tag == q("mc:Fallback"):
            return True
        p = p.getparent()
    return False


# ---------------------------------------------------------------- 输出
def audit(path, cjk="微软雅黑", latin="Arial"):
    pkg = Package(path)
    rep = Report()
    app = check_package(pkg, rep)
    fonts = check_fonts(pkg, rep, cjk, latin)
    check_autofit(pkg, rep)
    check_features(pkg, rep)
    check_glyphs(pkg, rep, cjk, latin)
    rep.items.sort(key=lambda x: (LEVEL_ORDER[x["level"]], x["category"]))
    pres = pkg.xml("ppt/presentation.xml").getroot()
    sz = pres.find(q("p:sldSz"))
    hidden = [i + 1 for i, s in enumerate(pkg.slides()) if pkg.xml(s).getroot().get("show") == "0"]
    return {"file": os.path.abspath(path), "app": app, "slides": len(pkg.slides()), "hidden": hidden,
            "size": (int(sz.get("cx")) / 914400 * 2.54, int(sz.get("cy")) / 914400 * 2.54) if sz is not None else None,
            "fonts": fonts, "findings": rep.items}


def to_markdown(res):
    L = []
    counts = defaultdict(int)
    for it in res["findings"]:
        counts[it["level"]] += 1
    L.append(f"# 兼容性体检：{os.path.basename(res['file'])}")
    L.append("")
    src = res["app"] or "未知"
    L.append(f"- 来源软件：{src}；共 {res['slides']} 页" + (f"；页面 {res['size'][0]:.1f}×{res['size'][1]:.1f} cm" if res["size"] else ""))
    if res.get("hidden"):
        L.append(f"- 隐藏页：第 {'、'.join(map(str, res['hidden']))} 页（PowerPoint 导出 PDF 时会跳过；对比时给 compare.py 加 --hidden {','.join(map(str, res['hidden']))}）")
    L.append(f"- 结论：高风险 {counts['高']} 项，中风险 {counts['中']} 项，低风险 {counts['低']} 项")
    auto = sum(1 for it in res["findings"] if it["fix"] == "自动")
    if auto:
        L.append(f"- 其中 {auto} 项可以用 fix.py 自动修")
    L.append("")
    if res["findings"]:
        L.append("| 等级 | 类别 | 位置 | 问题 | 修复 |")
        L.append("|---|---|---|---|---|")
        for it in res["findings"]:
            d = it["detail"].replace("|", "\\|")
            L.append(f"| {it['level']} | {it['category']} | {it['where']} | {d} | {it['fix']} |")
    else:
        L.append("没有发现已知的兼容性问题。")
    L.append("")
    L.append("## 用到的字体")
    L.append("")
    tag = {"safe": "通用", "win_only": "仅 Windows", "risky": "有风险", "symbol": "符号字体"}
    for f in res["fonts"]:
        L.append(f"- {f['font']}（{tag[f['status']]}）：{'、'.join(sorted(f['where'], key=_where_key)[:6])}")
    return "\n".join(L)


def main():
    ap = argparse.ArgumentParser(description="PPTX 兼容性体检")
    ap.add_argument("pptx")
    ap.add_argument("--json")
    ap.add_argument("--md", help="把报告另存为 Markdown")
    ap.add_argument("--cjk", default="微软雅黑", help="替换用的中文字体")
    ap.add_argument("--latin", default="Arial", help="替换用的西文字体")
    a = ap.parse_args()
    if not a.pptx.lower().endswith((".pptx", ".pptm", ".potx", ".ppsx")):
        sys.exit("只支持 .pptx/.pptm/.ppsx/.potx。.ppt 先用 render_powerpoint.py --to-pptx 转换；.dps 先用 WPS 另存为 .pptx")
    if os.path.basename(a.pptx).startswith("~$"):
        sys.exit("这是 Office 打开文件时留下的临时锁文件，不是演示文稿")
    try:
        res = audit(a.pptx, a.cjk, a.latin)
    except zipfile.BadZipFile:
        sys.exit("文件不是有效的 pptx（可能是改了扩展名的 .ppt/.dps，或文件已损坏）")
    md = to_markdown(res)
    print(md)
    if a.md:
        open(a.md, "w", encoding="utf-8").write(md)
    if a.json:
        json.dump(res, open(a.json, "w", encoding="utf-8"), ensure_ascii=False, indent=1)


if __name__ == "__main__":
    main()
