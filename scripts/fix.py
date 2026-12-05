#!/usr/bin/env python3
"""生成「兼容版」PPTX，原文件不动。

默认做的事（都可以单独关掉）：
  1. 把对方大概率没有的字体换成通用字体（中文默认微软雅黑，西文默认 Arial），字体名里带的粗细改成加粗
  2. 主题里留空的中文字体填上，避免两个软件各挑各的默认字体
  3. 已经被「溢出时缩排文字」缩小过的文本框，把缩放后的字号和行距写死，关掉自动缩放
  4. 修文件结构：补登记缺失的文件类型、重排重复的形状编号

可选：
  --flatten 3d,zoom,ink,math,chartex,all   把只有 PowerPoint 支持的对象换成文件里自带的备用图片
  --also-win-only                           连「仅 Windows 有」的字体也换掉（对方用 Mac 时开）

用法:
    python3 fix.py 原文件.pptx [-o 输出.pptx] [--cjk 微软雅黑] [--latin Arial] [--map "旧=新" ...] [--keep 字体 ...]
"""
from __future__ import annotations

import argparse
import copy
import os
import posixpath
import re
import sys
from collections import Counter, defaultdict

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from audit import (CT_DEFAULTS, FEATURE_NS, classify_alternate, in_fallback, iter_alternate,  # noqa: E402
                   iter_autofit, iter_font_elements, shape_name, theme_empty_ea)
from common import (NS, ZAPF_RE, Package, StyleResolver, classify_font, effective_latin, etree,  # noqa: E402
                    iter_slide_runs, norm, q, split_weight, suggest_font, zapf_to_unicode)

RPR_TAGS = {q("a:rPr"), q("a:defRPr"), q("a:endParaRPr")}
FLATTEN_KEYS = {
    "3d": "http://schemas.microsoft.com/office/drawing/2017/model3d",
    "zoom": ("http://schemas.microsoft.com/office/powerpoint/2016/slidezoom",
             "http://schemas.microsoft.com/office/powerpoint/2016/sectionzoom",
             "http://schemas.microsoft.com/office/powerpoint/2016/summaryzoom"),
    "ink": "http://schemas.microsoft.com/office/drawing/2016/ink",
    "chartex": "http://schemas.microsoft.com/office/drawing/2014/chartex",
    "math": "math",
}


class Log:
    def __init__(self):
        self.lines = defaultdict(list)
        self.replaced = Counter()  # (旧字体, 新字体) → 次数

    def add(self, section, line):
        self.lines[section].append(line)


# ---------------------------------------------------------------- 1+2 字体
def fix_fonts(pkg, log, cjk, latin, mapping, keep, also_win_only):
    changed = Counter()
    bolded = 0
    where = defaultdict(set)
    for part, el, role in iter_font_elements(pkg):
        name = el.get("typeface")
        n = norm(name)
        if n in keep:
            continue
        if n in mapping:
            new = mapping[n]
        else:
            level, _ = classify_font(name)
            if level == "safe" or level == "symbol" or (level == "win_only" and not also_win_only):
                continue
            new = suggest_font(name, cjk, latin, role)
        if not new or new == name:
            continue
        el.set("typeface", new)
        for attr in ("panose", "pitchFamily", "charset"):
            if attr in el.attrib:
                del el.attrib[attr]
        _, bold = split_weight(name)
        parent = el.getparent()
        if bold and parent is not None and parent.tag in RPR_TAGS and parent.get("b") is None:
            parent.set("b", "1")
            bolded += 1
        pkg.mark(part)
        changed[(name, new)] += 1
        where[(name, new)].add(pkg.label(part))
    log.replaced.update(changed)
    for (old, new), cnt in sorted(changed.items(), key=lambda kv: -kv[1]):
        log.add("字体替换", f"「{old}」→「{new}」，{cnt} 处")
    if bolded:
        log.add("字体替换", f"字体名里的粗细（Bold/Heavy/B 等）改成了加粗属性，{bolded} 处")

    for part, which, ea, hans in theme_empty_ea(pkg):
        target = hans if hans and classify_font(hans)[0] == "safe" else cjk
        ea.set("typeface", target)
        pkg.mark(part)
        log.add("主题字体", f"{pkg.label(part)} 的{'标题' if which == 'majorFont' else '正文'}中文字体由空改为「{target}」")


def fix_zapf(pkg, log):
    """ZapfDingbats 的字母编码符号 → 标准 Unicode 符号，字体换成 Segoe UI Symbol（Mac 上会自动找有该符号的字体）。"""
    runs = bullets = 0
    odd = {}  # 没装 ZapfDingbats 时 PowerPoint 会拿 Wingdings 顶替；这两个字体只在 lmnopqruv 这几个码位上图案相同
    for part, n, run, sp in list(iter_slide_runs(pkg)):
        name, _ = effective_latin(run, sp)
        if not name or not ZAPF_RE.search(name):
            continue
        t = run.find(q("a:t"))
        if t is None or not t.text:
            continue
        for ch in t.text:
            if 0x21 <= ord(ch) <= 0x7E and ch not in "lmnopqruv":
                odd.setdefault(ch, (zapf_to_unicode(ch), pkg.label(part)))
        t.text = zapf_to_unicode(t.text)
        rpr = ensure_rpr(run)
        lat = rpr.find(q("a:latin"))
        if lat is None:
            lat = etree.Element(q("a:latin"))
            # latin 要排在 ln/填充/效果/highlight 之后、ea/cs/sym 之前
            pos = len(rpr)
            for j, c in enumerate(rpr):
                if c.tag in (q("a:ea"), q("a:cs"), q("a:sym"), q("a:hlinkClick"), q("a:hlinkMouseOver"), q("a:rtl"), q("a:extLst")):
                    pos = j
                    break
            rpr.insert(pos, lat)
        lat.set("typeface", "Segoe UI Symbol")
        for attr in ("panose", "pitchFamily", "charset"):
            lat.attrib.pop(attr, None)
        sym = rpr.find(q("a:sym"))
        if sym is not None and ZAPF_RE.search(sym.get("typeface", "")):
            sym.set("typeface", "Segoe UI Symbol")
        runs += 1
        pkg.mark(part)
    for part, el, role in list(iter_font_elements(pkg)):
        if not ZAPF_RE.search(el.get("typeface", "")):
            continue
        if role == "bullet":
            bc = el.getparent().find(q("a:buChar"))
            if bc is not None and bc.get("char"):
                bc.set("char", zapf_to_unicode(bc.get("char")))
                bullets += 1
        el.set("typeface", "Segoe UI Symbol")
        for attr in ("panose", "pitchFamily", "charset"):
            el.attrib.pop(attr, None)
        pkg.mark(part)
    if runs or bullets:
        log.add("符号转换", f"ZapfDingbats 的字母编码符号转成了标准 Unicode 符号：文字 {runs} 处、项目符号 {bullets} 处（对方没有这个字体也不会再显示成字母）")
    if odd:
        pairs = "、".join(f"{k}→{v[0]}（{v[1]}）" for k, v in list(odd.items())[:10])
        log.add("符号转换", f"请核对这几个符号：{pairs}。转换按 ZapfDingbats 字体本来的图案来；但没装这个字体的电脑上，"
                            "PowerPoint 会拿 Wingdings 顶替，显示的是另一个图案。看对比图确认哪个才是想要的")


# ---------------------------------------------------------------- 3 自动缩放
def ensure_rpr(run):
    rpr = run.find(q("a:rPr"))
    if rpr is None:
        rpr = etree.Element(q("a:rPr"))
        run.insert(0, rpr)
    return rpr


def ensure_ppr(para):
    ppr = para.find(q("a:pPr"))
    if ppr is None:
        ppr = etree.Element(q("a:pPr"))
        para.insert(0, ppr)
    return ppr


def set_lnspc(ppr, val):
    ls = ppr.find(q("a:lnSpc"))
    if ls is None:
        ls = etree.Element(q("a:lnSpc"))
        ppr.insert(0, ls)  # lnSpc 是 pPr 的第一个子元素
    for c in list(ls):
        ls.remove(c)
    etree.SubElement(ls, q("a:spcPct")).set("val", str(val))


def scaled_size(sz, scale):
    """PowerPoint 按比例缩字号后会取整到整数磅（实测：16 磅 ×90% 按 14 磅排版，×80% 按 13 磅，×70% 按 11 磅）。
    照它的规则写死，固定前后在 PowerPoint 里才逐字一致。"""
    return max(100, int(sz * scale / 100 + 0.5) * 100)


def fix_autofit(pkg, log):
    res = StyleResolver(pkg)
    slides = set(pkg.slides())
    done, skipped = [], []
    for part, sp, bp, na in iter_autofit(pkg):
        if part not in slides:
            continue
        fs = int(na.get("fontScale", "100000")) / 100000
        lr = int(na.get("lnSpcReduction", "0"))
        if fs >= 1 and lr == 0:
            continue
        tb = sp.find(q("p:txBody"))
        plan = []
        ok = True
        for para in tb.findall(q("a:p")):
            for run in para:
                if run.tag in (q("a:r"), q("a:fld"), q("a:br")):
                    sz, found = res.font_size(part, sp, para, run.find(q("a:rPr")))
                    if not found:
                        ok = False
                    plan.append(("run", run, sz))
            end = para.find(q("a:endParaRPr"))
            sz, found = res.font_size(part, sp, para, end)
            if found:
                plan.append(("end", para, sz))
            if lr:
                kind, val = res.line_spacing(part, sp, para)
                if kind == "pct":
                    plan.append(("ln", para, max(val - lr, 50000)))
        label = f"{pkg.label(part)}「{shape_name(sp)}」"
        if not ok:
            skipped.append(label)
            continue
        for kind, el, val in plan:
            if kind == "run":
                ensure_rpr(el).set("sz", str(scaled_size(val, fs)))
            elif kind == "end":
                end = el.find(q("a:endParaRPr"))
                if end is None:
                    end = etree.SubElement(el, q("a:endParaRPr"))
                end.set("sz", str(scaled_size(val, fs)))
            elif kind == "ln":
                set_lnspc(ensure_ppr(el), val)
        noauto = etree.Element(q("a:noAutofit"))
        bp.replace(na, noauto)
        pkg.mark(part)
        done.append(f"{label}（{fs * 100:g}%" + (f"，行距 -{lr / 1000:g}%" if lr else "") + "）")
    for d in done:
        log.add("固定字号", d)
    for s in skipped:
        log.add("未能固定", f"{s}：字号继承链没解析出来，保留原样，请在验证时重点看这一页")


# ---------------------------------------------------------------- 4 文件结构
def fix_structure(pkg, log):
    ctn = "[Content_Types].xml"
    ct = pkg.xml(ctn).getroot()
    defaults = {d.get("Extension", "").lower() for d in ct.findall(q("ct:Default"))}
    overrides = {o.get("PartName", "").lstrip("/") for o in ct.findall(q("ct:Override"))}
    added = set()
    for n in pkg.names:
        if n.endswith("/") or n == ctn or n in overrides:
            continue
        base = posixpath.basename(n)
        if "." not in base:
            continue
        ext = base.rsplit(".", 1)[-1].lower()
        if ext in defaults or ext in added:
            continue
        el = etree.Element(q("ct:Default"))
        el.set("Extension", ext)
        el.set("ContentType", CT_DEFAULTS.get(ext, "application/octet-stream"))
        ct.insert(0, el)
        added.add(ext)
    if added:
        pkg.mark(ctn)
        log.add("文件结构", f"补登记文件类型：{', '.join(sorted(added))}")
    for i, part in enumerate(pkg.slides()):
        root = pkg.xml(part).getroot()
        els = [e for e in root.iter(q("p:cNvPr")) if not in_fallback(e)]
        ids = [int(e.get("id", "0")) for e in els if (e.get("id") or "").isdigit()]
        nxt = max(ids or [0]) + 1
        seen, fixed = set(), 0
        for e in els:
            v = e.get("id")
            if v in seen:
                e.set("id", str(nxt))
                nxt += 1
                fixed += 1
            seen.add(v)
        if fixed:
            pkg.mark(part)
            log.add("文件结构", f"第{i + 1}页：重排了 {fixed} 个重复的形状编号")


# ---------------------------------------------------------------- 可选：换成备用图
def fallback_is_picture(fb):
    """备用内容是图片：p:pic，或用图片填充的形状（公式的备用内容就是这种）。"""
    if fb is None:
        return False
    if fb.find(f".//{q('p:pic')}") is not None:
        return True
    for bf in fb.iter(q("a:blipFill")):
        blip = bf.find(q("a:blip"))
        if blip is not None and blip.get(q("r:embed")):
            return True
    return False


def flatten(pkg, log, kinds):
    want = set()
    for k in kinds:
        v = FLATTEN_KEYS[k]
        want.update(v if isinstance(v, tuple) else (v,))
    for part, ac, uris, has_fb in list(iter_alternate(pkg)):
        kind = classify_alternate(ac, uris)
        if kind not in want:
            continue
        name = "公式" if kind == "math" else FEATURE_NS[kind][0]
        fb = ac.find(q("mc:Fallback"))
        if not fallback_is_picture(fb):
            log.add("未能转图片", f"{pkg.label(part)} 的{name}：文件里的备用内容不是图片（多半是一句「此版本不支持」的提示），没有替换。"
                                  "请在 PowerPoint 里右键该对象「另存为图片」，再用图片替换")
            continue
        parent = ac.getparent()
        idx = parent.index(ac)
        for j, child in enumerate(list(fb)):
            parent.insert(idx + j, copy.deepcopy(child))
        parent.remove(ac)
        pkg.mark(part)
        log.add("转成图片", f"{pkg.label(part)} 的{name}换成了文件自带的备用图片（两边显示一致，但不能再编辑）")


# ---------------------------------------------------------------- main
def run(src, out, cjk="微软雅黑", latin="Arial", mapping=None, keep=(), also_win_only=False,
        autofit=True, structure=True, fonts=True, flatten_kinds=()):
    pkg = Package(src)
    log = Log()
    if structure:
        fix_structure(pkg, log)
    if fonts:
        fix_zapf(pkg, log)
        fix_fonts(pkg, log, cjk, latin, {norm(k): v for k, v in (mapping or {}).items()},
                  {norm(k) for k in keep}, also_win_only)
    if autofit:
        fix_autofit(pkg, log)
    if flatten_kinds:
        flatten(pkg, log, flatten_kinds)
    pkg.save(out)
    return log


def default_out(src):
    root, ext = os.path.splitext(src)
    return f"{root}_兼容版{ext}"


def main():
    ap = argparse.ArgumentParser(description="生成兼容版 PPTX（原文件不动）")
    ap.add_argument("pptx")
    ap.add_argument("-o", "--out")
    ap.add_argument("--cjk", default="微软雅黑")
    ap.add_argument("--latin", default="Arial")
    ap.add_argument("--map", action="append", default=[], help="自定义替换，如 --map \"思源黑体 CN Bold=黑体\"")
    ap.add_argument("--keep", action="append", default=[], help="不替换的字体（比如已经嵌入或确认对方有）")
    ap.add_argument("--also-win-only", action="store_true", help="连只在 Windows 上有的字体也换掉")
    ap.add_argument("--no-fonts", action="store_true")
    ap.add_argument("--no-autofit", action="store_true")
    ap.add_argument("--no-structure", action="store_true")
    ap.add_argument("--flatten", default="", help="逗号分隔：3d,zoom,ink,math,chartex 或 all")
    a = ap.parse_args()
    mapping = {}
    for m in a.map:
        if "=" not in m:
            sys.exit(f"--map 格式应为 旧=新：{m}")
        k, v = m.split("=", 1)
        mapping[k.strip()] = v.strip()
    kinds = [k.strip() for k in a.flatten.split(",") if k.strip()]
    if "all" in kinds:
        kinds = list(FLATTEN_KEYS)
    bad = [k for k in kinds if k not in FLATTEN_KEYS]
    if bad:
        sys.exit(f"--flatten 不认识：{bad}，可选 {list(FLATTEN_KEYS)}")
    out = a.out or default_out(a.pptx)
    if os.path.abspath(out) == os.path.abspath(a.pptx):
        sys.exit("输出不能覆盖原文件")
    log = run(a.pptx, out, a.cjk, a.latin, mapping, a.keep, a.also_win_only,
              not a.no_autofit, not a.no_structure, not a.no_fonts, kinds)
    print(f"# 已生成：{out}\n")
    if not log.lines:
        print("没有需要改的地方，输出与原文件内容相同。")
    for sec, lines in log.lines.items():
        print(f"## {sec}")
        for line in lines:
            print(f"- {line}")
        print()


if __name__ == "__main__":
    main()
