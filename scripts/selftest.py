#!/usr/bin/env python3
"""自测：造一份带各种已知问题的 PPT，检查体检能查出来、修复能修掉、修完的文件结构合法。
改过脚本之后跑一遍：python3 selftest.py   （加 --render 再用 PowerPoint 验证「固定字号」前后画面一致）
"""
from __future__ import annotations

import io
import os
import sys
import tempfile
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from lxml import etree  # noqa: E402
from PIL import Image  # noqa: E402
from pptx import Presentation  # noqa: E402
from pptx.util import Inches, Pt  # noqa: E402

import audit  # noqa: E402
import fix  # noqa: E402
from common import Package, classify_font, q, split_weight, suggest_font, weight_class, zapf_to_unicode  # noqa: E402

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
FAILS = []


def check(name, cond, detail=""):
    print(("  通过  " if cond else "  失败  ") + name + (f"  ← {detail}" if detail and not cond else ""))
    if not cond:
        FAILS.append(name)


def set_fonts(run, latin=None, ea=None):
    rpr = run._r.get_or_add_rPr()
    for tag, val in (("latin", latin), ("ea", ea)):
        if val:
            el = etree.SubElement(rpr, f"{{{A}}}{tag}")
            el.set("typeface", val)


def textbox(slide, top, text, latin=None, ea=None, size=None):
    tb = slide.shapes.add_textbox(Inches(0.5), Inches(top), Inches(4), Inches(0.5))
    r = tb.text_frame.paragraphs[0].add_run()
    r.text = text
    if size:
        r.font.size = Pt(size)
    set_fonts(r, latin, ea)
    return tb


def build(path):
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[5])  # 只有标题
    # 标题占位符：字号从母版继承，自动缩到 90%
    s.shapes.title.text = "继承字号的标题"
    bp = s.shapes.title.text_frame._txBody.find(q("a:bodyPr"))
    etree.SubElement(bp, q("a:normAutofit")).set("fontScale", "90000")

    textbox(s, 1.6, "中文 Title", "思源黑体 CN Bold", "思源黑体 CN Bold")
    textbox(s, 2.1, "正文 body", "Roboto", "Roboto")
    textbox(s, 2.6, "雅黑粗体", "Microsoft YaHei Bold")
    textbox(s, 3.1, "细体", "思源黑体 CN Light", "思源黑体 CN Light")
    textbox(s, 3.6, "r", "ZapfDingbats")
    # ZapfDingbats 写在文本框样式里，文字本身不带字体
    z = textbox(s, 4.1, "n")
    lst = z.text_frame._txBody.find(q("a:lstStyle"))
    d = etree.SubElement(etree.SubElement(lst, q("a:lvl1pPr")), q("a:defRPr"))
    etree.SubElement(d, q("a:latin")).set("typeface", "ZapfDingbats")
    textbox(s, 4.6, "图标")  # 私用区字符，没有图标字体：只能报告

    # 自动缩排到 62.5%、行距减 20%：一段写了字号，一段继承默认 18 磅
    f = s.shapes.add_textbox(Inches(5), Inches(1.6), Inches(4), Inches(2))
    f.name = "AutoFit"
    p = f.text_frame.paragraphs[0]
    r1 = p.add_run(); r1.text = "写了字号"; r1.font.size = Pt(24)
    p._p.append(etree.Element(q("a:br")))
    r2 = p.add_run(); r2.text = "继承字号"
    bp = f.text_frame._txBody.find(q("a:bodyPr"))
    for c in list(bp):
        bp.remove(c)
    na = etree.SubElement(bp, q("a:normAutofit"))
    na.set("fontScale", "62500"); na.set("lnSpcReduction", "20000")

    # 图片 + 公式（AlternateContent，备用内容是用图片填充的形状）
    buf = io.BytesIO(); Image.new("RGB", (40, 20), "navy").save(buf, "PNG"); buf.seek(0)
    pic = s.shapes.add_picture(buf, Inches(5), Inches(4), Inches(1), Inches(0.5))
    rid = pic._element.blipFill.blip.rEmbed
    ac = etree.fromstring(f'''<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
 xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" xmlns:a="{A}"
 xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
 xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
<mc:Choice Requires="a14"><p:sp><p:nvSpPr><p:cNvPr id="90" name="Eq"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
<p:spPr><a:xfrm><a:off x="6400800" y="3657600"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a14:m><m:oMathPara><m:oMath><m:r><m:t>x=1</m:t></m:r></m:oMath></m:oMathPara></a14:m></a:p></p:txBody></p:sp></mc:Choice>
<mc:Fallback><p:sp><p:nvSpPr><p:cNvPr id="90" name="Eq"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
<p:spPr><a:xfrm><a:off x="6400800" y="3657600"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
<a:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></p:spPr>
<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"><a:noFill/></a:rPr><a:t> </a:t></a:r></a:p></p:txBody></p:sp></mc:Fallback>
</mc:AlternateContent>''')
    s.shapes._spTree.append(ac)
    # 重复的形状编号
    ids = [el for el in s.shapes._spTree.iter(q("p:cNvPr"))]
    ids[2].set("id", ids[1].get("id"))
    prs.save(path)
    # 去掉 png 的类型登记（WPS、程序生成的文件里见过）
    zin = zipfile.ZipFile(path)
    data = {n: zin.read(n) for n in zin.namelist()}
    zin.close()
    ct = data["[Content_Types].xml"].decode()
    assert 'Extension="png"' in ct
    import re
    data["[Content_Types].xml"] = re.sub(r'<Default Extension="png"[^>]*/>', "", ct).encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for n, b in data.items():
            zout.writestr(n, b)


def runs_of(pkg, shape_name):
    root = pkg.xml(pkg.slides()[0]).getroot()
    for sp in root.iter(q("p:sp")):
        if audit.shape_name(sp) == shape_name and not audit.in_fallback(sp):
            return sp
    return None


def main():
    render = "--render" in sys.argv
    print("字体规则")
    check("带粗细的系统字体 → 基础字体", suggest_font("Microsoft YaHei Bold") == "Microsoft YaHei" and split_weight("Microsoft YaHei Bold")[1])
    check("中文槽位里的西文字体 → 中文字体", suggest_font("Roboto", role="ea") == "微软雅黑" and suggest_font("Roboto", role="latin") == "Arial")
    check("细体 → 微软雅黑 Light", suggest_font("思源黑体 CN Light") == "微软雅黑 Light" and weight_class("OPPOSans L") == "light")
    check("衬线体 → Times New Roman / 宋体", suggest_font("Source Serif 4") == "Times New Roman" and suggest_font("思源宋体 CN Heavy") == "宋体")
    check("名字里碰巧带 hy 的西文字体不当中文", suggest_font("Rhythm") == "Arial")
    check("通用字体不动", all(classify_font(n)[0] == "safe" for n in ("Arial", "微软雅黑", "宋体", "Calibri", "Times New Roman", "等线")))
    check("ZapfDingbats 转 Unicode", zapf_to_unicode("rnl4") == "❒■●✔")

    tmp = tempfile.mkdtemp(prefix="pptx_compat_selftest_")
    src, out, out2 = (os.path.join(tmp, n) for n in ("src.pptx", "fixed.pptx", "fixed2.pptx"))
    build(src)

    print("体检")
    res = audit.audit(src)
    text = " ".join(f"{i['level']}|{i['category']}|{i['detail']}|{i['fix']}" for i in res["findings"])
    for key, label in (("思源黑体 CN Bold", "没装的中文字体"), ("「Roboto」", "没装的西文字体"), ("字体名里带了粗细", "字体名带粗细"),
                       ("用字母编码符号", "ZapfDingbats"), ("私用区字符", "私用区字符"), ("并且已经缩过", "已缩过的自动缩排"),
                       ("没有登记类型", "缺文件类型登记"), ("重复的形状编号", "重复的形状编号"), ("公式", "公式"), ("主题的中文", "主题中文字体留空")):
        check(f"查出：{label}", key in text)

    print("修复")
    log = fix.run(src, out, flatten_kinds=["math"])
    res2 = audit.audit(out)
    high = [i for i in res2["findings"] if i["level"] == "高"]
    check("修完只剩修不了的高风险项（私用区字符）", len(high) == 1 and "私用区" in high[0]["detail"], str(high))
    check("修完没有还能自动修的项", not [i for i in res2["findings"] if i["fix"] == "自动"],
          str([i["detail"][:30] for i in res2["findings"] if i["fix"] == "自动"]))
    pkg = Package(out)
    xml = etree.tostring(pkg.xml(pkg.slides()[0]).getroot(), encoding="unicode")
    check("中文槽位换成中文字体", 'ea typeface="微软雅黑"' in xml and 'ea typeface="Arial"' not in xml)
    check("粗细改成加粗属性", 'b="1"' in xml and "YaHei Bold" not in xml)
    check("细体用微软雅黑 Light", 'typeface="微软雅黑 Light"' in xml)
    check("ZapfDingbats 两处都转成 Unicode 符号", "❒" in xml and "■" in xml and "ZapfDingbats" not in xml)
    check("公式换成备用图片", "AlternateContent" not in xml and "oMath" not in xml)
    sp = runs_of(pkg, "AutoFit")
    sizes = [r.find(q("a:rPr")).get("sz") for r in sp.iter(q("a:r"))]
    br = sp.find(f".//{q('a:br')}")
    check("写了字号的 24 磅 ×62.5% = 15 磅", sizes[0] == "1500", str(sizes))
    check("继承的 18 磅 ×62.5% = 11.25，按 PowerPoint 的规则取整成 11 磅", sizes[1] == "1100", str(sizes))
    check("换行符的字号也固定", br.find(q("a:rPr")) is not None and br.find(q("a:rPr")).get("sz") == "1100")
    check("行距 100% − 20% = 80%", sp.find(f".//{q('a:lnSpc')}/{q('a:spcPct')}").get("val") == "80000")
    check("自动缩排关掉", sp.find(f".//{q('a:normAutofit')}") is None and sp.find(f".//{q('a:noAutofit')}") is not None)
    title = next(s_ for s_ in pkg.xml(pkg.slides()[0]).getroot().iter(q("p:sp")) if "Title" in audit.shape_name(s_))
    tsz = [r.find(q("a:rPr")).get("sz") for r in title.iter(q("a:r"))]
    check("标题从母版继承 44 磅 ×90% = 39.6，取整成 40 磅", tsz == ["4000"], str(tsz))
    check("新加的属性没有乱写语言", 'lang="zh-CN"' not in xml)
    ids = [e.get("id") for e in pkg.xml(pkg.slides()[0]).getroot().iter(q("p:cNvPr"))]
    check("形状编号不再重复", len(ids) == len(set(ids)), str(ids))
    check("png 类型补登记", 'Extension="png"' in etree.tostring(pkg.xml("[Content_Types].xml").getroot(), encoding="unicode"))
    try:
        Presentation(out)
        ok = True
    except Exception as e:  # noqa: BLE001
        ok = False
        print("   ", e)
    check("修复后的文件能正常打开", ok)
    log2 = fix.run(out, out2, flatten_kinds=["math"])
    check("再修一遍没有新改动（幂等）", not log2.lines, str(dict(log2.lines)))
    check("原文件没被改动", audit.audit(src)["findings"] == res["findings"])

    if render:
        print("PowerPoint 渲染（只固定字号、不换字体，画面应当不变）")
        import compare
        import render_powerpoint
        base, frozen = os.path.join(tmp, "base.pptx"), os.path.join(tmp, "frozen.pptx")
        fix.run(src, base, fonts=False, autofit=False, structure=True)  # 原文件结构是故意造坏的，PowerPoint 会弹「需要修复」
        fix.run(src, frozen, fonts=False, structure=True)
        try:
            a = render_powerpoint.render(base, os.path.join(tmp, "base.pdf"), quit_after=False)
            b = render_powerpoint.render(frozen, os.path.join(tmp, "frozen.pdf"))
            r = compare.compare(a, b, os.path.join(tmp, "cmp"), ("原版", "只固定字号"))
            px = max(p["pixel"] for p in r["pages"]) * 100
            check(f"固定字号前后画面一致（差异 {px:.2f}%）", px < 1.0, os.path.join(tmp, "cmp"))
        except Exception as e:  # noqa: BLE001
            check("PowerPoint 渲染", False, str(e))

    print(f"\n{'全部通过' if not FAILS else '失败 ' + str(len(FAILS)) + ' 项：' + '、'.join(FAILS)}（临时文件在 {tmp}）")
    sys.exit(1 if FAILS else 0)


if __name__ == "__main__":
    main()
