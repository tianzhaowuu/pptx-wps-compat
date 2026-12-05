#!/usr/bin/env python3
"""一键流程：体检 → 生成兼容版 → PowerPoint 渲染原版和兼容版 → 对比确认修复没改坏版面。

用法:
    python3 pipeline.py 文件.pptx [--fix 参数...] [--no-render] [--image-deck]

产出：
    原文件旁边：文件_兼容版.pptx（以及 --image-deck 时的 文件_图片版.pptx）
    工作目录 ~/.cache/pptx-wps-compat/<文件名>/ 里：体检报告、PowerPoint 渲染的 PDF、修复前后对比报告
WPS 那一侧的渲染需要另外用 WPS 打开兼容版、输出为 PDF，再运行 compare.py（见 SKILL.md 第 4 步）。
"""
from __future__ import annotations

import argparse
import os
import re
import shutil
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import audit  # noqa: E402
import fix  # noqa: E402

WORK_ROOT = os.environ.get("PPTX_COMPAT_WORK", os.path.join(os.path.expanduser("~"), ".cache", "pptx-wps-compat"))


def installed_families():
    """本机（macOS）系统里装了的字体族名，中英文名都要；拿不到返回 None。"""
    js = ('ObjC.import("AppKit"); var fm=$.NSFontManager.sharedFontManager; var f=ObjC.deepUnwrap(fm.availableFontFamilies); var o=[];'
          'for (var i=0;i<f.length;i++){o.push(f[i]); var l=ObjC.unwrap(fm.localizedNameForFamilyFace(f[i], $())); if(l) o.push(l);} o.join(String.fromCharCode(10))')
    try:
        r = subprocess.run(["osascript", "-l", "JavaScript", "-e", js], capture_output=True, text=True, timeout=30)
        names = {n.strip().lower() for n in r.stdout.splitlines() if n.strip()}
        return names or None
    except Exception:  # noqa: BLE001
        return None


def missing_locally(replaced):
    """被替换掉的字体里，哪些本机也没装（那原版在本机显示的就已经是替代字体了）。"""
    fams = installed_families()
    if fams is None:
        return []
    from common import norm, split_weight
    out = []
    for old in sorted({o for o, _ in replaced}):
        if norm(old) not in fams and norm(split_weight(old)[0]) not in fams:
            out.append(old)
    return out


def slug(path):
    return re.sub(r"[^\w一-鿿.-]+", "_", os.path.splitext(os.path.basename(path))[0])[:60]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("-o", "--out", help="兼容版输出路径，默认在原文件旁边加「_兼容版」")
    ap.add_argument("--cjk", default="微软雅黑")
    ap.add_argument("--latin", default="Arial")
    ap.add_argument("--map", action="append", default=[])
    ap.add_argument("--keep", action="append", default=[])
    ap.add_argument("--also-win-only", action="store_true")
    ap.add_argument("--flatten", default="")
    ap.add_argument("--no-autofit", action="store_true")
    ap.add_argument("--no-render", action="store_true", help="不调用 PowerPoint")
    ap.add_argument("--image-deck", action="store_true", help="另外生成每页一张图的兜底版")
    ap.add_argument("--pdf", action="store_true", help="另外在原文件旁边放一份兼容版的 PDF")
    a = ap.parse_args()

    src = os.path.abspath(a.pptx)
    work = os.path.join(WORK_ROOT, slug(src))
    os.makedirs(work, exist_ok=True)
    out = os.path.abspath(a.out or fix.default_out(src))

    # 1 体检原文件
    res0 = audit.audit(src, a.cjk, a.latin)
    md0 = audit.to_markdown(res0)
    open(os.path.join(work, "体检_原版.md"), "w", encoding="utf-8").write(md0)

    # 2 修复
    mapping = dict(m.split("=", 1) for m in a.map if "=" in m)
    kinds = [k.strip() for k in a.flatten.split(",") if k.strip()]
    if "all" in kinds:
        kinds = list(fix.FLATTEN_KEYS)
    log = fix.run(src, out, a.cjk, a.latin, mapping, a.keep, a.also_win_only, not a.no_autofit, True, True, kinds)
    fixlog = ["# 修改记录", ""]
    for sec, lines in log.lines.items():
        fixlog.append(f"## {sec}")
        fixlog += [f"- {x}" for x in lines]
        fixlog.append("")
    open(os.path.join(work, "修改记录.md"), "w", encoding="utf-8").write("\n".join(fixlog))

    # 3 体检兼容版
    res1 = audit.audit(out, a.cjk, a.latin)
    md1 = audit.to_markdown(res1)
    open(os.path.join(work, "体检_兼容版.md"), "w", encoding="utf-8").write(md1)

    print(md0)
    print("\n" + "\n".join(fixlog))
    print(f"\n# 兼容版复查\n")
    print("\n".join(md1.splitlines()[2:6]))
    remaining = [it for it in res1["findings"] if it["level"] in ("高", "中")]
    if remaining:
        print("\n仍需人工处理：")
        for it in remaining:
            print(f"- [{it['level']}] {it['category']} · {it['where']}：{it['detail']}")

    # 4 PowerPoint 渲染并对比修复前后
    if not a.no_render:
        if not os.path.isdir("/Applications/Microsoft PowerPoint.app"):
            print("\n没装 PowerPoint，跳过渲染对比")
        else:
            import compare
            import render_powerpoint
            p0, p1 = os.path.join(work, "原版_PowerPoint.pdf"), os.path.join(work, "兼容版_PowerPoint.pdf")
            was_running = render_powerpoint.is_running()
            try:
                base = src
                if any(it["category"] == "文件结构" and it["level"] == "高" for it in res0["findings"]):
                    # 结构有错的原文件会让 PowerPoint 弹「需要修复」卡住导出：基准改用只修了结构的副本
                    base = os.path.join(work, "原版_仅修结构" + os.path.splitext(src)[1])
                    fix.run(src, base, fonts=False, autofit=False, structure=True)
                    print("\n注意：原文件结构有错，PowerPoint 直接打开会提示「需要修复」。下面的「原版」用的是只修了结构的副本。")
                render_powerpoint.render(base, p0, quit_after=False)
                render_powerpoint.render(out, p1, quit_after=False)
                r = compare.compare(p0, p1, os.path.join(work, "对比_修复前后"), ("原版", "兼容版"), res0.get("hidden", ()))
                bad = [p for p in r["pages"] if compare.verdict(p) != "基本一致"]
                print(f"\n# 修复前后在 PowerPoint 里的对比\n")
                miss = missing_locally(log.replaced)
                if miss:
                    print(f"本机没装这些原字体：{'、'.join(miss[:12])}{' 等' if len(miss) > 12 else ''}。"
                          "所以「原版」在这台电脑上显示的已经是系统临时找的替代字体，不是作者当初看到的样子；"
                          "下面列出的变化不等于改坏了。兼容版用的字体本机都有，它显示的就是对方会看到的样子，重点看它本身有没有文字挤出框或撞到别的元素。\n")
                print(f"{len(r['pages'])} 页里 {len(r['pages']) - len(bad)} 页基本一致。"
                      + (f"有变化的页：{'、'.join(str(p['page']) for p in sorted(bad, key=lambda x: x['page']))}（换字体后字宽变了，打开对比图确认能接受）" if bad else ""))
                if bad:
                    print("有变化的页（每张图从左到右：原版、兼容版、差异标红），用 Read 直接看：")
                    for p in sorted(bad, key=lambda x: -x["severity"])[:12]:
                        print(f"- 第 {p['page']} 页（画面差异 {p['pixel'] * 100:.1f}%）：{p['sbs']}")
                print(f"全部并排对比：{os.path.join(work, '对比_修复前后', 'report.html')}")
                if a.pdf:
                    pdf_out = os.path.splitext(out)[0] + ".pdf"
                    shutil.copyfile(p1, pdf_out)
                    print(f"PDF：{pdf_out}")
                if a.image_deck:
                    import to_image_deck  # noqa: F401
                    img_out = os.path.splitext(src)[0] + "_图片版.pptx"
                    subprocess.run([sys.executable, os.path.join(HERE, "to_image_deck.py"), out, p1, "-o", img_out], check=True)
            except Exception as e:  # noqa: BLE001
                print(f"\nPowerPoint 渲染失败：{e}")
            finally:
                if not was_running:
                    render_powerpoint.quit_if_idle()

    print(f"\n兼容版：{out}")
    print(f"报告目录：{work}")


if __name__ == "__main__":
    main()
