#!/usr/bin/env python3
"""用 Mac 上的 Microsoft PowerPoint 把演示文稿导出成 PDF（或把 .ppt 转成 .pptx）。

PowerPoint 是沙盒应用：第一次读写某个文件夹时可能弹「授予访问权限」，在弹窗里点「授权」即可。
所有中间文件都放在固定的工作目录里（默认 ~/.cache/pptx-wps-compat），授权一次以后就不再弹。

用法:
    python3 render_powerpoint.py 文件.pptx -o 输出.pdf
    python3 render_powerpoint.py 旧文件.ppt --to-pptx -o 新文件.pptx
"""
from __future__ import annotations

import argparse
import os
import shutil
import subprocess
import sys
import time
import uuid

APP = "/Applications/Microsoft PowerPoint.app"
WORK = os.environ.get("PPTX_COMPAT_WORK", os.path.join(os.path.expanduser("~"), ".cache", "pptx-wps-compat"))

SCRIPT = '''
with timeout of {timeout} seconds
tell application "Microsoft PowerPoint"
    open POSIX file "{src}"
    if exists presentation "{name}" then
        set p to presentation "{name}"
    else
        set p to active presentation
    end if
    save p in POSIX file "{dst}" as {fmt}
    close p saving no
end tell
end timeout
'''


def esc(s: str) -> str:
    return s.replace("\\", "\\\\").replace('"', '\\"')


def is_running() -> bool:
    return subprocess.run(["pgrep", "-x", "Microsoft PowerPoint"], capture_output=True).returncode == 0


def quit_if_idle():
    """没有打开任何演示文稿时才退出，不动用户自己开着的文件。"""
    subprocess.run(["osascript", "-e", 'with timeout of 10 seconds\ntell application "Microsoft PowerPoint" to '
                    'if (count of presentations) is 0 then quit\nend timeout'], capture_output=True, timeout=20)


def render(src: str, out: str, fmt: str = "pdf", timeout: int = 120, quit_after=None) -> str:
    """quit_after=None：PowerPoint 原本没开就用完退出；False：留着（连续渲染多个文件时用）。"""
    if not os.path.isdir(APP):
        raise RuntimeError("没找到 Microsoft PowerPoint.app")
    os.makedirs(WORK, exist_ok=True)
    was_running = is_running()
    tag = uuid.uuid4().hex[:8]
    ext = os.path.splitext(src)[1]
    tmp_src = os.path.join(WORK, f"in_{tag}{ext}")
    tmp_dst = os.path.join(WORK, f"out_{tag}.{'pdf' if fmt == 'pdf' else 'pptx'}")
    shutil.copyfile(src, tmp_src)
    f = "save as PDF" if fmt == "pdf" else "save as Open XML presentation"
    script = SCRIPT.format(src=esc(tmp_src), dst=esc(tmp_dst), fmt=f, timeout=timeout, name=esc(os.path.basename(tmp_src)))
    t0 = time.time()
    try:
        try:
            r = subprocess.run(["osascript", "-e", script], capture_output=True, text=True, timeout=timeout + 30)
            err = r.stderr.strip() if r.returncode != 0 else ""
        except subprocess.TimeoutExpired:
            err = "超时"
        if err or not os.path.exists(tmp_dst):
            raise RuntimeError("PowerPoint 导出失败：" + (err or "没有生成文件")
                               + f"\n多半是 PowerPoint 弹了对话框在等人点，截屏看一下 PowerPoint 的窗口：\n"
                               f"- 「授予文件访问权限」（第一次用时）：请用户自己点「选择…」→「授予访问权限」\n"
                               f"- 「内容有问题，可尝试修复」：说明这个文件结构有错。对话框针对的是临时副本 {os.path.basename(tmp_src)}，点「取消」关掉，"
                               f"先用 fix.py 修结构再渲染\n"
                               f"- 第一次运行：要在「系统设置 → 隐私与安全性 → 自动化」里允许控制 PowerPoint\n"
                               f"对话框不关掉，后面的导出都会卡住")
        os.makedirs(os.path.dirname(os.path.abspath(out)) or ".", exist_ok=True)
        shutil.move(tmp_dst, out)
    finally:
        for p in (tmp_src, tmp_dst, os.path.join(WORK, "~$" + os.path.basename(tmp_src))):
            if os.path.exists(p):
                os.remove(p)
        if quit_after or (quit_after is None and not was_running):
            quit_if_idle()
    print(f"PowerPoint 已导出：{out}（{time.time() - t0:.0f} 秒）")
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("src")
    ap.add_argument("-o", "--out")
    ap.add_argument("--to-pptx", action="store_true", help="把 .ppt 另存为 .pptx")
    ap.add_argument("--timeout", type=int, default=120)
    a = ap.parse_args()
    src = os.path.abspath(a.src)
    if a.to_pptx:
        out = a.out or os.path.splitext(src)[0] + ".pptx"
        render(src, out, "pptx", a.timeout)
    else:
        out = a.out or os.path.splitext(src)[0] + "_PowerPoint.pdf"
        render(src, out, "pdf", a.timeout)


if __name__ == "__main__":
    try:
        main()
    except (RuntimeError, subprocess.TimeoutExpired) as e:
        sys.exit(str(e))
