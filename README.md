# pptx-wps-compat

**让 PPT 在 PowerPoint 和 WPS 之间互相打开时不乱码、不错位、不丢东西。**

[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
![Python 3.9+](https://img.shields.io/badge/Python-3.9%2B-blue.svg)
![Claude Code Skill](https://img.shields.io/badge/Claude%20Code-Skill-d97757.svg)

用 PowerPoint 做好的 PPT 发给用 WPS 的同事，字体变了、文字挤出框、符号成了字母。这个工具在发出去之前把问题查出来，能修的自动修掉，再用真实软件渲染一遍验证。

![同一份 PPT：PowerPoint 里的样子、直接用 WPS 打开、修复后用 WPS 打开](docs/before-after.png)

<sub>实测截图：Microsoft PowerPoint 16.112 和 WPS Office for Mac 6.9。演示文件在 [examples/demo.pptx](examples/demo.pptx)，可以自己跑一遍。</sub>

## 它做三件事

1. **体检**：解析 .pptx，列出每一处会走样的地方，标明第几页、为什么、能不能自动修。
2. **修复**：生成「原文件名_兼容版.pptx」，原文件不动。
3. **验证**：用本机的 PowerPoint 把修复前后各渲染一次，逐页对比，有变化的页拼成对比图；有 WPS 的话再和 WPS 的渲染结果比。

## 为什么会「乱码」

pptx 里的文字都是 UTF-8，真正的编码乱码很少见。常说的「乱码」基本是这三类：

- **字体被替换**。对方没装思源黑体、苹方、Roboto 这些字体，软件拿别的字体顶上，字宽一变，换行、溢出、错位就都来了。占绝大多数。
- **符号字体露馅**。ZapfDingbats、图标字体用字母或私用区编码存符号，对方没有字体时，显示出来的就是字母或方框（上图）。
- **只有一边支持的功能**。3D 模型、缩放定位、新式图表等，在另一边变成空白或静态图。

## 快速开始

### 作为 Claude Code skill

```bash
git clone https://github.com/tianzhaowuu/pptx-wps-compat.git ~/.claude/skills/pptx-wps-compat
```

```bash
pip install -r ~/.claude/skills/pptx-wps-compat/requirements.txt
```

之后对 Claude 说「这个 PPT 要发给用 WPS 的人」或「WPS 打开乱了」，它会自己跑完体检、修复和验证，并告诉你哪几页还需要手动调。

### 直接当命令行工具

```bash
python3 scripts/pipeline.py 你的文件.pptx
```

常用选项：

| 选项 | 作用 |
|---|---|
| `--pdf` | 另出一份 PDF，给只看不改的人 |
| `--image-deck` | 另出一份每页一张图的 PPT，百分之百不走样 |
| `--flatten 3d,zoom,ink,math` | 把只有 PowerPoint 支持的对象换成图片 |
| `--also-win-only` | 对方用 Mac 时，把只在 Windows 上有的字体也换掉 |
| `--map "旧字体=新字体"` / `--keep "字体"` | 自己指定替换，或保留某个字体 |
| `--cjk 黑体` / `--latin Calibri` | 改默认替换字体（默认微软雅黑、Arial） |
| `--no-render` | 不调用 PowerPoint，只体检和修复 |

也可以分步用：`audit.py` 只体检，`fix.py` 只修复，`compare.py` 对比两个 PDF。

## 体检报告长什么样

```text
# 兼容性体检：demo.pptx

- 来源软件：Microsoft Macintosh PowerPoint；共 1 页
- 结论：高风险 1 项，中风险 1 项，低风险 0 项
- 其中 2 项可以用 fix.py 自动修

| 等级 | 类别 | 位置  | 问题                                                        | 修复 |
| 高   | 乱码 | 第1页 | 「ZapfDingbats」用字母编码符号。对方没有这个字体时，        | 自动 |
|      |      |       | 符号会直接显示成字母「nru」                                 |      |
| 中   | 字体 | 主题  | 主题的中文字体留空，两个软件可能各挑各的默认字体            | 自动 |
```

## 查什么、修什么

| 问题 | 自动修？ |
|---|---|
| 对方没装的字体（思源黑体、OPPOSans、MiSans、苹方、Roboto、Inter、Helvetica、Aptos 等） | 换成微软雅黑、宋体、楷体、Arial、Times New Roman 等两边都有的字体 |
| 字体名里带粗细（「Microsoft YaHei Bold」「思源黑体 CN Light」） | 换成基础字体，粗的加粗，细的用微软雅黑 Light |
| 主题里的中文字体留空 | 填上明确的字体 |
| 「溢出时缩排文字」已经缩过的文本框 | 按 PowerPoint 的取整规则把字号和行距写死 |
| ZapfDingbats 符号显示成字母 | 转成标准 Unicode 符号 |
| 文件结构错误（PowerPoint 提示「需要修复」） | 补登记文件类型、重排重复的形状编号 |
| 3D 模型、缩放定位、墨迹、公式 | 可选：换成文件自带的备用图片 |
| 图标字体、私用区字符、emoji、生僻字 | 只报告 |
| SmartArt、SVG、艺术字、竖排文字、新式图表、平滑切换 | 只报告 |
| 外部链接、非通用音视频格式、宏、WebP/HEIC 图片 | 只报告 |

## 验证到什么程度

说清楚哪些是测过的，哪些没有：

- **测过**：37 份真实 PPT（PowerPoint 和 WPS 做的都有）全部能体检和修复。修复后的文件结构合法、能正常打开、再修一遍没有新改动。
- **测过**：只固定字号、不换字体时，一份有 35 个缩排文本框的 39 页模板，在 PowerPoint 里修复前后每一行文字的位置都一样。
- **测过**：Mac 版 WPS 6.9 上的符号乱码修复（上图）。
- **没测过**：Windows 版 WPS。Mac 版 WPS 读不到 Office 自带的微软雅黑、Calibri 等字体，所以本机对比会多出一些在 Windows 上不存在的差异，报告里会单独标明。
- **修不了**：两个软件排版引擎本身的差异，比如两端对齐时的字间距、公式里符号的位置、艺术字效果。这些会如实写在报告里。

`python3 scripts/selftest.py` 会造一份带各种问题的 PPT 并检查 36 项，改脚本之后先跑它。

## 运行环境

- 体检和修复只需要 Python 3.9+，原理上跨平台，但目前只在 macOS 上测过。
- 渲染对比需要 macOS 上装有 Microsoft PowerPoint（通过 AppleScript 导出 PDF）。
- WPS 没有脚本接口。作为 Claude Code skill 使用时，由 Claude 操作 WPS 界面导出 PDF；命令行使用时，手动在 WPS 里「输出为 PDF」，再用 `compare.py` 对比。
- 不支持 .ppt 和 .dps，先另存为 .pptx。

## English

**pptx-wps-compat** makes PowerPoint decks survive being opened in WPS Office (and vice versa). It audits a `.pptx` for portability problems (missing fonts, weight-suffixed font names, empty theme East Asian fonts, auto-shrunk text, symbol fonts that degrade into letters, PowerPoint-only features, package errors), writes a fixed copy without touching the original, then renders both versions through real PowerPoint and diffs them page by page.

Works as a [Claude Code](https://claude.com/claude-code) skill or as plain command-line scripts: `python3 scripts/pipeline.py deck.pptx`. Reports are in Chinese.

## License

[MIT](LICENSE)
