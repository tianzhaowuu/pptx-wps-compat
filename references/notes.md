# 背景说明和已知局限

## 为什么「乱码」多半不是编码问题

pptx 里的文字一律是 UTF-8 XML，真正的编码乱码很少见。用户说的「乱码」通常是下面几种：

1. **字体被替换**：对方没有原字体，软件找别的字体代替。字宽、行高变了，于是换行、溢出、错位。占绝大多数。
2. **符号字体露馅**：ZapfDingbats、Wingdings、Webdings 这类字体用字母或私用区编码存符号。对方没有字体时，显示成字母（r、n、l）或方框。
3. **只有一边支持的功能**：显示成空白、静态图或一句「此版本不支持」。

## 字体替换表的依据

「通用」的标准是：Windows 10/11 自带（国内 WPS 用户的主流环境），并且 Mac 版 Office 自带。

- 中文：微软雅黑、宋体、黑体、楷体、仿宋、等线，繁体的微软正黑体、新細明體、標楷體
- 西文：Arial、Times New Roman、Calibri、Cambria、Georgia、Verdana、Tahoma、Courier New、Consolas、Century Gothic 等
- 华文系列（华文细黑、华文中宋……）随 Office 安装，只装 WPS 的电脑没有，所以算有风险
- Aptos 是 Office 2023 起的新默认字体，只装 WPS 的电脑没有，换成 Calibri
- Segoe UI、隶书、幼圆等算「仅 Windows」，默认不换；对方用 Mac 时加 `--also-win-only`

替换规则：名字里带宋、Song、Serif、明的换宋体；带楷的换楷体；带仿宋的换仿宋；其余中文字体换微软雅黑。西文衬线体换 Times New Roman，等宽字体换 Courier New，其余换 Arial。

不想换某个字体（比如已经嵌入，或确认对方有），用 `--keep`。也可以在 PowerPoint 里「文件 → 选项 → 保存 → 嵌入字体」，但子集嵌入后对方改字会变回别的字体，而且很多中文商用字体不允许嵌入。

## 本机验证的局限

- **Mac 版 WPS ≠ Windows 版 WPS**。Mac 版 WPS 读不到 Office 私有的字体目录，所以 Calibri、微软雅黑、等线、Cambria Math、Symbol、Wingdings 在 Mac 版 WPS 里都会被替换（实测换成汉仪旗黑 HYQiHei、Thonburi 等）。对方用 Windows 时这些差异不存在。compare.py 会在报告里注明。
- **WPS 导出 PDF 会把部分文字转成曲线**（带效果的文字、公式），所以对比以画面为主，文字层只作参考。
- **两端对齐**的段落，WPS 的字间距通常比 PowerPoint 拉得更开，这是排版引擎的差异，改不了。
- **公式**：WPS 用自己的 KingsoftMath 字体排公式，积分号、上下标的位置会有轻微偏移。

## 读「修复前后对比」时的陷阱

被换掉的字体（思源黑体、Roboto 等）如果这台 Mac 上也没装，「原版」在本机 PowerPoint 里显示的就已经是系统临时找的替代字体（常见是苹方），不是作者当初看到的样子。这时前后对比的差异不说明改坏了，只需要检查兼容版本身排得好不好。pipeline.py 会查本机装了哪些字体并给出提示。

隐藏页：PowerPoint 导出 PDF 时跳过隐藏页（实测）。compare.py 的 `--hidden` 用真实幻灯片编号对齐。

结构有错的文件（比如图片类型没登记）：PowerPoint 打开时弹「内容有问题，可尝试修复」（实测），自动导出会卡住。

## 实测记录（2026-11，PowerPoint 16.112 / WPS Mac 6.9.0）

- 37 份真实 PPT 全部能体检和修复；修复后 XML 合法、能被 python-pptx 打开、复查没有还能自动修的项、再修一遍没有新改动
- 最常见的风险字体：思源黑体各字重、OPPOSans、Roboto、Barlow、Inter、HarmonyOS Sans、MiSans、阿里巴巴普惠体、Helvetica Neue
- 一份 39 页、带公式的课件：ZapfDingbats 复选框「❒」在 WPS 里显示成字母「r」，修复后两边都正确；修复版和原版在 PowerPoint 里对比，38 页基本一致

## ZapfDingbats 和 Wingdings

没装 ZapfDingbats 的电脑上，PowerPoint 会拿 Wingdings 顶替它（实测）。这两个字体只在 l m n o p q r u v 这几个码位上图案相同（● ❍ ■ ❏ ❐ ❑ ❒ ◆ ❖），其余码位是不同的图案，比如 4 在 ZapfDingbats 里是 ✔，在 Wingdings 里是文件图标。fix.py 按 ZapfDingbats 本来的图案转换，遇到不一致的码位会在修改记录里列出来请人核对。WPS 不做这种顶替，直接显示字母。

转换后的符号字体写的是 Segoe UI Symbol（Windows 自带）。Mac 上没有这个字体，系统会自动找别的字体显示；其中 ✔ ✈ ❤ 这类有表情形态的符号在 Mac 上可能落到彩色表情字体，颜色设置会失效。Windows 上没有这个问题。

## 自动缩放写死的规则

**取整规则（实测）**：PowerPoint 按比例缩小字号后，会取整到整数磅再排版。16 磅 ×90% 按 14 磅排、×80% 按 13 磅、×70% 按 11 磅。fix.py 照这个规则写死。验证：一份有 35 个缩排文本框的 39 页模板，只固定字号不换字体，PowerPoint 导出的 PDF 里每一行文字的位置都和原版一致。WPS 是否也取整没有验证过；如果不取整，这就是两边缩排结果不同的一个来源。

PowerPoint 把「溢出时缩排文字」的结果存成 `normAutofit fontScale="62500" lnSpcReduction="20000"`，意思是字号缩到 62.5%、行距减 20 个百分点。WPS 打开时会自己重算，结果常常不同。fix.py 沿着文字自身、文本框、版式占位符、母版占位符、母版文字样式、演示文稿默认样式这条继承链找到每段文字的实际字号，乘以缩放比例后写死，行距同样处理，然后把自动缩放换成「不自动调整」。继承链解析不出来的文本框不动，并在修改记录里列出。
