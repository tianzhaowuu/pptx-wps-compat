"""PPTX 包读写、命名空间、字体表、样式继承解析。供 audit.py / fix.py 共用。"""
from __future__ import annotations

import io
import posixpath
import re
import sys
import zipfile

try:
    from lxml import etree
except ImportError:  # pragma: no cover
    sys.exit("缺少 lxml：pip install python-pptx lxml pymupdf fonttools")

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "dgm": "http://schemas.openxmlformats.org/drawingml/2006/diagram",
    "pr": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
    "ep": "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
}
REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"


def q(tag: str) -> str:
    prefix, local = tag.split(":")
    return "{%s}%s" % (NS[prefix], local)


# ---------------------------------------------------------------- 字体表
# 「安全」= Windows 10/11 自带（WPS 用户的主流环境），且 Mac 版 Office 自带。
SAFE_LATIN = {
    "arial", "arial black", "arial narrow", "times new roman", "calibri", "calibri light",
    "cambria", "cambria math", "georgia", "verdana", "tahoma", "trebuchet ms",
    "courier new", "consolas", "impact", "comic sans ms", "symbol", "wingdings",
    "wingdings 2", "wingdings 3", "webdings", "candara", "constantia", "corbel",
    "franklin gothic medium", "lucida console", "palatino linotype", "book antiqua",
    "century gothic", "garamond", "segoe ui symbol", "segoe ui emoji", "marlett",
}
SAFE_CJK = {
    "微软雅黑", "microsoft yahei", "微软雅黑 light", "microsoft yahei light", "microsoft yahei ui",
    "宋体", "simsun", "新宋体", "nsimsun", "黑体", "simhei", "楷体", "kaiti", "楷体_gb2312",
    "仿宋", "fangsong", "仿宋_gb2312", "等线", "dengxian", "等线 light", "dengxian light",
    "微软正黑体", "microsoft jhenghei", "微軟正黑體", "新細明體", "pmingliu", "細明體", "mingliu",
    "標楷體", "dfkai-sb", "simsun-extb", "mingliu-extb", "pmingliu-extb", "ms gothic", "ms mincho", "yu gothic", "malgun gothic",
}
# 只在 Windows 上有：发给 Windows 上的 WPS 没问题，Mac 用户打开会被替换
WIN_ONLY = {"segoe ui", "segoe ui light", "segoe ui semibold", "segoe print", "segoe script",
            "隶书", "幼圆", "lisu", "youyuan", "gill sans mt", "arial rounded mt bold", "century", "bookman old style"}

# 明确的替换表（小写匹配）。值 = 替换成的字体。
EXPLICIT_MAP = {
    # Mac 系统字体
    "pingfang sc": "微软雅黑", "pingfang tc": "微软正黑体", "pingfang hk": "微软正黑体",
    "苹方-简": "微软雅黑", "苹方-繁": "微软正黑体", "苹方": "微软雅黑", ".pingfang sc": "微软雅黑",
    "hiragino sans gb": "微软雅黑", "冬青黑体简体中文": "微软雅黑", "heiti sc": "黑体", "heiti tc": "黑体",
    "黑体-简": "黑体", "黑体-繁": "黑体", "stheiti": "黑体", "华文黑体": "黑体", "lantinghei sc": "微软雅黑",
    "兰亭黑-简": "微软雅黑", "songti sc": "宋体", "songti tc": "宋体", "宋体-简": "宋体", "宋体-繁": "宋体",
    "kaiti sc": "楷体", "kaiti tc": "楷体", "楷体-简": "楷体", "楷体-繁": "楷体", "yuanti sc": "微软雅黑",
    "圆体-简": "微软雅黑", "stsong": "宋体", "stkaiti": "楷体", "stfangsong": "仿宋",
    "华文细黑": "微软雅黑", "stxihei": "微软雅黑", "华文宋体": "宋体", "华文中宋": "宋体", "stzhongsong": "宋体",
    "华文楷体": "楷体", "华文行楷": "楷体", "华文新魏": "楷体", "华文隶书": "隶书", "华文仿宋": "仿宋",
    "华文彩云": "微软雅黑", "华文琥珀": "微软雅黑", "方正舒体": "楷体", "方正姚体": "微软雅黑",
    "microsoft yahei ui": "微软雅黑",
    "helvetica": "Arial", "helvetica neue": "Arial", "helvetica light": "Arial", "helvetica neue light": "Arial",
    ".applesystemuifont": "Arial", "sf pro": "Arial", "sf pro display": "Arial", "sf pro text": "Arial",
    "san francisco": "Arial", "avenir": "Arial", "avenir next": "Arial", "futura": "Century Gothic",
    "gill sans": "Calibri", "optima": "Calibri", "menlo": "Consolas", "monaco": "Consolas",
    "baskerville": "Times New Roman", "times": "Times New Roman", "palatino": "Palatino Linotype",
    "american typewriter": "Courier New", "lucida grande": "Arial",
    # Office 新默认字体（2023 起），Windows 上只装 WPS 的电脑没有
    "aptos": "Calibri", "aptos display": "Calibri Light", "aptos narrow": "Arial Narrow",
    "aptos light": "Calibri Light", "aptos semibold": "Calibri", "aptos black": "Arial Black",
    # 常见开源、商用中文字体
    "思源黑体": "微软雅黑", "思源黑体 cn": "微软雅黑", "source han sans": "微软雅黑",
    "source han sans cn": "微软雅黑", "source han sans sc": "微软雅黑", "noto sans sc": "微软雅黑",
    "noto sans cjk sc": "微软雅黑", "思源宋体": "宋体", "source han serif": "宋体",
    "source han serif cn": "宋体", "source han serif sc": "宋体", "noto serif sc": "宋体",
    "noto serif cjk sc": "宋体",
}


def norm(name: str) -> str:
    return re.sub(r"\s+", " ", (name or "").strip()).lower()


def has_cjk(s: str) -> bool:
    return bool(re.search(r"[㐀-鿿豈-﫿]", s or ""))


CJK_LATIN_HINT = re.compile(
    r"pingfang|hiragino|heiti|songti|kaiti|fangsong|yahei|simsun|simhei|source han|noto (sans|serif) (cjk|sc|tc|hk)|"
    r"\bhan\b|\b(sc|tc)\b|alibaba|puhuiti|harmonyos|misans|oppo ?sans|smiley|zcool|^fz|^hy[a-z]|lxgw|wenkai|dengxian", re.I)


def is_cjk_font(name: str) -> bool:
    return has_cjk(name) or bool(CJK_LATIN_HINT.search(name or ""))


SYMBOL_FONTS = re.compile(r"dingbat|wingding|webding|^symbol$|font ?awesome|iconfont|icomoon|mdl2|fluent icons|"
                          r"material (icons|symbols)|marlett|ionicons|glyphicons|remixicon", re.I)
WEIGHT_RE = re.compile(
    r"[\s\-_]+(thin|hairline|extra ?light|ultra ?light|light|normal|regular|book|roman|medium|semi ?bold|demi ?bold|"
    r"bold|extra ?bold|ultra ?bold|heavy|black|extra ?black|w\d|[1-9]00|el|l|r|m|db|b|h)$", re.I)
BOLD_WEIGHTS = re.compile(r"^(semi ?bold|demi ?bold|bold|extra ?bold|ultra ?bold|heavy|black|extra ?black|db|b|h|[6-9]00|w[6-9])$", re.I)


LIGHT_WEIGHTS = re.compile(r"^(thin|hairline|extra ?light|ultra ?light|light|el|l|[1-3]00|w[1-3])$", re.I)
EA_ROLES = {"ea", "theme-Hans", "theme-Hant"}


def weight_class(name: str):
    """字体名末尾的粗细："bold" / "light" / "regular"；名字里没写粗细返回 None。"""
    m = WEIGHT_RE.search(name or "")
    if not m or m.start() == 0:
        return None
    w = m.group(1)
    if BOLD_WEIGHTS.match(w):
        return "bold"
    if LIGHT_WEIGHTS.match(w):
        return "light"
    return "regular"


def split_weight(name: str):
    """「思源黑体 CN Bold」→ ("思源黑体 CN", True)；「Inter」→ ("Inter", None)。"""
    m = WEIGHT_RE.search(name or "")
    if not m or m.start() == 0:
        return name, None
    return name[:m.start()].strip(), bool(BOLD_WEIGHTS.match(m.group(1)))


# ZapfDingbats 用 ASCII 码位放符号（'r' 显示成 ❒）。对方没有这个字体就会露出字母。
# Unicode 的 Dingbats 区就是照它排的：U+2700 + (码 - 0x20)，个别空位当年已有字符。
ZAPF_HOLES = {0x25: 0x260E, 0x2A: 0x261B, 0x2B: 0x261E, 0x48: 0x2605, 0x6C: 0x25CF, 0x6E: 0x25A0,
              0x73: 0x25B2, 0x74: 0x25BC, 0x75: 0x25C6, 0x77: 0x25D7}
ZAPF_RE = re.compile(r"zapf ?dingbats", re.I)


def zapf_to_unicode(text: str) -> str:
    out = []
    for ch in text:
        c = ord(ch)
        if 0x21 <= c <= 0x7E:
            out.append(chr(ZAPF_HOLES.get(c, 0x2700 + c - 0x20)))
        else:
            out.append(ch)
    return "".join(out)


def is_symbol_font(name: str) -> bool:
    return bool(SYMBOL_FONTS.search(name or ""))


def classify_font(name: str):
    """返回 (等级, 说明)。等级: safe / win_only / risky / symbol"""
    n = norm(name)
    if not n:
        return "safe", ""
    if n in SAFE_LATIN or n in SAFE_CJK:
        return "safe", ""
    if is_symbol_font(name):
        return "symbol", "是符号/图标字体，换字体会变成别的符号，只能手动处理"
    base, bold = split_weight(name)
    if bold is not None and (norm(base) in SAFE_LATIN or norm(base) in SAFE_CJK or norm(base) in WIN_ONLY):
        return "risky", f"字体名里带了粗细，系统里没有叫这个名字的字体（正确写法是「{base}」再加粗）"
    if n in WIN_ONLY:
        return "win_only", "Windows 上一般有（系统或 Office 自带），Mac 上会被替换"
    if n in EXPLICIT_MAP:
        if n.startswith("aptos"):
            return "risky", "Office 2023 起的新默认字体，只装 WPS 的电脑没有"
        return "risky", "Mac 专有或第三方字体，对方大概率没装"
    return "risky", "非系统自带字体，对方大概率没装"


def suggest_font(name: str, cjk_default="微软雅黑", latin_default="Arial", role=None) -> str:
    """role 是字体所在的槽位（latin / ea / cs / sym / bullet / theme-Hans）。
    中文槽位里只放中文字体：放了西文字体的话，汉字要靠系统临时找字体，两个软件找到的不一样。"""
    new = _suggest(name, cjk_default, latin_default)
    if role in EA_ROLES and norm(new) not in SAFE_CJK:
        new = "宋体" if new == "Times New Roman" else cjk_default
    if new == "微软雅黑" and weight_class(name) == "light":
        new = "微软雅黑 Light"  # Windows 8 起自带，Mac 版 Office 也带
    return new


def _suggest(name: str, cjk_default: str, latin_default: str) -> str:
    n = norm(name)
    if n not in EXPLICIT_MAP:
        base, bold = split_weight(name)
        if bold is not None:
            nb = norm(base)
            if nb in SAFE_LATIN or nb in SAFE_CJK or nb in WIN_ONLY:
                return base
            if nb in EXPLICIT_MAP:
                n = nb
    if n in EXPLICIT_MAP:
        v = EXPLICIT_MAP[n]
        if v == "微软雅黑":
            return cjk_default
        if v == "Arial":
            return latin_default
        return v
    if is_cjk_font(name):
        if re.search(r"楷|kai", name, re.I):
            return "楷体"
        if re.search(r"仿宋|fangsong", name, re.I):
            return "仿宋"
        if re.search(r"宋|song|serif|明|ming|书宋", name, re.I):
            return "宋体"
        return cjk_default
    if re.search(r"mono|code|courier|consol", name, re.I):
        return "Courier New"
    if re.search(r"serif|roman|garamond|georgia|baskerville|didot|bodoni|caslon|playfair|merriweather|lora", name, re.I) \
            and not re.search(r"sans", name, re.I):
        return "Times New Roman"
    return latin_default


# ---------------------------------------------------------------- 包
class Package:
    def __init__(self, path: str):
        self.path = path
        self.zf = zipfile.ZipFile(path)
        self.infos = self.zf.infolist()
        self.names = [i.filename for i in self.infos]
        self.nameset = set(self.names)
        self._xml: dict[str, etree._ElementTree] = {}
        self.dirty: set[str] = set()
        self.parse_errors: dict[str, str] = {}

    @staticmethod
    def is_xml(name: str) -> bool:
        return name.endswith(".xml") or name.endswith(".rels")

    def raw(self, name: str) -> bytes:
        return self.zf.read(name)

    def xml(self, name: str):
        if name not in self._xml:
            parser = etree.XMLParser(remove_blank_text=False, huge_tree=True, recover=False)
            try:
                self._xml[name] = etree.parse(io.BytesIO(self.raw(name)), parser)
            except etree.XMLSyntaxError as e:
                self.parse_errors[name] = str(e)
                self._xml[name] = etree.parse(io.BytesIO(self.raw(name)),
                                              etree.XMLParser(recover=True, huge_tree=True))
        return self._xml[name]

    def xml_parts(self):
        return [n for n in self.names if self.is_xml(n) and n.startswith("ppt/")]

    def mark(self, name: str):
        self.dirty.add(name)

    # -- relationships
    @staticmethod
    def rels_name(part: str) -> str:
        d, b = posixpath.split(part)
        return posixpath.join(d, "_rels", b + ".rels")

    def rels(self, part: str):
        if not hasattr(self, "_rels_cache"):
            self._rels_cache = {}
        if part in self._rels_cache:
            return self._rels_cache[part]
        out = self._rels_cache[part] = self._load_rels(part)
        return out

    def _load_rels(self, part: str):
        rn = self.rels_name(part)
        out = []
        if rn not in self.nameset:
            return out
        base = posixpath.dirname(part)
        for el in self.xml(rn).getroot():
            target = el.get("Target", "")
            mode = el.get("TargetMode", "")
            if mode == "External":
                resolved = target
            elif target.startswith("/"):
                resolved = target[1:]
            else:
                resolved = posixpath.normpath(posixpath.join(base, target))
            out.append({"id": el.get("Id"), "type": el.get("Type", "").rsplit("/", 1)[-1],
                        "target": resolved, "external": mode == "External", "el": el})
        return out

    def rel_target(self, part: str, rid: str):
        for r in self.rels(part):
            if r["id"] == rid:
                return r["target"]
        return None

    # -- structure
    def slides(self):
        """按放映顺序返回幻灯片 part 名。"""
        if getattr(self, "_slides", None) is not None:
            return list(self._slides)
        pres = "ppt/presentation.xml"
        root = self.xml(pres).getroot()
        out = []
        lst = root.find(q("p:sldIdLst"))
        if lst is None:
            return out
        for sid in lst:
            t = self.rel_target(pres, sid.get(q("r:id")))
            if t:
                out.append(t)
        self._slides = out
        return list(out)

    def label(self, part: str) -> str:
        if not hasattr(self, "_slide_no"):
            self._slide_no = {s: i + 1 for i, s in enumerate(self.slides())}
        if part in self._slide_no:
            return f"第{self._slide_no[part]}页"
        b = posixpath.basename(part)
        if "slideLayout" in part:
            return f"版式 {b}"
        if "slideMaster" in part:
            return f"母版 {b}"
        if "theme" in part:
            return f"主题 {b}"
        if "notesMaster" in part:
            return f"备注母版 {b}"
        if "notesSlide" in part:
            return "备注页"
        if part == "ppt/presentation.xml":
            return "全局默认样式"
        if "chart" in part:
            owner = self.owner_slide(part)
            return f"图表 {b}" + (f"（{owner}）" if owner else "")
        if "diagram" in part:
            owner = self.owner_slide(part)
            return f"SmartArt {b}" + (f"（{owner}）" if owner else "")
        return part

    def owner_slide(self, part: str):
        if not hasattr(self, "_owner"):
            self._owner = {}
            for i, s in enumerate(self.slides()):
                for r in self.rels(s):
                    self._owner.setdefault(r["target"], f"第{i + 1}页")
        return self._owner.get(part)

    def app_name(self) -> str:
        n = "docProps/app.xml"
        if n not in self.nameset:
            return ""
        el = self.xml(n).getroot().find(q("ep:Application"))
        return (el.text or "") if el is not None else ""

    def save(self, out_path: str):
        with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zout:
            order = sorted(self.infos, key=lambda i: 0 if i.filename == "[Content_Types].xml" else 1)
            for info in order:
                name = info.filename
                if name in self.dirty:
                    buf = io.BytesIO()
                    self._xml[name].write(buf, xml_declaration=True, encoding="UTF-8", standalone=True)
                    data = buf.getvalue()
                else:
                    data = self.raw(name)
                zi = zipfile.ZipInfo(name, date_time=info.date_time)
                zi.compress_type = zipfile.ZIP_DEFLATED if info.compress_type != zipfile.ZIP_STORED else zipfile.ZIP_STORED
                zi.external_attr = info.external_attr
                zout.writestr(zi, data)


# ---------------------------------------------------------------- 样式继承（解析字号）
TXSTYLE_FOR = {"title": "titleStyle", "ctrTitle": "titleStyle", "body": "bodyStyle", "subTitle": "bodyStyle",
               "obj": "bodyStyle", None: "bodyStyle"}


def _ph(sp):
    nv = None
    for child in sp:
        if child.tag.endswith("}nvSpPr") or child.tag.endswith("}nvPicPr") or child.tag.endswith("}nvGraphicFramePr"):
            nv = child
    if nv is None:
        return None
    nvpr = nv.find(q("p:nvPr"))
    if nvpr is None:
        return None
    return nvpr.find(q("p:ph"))


def _lvl_sz(lststyle, lvl):
    if lststyle is None:
        return None
    lp = lststyle.find(q(f"a:lvl{lvl}pPr"))
    if lp is None:
        return None
    d = lp.find(q("a:defRPr"))
    if d is not None and d.get("sz"):
        return int(d.get("sz"))
    return None


def _find_ph(tree_root, ph_type, ph_idx):
    """在版式/母版里找对应占位符：先按 idx，再按 type。"""
    cands = []
    for sp in tree_root.iter(q("p:sp")):
        ph = _ph(sp)
        if ph is None:
            continue
        cands.append((sp, ph.get("type", "obj"), ph.get("idx")))
    if ph_idx is not None:
        for sp, t, i in cands:
            if i == ph_idx:
                return sp
    want = ph_type or "obj"
    alias = {"ctrTitle": "title", "subTitle": "body", "obj": "body"}
    for sp, t, i in cands:
        if t == want:
            return sp
    for sp, t, i in cands:
        if alias.get(t, t) == alias.get(want, want):
            return sp
    return None


class StyleResolver:
    def __init__(self, pkg: Package):
        self.pkg = pkg

    def chain(self, slide_part):
        """返回 (layout_part, master_part)。"""
        layout = next((r["target"] for r in self.pkg.rels(slide_part) if r["type"] == "slideLayout"), None)
        master = None
        if layout:
            master = next((r["target"] for r in self.pkg.rels(layout) if r["type"] == "slideMaster"), None)
        elif "slideLayout" in slide_part:
            master = next((r["target"] for r in self.pkg.rels(slide_part) if r["type"] == "slideMaster"), None)
        return layout, master

    def lvl_chain(self, part, sp, lvl):
        """按优先级产出适用于该段落级别的 lvlNpPr 元素；最后产出 "END-PH"/"END" 标记是否走完。"""
        txbody = sp.find(q("p:txBody"))
        if txbody is not None:
            yield _lvl(txbody.find(q("a:lstStyle")), lvl)
        ph = _ph(sp)
        layout, master = self.chain(part)
        if ph is not None:
            ph_type, ph_idx = ph.get("type"), ph.get("idx")
            for holder in (layout, master):
                if not holder or holder == part:
                    continue
                hsp = _find_ph(self.pkg.xml(holder).getroot(), ph_type, ph_idx)
                if hsp is not None:
                    tb = hsp.find(q("p:txBody"))
                    if tb is not None:
                        yield _lvl(tb.find(q("a:lstStyle")), lvl)
            if master:
                txs = self.pkg.xml(master).getroot().find(q("p:txStyles"))
                if txs is not None:
                    yield _lvl(txs.find(q(f"p:{TXSTYLE_FOR.get(ph_type, 'otherStyle')}")), lvl)
            return
        if master:
            theme = next((r["target"] for r in self.pkg.rels(master) if r["type"] == "theme"), None)
            if theme:
                od = self.pkg.xml(theme).getroot().find(q("a:objectDefaults"))
                if od is not None:
                    for d in od:
                        yield _lvl(d.find(f".//{q('a:lstStyle')}"), lvl)
        yield _lvl(self.pkg.xml("ppt/presentation.xml").getroot().find(q("p:defaultTextStyle")), lvl)

    @staticmethod
    def para_lvl(para):
        ppr = para.find(q("a:pPr"))
        return int(ppr.get("lvl", "0")) + 1 if ppr is not None else 1

    def font_size(self, part, sp, para, run_rpr):
        """返回 (字号 百分之一磅, 是否解析到)。"""
        if run_rpr is not None and run_rpr.get("sz"):
            return int(run_rpr.get("sz")), True
        for lp in self.lvl_chain(part, sp, self.para_lvl(para)):
            if lp is None:
                continue
            d = lp.find(q("a:defRPr"))
            if d is not None and d.get("sz"):
                return int(d.get("sz")), True
        if _ph(sp) is not None:
            return None, False
        return 1800, True  # 规范默认 18pt

    def line_spacing(self, part, sp, para):
        """返回段落有效行距：("pct", 100000) / ("pts", 2400)。"""
        ppr = para.find(q("a:pPr"))
        cands = [ppr] if ppr is not None else []
        cands += list(self.lvl_chain(part, sp, self.para_lvl(para)))
        for lp in cands:
            if lp is None:
                continue
            ls = lp.find(q("a:lnSpc"))
            if ls is not None:
                pct, pts = ls.find(q("a:spcPct")), ls.find(q("a:spcPts"))
                if pct is not None:
                    return "pct", int(pct.get("val"))
                if pts is not None:
                    return "pts", int(pts.get("val"))
        return "pct", 100000


def _lvl(lststyle, lvl):
    if lststyle is None:
        return None
    return lststyle.find(q(f"a:lvl{lvl}pPr"))


def effective_latin(run, sp):
    """一段文字实际的西文字体：先看自己的 rPr，再看所在文本框的 lstStyle。返回 (字体名, 定义它的元素)。"""
    rpr = run.find(q("a:rPr"))
    if rpr is not None:
        for tag in ("a:sym", "a:latin"):
            el = rpr.find(q(tag))
            if el is not None and el.get("typeface") and not el.get("typeface").startswith("+"):
                return el.get("typeface"), el
    para = run.getparent()
    ppr = para.find(q("a:pPr")) if para is not None else None
    lvl = int(ppr.get("lvl", "0")) + 1 if ppr is not None else 1
    if sp is not None:
        tb = sp.find(q("p:txBody"))
        lst = tb.find(q("a:lstStyle")) if tb is not None else None
        lp = lst.find(q(f"a:lvl{lvl}pPr")) if lst is not None else None
        d = lp.find(q("a:defRPr")) if lp is not None else None
        if d is not None:
            el = d.find(q("a:latin"))
            if el is not None and el.get("typeface") and not el.get("typeface").startswith("+"):
                return el.get("typeface"), el
    return None, None


def iter_slide_runs(pkg):
    """产出 (part, 页码, run, 所在形状)。"""
    for i, part in enumerate(pkg.slides()):
        root = pkg.xml(part).getroot()
        for sp in root.iter(q("p:sp")):
            for run in sp.iter(q("a:r"), q("a:fld")):
                yield part, i + 1, run, sp
        for tc in root.iter(q("a:tc")):
            for run in tc.iter(q("a:r"), q("a:fld")):
                yield part, i + 1, run, None
