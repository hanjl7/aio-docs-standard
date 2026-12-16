# -*- coding: utf-8 -*-
"""Word 成品校验：按 tokens.yml 逐项核对页面、封面、修订记录、页眉页脚、标题、正文、表格、图与题注。

核对的是「有效格式」：run 上没写的属性沿段落样式、基样式、文档默认值逐级取。
所以用模板手工写的文档与脚本生成的文档按同一把尺子量。
"""
import os
import re

from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

from . import textrules
from .kit import STYLES
from .mdsrc import ERROR, HINT, valid_date, version_key
from .tokens import text_width_cm

H1 = re.compile(r"^(\d+)\. (\S.*)$")
H1_APPENDIX = re.compile(r"^附录([A-Z])  (\S.*)$")
H2 = re.compile(r"^(\d+|[A-Z])\.(\d+)\. (\S.*)$")
H3 = re.compile(r"^(\d+|[A-Z])\.(\d+)\.(\d+)\. (\S.*)$")
TABLE_CAP = re.compile(r"^表\s*(\d+)(\s*)(\S.*)$")
FIG_CAP = re.compile(r"^图\s*([\dA-Z]+)-(\d+)(\s*)(\S.*)$")
TABLE_REF = re.compile(r"表(\d+)")
FIG_REF = re.compile(r"图([\dA-Z]+-\d+)")
DOC_NO = re.compile(r"^[A-Z][A-Z0-9]*(?:-[A-Z0-9]+)+-\d{4}-\d{2}$")
FILE_NAME = re.compile(r"^(?:.+_)?(.+)_(V\d+\.\d+)\.docx$")
HAS_CJK = re.compile(r"[\u4e00-\u9fff]")
HAS_LATIN = re.compile(r"[A-Za-z0-9]")
SONG = {"宋体", "SimSun"}
BLACK = {None, "auto", "000000"}
STYLE_NAME = {k: v[0] for k, v in STYLES.items()}
LIST_STYLES = {STYLE_NAME["bullet"], STYLE_NAME["step"], "List Bullet", "List Number", "List Paragraph"}
THEME = "跟随主题字体"


def _attr(el, name):
    return None if el is None else el.get(qn(name))


def _on(el):
    """开关类属性（w:b、w:keepNext 等）：元素在且 val 不是 0 / false 即为开。"""
    if el is None:
        return None
    return el.get(qn("w:val")) not in ("0", "false")


class Fmt:
    """有效格式解析。"""

    def __init__(self, doc):
        self.doc = doc
        dd = doc.styles.element.find(qn("w:docDefaults"))
        self.def_rpr = dd.find(qn("w:rPrDefault")).find(qn("w:rPr")) if dd is not None and dd.find(
            qn("w:rPrDefault")) is not None else None
        self.def_ppr = dd.find(qn("w:pPrDefault")).find(qn("w:pPr")) if dd is not None and dd.find(
            qn("w:pPrDefault")) is not None else None

    @staticmethod
    def _chain(style):
        seen = set()
        while style is not None and style.style_id not in seen:
            seen.add(style.style_id)
            yield style.element
            style = style.base_style

    def _rprs(self, run, para):
        if run is not None:
            yield run._r.find(qn("w:rPr"))
            rstyle = run._r.find(qn("w:rPr"))
            rstyle = rstyle.find(qn("w:rStyle")) if rstyle is not None else None
            if rstyle is not None:
                try:
                    for el in self._chain(run.style):
                        yield el.find(qn("w:rPr"))
                except (KeyError, AttributeError):
                    pass
        for el in self._chain(para.style):
            yield el.find(qn("w:rPr"))
        yield self.def_rpr

    def _pprs(self, para):
        yield para._p.find(qn("w:pPr"))
        for el in self._chain(para.style):
            yield el.find(qn("w:pPr"))
        yield self.def_ppr

    def _first(self, sources, getter):
        for src in sources:
            if src is not None:
                v = getter(src)
                if v is not None:
                    return v
        return None

    def run(self, run, para):
        """一个 run 的有效字号、加粗、中西文字体与颜色。run 传 None 时取段落样式上的值。"""
        def font(attr, theme_attr):
            def get(rpr):
                rf = rpr.find(qn("w:rFonts"))
                if rf is None:
                    return None
                return rf.get(qn(attr)) or (THEME if rf.get(qn(theme_attr)) else None)
            return get

        def color(rpr):
            c = rpr.find(qn("w:color"))
            if c is None:
                return None
            theme = c.get(qn("w:themeColor"))
            if theme and theme not in ("text1", "dark1"):
                return "主题色"
            return (c.get(qn("w:val")) or "auto").upper().replace("AUTO", "auto")

        size = self._first(self._rprs(run, para), lambda r: _attr(r.find(qn("w:sz")), "w:val"))
        return {
            "size": int(size) / 2 if size else 10.0,
            "bold": bool(self._first(self._rprs(run, para), lambda r: _on(r.find(qn("w:b"))))),
            "ea": self._first(self._rprs(run, para), font("w:eastAsia", "w:eastAsiaTheme")),
            "latin": self._first(self._rprs(run, para), font("w:ascii", "w:asciiTheme")),
            "color": self._first(self._rprs(run, para), color) or "auto",
        }

    def para(self, para):
        """段落的有效对齐、段前段后、行距、缩进与分页属性。"""
        def spacing(attr):
            return lambda p: _attr(p.find(qn("w:spacing")), attr)

        def ind(attr):
            return lambda p: _attr(p.find(qn("w:ind")), attr)

        src = lambda: self._pprs(para)  # noqa: E731
        before, after = self._first(src(), spacing("w:before")), self._first(src(), spacing("w:after"))
        line, rule = self._first(src(), spacing("w:line")), self._first(src(), spacing("w:lineRule"))
        first, chars = self._first(src(), ind("w:firstLine")), self._first(src(), ind("w:firstLineChars"))
        return {
            "align": self._first(src(), lambda p: _attr(p.find(qn("w:jc")), "w:val")) or "left",
            "before": int(before) / 20 if before else 0.0,
            "after": int(after) / 20 if after else 0.0,
            "line": (int(line) / 240 if (rule or "auto") == "auto" else None) if line else 1.0,
            "first_pt": int(first) / 20 if first else 0.0,
            "first_chars": int(chars) / 100 if chars else 0.0,
            "page_break_before": bool(self._first(src(), lambda p: _on(p.find(qn("w:pageBreakBefore"))))),
        }


class Report:
    """同一类问题合并成一条：记条数与首处位置，免得一份文档刷出几百行。"""

    def __init__(self):
        self.items = {}

    def add(self, level, where, message):
        key = (level, message)
        if key in self.items:
            self.items[key][1] += 1
        else:
            self.items[key] = [where, 1]

    def findings(self):
        out = []
        for (level, message), (where, count) in self.items.items():
            out.append((level, where, message if count == 1 else "%s（共 %d 处，这是第一处）" % (message, count)))
        out.sort(key=lambda f: f[0] != ERROR)
        return out


def _text(p):
    return p.text.strip()


def _snip(text, n=14):
    text = " ".join(text.split())
    return "「%s」" % (text if len(text) <= n else text[:n] + "…")


def _has_drawing(p):
    return p._p.find(".//" + qn("w:drawing")) is not None


def _has_page_break(p):
    return any(br.get(qn("w:type")) == "page" for br in p._p.iter(qn("w:br")))


def _cm(emu):
    return int(emu) / 360000.0


def _near(a, b, tol=0.03):
    return a is not None and abs(a - b) <= tol


class Checker:
    def __init__(self, path, tokens, cfg):
        self.path, self.T, self.cfg = path, tokens, cfg
        self.doc = Document(path)
        self.fmt = Fmt(self.doc)
        self.rep = Report()
        self.text_w = text_width_cm(tokens)
        self.items = []
        for el in self.doc.element.body:
            if el.tag == qn("w:p"):
                self.items.append(Paragraph(el, self.doc))
            elif el.tag == qn("w:tbl"):
                self.items.append(Table(el, self.doc))
        self.body_start = next((i for i, it in enumerate(self.items)
                                if isinstance(it, Paragraph) and it.style.name == "Heading 1"), len(self.items))
        self.released = False
        self.cover_table = None
        self.doc_name = None
        self.version = None

    # ------------------------------------------------------------------ 通用

    def err(self, where, msg):
        self.rep.add(ERROR, where, msg)

    def hint(self, where, msg):
        self.rep.add(HINT, where, msg)

    def check_runs(self, para, where, size, bold=None, allow_color=None, what="文字"):
        """核对一个段落里各个 run 的字体、字号、颜色、加粗。等宽 run（行内代码）只查不带颜色。"""
        fonts = self.T["fonts"]
        for r in para.runs:
            text = r.text
            if not text.strip():
                continue
            f = self.fmt.run(r, para)
            mono = f["latin"] == fonts["mono"]
            if HAS_CJK.search(text) and f["ea"] not in SONG:
                self.err(where, "%s的中文字体应为%s，实际是%s" % (what, fonts["east_asia"], f["ea"] or "未指定"))
            if HAS_LATIN.search(text) and not mono and f["latin"] != fonts["latin"]:
                self.err(where, "%s的西文与数字字体应为 %s，实际是%s" % (what, fonts["latin"], f["latin"] or "未指定"))
            if not mono and size is not None and not _near(f["size"], size, 0.01):
                self.err(where, "%s字号应为 %g 磅，实际 %g 磅" % (what, size, f["size"]))
            if bold is not None and f["bold"] != bold and not mono:
                self.err(where, "%s%s加粗" % (what, "应" if bold else "不应"))
            if f["color"] not in BLACK and f["color"] != allow_color:
                self.err(where, "%s应为黑色，实际颜色 %s" % (what, f["color"]))

    # ------------------------------------------------------------------ 页面与页眉页脚

    def page(self):
        p = self.T["page"]
        for i, sec in enumerate(self.doc.sections):
            where = "页面设置" if len(self.doc.sections) == 1 else "第 %d 节的页面设置" % (i + 1)
            w, h = sec.page_width.cm, sec.page_height.cm
            if not (_near(w, p["width_cm"]) and _near(h, p["height_cm"])):
                if _near(w, p["height_cm"]) and _near(h, p["width_cm"]):
                    self.hint(where, "这一节是横向页。宽表优先拆表，确实放不下才单设横向页")
                    continue
                self.err(where, "纸张应为 A4 纵向 %g × %g cm，实际 %.2f × %.2f cm" % (
                    p["width_cm"], p["height_cm"], w, h))
                continue
            for name, value, want in (("上边距", sec.top_margin.cm, p["margin_top_cm"]),
                                      ("下边距", sec.bottom_margin.cm, p["margin_bottom_cm"]),
                                      ("左边距", sec.left_margin.cm, p["margin_left_cm"]),
                                      ("右边距", sec.right_margin.cm, p["margin_right_cm"]),
                                      ("页眉距边界", sec.header_distance.cm, p["header_distance_cm"]),
                                      ("页脚距边界", sec.footer_distance.cm, p["footer_distance_cm"])):
                if not _near(value, want):
                    self.err(where, "%s应为 %g cm，实际 %.2f cm" % (name, want, value))

    def header_footer(self):
        hf = self.T["header_footer"]
        sec = self.doc.sections[0]
        if not sec.different_first_page_header_footer:
            self.err("页眉页脚", "封面不带页眉页脚：页面设置里勾选「首页不同」")
        elif any(_text(p) for p in sec.first_page_header.paragraphs + sec.first_page_footer.paragraphs):
            self.err("页眉页脚", "封面不带页眉页脚，首页的页眉页脚要留空")
        heads = [p for p in sec.header.paragraphs if _text(p)]
        if not heads:
            self.err("页眉", "缺页眉。页眉写「系统短名  文档名」，居中")
        else:
            hp = heads[0]
            if self.doc_name and "".join(_text(hp).split()) != "".join(self.doc_name.split()):
                system, _, title = self.doc_name.rpartition(" ")
                self.err("页眉", "页眉应为「%s  %s」，实际是「%s」" % (system, title, _text(hp)))
            elif "  " not in hp.text:
                self.hint("页眉", "系统短名与文档名之间空两格")
            if self.fmt.para(hp)["align"] != "center":
                self.err("页眉", "页眉应居中")
            self.check_runs(hp, "页眉", hf["size"], what="页眉")
            bottom = hp._p.find(".//" + qn("w:pBdr"))
            bottom = bottom.find(qn("w:bottom")) if bottom is not None else None
            if bottom is None or bottom.get(qn("w:val")) in (None, "nil", "none"):
                self.err("页眉", "页眉下方应有一条 %g 磅的黑色细线" % hf["rule_pt"])
        foots = [p for p in sec.footer.paragraphs if _text(p) or p._p.find(".//" + qn("w:instrText")) is not None]
        if not foots:
            self.err("页脚", "缺页脚。页脚写「第 X 页 / 共 Y 页」，居中")
            return
        fp = foots[0]
        instr = " ".join(t.text or "" for t in fp._p.iter(qn("w:instrText")))
        simple = " ".join(f.get(qn("w:instr")) or "" for f in fp._p.iter(qn("w:fldSimple")))
        fields = (instr + " " + simple).upper()
        literal = "".join(t.text or "" for r in fp.runs for t in r._r.findall(qn("w:t")))
        if "NUMPAGES" not in fields or not re.search(r"(?<!NUM)PAGE", fields):
            self.err("页脚", "页脚的页码与总页数要用域（PAGE、NUMPAGES），不能手写数字")
        if not re.search(r"第\s.*页\s/\s共\s.*页", literal):
            self.err("页脚", "页脚格式应为「第 X 页 / 共 Y 页」，实际是「%s」" % " ".join(literal.split()))
        if self.fmt.para(fp)["align"] != "center":
            self.err("页脚", "页脚应居中")
        self.check_runs(fp, "页脚", hf["size"], what="页脚")

    # ------------------------------------------------------------------ 封面与前置部分

    def front(self):
        cv, rv = self.T["cover"], self.T["revisions"]
        front = self.items[:self.body_start]
        paras = [p for p in front if isinstance(p, Paragraph)]
        tables = [t for t in front if isinstance(t, Table)]

        def find(prefix):
            return next((p for p in paras if _text(p).startswith(prefix)), None)

        no = find("文档编号：")
        if no is None:
            self.err("封面", "封面右上角缺「文档编号：…」一行")
        else:
            value = _text(no).split("：", 1)[1].strip()
            if not DOC_NO.match(value):
                self.err("封面", "文档编号「%s」不合格式，应为 项目代号-类型代号-年份-两位序号" % value)
            if self.fmt.para(no)["align"] != "right":
                self.err("封面", "文档编号应右对齐")
            self.check_runs(no, "封面", cv["doc_no"]["size"], what="文档编号")
        sec = find("密级：")
        if sec is None:
            self.err("封面", "封面右上角缺「密级：…」一行")
        else:
            if self.fmt.para(sec)["align"] != "right":
                self.err("封面", "密级应右对齐")
            colors = {self.fmt.run(r, sec)["color"] for r in sec.runs if r.text.strip()}
            if colors != {self.T["colors"]["secrecy"]}:
                self.err("封面", "密级一行用红色 %s 加粗" % self.T["colors"]["secrecy"])
            self.check_runs(sec, "封面", cv["secrecy"]["size"], bold=True,
                            allow_color=self.T["colors"]["secrecy"], what="密级")

        # 信息表：两列，左列标签固定
        labels = cv["info_labels"]
        for t in tables:
            if len(t.columns) == 2 and [c.text.strip() for c in t.columns[0].cells] == labels:
                self.cover_table = t
                break
        if self.cover_table is None:
            self.err("封面", "封面下方缺信息表，左列依次为：%s" % "、".join(labels))
        else:
            info = {r.cells[0].text.strip(): r.cells[1].text.strip() for r in self.cover_table.rows}
            self.version = info["文档版本"]
            self.doc_name = re.sub(r"（[^（）]*）$", "", " ".join(info["文档名称"].split()))
            if not version_key(self.version):
                self.err("封面", "文档版本「%s」不合格式，应为 V主版本.次版本" % self.version)
            if not valid_date(info["编制日期"]):
                self.err("封面", "编制日期「%s」不合格式，应为 YYYY-MM-DD" % info["编制日期"])
            for label in ("文档名称", "文档类别", "委托方"):
                if not info[label]:
                    self.err("封面", "信息表的「%s」没有填" % label)
            self.table_borders(self.cover_table, "封面信息表")
            fill = self.T["colors"]["table_header_fill"]
            style_bold = self._style_first_row_bold(self.cover_table)
            for ri, row in enumerate(self.cover_table.rows):
                # 信息表没有表头行：只有左列灰底，全表不加粗（套了带表头格式的表格样式会把第一行整行染灰加粗）
                if self.cell_fill(row.cells[0], self.cover_table, ri == 0) != fill:
                    self.err("封面信息表", "左列标签格用浅灰底 %s" % fill)
                if self.cell_fill(row.cells[1], self.cover_table, ri == 0) not in (None, "FFFFFF"):
                    self.err("封面信息表", "信息表只有左列是灰底，右列内容格不加底色")
                if ri == 0 and style_bold:
                    self.err("封面信息表", "信息表的文字不加粗：不要给它套带表头格式的表格样式")
                for cell in row.cells:
                    for p in cell.paragraphs:
                        self.check_runs(p, "封面信息表", cv["info_size"], bold=False, what="封面信息表文字")

        # 居中四行：系统名、文档名、类别、版本
        head = paras[:paras.index(find("修订记录"))] if find("修订记录") in paras else paras
        centered = [p for p in head if _text(p) and self.fmt.para(p)["align"] == "center"]
        version_p = next((p for p in centered if version_key(_text(p))), None)
        category_p = next((p for p in centered if re.fullmatch(r"（.+）", _text(p))), None)
        titles = [p for p in centered if p is not version_p and p is not category_p]
        if len(titles) < 2:
            self.err("封面", "封面正中依次是系统名称、文档名称两行，居中加粗")
        else:
            self.check_runs(titles[0], "封面", cv["system"]["size"], bold=True, what="封面系统名称")
            self.check_runs(titles[1], "封面", cv["title"]["size"], bold=True, what="封面文档名称")
        if category_p is None:
            self.err("封面", "文档名称下面缺类别一行，如「（软件类）」")
        else:
            self.check_runs(category_p, "封面", cv["category"]["size"], what="封面类别")
        if version_p is None:
            self.err("封面", "类别下面缺版本号一行，如「V1.0」")
        else:
            self.check_runs(version_p, "封面", cv["version"]["size"], bold=True, what="封面版本号")
            if self.version and _text(version_p) != self.version:
                self.err("封面", "封面版本号 %s 与信息表里的 %s 不一致" % (_text(version_p), self.version))

        # 修订记录
        title = find(rv["title"])
        rev = next((t for t in tables if [c.text.strip() for c in t.rows[0].cells] == rv["header"]), None)
        if title is None or _text(title) != rv["title"]:
            self.err("修订记录", "封面之后缺「%s」页" % rv["title"])
        else:
            self.check_runs(title, "修订记录", self.T["front_title"]["size"], bold=True, what="「修订记录」标题")
            if self.fmt.para(title)["align"] != "center":
                self.err("修订记录", "「%s」标题应居中" % rv["title"])
        if rev is None:
            self.err("修订记录", "缺修订记录表，表头为：%s" % " | ".join(rv["header"]))
        else:
            last, rows = None, [[c.text.strip() for c in r.cells] for r in rev.rows[1:]]
            rows = [r for r in rows if any(r)]
            if not rows:
                self.err("修订记录", "修订记录至少要有一行")
            for r in rows:
                key = version_key(r[0])
                if key is None:
                    self.err("修订记录", "版本「%s」不合格式" % r[0])
                    continue
                if not valid_date(r[1]):
                    self.err("修订记录", "%s 的日期「%s」不合格式，应为 YYYY-MM-DD" % (r[0], r[1]))
                if not r[2] or not r[3]:
                    self.err("修订记录", "%s 的修订人与修订内容都要填" % r[0])
                if last is not None and key <= last:
                    self.err("修订记录", "修订记录按版本从旧到新排，%s 的位置不对" % r[0])
                last = key
            if rows and self.version and rows[-1][0] != self.version:
                self.err("修订记录", "封面版本是 %s，修订记录最后一行却是 %s" % (self.version, rows[-1][0]))
        status = find("文档状态：")
        if status is None:
            self.err("修订记录", "修订记录表下面缺「文档状态：」一行")
        else:
            marks = re.findall(r"([■□])\s*(\S+)", _text(status).split("：", 1)[1])
            if [m[1] for m in marks] != rv["statuses"]:
                self.err("修订记录", "文档状态依次列出：%s，前面各带一个方框" % "、".join(rv["statuses"]))
            elif [m[0] for m in marks].count("■") != 1:
                self.err("修订记录", "文档状态只能有一项涂成实心方框 ■")
            else:
                self.released = marks[0][0] == "■"

        # 目录
        toc_title = next((p for p in paras if re.sub(r"\s", "", _text(p)) == "目录"), None)
        has_toc = any("TOC" in (t.text or "") for p in paras for t in p._p.iter(qn("w:instrText")))
        if toc_title is None:
            self.err("目录", "修订记录之后缺「%s」页" % self.T["toc"]["title"])
        else:
            if _text(toc_title) != self.T["toc"]["title"]:
                self.hint("目录", "目录标题写成「%s」，两字之间空两格" % self.T["toc"]["title"])
            self.check_runs(toc_title, "目录", self.T["front_title"]["size"], bold=True, what="「目录」标题")
        if not has_toc:
            self.err("目录", "目录要用 Word 的目录域生成，不能手打")

    # ------------------------------------------------------------------ 表格

    def _table_style_el(self, tbl):
        try:
            return tbl.style.element if tbl.style is not None else None
        except (KeyError, AttributeError):
            return None

    @staticmethod
    def _first_row_on(tbl):
        """表格是否启用了样式里的「标题行」格式（tblLook 的 firstRow）。"""
        look = tbl._tbl.tblPr.find(qn("w:tblLook"))
        if look is None:
            return False
        flag = look.get(qn("w:firstRow"))
        if flag is not None:
            return flag in ("1", "true")
        try:
            return bool(int(look.get(qn("w:val")) or "0", 16) & 0x0020)
        except ValueError:
            return False

    def table_borders(self, tbl, where):
        tb = self.T["table"]
        borders = tbl._tbl.tblPr.find(qn("w:tblBorders"))
        if borders is None:
            st = self._table_style_el(tbl)
            pr = st.find(qn("w:tblPr")) if st is not None else None
            borders = pr.find(qn("w:tblBorders")) if pr is not None else None
        want = str(int(round(tb["border_pt"] * 8)))
        for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
            e = borders.find(qn("w:" + edge)) if borders is not None else None
            if e is None or e.get(qn("w:val")) != "single" or e.get(qn("w:sz")) != want or \
                    (e.get(qn("w:color")) or "auto").upper() not in ("AUTO", self.T["colors"]["table_border"]):
                self.err(where, "表格用 %g 磅黑色单线，外框与内部横竖线都要有" % tb["border_pt"])
                return

    def cell_fill(self, cell, tbl, first_row):
        tcpr = cell._tc.find(qn("w:tcPr"))
        s = tcpr.find(qn("w:shd")) if tcpr is not None else None
        if s is not None and (s.get(qn("w:fill")) or "auto").lower() != "auto":
            return s.get(qn("w:fill")).upper()
        st = self._table_style_el(tbl)
        if first_row and st is not None and self._first_row_on(tbl):
            for cond in st.findall(qn("w:tblStylePr")):
                if cond.get(qn("w:type")) == "firstRow":
                    s = cond.find(qn("w:tcPr") + "/" + qn("w:shd"))
                    if s is not None and s.get(qn("w:fill")):
                        return s.get(qn("w:fill")).upper()
        return None

    def _style_first_row_bold(self, tbl):
        st = self._table_style_el(tbl)
        if st is None or not self._first_row_on(tbl):
            return False
        for cond in st.findall(qn("w:tblStylePr")):
            if cond.get(qn("w:type")) == "firstRow":
                return bool(_on(cond.find(qn("w:rPr") + "/" + qn("w:b"))))
        return False

    def data_table(self, tbl, where):
        tb, colors = self.T["table"], self.T["colors"]
        self.table_borders(tbl, where)
        grid = tbl._tbl.find(qn("w:tblGrid"))
        if grid is not None:
            width = sum(int(g.get(qn("w:w")) or 0) for g in grid.findall(qn("w:gridCol"))) / 567.0
            if width > self.text_w + 0.1:
                self.err(where, "表格宽 %.1f cm，超出版心宽 %g cm" % (width, self.text_w))
        style_bold = self._style_first_row_bold(tbl)
        for ri, row in enumerate(tbl.rows):
            seen = set()
            for cell in row.cells:
                if id(cell._tc) in seen:
                    continue
                seen.add(id(cell._tc))
                if ri == 0 and self.cell_fill(cell, tbl, True) != colors["table_header_fill"]:
                    self.err(where, "表头行用浅灰底 %s" % colors["table_header_fill"])
                for p in cell.paragraphs:
                    if not _text(p):
                        continue
                    if ri == 0:
                        if not style_bold:
                            self.check_runs(p, where, tb["size"], bold=True, what="表头")
                        else:
                            self.check_runs(p, where, tb["size"], what="表头")
                        if self.fmt.para(p)["align"] != "center" and not style_bold:
                            self.err(where, "表头文字居中")
                    else:
                        self.check_runs(p, where, tb["size"], what="表格文字")

    # ------------------------------------------------------------------ 正文

    def body(self):
        T = self.T
        body_size, levels = T["body"]["size"], T["headings"]["levels"]
        note_fill = T["colors"]["shade_fill"]
        items = self.items
        state = {"number": 0, "appendix": 0, "chapter": None, "section": 0, "sub": 0}
        where = "正文"
        table_no = 0
        fig_no = {}
        table_caps, fig_caps, mentions = [], [], []
        texts = []
        captions_used = set()

        def next_para(i):
            for j in range(i + 1, len(items)):
                it = items[j]
                if isinstance(it, Table):
                    return None, j
                if _text(it) or _has_drawing(it):
                    return it, j
            return None, len(items)

        def prev_para(i):
            for j in range(i - 1, -1, -1):
                it = items[j]
                if isinstance(it, Table):
                    return None
                if _text(it) or _has_drawing(it):
                    return it
            return None

        def check_caption(p, where, kind):
            if self.fmt.para(p)["align"] != "center":
                self.err(where, "%s题应居中" % kind)
            self.check_runs(p, where, T["table"]["caption_size"], bold=False, what="%s题" % kind)

        for i, it in enumerate(items):
            if isinstance(it, Table):
                if it is self.cover_table:
                    continue
                table_no += 1
                twhere = "第 %d 张表（%s）" % (table_no, where if i >= self.body_start else "修订记录")
                self.data_table(it, twhere)
                nxt, j = next_para(i)
                m = TABLE_CAP.match(_text(nxt)) if nxt is not None else None
                if m is None:
                    prev = prev_para(i)
                    if prev is not None and TABLE_CAP.match(_text(prev)) and id(prev._p) not in captions_used:
                        captions_used.add(id(prev._p))
                        self.err(twhere, "表题要放在表格下方")
                    else:
                        self.err(twhere, "表格下方缺表题，格式「表%d  表题」" % table_no)
                    continue
                captions_used.add(id(nxt._p))
                if int(m.group(1)) != table_no:
                    self.err(twhere, "表号应为 表%d，实际是 表%s（表号全文连续，表1 是修订记录）" % (table_no, m.group(1)))
                if m.group(2) != "  " or _text(nxt).startswith("表 "):
                    self.hint(twhere, "表号与表题之间空两格，「表」与数字之间不空：表%d  %s" % (table_no, m.group(3)))
                check_caption(nxt, twhere, "表")
                table_caps.append(int(m.group(1)))
                continue
            p = it
            text = _text(p)
            if i < self.body_start:
                continue
            style = p.style.name
            if style.startswith("Heading"):
                level = int(style[-1]) if style[-1].isdigit() else 9
                where = "标题「%s」" % text[:20]
                self.heading(p, level, text, state, levels, i)
                texts.append((where, text, False))
                continue
            if _has_drawing(p):
                chapter = state["chapter"] or "?"
                fig_no[chapter] = fig_no.get(chapter, 0) + 1
                fwhere = "图%s-%d（%s）" % (chapter, fig_no[chapter], where)
                for ext in p._p.iter(qn("wp:extent")):
                    if _cm(ext.get("cx")) > self.text_w + 0.1:
                        self.err(fwhere, "图片宽 %.1f cm，超出版心宽 %g cm" % (_cm(ext.get("cx")), self.text_w))
                if self.fmt.para(p)["align"] != "center":
                    self.err(fwhere, "图片应居中")
                nxt, j = next_para(i)
                m = FIG_CAP.match(_text(nxt)) if nxt is not None and not _has_drawing(nxt) else None
                if m is None:
                    self.err(fwhere, "图片下方缺图题，格式「图%s-%d  图题」" % (chapter, fig_no[chapter]))
                    continue
                captions_used.add(id(nxt._p))
                got = "%s-%s" % (m.group(1), m.group(2))
                if got != "%s-%d" % (chapter, fig_no[chapter]):
                    self.err(fwhere, "图号应为 图%s-%d，实际是 图%s（图号按章编）" % (chapter, fig_no[chapter], got))
                if m.group(3) != "  " or _text(nxt).startswith("图 "):
                    self.hint(fwhere, "图号与图题之间空两格，「图」与数字之间不空")
                check_caption(nxt, fwhere, "图")
                fig_caps.append(got)
                continue
            if not text:
                continue
            if id(p._p) in captions_used:
                continue
            pwhere = "%s之下 %s" % (where, _snip(text))
            if (TABLE_CAP.match(text) or FIG_CAP.match(text)) and len(text) < 50 and "。" not in text \
                    and self.fmt.para(p)["align"] == "center":
                kind = "表" if text.startswith("表") else "图"
                self.err(pwhere, "这条%s题上方没有紧挨着的%s" % (kind, "表格" if kind == "表" else "图片"))
                continue
            f = self.fmt.para(p)
            ppr = p._p.find(qn("w:pPr"))
            shade = None
            for el in [ppr] + [s.find(qn("w:pPr")) for s in Fmt._chain(p.style)]:
                s = el.find(qn("w:shd")) if el is not None else None
                if s is not None:
                    shade = (s.get(qn("w:fill")) or "").upper()
                    break
            runs = [r for r in p.runs if r.text.strip()]
            mono = bool(runs) and all(self.fmt.run(r, p)["latin"] == T["fonts"]["mono"] for r in runs)
            if style == STYLE_NAME["code"] or (mono and shade):
                for r in runs:
                    fr = self.fmt.run(r, p)
                    if not _near(fr["size"], T["code"]["size"], 0.01):
                        self.err(pwhere, "代码块字号应为 %g 磅，实际 %g 磅" % (T["code"]["size"], fr["size"]))
                if shade != note_fill:
                    self.err(pwhere, "代码块用浅灰底 %s" % note_fill)
                continue
            # 等宽的行内文字是原文示例，不当成正文里的引用，也不查文字规则
            prose = "".join(r.text for r in p.runs
                            if self.fmt.run(r, p)["latin"] != T["fonts"]["mono"]) if p.runs else text
            texts.append((pwhere, prose, mono))
            mentions.append(prose)
            if style == STYLE_NAME["note"] or (shade and shade != "AUTO"):
                label = text.split("：", 1)[0]
                if label not in T["note"]["labels"]:
                    self.err(pwhere, "提示框以「%s：」开头" % "：」或「".join(T["note"]["labels"]))
                if shade != note_fill:
                    self.err(pwhere, "提示框用浅灰底 %s" % note_fill)
                self.check_runs(p, pwhere, T["note"]["size"], what="提示框")
                continue
            is_list = style in LIST_STYLES or p._p.find(".//" + qn("w:numPr")) is not None \
                or re.match(r"^(%s|\d+\.)\t" % re.escape(T["list"]["bullet_char"]), p.text)
            self.check_runs(p, pwhere, body_size, what="列表" if is_list else "正文")
            if is_list:
                continue
            if f["line"] is None or not _near(f["line"], T["body"]["line_spacing"], 0.01):
                self.hint(pwhere, "正文行距应为 %g 倍" % T["body"]["line_spacing"])
            want = T["body"]["first_line_chars"]
            if not (_near(f["first_chars"], want, 0.01) or _near(f["first_pt"], want * body_size, 3.1)):
                self.hint(pwhere, "正文段落首行缩进 %d 个字" % want)

        self.cross_refs(mentions, table_caps, fig_caps)
        return texts

    def heading(self, p, level, text, state, levels, index):
        where = "标题「%s」" % text[:20]
        if level > 3:
            self.err(where, "正文标题最多三级，这里用了「标题 %d」。更细的内容用列表或加粗的段首语" % level)
            return
        want = levels[level]
        self.check_runs(p, where, want["size"], bold=self.T["headings"]["bold"], what="%s级标题" % "一二三"[level - 1])
        if level == 1:
            a, m = H1_APPENDIX.match(text), H1.match(text)
            if a:
                expected = chr(ord("A") + state["appendix"])
                if a.group(1) != expected:
                    self.err(where, "附录编号应为 %s" % expected)
                state.update(appendix=ord(a.group(1)) - ord("A") + 1, chapter=a.group(1), section=0, sub=0)
            elif m:
                if int(m.group(1)) != state["number"] + 1:
                    self.err(where, "章编号应为 %d" % (state["number"] + 1))
                state.update(number=int(m.group(1)), chapter=m.group(1), section=0, sub=0)
            else:
                # 编号写法不对时仍记下章号，免得后面每个标题都连带报错
                lead = re.match(r"^(\d+)", text)
                number = int(lead.group(1)) if lead else state["number"] + 1
                state.update(number=number, chapter=str(number), section=0, sub=0)
                self.err(where, "一级标题写成「1. 标题」（编号、点、一个空格），附录写成「附录A  标题」")
            if self.T["headings"]["chapter_new_page"] and index > self.body_start:
                prev = next((x for x in reversed(self.items[:index]) if isinstance(x, Table) or _text(x)
                             or _has_page_break(x) or _has_drawing(x)), None)
                broke = isinstance(prev, Paragraph) and _has_page_break(prev) and not _text(prev)
                if not (self.fmt.para(p)["page_break_before"] or broke):
                    self.hint(where, "每章另起一页")
            return
        if state["chapter"] is None:
            self.err(where, "正文第一个标题要是一级标题")
            return
        if level == 2:
            m, loose = H2.match(text), re.match(r"^(\d+|[A-Z])\.(\d+)", text)
            want_no = "%s.%d." % (state["chapter"], state["section"] + 1)
            if not m:
                self.err(where, "二级标题写成「%s 标题」（编号以点结尾，后跟一个空格）" % want_no)
            elif "%s.%s." % (m.group(1), m.group(2)) != want_no:
                self.err(where, "二级标题编号应为 %s" % want_no)
            state.update(section=int(loose.group(2)) if loose else state["section"] + 1, sub=0)
            return
        m, loose = H3.match(text), re.match(r"^(\d+|[A-Z])\.(\d+)\.(\d+)", text)
        if state["section"] == 0:
            self.err(where, "三级标题前面缺二级标题")
        want_no = "%s.%d.%d." % (state["chapter"], state["section"], state["sub"] + 1)
        if not m:
            self.err(where, "三级标题写成「%s 标题」（编号以点结尾，后跟一个空格）" % want_no)
        elif "%s.%s.%s." % (m.group(1), m.group(2), m.group(3)) != want_no:
            self.err(where, "三级标题编号应为 %s" % want_no)
        state["sub"] = int(loose.group(3)) if loose else state["sub"] + 1

    def cross_refs(self, mentions, table_caps, fig_caps):
        joined = "\n".join(mentions)
        cited_t = {int(x) for x in TABLE_REF.findall(joined)}
        cited_f = set(FIG_REF.findall(joined))
        for n in sorted(cited_t - set(table_caps)):
            if n > 1:
                self.err("正文", "正文提到 表%d，文中没有这张表" % n)
        for n in sorted(cited_f - set(fig_caps)):
            self.err("正文", "正文提到 图%s，文中没有这张图" % n)
        for n in table_caps:
            if n > 1 and n not in cited_t:
                self.hint("表%d" % n, "表%d 没有在正文里提到，每张表至少引用一次" % n)
        for n in fig_caps:
            if n not in cited_f:
                self.hint("图%s" % n, "图%s 没有在正文里提到，每张图至少引用一次" % n)

    # ------------------------------------------------------------------ 其余

    def text_rules(self, texts):
        for where, text, mono in texts:
            if mono:
                continue
            for level, msg in textrules.scan(text, self.cfg["forbidden_words"], self.released):
                self.rep.add(level, where, msg)

    def misc(self):
        body = self.doc.element.body
        if body.find(".//" + qn("w:ins")) is not None or body.find(".//" + qn("w:del")) is not None:
            self.hint("全文", "文档里有没接受的修订痕迹，定稿交付前接受或拒绝全部修订")
        name = os.path.basename(self.path)
        m = FILE_NAME.match(name)
        if not m:
            self.hint("文件名", "成品文件名写成「项目代号_文档名_V版本.docx」")
        elif self.version and m.group(2) != self.version:
            self.err("文件名", "文件名里的版本 %s 与封面的 %s 不一致" % (m.group(2), self.version))
        if not any(isinstance(x, Paragraph) and x.style.name == "Heading 1" for x in self.items):
            self.err("正文", "正文没有用「标题 1」样式的章标题，目录与编号都无从核对")

    def run(self):
        self.page()
        self.front()
        self.header_footer()
        texts = self.body()
        self.text_rules(texts)
        self.misc()
        return self.rep.findings()


def check(path, tokens, cfg):
    """返回 [(级别, 位置, 说明)]，错误排在前面。"""
    return Checker(path, tokens, cfg).run()
