# -*- coding: utf-8 -*-
"""Word 版式工具：按 tokens.yml 建样式，输出封面、修订记录、目录、正文各类段落、表格与图。

每个段落都套命名样式，字符级的直接格式只有加粗与等宽两种。这样生成的文档与
手工用模板写的文档共用同一套样式定义，接着在 Word 里改也不会走样。
"""
import datetime
import os
import re

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH as AL
from docx.enum.text import WD_LINE_SPACING as LS
from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.image.image import Image
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

from .tokens import text_width_cm

# 样式键 → (Word 里显示的样式名, 样式 ID)。校验脚本按样式名认段落的角色。
STYLES = {
    "body": ("正文段落", "StdBody"),
    "bullet": ("列表要点", "StdBullet"),
    "step": ("列表步骤", "StdStep"),
    "table_text": ("表格文字", "StdTableText"),
    "table_head": ("表头文字", "StdTableHead"),
    "caption": ("图表题注", "StdCaption"),
    "figure": ("图片段落", "StdFigure"),
    "note": ("提示框", "StdNote"),
    "code": ("代码块", "StdCode"),
    "cover_no": ("封面编号", "StdCoverNo"),
    "cover_secrecy": ("封面密级", "StdCoverSecrecy"),
    "cover_system": ("封面系统名", "StdCoverSystem"),
    "cover_title": ("封面文档名", "StdCoverTitle"),
    "cover_category": ("封面类别", "StdCoverCategory"),
    "cover_version": ("封面版本", "StdCoverVersion"),
    "cover_cell": ("封面信息表", "StdCoverCell"),
    "front_title": ("前置标题", "StdFrontTitle"),
    "status": ("文档状态", "StdStatus"),
}
TABLE_STYLE = ("规范表格", "StdTable")

INLINE = re.compile(r"(\*\*.+?\*\*|`[^`]+`|\[[^\]]+\]\([^)]*\))")
LINK = re.compile(r"^\[([^\]]+)\]\([^)]*\)$")

# 属性元素在 pPr / tcPr / tblPr 里有固定先后（OOXML 规范），排错了 Word 会报文件损坏；
# 插入时放到第一个已存在的「后继」元素前面，没有后继才追加到末尾。
PPR_AFTER_SHD = ("w:tabs", "w:suppressAutoHyphens", "w:kinsoku", "w:wordWrap", "w:overflowPunct",
                 "w:topLinePunct", "w:autoSpaceDE", "w:autoSpaceDN", "w:bidi", "w:adjustRightInd",
                 "w:snapToGrid", "w:spacing", "w:ind", "w:contextualSpacing", "w:mirrorIndents",
                 "w:suppressOverlap", "w:jc", "w:textDirection", "w:textAlignment", "w:textboxTightWrap",
                 "w:outlineLvl", "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr", "w:pPrChange")
PPR_AFTER_PBDR = ("w:shd",) + PPR_AFTER_SHD
TCPR_AFTER_SHD = ("w:noWrap", "w:tcMar", "w:textDirection", "w:tcFitText", "w:vAlign", "w:hideMark")
TBLPR_AFTER_BORDERS = ("w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook", "w:tblCaption", "w:tblDescription")
SETTINGS_AFTER_UPDATE_FIELDS = ("w:hdrShapeDefaults", "w:footnotePr", "w:endnotePr", "w:compat", "w:docVars",
                                "w:rsids", "m:mathPr", "w:attachedSchema", "w:themeFontLang",
                                "w:clrSchemeMapping", "w:doNotIncludeSubdocsInStats",
                                "w:doNotAutoCompressPictures", "w:forceUpgrade", "w:captions",
                                "w:readModeInkLockDown", "w:smartTagType", "w:schemaLibrary",
                                "w:shapeDefaults", "w:doNotEmbedSmartTags", "w:decimalSymbol", "w:listSeparator")
ALIGN = {"l": AL.LEFT, "c": AL.CENTER, "r": AL.RIGHT, "j": AL.JUSTIFY}


def insert_ordered(parent, el, successors):
    for tag in successors:
        found = parent.find(qn(tag))
        if found is not None:
            found.addprevious(el)
            return el
    parent.append(el)
    return el


def rgb(hex6):
    return RGBColor(int(hex6[0:2], 16), int(hex6[2:4], 16), int(hex6[4:6], 16))


def set_fonts(el, latin, east_asia):
    """给 run 或样式写死中西文字体，去掉主题字体引用。"""
    rpr = el.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        if rf.get(qn(a)) is not None:
            del rf.attrib[qn(a)]
    rf.set(qn("w:ascii"), latin)
    rf.set(qn("w:hAnsi"), latin)
    rf.set(qn("w:eastAsia"), east_asia)
    rf.set(qn("w:cs"), latin)


def shd(fill):
    return parse_xml(r'<w:shd %s w:val="clear" w:color="auto" w:fill="%s"/>' % (nsdecls("w"), fill))


def image_size_cm(path, tokens, width_cm=None, max_width_cm=None):
    """图片排版宽度：没指定时按 assumed_dpi 折算，不超过版心宽；排出来太高时按高度再缩。"""
    img = Image.from_file(path)
    f = tokens["figure"]
    limit = max_width_cm or text_width_cm(tokens)
    width = width_cm if width_cm else min(limit, img.px_width * 2.54 / f["assumed_dpi"])
    width = min(width, limit)
    if width * img.px_height / img.px_width > f["max_height_cm"]:
        width = f["max_height_cm"] * img.px_width / img.px_height
    return round(width, 2)


class Kit:
    """一份 Word 文档的版式工具。用法：Kit(tokens, 页眉文字) 之后依次调各个块。"""

    def __init__(self, tokens, header_text, properties=None):
        self.T = tokens
        self.text_w = text_width_cm(tokens)
        self.doc = Document()
        self._bookmark_id = 0
        self._setup_styles()
        self._tidy_styles()
        sec = self.doc.sections[0]
        self._page_setup(sec)
        self._header_footer(sec, header_text)
        self._properties(properties or {})

    # ------------------------------------------------------------------ 样式

    def _para_style(self, key, base="Normal"):
        name, style_id = STYLES[key]
        s = self.doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        s.element.set(qn("w:styleId"), style_id)
        s.base_style = self.doc.styles[base]
        s.quick_style = True
        return s

    def _fmt(self, style, size=None, bold=None, color=None, align=None, before=None, after=None,
             line=None, first_chars=None, left_cm=None, right_cm=None, hanging_cm=None,
             keep_next=None, fill=None, mono=False):
        f, pf = style.font, style.paragraph_format
        fonts = self.T["fonts"]
        set_fonts(style.element, fonts["mono"] if mono else fonts["latin"], fonts["east_asia"])
        if size is not None:
            f.size = Pt(size)
        if bold is not None:
            f.bold = bold
        f.italic = False
        f.color.rgb = rgb(color or self.T["colors"]["text"])
        if align is not None:
            pf.alignment = align
        if before is not None:
            pf.space_before = Pt(before)
        if after is not None:
            pf.space_after = Pt(after)
        if line == 1:
            pf.line_spacing_rule = LS.SINGLE
        elif line == 1.5:
            pf.line_spacing_rule = LS.ONE_POINT_FIVE
        elif line is not None:
            pf.line_spacing = line
        if left_cm is not None:
            pf.left_indent = Cm(left_cm)
        if right_cm is not None:
            pf.right_indent = Cm(right_cm)
        if hanging_cm is not None:
            pf.first_line_indent = Cm(-hanging_cm)
        if first_chars:
            pf.first_line_indent = Pt(size * first_chars)
            ind = style.element.get_or_add_pPr().find(qn("w:ind"))
            ind.set(qn("w:firstLineChars"), str(first_chars * 100))
        if keep_next is not None:
            pf.keep_with_next = keep_next
        if fill:
            insert_ordered(style.element.get_or_add_pPr(), shd(fill), PPR_AFTER_SHD)

    def _setup_styles(self):
        T, doc = self.T, self.doc
        body, colors = T["body"], T["colors"]

        # 文档默认语言：东亚文字按简体中文断行与标点压缩
        rpr_default = doc.styles.element.find(qn("w:docDefaults")).find(qn("w:rPrDefault")).find(qn("w:rPr"))
        lang = rpr_default.find(qn("w:lang"))
        if lang is None:
            lang = OxmlElement("w:lang")
            rpr_default.append(lang)
        lang.set(qn("w:val"), "en-US")
        lang.set(qn("w:eastAsia"), "zh-CN")

        normal = doc.styles["Normal"]
        self._fmt(normal, size=body["size"], before=0, after=0, line=body["line_spacing"])

        for lvl, h in T["headings"]["levels"].items():
            s = doc.styles["Heading %d" % lvl]
            self._fmt(s, size=h["size"], bold=T["headings"]["bold"], before=h["space_before"],
                      after=h["space_after"], line=T["headings"]["line_spacing"], keep_next=True)
            s.paragraph_format.keep_together = True
            # 每章另起一页靠章前的分页符实现，样式本身不带「段前分页」：
            # 两种做法在页首留白上的排版结果不同，这里与既有成品保持同一种
            s.paragraph_format.page_break_before = False

        self._fmt(self._para_style("body"), size=body["size"], align=AL.JUSTIFY, before=body["space_before"],
                  after=body["space_after"], first_chars=body["first_line_chars"])

        ls = T["list"]
        self._fmt(self._para_style("bullet"), size=body["size"], align=AL.JUSTIFY, before=ls["space_before"],
                  after=ls["space_after"], left_cm=ls["indent_left_cm"], hanging_cm=ls["bullet_hang_cm"])
        self._fmt(self._para_style("step"), size=body["size"], align=AL.JUSTIFY, before=ls["space_before"],
                  after=ls["space_after"], left_cm=ls["indent_left_cm"], hanging_cm=ls["step_hang_cm"])
        for key in ("bullet", "step"):
            doc.styles[STYLES[key][0]].paragraph_format.tab_stops.add_tab_stop(Cm(ls["indent_left_cm"]))

        tb = T["table"]
        self._fmt(self._para_style("table_text"), size=tb["size"], align=AL.LEFT, before=tb["cell_space"],
                  after=tb["cell_space"], line=tb["line_spacing"])
        self._fmt(self._para_style("table_head", base=STYLES["table_text"][0]), size=tb["size"], bold=True,
                  align=AL.CENTER)
        self._fmt(self._para_style("caption"), size=tb["caption_size"], align=AL.CENTER,
                  before=tb["caption_space_before"], after=tb["caption_space_after"], line=1)
        self._fmt(self._para_style("figure"), size=body["size"], align=AL.CENTER,
                  before=T["figure"]["space_before"], after=0, line=1, keep_next=True)

        nt = T["note"]
        self._fmt(self._para_style("note"), size=nt["size"], align=AL.JUSTIFY, before=nt["space_before"],
                  after=nt["space_after"], line=1, left_cm=nt["indent_left_cm"], right_cm=nt["indent_right_cm"],
                  fill=colors["shade_fill"])
        cd = T["code"]
        self._fmt(self._para_style("code"), size=cd["size"], align=AL.LEFT, before=0, after=0, line=1,
                  left_cm=cd["indent_left_cm"], right_cm=cd["indent_right_cm"], fill=colors["shade_fill"],
                  mono=True)

        cv = T["cover"]
        self._fmt(self._para_style("cover_no"), size=cv["doc_no"]["size"], align=AL.RIGHT,
                  after=cv["doc_no"]["space_after"])
        self._fmt(self._para_style("cover_secrecy"), size=cv["secrecy"]["size"], bold=True,
                  color=colors["secrecy"], align=AL.RIGHT, after=cv["secrecy"]["space_after"])
        self._fmt(self._para_style("cover_system"), size=cv["system"]["size"], bold=True, align=AL.CENTER,
                  before=cv["system"]["space_before"], after=cv["system"]["space_after"])
        self._fmt(self._para_style("cover_title"), size=cv["title"]["size"], bold=True, align=AL.CENTER,
                  after=cv["title"]["space_after"])
        self._fmt(self._para_style("cover_category"), size=cv["category"]["size"], align=AL.CENTER,
                  after=cv["category"]["space_after"])
        self._fmt(self._para_style("cover_version"), size=cv["version"]["size"], bold=True, align=AL.CENTER,
                  after=cv["version"]["space_after"])
        self._fmt(self._para_style("cover_cell"), size=cv["info_size"], align=AL.JUSTIFY,
                  before=cv["info_cell_space"], after=cv["info_cell_space"], line=cv["info_line_spacing"])

        ft = T["front_title"]
        self._fmt(self._para_style("front_title"), size=ft["size"], bold=True, align=AL.CENTER,
                  before=ft["space_before"], after=ft["space_after"], keep_next=True)
        rv = T["revisions"]
        self._fmt(self._para_style("status"), size=rv["status_size"], before=rv["status_space_before"], after=0)

        # 目录各级：与 Word 内置目录样式同一 ID、不标自定义，Word 更新目录时按内置样式套用
        toc = T["toc"]
        for lvl in (1, 2, 3):
            try:
                s = doc.styles["toc %d" % lvl]
            except KeyError:
                s = doc.styles.add_style("toc %d" % lvl, WD_STYLE_TYPE.PARAGRAPH)
                s.base_style = normal
            s.element.set(qn("w:styleId"), "TOC%d" % lvl)
            s.element.attrib.pop(qn("w:customStyle"), None)
            self._fmt(s, size=toc["size"], bold=(lvl == 1), line=toc["line_spacing"],
                      before=toc["level1_space_before"] if lvl == 1 else 0,
                      after=toc["level1_space_after"] if lvl == 1 else 0,
                      left_cm=toc["indent_cm"][lvl - 1])
            s.paragraph_format.tab_stops.add_tab_stop(Cm(self.text_w), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)

        hf = T["header_footer"]
        for name, after in (("Header", hf["header_space_after"]), ("Footer", 0)):
            self._fmt(doc.styles[name], size=hf["size"], align=AL.CENTER, before=0, after=after, line=1)
        self._table_style()

    def _tidy_styles(self):
        """样式库里只留规范用得到的样式，其余内置样式收起来（用到时 Word 会自动显示），
        免得手工编写时误用。"""
        keep = {v[0] for v in STYLES.values()} | {TABLE_STYLE[0], "Normal", "Heading 1", "Heading 2", "Heading 3",
                                                  "toc 1", "toc 2", "toc 3", "Header", "Footer",
                                                  "Default Paragraph Font", "Normal Table", "No List"}
        for style in self.doc.styles:
            if style.name in keep:
                continue
            style.quick_style = False
            style.hidden = True
            style.unhide_when_used = True
        latent = self.doc.styles.element.find(qn("w:latentStyles"))
        if latent is not None:
            keep_latent = {"Normal", "heading 1", "heading 2", "heading 3", "toc 1", "toc 2", "toc 3",
                           "header", "footer", "Default Paragraph Font", "Normal Table", "No List"}
            for exc in latent.findall(qn("w:lsdException")):
                if exc.get(qn("w:name")) not in keep_latent:
                    exc.set(qn("w:qFormat"), "0")
                    exc.set(qn("w:semiHidden"), "1")
                    exc.set(qn("w:unhideWhenUsed"), "1")

    def _table_style(self):
        """表格样式「规范表格」：手工插入的表套上它就有框线与灰底表头。"""
        T = self.T
        tb, colors, fonts = T["table"], T["colors"], T["fonts"]
        sz8 = int(round(tb["border_pt"] * 8))
        edges = "".join('<w:%s w:val="single" w:sz="%d" w:space="0" w:color="%s"/>' % (e, sz8, colors["table_border"])
                        for e in ("top", "left", "bottom", "right", "insideH", "insideV"))
        half = int(round(tb["size"] * 2))
        xml = (
            '<w:style %s w:type="table" w:customStyle="1" w:styleId="%s">'
            '<w:name w:val="%s"/><w:basedOn w:val="TableNormal"/><w:uiPriority w:val="59"/><w:qFormat/>'
            '<w:pPr><w:spacing w:before="%d" w:after="%d" w:line="%d" w:lineRule="auto"/></w:pPr>'
            '<w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s" w:eastAsia="%s" w:cs="%s"/>'
            '<w:sz w:val="%d"/><w:szCs w:val="%d"/></w:rPr>'
            '<w:tblPr><w:jc w:val="center"/><w:tblBorders>%s</w:tblBorders></w:tblPr>'
            '<w:tcPr><w:vAlign w:val="center"/></w:tcPr>'
            '<w:tblStylePr w:type="firstRow"><w:pPr><w:jc w:val="center"/></w:pPr>'
            '<w:rPr><w:b/><w:bCs/></w:rPr>'
            '<w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="%s"/></w:tcPr></w:tblStylePr>'
            '</w:style>'
        ) % (nsdecls("w"), TABLE_STYLE[1], TABLE_STYLE[0], int(tb["cell_space"] * 20), int(tb["cell_space"] * 20),
             int(tb["line_spacing"] * 240), fonts["latin"], fonts["latin"], fonts["east_asia"], fonts["latin"],
             half, half, edges, colors["table_header_fill"])
        self.doc.styles.element.append(parse_xml(xml))

    def _page_setup(self, sec):
        p = self.T["page"]
        sec.orientation = WD_ORIENT.PORTRAIT
        sec.page_width, sec.page_height = Cm(p["width_cm"]), Cm(p["height_cm"])
        sec.top_margin, sec.bottom_margin = Cm(p["margin_top_cm"]), Cm(p["margin_bottom_cm"])
        sec.left_margin, sec.right_margin = Cm(p["margin_left_cm"]), Cm(p["margin_right_cm"])
        sec.header_distance, sec.footer_distance = Cm(p["header_distance_cm"]), Cm(p["footer_distance_cm"])
        sec.different_first_page_header_footer = True  # 封面不带页眉页脚

    def _field(self, par, instr, placeholder):
        """插一个域（PAGE、NUMPAGES），结果先放占位文字，Word 打开时自行计算。"""
        for kind in ("begin", "instr", "separate", "text", "end"):
            r = par.add_run()
            if kind == "instr":
                e = OxmlElement("w:instrText")
                e.set(qn("xml:space"), "preserve")
                e.text = instr
                r._r.append(e)
            elif kind == "text":
                r.text = placeholder
            else:
                e = OxmlElement("w:fldChar")
                e.set(qn("w:fldCharType"), kind)
                r._r.append(e)

    def _header_footer(self, sec, header_text):
        hf = self.T["header_footer"]
        hp = sec.header.paragraphs[0]
        hp.style = self.doc.styles["Header"]
        hp.add_run(header_text)
        pbdr = OxmlElement("w:pBdr")
        bottom = OxmlElement("w:bottom")
        for k, v in (("w:val", "single"), ("w:sz", str(int(round(hf["rule_pt"] * 8)))), ("w:space", "1"),
                     ("w:color", self.T["colors"]["text"])):
            bottom.set(qn(k), v)
        pbdr.append(bottom)
        insert_ordered(hp._p.get_or_add_pPr(), pbdr, PPR_AFTER_PBDR)
        fp = sec.footer.paragraphs[0]
        fp.style = self.doc.styles["Footer"]
        fp.add_run("第 ")
        self._field(fp, " PAGE ", "1")
        fp.add_run(" 页 / 共 ")
        self._field(fp, " NUMPAGES ", "1")
        fp.add_run(" 页")

    def _properties(self, props):
        cp = self.doc.core_properties
        now = datetime.datetime.now().replace(microsecond=0)
        cp.title = props.get("title", "")
        cp.subject = props.get("subject", "")
        cp.author = props.get("author", "")
        cp.last_modified_by = props.get("author", "")
        cp.category = props.get("category", "")
        cp.keywords = ""
        cp.comments = ""
        cp.created = now
        cp.modified = now
        cp.revision = 1

    # ------------------------------------------------------------------ 文字

    def _p(self, key, container=None):
        return (container or self.doc).add_paragraph(style=self.doc.styles[STYLES[key][0]])

    def rich(self, par, text, base_size, bold=False):
        """行内只认 **加粗**、`等宽` 与 [文字](链接)（链接只留文字），其余原样输出。"""
        fonts = self.T["fonts"]
        for seg in INLINE.split(text):
            if not seg:
                continue
            if seg.startswith("**") and seg.endswith("**") and len(seg) > 4:
                par.add_run(seg[2:-2]).bold = True
            elif seg.startswith("`") and seg.endswith("`") and len(seg) > 2:
                r = par.add_run(seg[1:-1])
                set_fonts(r._r, fonts["mono"], fonts["east_asia"])
                r.font.size = Pt(base_size - 1)
                if bold:
                    r.bold = True
            elif LINK.match(seg):
                r = par.add_run(LINK.match(seg).group(1))
                if bold:
                    r.bold = True
            else:
                r = par.add_run(seg)
                if bold:
                    r.bold = True

    def page_break(self):
        p = self.doc.add_paragraph()
        p.paragraph_format.line_spacing_rule = LS.SINGLE
        br = OxmlElement("w:br")
        br.set(qn("w:type"), "page")
        p.add_run()._r.append(br)

    # ------------------------------------------------------------------ 正文块

    def heading(self, level, text, anchor=None):
        """标题。anchor 是目录条目跳转用的书签名，书签包住整行标题文字。"""
        p = self.doc.add_paragraph(style=self.doc.styles["Heading %d" % level])
        r = p.add_run(text)
        if anchor:
            self._bookmark_id += 1
            start = OxmlElement("w:bookmarkStart")
            start.set(qn("w:id"), str(self._bookmark_id))
            start.set(qn("w:name"), anchor)
            end = OxmlElement("w:bookmarkEnd")
            end.set(qn("w:id"), str(self._bookmark_id))
            r._r.addprevious(start)
            r._r.addnext(end)
        return p

    def body(self, text):
        p = self._p("body")
        self.rich(p, text, self.T["body"]["size"])
        return p

    def bullet(self, text, level=0):
        ls = self.T["list"]
        p = self._p("bullet")
        if level:
            p.paragraph_format.left_indent = Cm(ls["indent_left_cm"] + ls["level_step_cm"] * level)
        p.add_run(ls["bullet_char"] + "\t")
        self.rich(p, text, self.T["body"]["size"])
        return p

    def step(self, label, text):
        p = self._p("step")
        p.add_run(label + "\t")
        self.rich(p, text, self.T["body"]["size"])
        return p

    def note(self, label, text):
        p = self._p("note")
        p.add_run(label + "：").bold = True
        self.rich(p, text, self.T["note"]["size"])
        return p

    def code(self, lines):
        """代码块：一行一段，等宽小五，浅灰底；空格原样保留，制表符换成四个空格。"""
        cd = self.T["code"]
        lines = lines or [""]
        for i, ln in enumerate(lines):
            p = self._p("code")
            if i == 0:
                p.paragraph_format.space_before = Pt(cd["block_space"])
            if i == len(lines) - 1:
                p.paragraph_format.space_after = Pt(cd["block_space"])
            r = p.add_run(ln.replace("\t", "    "))
            t = r._r.find(qn("w:t"))
            if t is not None:
                t.set(qn("xml:space"), "preserve")

    def caption(self, text):
        p = self._p("caption")
        p.add_run(text)
        return p

    def figure(self, path, caption, width_cm=None):
        p = self._p("figure")
        p.add_run().add_picture(path, width=Cm(image_size_cm(path, self.T, width_cm, self.text_w)))
        self.caption(caption)

    # ------------------------------------------------------------------ 表格

    def _borders(self, tbl):
        b = OxmlElement("w:tblBorders")
        sz8 = str(int(round(self.T["table"]["border_pt"] * 8)))
        for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
            e = OxmlElement("w:%s" % edge)
            for k, v in (("w:val", "single"), ("w:sz", sz8), ("w:space", "0"),
                         ("w:color", self.T["colors"]["table_border"])):
                e.set(qn(k), v)
            b.append(e)
        insert_ordered(tbl._tbl.tblPr, b, TBLPR_AFTER_BORDERS)

    def _fixed(self, tbl, widths_cm):
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False  # 固定列宽
        for row in tbl.rows:
            # 一行不跨页拆开，否则页尾会留下半截行
            trpr = row._tr.get_or_add_trPr()
            if trpr.find(qn("w:cantSplit")) is None:
                trpr.insert(0, OxmlElement("w:cantSplit"))
        for i, w in enumerate(widths_cm):
            tbl.columns[i].width = Cm(w)
            for row in tbl.rows:
                row.cells[i].width = Cm(w)

    def _cell(self, cell, text, key, align=None, fill=None):
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        if fill:
            insert_ordered(cell._tc.get_or_add_tcPr(), shd(fill), TCPR_AFTER_SHD)
        style = self.doc.styles[STYLES[key][0]]
        size = self.T["cover"]["info_size"] if key == "cover_cell" else self.T["table"]["size"]
        for i, ln in enumerate(str(text).split("\n")):
            p = cell.paragraphs[0] if i == 0 else cell.add_paragraph()
            p.style = style
            if align is not None:
                p.alignment = align
            self.rich(p, ln, size)

    def _new_table(self, cols, header_row=True):
        """header_row 为假时不套「规范表格」样式：那个样式会给第一行加灰底与加粗，
        封面信息表没有表头行，只有左列是灰底。"""
        t = self.doc.add_table(rows=0, cols=cols)
        if header_row:
            t.style = self.doc.styles[TABLE_STYLE[0]]
        self._borders(t)
        return t

    def table(self, header, rows, widths_cm, caption=None, aligns=None):
        """数据表：表头灰底加粗居中、跨页重复，表题在表下方。aligns 逐列取 l / c / r，
        默认首列居中、其余左对齐。"""
        aligns = aligns or ["c"] + ["l"] * (len(header) - 1)
        t = self._new_table(len(header))
        hdr = t.add_row()
        th = OxmlElement("w:tblHeader")
        th.set(qn("w:val"), "true")
        hdr._tr.get_or_add_trPr().append(th)
        for i, txt in enumerate(header):
            self._cell(hdr.cells[i], txt, "table_head", fill=self.T["colors"]["table_header_fill"])
        for row in rows:
            cells = t.add_row().cells
            for i, txt in enumerate(row):
                self._cell(cells[i], txt, "table_text", align=ALIGN[aligns[i]])
        self._fixed(t, widths_cm)
        if caption:
            self._keep_with_caption(t)
            self.caption(caption)
        return t

    def _keep_with_caption(self, tbl, whole_rows=8):
        """表题在表下方，不能被分页甩到下一页单独待着：行内段落设「与下段同页」。
        数据行不超过 whole_rows 的小表整张不拆；大表只把末两行与表题绑在一起。"""
        rows = list(tbl.rows)
        keep = rows if len(rows) - 1 <= whole_rows else rows[-2:]
        for row in keep:
            for cell in row.cells:
                for p in cell.paragraphs:
                    p.paragraph_format.keep_with_next = True

    # ------------------------------------------------------------------ 封面与前置部分

    def cover(self, meta):
        """封面：右上角文档编号与密级，居中四行（系统名、文档名、类别、版本），下方信息表。"""
        cv = self.T["cover"]
        self._p("cover_no").add_run("文档编号：%s" % meta["doc_no"])
        self._p("cover_secrecy").add_run("密级：%s" % meta["secrecy"])
        self._p("cover_system").add_run(meta["system"])
        self._p("cover_title").add_run(meta["title"])
        self._p("cover_category").add_run("（%s）" % meta["category"])
        self._p("cover_version").add_run(meta["version"])
        values = dict(zip(cv["info_labels"], (
            "%s %s（%s）" % (meta["system_short"], meta["title"], meta["category"]), meta["version"],
            meta["doc_class"], meta["client"], meta["vendor"], meta["date"])))
        t = self._new_table(2, header_row=False)
        for label in cv["info_labels"]:
            cells = t.add_row().cells
            self._cell(cells[0], label, "cover_cell", fill=self.T["colors"]["table_header_fill"])
            self._cell(cells[1], values[label], "cover_cell")
        self._fixed(t, cv["info_widths_cm"])
        self.page_break()

    def front_title(self, text):
        """修订记录、目录这类前置标题：不带大纲级别，不进目录。"""
        p = self._p("front_title")
        p.add_run(text)
        return p

    def revisions(self, rows, status):
        rv = self.T["revisions"]
        self.front_title(rv["title"])
        self.table(rv["header"], rows, rv["widths_cm"], caption="表1  %s" % rv["caption"],
                   aligns=["c", "c", "c", "l"])
        p = self._p("status")
        p.add_run("文档状态：").bold = True
        p.add_run("    ".join(("■ " if s == status else "□ ") + s for s in rv["statuses"]))
        self.page_break()

    def toc(self, entries, numbered=True):
        """目录：TOC 域，结果部分预先填好标题与页码。

        entries: [(级别, 标题文字, 页码字符串, 书签名)]。每条包成跳到标题书签的内部链接，
        不更新域、转成 PDF 后也能点目录跳转。numbered 为假时页码还没算出来，给域打上待更新标记，
        Word 打开时自行重排。
        """
        self.front_title(self.T["toc"]["title"])
        first = True
        for level, text, page, anchor in entries:
            p = self.doc.add_paragraph(style=self.doc.styles["toc %d" % level])
            if first:
                begin = OxmlElement("w:fldChar")
                begin.set(qn("w:fldCharType"), "begin")
                if not numbered:
                    begin.set(qn("w:dirty"), "true")
                p.add_run()._r.append(begin)
                it = OxmlElement("w:instrText")
                it.set(qn("xml:space"), "preserve")
                it.text = ' TOC \\o "1-3" \\h \\z \\u '
                p.add_run()._r.append(it)
                sep = OxmlElement("w:fldChar")
                sep.set(qn("w:fldCharType"), "separate")
                p.add_run()._r.append(sep)
                first = False
            link = OxmlElement("w:hyperlink")
            link.set(qn("w:anchor"), anchor)
            link.set(qn("w:history"), "1")
            p._p.append(link)
            for r in (p.add_run(text), p.add_run("\t" + page)):
                link.append(r._r)
        end = self.doc.add_paragraph(style=self.doc.styles["toc 1"])
        fc = OxmlElement("w:fldChar")
        fc.set(qn("w:fldCharType"), "end")
        end.add_run()._r.append(fc)
        if not numbered:
            uf = OxmlElement("w:updateFields")
            uf.set(qn("w:val"), "true")
            insert_ordered(self.doc.settings.element, uf, SETTINGS_AFTER_UPDATE_FIELDS)
        self.page_break()

    def save(self, path):
        os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
        self.doc.save(path)
