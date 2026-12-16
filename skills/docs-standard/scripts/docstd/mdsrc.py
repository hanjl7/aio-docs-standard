# -*- coding: utf-8 -*-
"""Markdown 源稿解析：只认规范第 3 章定下的那一个子集，写法不对的逐条报出来。

parse() 不抛异常，把问题记在 Source.problems 里，校验脚本直接用；生成脚本在有「错误」时停下。
"""
import datetime
import re
from dataclasses import dataclass, field

ERROR, HINT = "错误", "提示"

HEADING = re.compile(r"^(#{1,6})\s+(.+?)\s*$")
CHAPTER = re.compile(r"^(\d+)\.\s+(\S.*)$")
APPENDIX = re.compile(r"^附录\s*([A-Z])\s+(\S.*)$")
SECTION = re.compile(r"^(\d+|[A-Z])\.(\d+)\s+(\S.*)$")
SUBSECTION = re.compile(r"^(\d+|[A-Z])\.(\d+)\.(\d+)\s+(\S.*)$")
TABLE_SEP = re.compile(r"^:?-+:?$")
FIGURE = re.compile(r"^!\[(.*?)\]\((.+?)\)\s*$")
FENCE = re.compile(r"^(`{3,})\s*([\w+#.-]*)\s*$")
BULLET = re.compile(r"^(\s*)[-*]\s+(.+)$")
STEP = re.compile(r"^(\d+)\.\s+(.+)$")
QUOTE = re.compile(r"^>\s?(.*)$")
RULE = re.compile(r"^(-{3,}|\*{3,}|_{3,})$")
COMMENT = re.compile(r"^<!--\s*(.*?)\s*-->$")
CAPTION = re.compile(r"^表[：:]\s*(\S.*)$")
REF = re.compile(r"\{(表|图)[:：]\s*([^{}]+?)\s*\}")
SECTION_REF = re.compile(r"(》\s*)?§\s*((?:\d+|[A-Z])(?:\.\d+){0,2})")
VERSION = re.compile(r"^V(\d+)\.(\d+)$")
DATE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
DOC_NO = re.compile(r"^[A-Z][A-Z0-9]*(?:-[A-Z0-9]+)+-\d{4}-\d{2}$")
INLINE_MARK = re.compile(r"\*\*|`|\[([^\]]+)\]\([^)]*\)")

IDENTITY_KEYS = {"文档编号": "doc_no", "文档版本": "version", "编制日期": "date", "文档状态": "status",
                 "文档类别": "doc_class", "委托方": "client", "实施方": "vendor", "密级": "secrecy"}
IDENTITY_REQUIRED = ("文档编号", "文档版本", "编制日期", "文档状态")
REVISION_HEADER = ["版本", "日期", "修订人", "修订内容"]
REVISION_MARK = "**修订记录**"


@dataclass
class Block:
    kind: str
    line: int
    data: dict = field(default_factory=dict)


@dataclass
class Source:
    meta: dict = field(default_factory=dict)
    blocks: list = field(default_factory=list)
    problems: list = field(default_factory=list)   # [(行号, 级别, 说明)]

    def add(self, line, level, message):
        self.problems.append((line, level, message))

    @property
    def errors(self):
        return [p for p in self.problems if p[1] == ERROR]


# ---------------------------------------------------------------------- 小工具

def display_width(s):
    """按显示宽度计：中日韩文字与全角标点算 2，其余算 1。"""
    return sum(2 if ord(ch) > 0x2E7F else 1 for ch in s)


def strip_inline(s):
    """去掉行内标记，只留读者看到的文字。"""
    return INLINE_MARK.sub(lambda m: m.group(1) or "", s)


def join_lines(parts):
    """把源稿里折成几行的一段接起来：两头都是英文数字时补一个空格，其余直接相连。"""
    out = ""
    for p in parts:
        p = p.strip()
        if not p:
            continue
        if out and re.match(r"[A-Za-z0-9]", out[-1]) and re.match(r"[A-Za-z0-9]", p[0]):
            out += " "
        out += p
    return out


def split_row(line):
    """拆表格行：反引号里的竖线与写成 \\| 的竖线不算分隔。"""
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    cells, cur, in_code, i = [], "", False, 0
    while i < len(s):
        ch = s[i]
        if ch == "\\" and i + 1 < len(s) and s[i + 1] == "|":
            cur += "|"
            i += 2
            continue
        if ch == "`":
            in_code = not in_code
        if ch == "|" and not in_code:
            cells.append(cur.strip())
            cur = ""
        else:
            cur += ch
        i += 1
    if cur.strip():
        cells.append(cur.strip())
    return cells


def version_key(v):
    m = VERSION.match(v or "")
    return (int(m.group(1)), int(m.group(2))) if m else None


def valid_date(s):
    if not DATE.match(s or ""):
        return False
    try:
        datetime.date.fromisoformat(s)
        return True
    except ValueError:
        return False


def parse_h1(text):
    """标题行「系统名 · 文档名」或「系统名 · 文档名 · 分册名」，分册名进封面时放在全角括号里。"""
    parts = [p.strip() for p in re.split(r"\s+·\s+", text) if p.strip()]
    if len(parts) == 2:
        return parts[0], parts[1]
    if len(parts) == 3:
        return parts[0], "%s（%s）" % (parts[1], parts[2])
    return None


# ---------------------------------------------------------------------- 解析

def _read_table(lines, i):
    """从第 i 行起读一张竖线表格，返回 (表头, 对齐, 数据行, 下一行号, 问题)。"""
    raw = []
    while i < len(lines) and lines[i].strip().startswith("|"):
        raw.append((i + 1, split_row(lines[i])))
        i += 1
    problems = []
    if len(raw) < 2 or not all(TABLE_SEP.match(c) for c in raw[1][1]):
        problems.append((raw[0][0], ERROR, "表格第二行要是分隔行（|---|---|）"))
        return raw[0][1], None, [r for _, r in raw[1:]], i, problems
    header, sep = raw[0][1], raw[1][1]
    aligns = []
    for c in sep:
        aligns.append("c" if c.startswith(":") and c.endswith(":") else "r" if c.endswith(":")
                      else "l" if c.startswith(":") else None)
    rows = []
    for no, cells in raw[2:]:
        if len(cells) != len(header):
            problems.append((no, ERROR, "这一行有 %d 列，表头是 %d 列" % (len(cells), len(header))))
            continue
        rows.append([c.replace("<br>", "\n").replace("<br/>", "\n") for c in cells])
    if len(sep) != len(header):
        problems.append((raw[1][0], ERROR, "分隔行的列数与表头对不上"))
        aligns = [None] * len(header)
    return header, aligns, rows, i, problems


def _parse_front(src, lines, i, statuses):
    """标题行之后、第一章之前：标识表、修订记录、导读块。返回正文起始行号。"""
    meta = src.meta
    meta.update({"revisions": [], "lead": [], "extra": []})
    seen_identity = seen_revisions = False
    expect_revisions = False
    while i < len(lines):
        line = lines[i].strip()
        if line.startswith("## "):
            break
        if not line or RULE.match(line):
            i += 1
            continue
        if line == REVISION_MARK:
            expect_revisions = True
            i += 1
            continue
        if line.startswith("|"):
            no = i + 1
            header, _, rows, i, problems = _read_table(lines, i)
            src.problems.extend(problems)
            if expect_revisions:
                expect_revisions, seen_revisions = False, True
                if header != REVISION_HEADER:
                    src.add(no, ERROR, "修订记录的表头要是「%s」" % " | ".join(REVISION_HEADER))
                else:
                    meta["revisions"] = rows
            elif not seen_identity:
                seen_identity = True
                if header != ["项", "内容"]:
                    src.add(no, ERROR, "标识表的表头要是「项 | 内容」")
                for row in rows:
                    if len(row) != 2:
                        continue
                    if row[0] in IDENTITY_KEYS:
                        meta[IDENTITY_KEYS[row[0]]] = row[1]
                    else:
                        meta["extra"].append((row[0], row[1]))
            else:
                src.add(no, ERROR, "第一章之前只放标识表与修订记录两张表，这张表挪到正文里")
            continue
        m = QUOTE.match(line)
        if m:
            key, sep, value = m.group(1).partition("：")
            if sep and value.strip():
                meta["lead"].append((key.strip(), value.strip()))
            elif m.group(1).strip():
                src.add(i + 1, ERROR, "导读块每行写成「> 名称：内容」")
            i += 1
            continue
        src.add(i + 1, ERROR, "第一章之前只能有标识表、修订记录与导读块，这一行挪到正文里：%s" % line[:30])
        i += 1

    first = src.meta.get("_h1_line", 1)
    if not seen_identity:
        src.add(first, ERROR, "标题行下面缺标识表（表头「项 | 内容」）")
    else:
        for key in IDENTITY_REQUIRED:
            if not meta.get(IDENTITY_KEYS[key]):
                src.add(first, ERROR, "标识表缺「%s」一行" % key)
    if not seen_revisions:
        src.add(first, ERROR, "缺修订记录（单独一行 %s，下面跟表格）" % REVISION_MARK)
    if meta.get("doc_no") and not DOC_NO.match(meta["doc_no"]):
        src.add(first, ERROR, "文档编号「%s」不合格式，应为 项目代号-类型代号-年份-两位序号" % meta["doc_no"])
    if meta.get("version") and not version_key(meta["version"]):
        src.add(first, ERROR, "文档版本「%s」不合格式，应为 V主版本.次版本" % meta["version"])
    if meta.get("date") and not valid_date(meta["date"]):
        src.add(first, ERROR, "编制日期「%s」不合格式，应为 YYYY-MM-DD" % meta["date"])
    if meta.get("status") and meta["status"] not in statuses:
        src.add(first, ERROR, "文档状态「%s」只能是：%s" % (meta["status"], "、".join(statuses)))
    last = None
    for row in meta["revisions"]:
        key = version_key(row[0])
        if key is None:
            src.add(first, ERROR, "修订记录里的版本「%s」不合格式" % row[0])
            continue
        if not valid_date(row[1]):
            src.add(first, ERROR, "修订记录 %s 的日期「%s」不合格式" % (row[0], row[1]))
        if not row[2].strip() or not row[3].strip():
            src.add(first, ERROR, "修订记录 %s 的修订人与修订内容都要填" % row[0])
        if last is not None and key <= last:
            src.add(first, ERROR, "修订记录按版本从旧到新排，%s 的位置不对" % row[0])
        last = key
    if seen_revisions and not meta["revisions"] and not [p for p in src.problems if "修订记录" in p[2]]:
        src.add(first, ERROR, "修订记录至少要有一行")
    if meta["revisions"] and meta.get("version") and meta["revisions"][-1][0] != meta["version"]:
        src.add(first, ERROR, "文档版本是 %s，修订记录最后一行却是 %s" % (meta["version"], meta["revisions"][-1][0]))
    return i


def _check_heading(src, no, level, text, state):
    """按「## 1. 标题 / ### 1.1 标题 / #### 1.1.1 标题」核对编号是否连续，返回 (章号, 编号, 标题文字)。

    编号对不上时报一次，随后按写出来的编号接着数，免得后面的标题跟着全错。
    """
    if level == 2:
        m, a = CHAPTER.match(text), APPENDIX.match(text)
        if a:
            expected = chr(ord("A") + state["appendix"])
            if a.group(1) != expected:
                src.add(no, ERROR, "附录编号应为 %s，这里写的是 %s" % (expected, a.group(1)))
            state.update(appendix=ord(a.group(1)) - ord("A") + 1, chapter=a.group(1), section=0, sub=0,
                         in_appendix=True)
            return a.group(1), "附录" + a.group(1), a.group(2)
        if not m:
            src.add(no, ERROR, "章标题写成「## 1. 标题」，附录写成「## 附录A 标题」：%s" % text)
            state.update(section=0, sub=0)
            return state["chapter"], "", text
        if state["in_appendix"]:
            src.add(no, ERROR, "附录要排在全部章节之后：%s" % text)
        if int(m.group(1)) != state["number"] + 1:
            src.add(no, ERROR, "章编号应为 %d，这里写的是 %s" % (state["number"] + 1, m.group(1)))
        state.update(number=int(m.group(1)), chapter=m.group(1), section=0, sub=0)
        return m.group(1), m.group(1), m.group(2)
    if state["chapter"] is None:
        src.add(no, ERROR, "正文第一个标题要是章标题（##）：%s" % text)
        return None, "", text
    if level == 3:
        m = SECTION.match(text)
        if not m:
            hint = "，编号后面不带点" if re.match(r"^(\d+|[A-Z])\.\d+\.\s", text) else ""
            src.add(no, ERROR, "节标题写成「### %s.%d 标题」%s：%s" % (state["chapter"], state["section"] + 1, hint, text))
            state["sub"] = 0
            return state["chapter"], "", text
        want = "%s.%d" % (state["chapter"], state["section"] + 1)
        got = "%s.%s" % (m.group(1), m.group(2))
        if got != want:
            src.add(no, ERROR, "节编号应为 %s，这里写的是 %s" % (want, got))
        state.update(section=int(m.group(2)), sub=0)
        return state["chapter"], got, m.group(3)
    m = SUBSECTION.match(text)
    if state["section"] == 0:
        src.add(no, ERROR, "小节标题（####）前面缺节标题（###）：%s" % text)
    if not m:
        hint = "，编号后面不带点" if re.match(r"^(\d+|[A-Z])\.\d+\.\d+\.\s", text) else ""
        src.add(no, ERROR, "小节标题写成「#### %s.%d.%d 标题」%s：%s" % (
            state["chapter"], state["section"], state["sub"] + 1, hint, text))
        return state["chapter"], "", text
    want = "%s.%d.%d" % (state["chapter"], state["section"], state["sub"] + 1)
    got = "%s.%s.%s" % (m.group(1), m.group(2), m.group(3))
    if got != want:
        src.add(no, ERROR, "小节编号应为 %s，这里写的是 %s" % (want, got))
    state["sub"] = int(m.group(3))
    return state["chapter"], got, m.group(4)


def _parse_body(src, lines, i, note_labels):
    blocks = src.blocks
    state = {"number": 0, "appendix": 0, "chapter": None, "section": 0, "sub": 0, "in_appendix": False}
    para, para_line = [], 0
    pending = {}   # 紧跟其后的表或图要用的指令

    def flush():
        if para:
            blocks.append(Block("para", para_line, {"text": join_lines(para)}))
            para.clear()

    def drop_pending(no):
        if pending:
            src.add(no, ERROR, "指令后面要紧跟表格或图片：<!-- %s -->" % pending.pop("_raw", ""))
            pending.clear()

    while i < len(lines):
        raw = lines[i]
        line = raw.strip()
        no = i + 1
        if not line:
            flush()
            i += 1
            continue
        m = FENCE.match(line)
        if m:
            flush()
            drop_pending(no)
            fence, lang, body = m.group(1), m.group(2).lower(), []
            i += 1
            closed = False
            while i < len(lines):
                c = lines[i].strip()
                if re.fullmatch(r"`{%d,}" % len(fence), c):
                    closed = True
                    i += 1
                    break
                body.append(lines[i].rstrip("\n"))
                i += 1
            if not closed:
                src.add(no, ERROR, "代码块没有收尾的 ```")
            blocks.append(Block("code", no, {"lang": lang, "lines": body}))
            continue
        m = COMMENT.match(line)
        if m:
            flush()
            text = m.group(1)
            d = re.match(r"^(widths|width|pagebreak)\s*(?::\s*(.*))?$", text)
            if not d:
                src.add(no, ERROR, "注释只用作指令（widths、width、pagebreak），别的注释删掉：%s" % line)
            elif d.group(1) == "pagebreak":
                drop_pending(no)
                blocks.append(Block("pagebreak", no))
            else:
                drop_pending(no)
                try:
                    values = [float(x) for x in (d.group(2) or "").split(",") if x.strip()]
                except ValueError:
                    values = []
                if not values or (d.group(1) == "width" and len(values) != 1):
                    src.add(no, ERROR, "指令的数字写法不对：%s" % line)
                else:
                    pending[d.group(1)] = values
                    pending["_raw"] = text
                    pending["_line"] = no
            i += 1
            continue
        if "<!--" in line or "-->" in line:
            flush()
            src.add(no, ERROR, "注释要独占一行，且只用作指令：%s" % line[:40])
            i += 1
            continue
        if RULE.match(line):
            flush()
            i += 1
            continue
        m = HEADING.match(line)
        if m:
            flush()
            drop_pending(no)
            level, text = len(m.group(1)), m.group(2)
            if level == 1:
                src.add(no, ERROR, "一级标题（#）只用于文档标题行，全文一个；章标题用 ##")
            elif level > 4:
                src.add(no, ERROR, "标题最多到 ####（对应 1.1.1），更细的内容用列表或加粗的段首语")
            else:
                chapter, number, title = _check_heading(src, no, level, text, state)
                if REF.search(text):
                    src.add(no, ERROR, "标题里不写图表引用：%s" % text)
                blocks.append(Block("heading", no, {"level": level - 1, "chapter": chapter, "number": number,
                                                    "title": title}))
            i += 1
            continue
        if line.startswith("|"):
            flush()
            header, aligns, rows, i, problems = _read_table(lines, i)
            src.problems.extend(problems)
            data = {"header": header, "aligns": aligns, "rows": rows, "caption": None,
                    "widths": pending.pop("widths", None)}
            if "width" in pending:
                src.add(pending["_line"], ERROR, "表格的列宽指令是 widths，不是 width")
            pending.clear()
            j = i
            while j < len(lines) and not lines[j].strip():
                j += 1
            if j < len(lines) and j - i <= 1 and CAPTION.match(lines[j].strip()):
                data["caption"] = CAPTION.match(lines[j].strip()).group(1).strip()
                i = j + 1
            if data["widths"] and len(data["widths"]) != len(header):
                src.add(no, ERROR, "列宽指令给了 %d 个数，表格是 %d 列" % (len(data["widths"]), len(header)))
                data["widths"] = None
            blocks.append(Block("table", no, data))
            continue
        m = FIGURE.match(line)
        if m:
            flush()
            width = pending.pop("width", None)
            if "widths" in pending:
                src.add(pending["_line"], ERROR, "图片的宽度指令是 width，不是 widths")
            pending.clear()
            if not m.group(1).strip():
                src.add(no, ERROR, "图片要写图题：![图题](路径)")
            blocks.append(Block("figure", no, {"caption": m.group(1).strip(), "path": m.group(2).strip(),
                                               "width": width[0] if width else None}))
            i += 1
            continue
        if line.startswith("!["):
            src.add(no, ERROR, "图片要独占一行：![图题](路径)")
        if line.startswith("#"):
            src.add(no, ERROR, "标题的 # 后面要有空格：%s" % line[:30])
        drop_pending(no)
        m = QUOTE.match(line)
        if m:
            flush()
            buf = [m.group(1)]
            i += 1
            while i < len(lines) and QUOTE.match(lines[i].strip()) and lines[i].strip() != ">":
                buf.append(QUOTE.match(lines[i].strip()).group(1))
                i += 1
            content = join_lines(buf)
            label, sep, rest = content.partition("：")
            if not sep or not rest.strip() or label not in note_labels:
                src.add(no, ERROR, "提示框写成「> %s：内容」，标签只有这几种：%s" % (
                    note_labels[0], "、".join(note_labels)))
                label, rest = (label if sep else note_labels[0]), (rest if sep else content)
            blocks.append(Block("note", no, {"label": label, "text": rest.strip()}))
            continue
        b, s = BULLET.match(raw.rstrip("\n")), STEP.match(line)
        if b or s:
            flush()
            if b:
                level = len(b.group(1).replace("\t", "  ")) // 2
                if level > 1:
                    src.add(no, ERROR, "列表最多两层")
                    level = 1
                buf, kind, data = [b.group(2)], "bullet", {"level": level}
            else:
                buf, kind, data = [s.group(2)], "step", {"number": int(s.group(1))}
            i += 1
            # 续行：缩进的下一行接在同一条里
            while i < len(lines) and lines[i].startswith(("  ", "\t")) and lines[i].strip() \
                    and not BULLET.match(lines[i].rstrip("\n")) and not STEP.match(lines[i].strip()):
                buf.append(lines[i].strip())
                i += 1
            data["text"] = join_lines(buf)
            blocks.append(Block(kind, no, data))
            continue
        if not para:
            para_line = no
        para.append(line)
        i += 1
    flush()
    if pending:
        src.add(pending.get("_line", len(lines)), ERROR, "指令后面要紧跟表格或图片：<!-- %s -->" % pending.get("_raw", ""))

    # 步骤编号：从 1 起连续；中间可以夹图、表与说明，换了标题重新从 1 起
    prev = None
    for blk in blocks:
        if blk.kind == "heading":
            prev = None
        elif blk.kind == "step":
            n = blk.data["number"]
            if n != 1 and n != (prev or 0) + 1:
                src.add(blk.line, ERROR, "步骤编号应为 %d，这里写的是 %d" % ((prev or 0) + 1, n))
            prev = n


def parse(text, tokens):
    """解析一份源稿，返回 Source（meta、blocks、problems）。"""
    src = Source()
    lines = text.replace("\r\n", "\n").split("\n")
    i = 0
    while i < len(lines) and not lines[i].strip():
        i += 1
    m = HEADING.match(lines[i].strip()) if i < len(lines) else None
    if not m or len(m.group(1)) != 1:
        src.add(i + 1, ERROR, "文件第一行要是标题行：# 系统名 · 文档名")
        return src
    src.meta["_h1_line"] = i + 1
    src.meta["h1"] = m.group(2)
    names = parse_h1(m.group(2))
    if not names:
        src.add(i + 1, ERROR, "标题行写成「# 系统名 · 文档名」或「# 系统名 · 文档名 · 分册名」，间隔号两边各一个空格")
        names = (m.group(2), m.group(2))
    src.meta["system_short"], src.meta["title"] = names
    i = _parse_front(src, lines, i + 1, tokens["revisions"]["statuses"])
    _parse_body(src, lines, i, tokens["note"]["labels"])
    if not any(b.kind == "heading" for b in src.blocks):
        src.add(len(lines), ERROR, "正文至少要有一章（## 1. 标题）")
    return src


# ---------------------------------------------------------------------- 编号与引用

def number(src):
    """给带表题的表与全部的图编号：表全文连续（表1 是修订记录），图按章编。

    返回 refs：{"表:表题": "表2", "图:图题": "图3-1"}，重名的题目记为错误。
    """
    refs, table_no, fig_no, chapter = {}, 1, {}, None
    for blk in src.blocks:
        if blk.kind == "heading" and blk.data["level"] == 1:
            chapter = blk.data["chapter"]
        elif blk.kind == "table" and blk.data["caption"]:
            table_no += 1
            blk.data["label"] = "表%d" % table_no
            key = "表:" + blk.data["caption"]
            if key in refs:
                src.add(blk.line, ERROR, "表题重名，引用会指错：%s" % blk.data["caption"])
            refs[key] = blk.data["label"]
        elif blk.kind == "figure":
            if chapter is None:
                src.add(blk.line, ERROR, "图不能出现在第一章之前")
                continue
            fig_no[chapter] = fig_no.get(chapter, 0) + 1
            blk.data["label"] = "图%s-%d" % (chapter, fig_no[chapter])
            key = "图:" + blk.data["caption"]
            if key in refs:
                src.add(blk.line, ERROR, "图题重名，引用会指错：%s" % blk.data["caption"])
            refs[key] = blk.data["label"]
    return refs


def texts_of(blk):
    """一个块里读者看得到的文字（引用与禁用词都在这里面找）。"""
    d = blk.data
    if blk.kind in ("para", "bullet", "step", "note"):
        return [d["text"]]
    if blk.kind == "heading":
        return [d["title"]]
    if blk.kind == "figure":
        return [d["caption"]]
    if blk.kind == "table":
        return ([d["caption"]] if d["caption"] else []) + d["header"] + [c for r in d["rows"] for c in r]
    return []


CODE_SPLIT = re.compile(r"(`[^`]*`)")


def _prose(text):
    """去掉反引号里的内容：示例写法不当成真的引用。"""
    return "".join(seg for seg in CODE_SPLIT.split(text) if not seg.startswith("`"))


def check_refs(src, refs):
    """图表引用要指得到；章节引用（§1.2）要有对应的标题；每张带编号的图表在正文里至少引用一次。"""
    numbers = {b.data["number"] for b in src.blocks if b.kind == "heading" and b.data["number"]}
    numbers |= {n[2:] for n in numbers if n.startswith("附录")}
    cited = set()
    for blk in src.blocks:
        for text in map(_prose, texts_of(blk)):
            for kind, name in REF.findall(text):
                key = "%s:%s" % (kind, name)
                if key not in refs:
                    src.add(blk.line, ERROR, "引用了不存在的%s：%s" % (kind, name))
                cited.add(key)
            for external, num in SECTION_REF.findall(text):
                if not external and num not in numbers:
                    src.add(blk.line, HINT, "§%s 在本文里没有对应的标题（引用别的文档时把书名号紧贴在 § 前面）" % num)
    for blk in src.blocks:
        if blk.kind in ("table", "figure") and blk.data.get("label"):
            kind = "表" if blk.kind == "table" else "图"
            if "%s:%s" % (kind, blk.data["caption"]) not in cited:
                src.add(blk.line, HINT, "%s「%s」没有在正文里引用（写 {%s:%s}）" % (
                    blk.data["label"], blk.data["caption"], kind, blk.data["caption"]))


def resolve(text, refs):
    """把 {表:表题} {图:图题} 换成编号；反引号里的不换，指不到的原样留着（check_refs 已报过）。"""
    def sub(seg):
        if seg.startswith("`"):
            return seg
        return REF.sub(lambda m: refs.get("%s:%s" % (m.group(1), m.group(2)), m.group(0)), seg)
    return "".join(sub(seg) for seg in CODE_SPLIT.split(text))
