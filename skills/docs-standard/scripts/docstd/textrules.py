# -*- coding: utf-8 -*-
"""文字层面的机检：表情符号、占位字样、项目禁用词、中文语境里的半角标点。

Markdown 源稿与 Word 成品共用。调用方先去掉代码（等宽）部分再送进来。
"""
import re

EMOJI = re.compile("[\U0001F000-\U0001FAFF\u2600-\u26FF\u2705\u274C\u2728\u2B50\uFE0F]")
PLACEHOLDER = re.compile(r"TODO|TBD|FIXME|(?<![A-Za-z])[xX]{3,}(?![A-Za-z])|待补充|待完善|此处填写")
CJK = "\u4e00-\u9fff"
HALF_PUNCT = re.compile(r"[%s][,;:!?](?!\d)|[,;:!?][%s]|[%s]\(|\)[%s]" % (CJK, CJK, CJK, CJK))
CODE_SPAN = re.compile(r"`[^`]*`")
URL = re.compile(r"https?://\S+")
REF = re.compile(r"\{(?:表|图)[:：][^{}]*\}")


def scan(text, forbidden=(), released=False):
    """返回 [(级别, 说明)]。released 为真（文档状态是正式发布）时占位字样升为错误。"""
    out = []
    plain = REF.sub("", URL.sub("", CODE_SPAN.sub("", text)))
    m = EMOJI.search(plain)
    if m:
        out.append(("错误", "不用表情符号：%s" % _around(plain, m)))
    low = plain.lower()
    for word in forbidden:
        if word and word.lower() in low:
            out.append(("错误", "出现了项目禁用词「%s」" % word))
    m = PLACEHOLDER.search(plain)
    if m:
        out.append(("错误" if released else "提示", "有没填完的占位字样：%s" % _around(plain, m)))
    m = HALF_PUNCT.search(plain)
    if m:
        out.append(("提示", "中文语境里用全角标点：%s" % _around(plain, m)))
    return out


def _around(text, m, span=8):
    return text[max(0, m.start() - span):m.end() + span].strip()
