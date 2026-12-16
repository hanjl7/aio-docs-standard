# -*- coding: utf-8 -*-
"""Markdown 源稿 → 规范版式 Word：先把源稿查一遍，有错不出文档；目录页码用 LibreOffice 排版后回填。"""
import os
import shutil
import tempfile

from . import mdsrc, render, textrules
from .kit import Kit
from .mdsrc import ERROR, HINT
from .tokens import load_config, load_tokens, text_width_cm

MIN_COL_CM = 1.6


class BuildError(Exception):
    def __init__(self, problems):
        super().__init__("源稿有 %d 处错误" % len(problems))
        self.problems = problems


def auto_widths(header, rows, total):
    """没写列宽时按各列文字量分配：最长的一行越长列越宽，每列不窄于 MIN_COL_CM，合计等于版心宽。"""
    weights = []
    for i in range(len(header)):
        cells = [header[i]] + [r[i] for r in rows]
        longest = max(mdsrc.display_width(mdsrc.strip_inline(seg)) for c in cells for seg in c.split("\n"))
        weights.append(min(max(longest, 4), 40))
    widths = [total * w / sum(weights) for w in weights]
    for _ in range(len(widths)):
        narrow = [i for i, w in enumerate(widths) if w < MIN_COL_CM]
        if not narrow:
            break
        rest = total - MIN_COL_CM * len(narrow)
        wide_sum = sum(w for i, w in enumerate(widths) if i not in narrow)
        widths = [MIN_COL_CM if i in narrow else w * rest / wide_sum for i, w in enumerate(widths)]
    widths = [round(w, 1) for w in widths]
    widths[-1] = round(total - sum(widths[:-1]), 1)
    return widths


def resolve_meta(src, cfg):
    """把源稿标识表与项目配置合成封面要用的全部字段。"""
    m = src.meta
    title = m["title"]
    category = cfg["category"]
    return {
        "system": cfg["system"] or m["system_short"],
        "system_short": m["system_short"],
        "title": title,
        "category": category,
        "doc_no": m.get("doc_no", ""),
        "version": m.get("version", ""),
        "date": m.get("date", ""),
        "status": m.get("status", ""),
        "doc_class": m.get("doc_class") or category + title.split("（")[0],
        "client": m.get("client") or cfg["client"],
        "vendor": m.get("vendor") or cfg["vendor"],
        "secrecy": m.get("secrecy") or cfg["secrecy"],
        "revisions": m.get("revisions", []),
    }


def output_name(meta, cfg):
    """成品文件名：项目代号_文档名_版本.docx，没配项目代号时省去前缀。"""
    parts = [cfg["project_code"], meta["title"], meta["version"]]
    return "_".join(p for p in parts if p) + ".docx"


def precheck(src, md_path, tokens, cfg, for_word=True):
    """解析之后的整篇核对：编号、引用、文字规则；for_word 时再查出 Word 才要求的几项。返回 refs。"""
    refs = mdsrc.number(src)
    mdsrc.check_refs(src, refs)
    base = os.path.dirname(os.path.abspath(md_path))
    total = text_width_cm(tokens)
    released = src.meta.get("status") == tokens["revisions"]["statuses"][0]
    short = cfg["system_short"]
    if short and src.meta.get("system_short") and short != src.meta["system_short"]:
        src.add(src.meta.get("_h1_line", 1), ERROR,
                "标题行里的系统名「%s」与项目配置的 system_short「%s」不一致" % (src.meta["system_short"], short))
    code = cfg["project_code"]
    if code and src.meta.get("doc_no") and not src.meta["doc_no"].startswith(code.replace("_", "-") + "-"):
        src.add(src.meta.get("_h1_line", 1), HINT,
                "文档编号「%s」没有用项目代号 %s 开头" % (src.meta["doc_no"], code))
    for blk in src.blocks:
        for text in mdsrc.texts_of(blk):
            for level, msg in textrules.scan(text, cfg["forbidden_words"], released):
                src.add(blk.line, level, msg)
        if blk.kind == "figure":
            path = os.path.join(base, blk.data["path"])
            if not os.path.isfile(path):
                src.add(blk.line, ERROR, "图片文件不存在：%s" % blk.data["path"])
            elif not path.lower().endswith((".png", ".jpg", ".jpeg")):
                src.add(blk.line, ERROR if for_word else HINT, "图片用 PNG 或 JPG：%s" % blk.data["path"])
            if blk.data["width"] and blk.data["width"] > total:
                src.add(blk.line, ERROR, "图片宽度 %.1f cm 超过版心宽 %.0f cm" % (blk.data["width"], total))
        elif blk.kind == "table":
            w = blk.data["widths"]
            if w and abs(sum(w) - total) > 0.05:
                src.add(blk.line, ERROR, "列宽合计 %.2f cm，应为版心宽 %.0f cm" % (sum(w), total))
            if for_word and not blk.data["caption"]:
                src.add(blk.line, ERROR, "要出 Word 的源稿每张表都要有表题，在表格下一行写「表：表题」")
        elif blk.kind == "code" and for_word and blk.data["lang"] == "mermaid":
            src.add(blk.line, ERROR, "Word 里放不了 mermaid 图，先导出成图片再用 ![图题](路径) 引用")
    if for_word and "title" in src.meta:
        meta = resolve_meta(src, cfg)
        if not meta["client"]:
            src.add(src.meta.get("_h1_line", 1), HINT, "封面的委托方是空的：在标识表加「委托方」一行，或在项目配置里写 client")
    src.problems.sort(key=lambda p: p[0])
    return refs


def _heading_label(blk):
    num, title = blk.data["number"], blk.data["title"]
    return "%s  %s" % (num, title) if num.startswith("附录") else "%s. %s" % (num, title)


def _assemble(src, refs, meta, tokens, base, entries, numbered):
    kit = Kit(tokens, "%s  %s" % (meta["system_short"], meta["title"]),
              {"title": "%s %s" % (meta["system_short"], meta["title"]), "author": meta["vendor"],
               "category": meta["doc_class"], "subject": meta["doc_no"]})
    kit.cover(meta)
    kit.revisions([[mdsrc.strip_inline(c) for c in r] for r in meta["revisions"]], meta["status"])
    kit.toc(entries, numbered=numbered)
    total = text_width_cm(tokens)
    n = 0
    R = lambda s: mdsrc.resolve(s, refs)  # noqa: E731
    for blk in src.blocks:
        d = blk.data
        if blk.kind == "heading":
            n += 1
            if d["level"] == 1 and n > 1 and tokens["headings"]["chapter_new_page"]:
                kit.page_break()
            kit.heading(d["level"], _heading_label(blk), anchor="_TocS%04d" % n)
        elif blk.kind == "para":
            kit.body(R(d["text"]))
        elif blk.kind == "bullet":
            kit.bullet(R(d["text"]), d["level"])
        elif blk.kind == "step":
            kit.step("%d." % d["number"], R(d["text"]))
        elif blk.kind == "note":
            kit.note(d["label"], R(d["text"]))
        elif blk.kind == "code":
            kit.code(d["lines"])
        elif blk.kind == "pagebreak":
            kit.page_break()
        elif blk.kind == "figure":
            kit.figure(os.path.join(base, d["path"]), "%s  %s" % (d["label"], R(d["caption"])), d["width"])
        elif blk.kind == "table":
            header = [R(c) for c in d["header"]]
            rows = [[R(c) for c in r] for r in d["rows"]]
            widths = d["widths"] or auto_widths(header, rows, total)
            aligns = None
            if d["aligns"] and any(d["aligns"]):
                aligns = [a or ("c" if i == 0 else "l") for i, a in enumerate(d["aligns"])]
            kit.table(header, rows, widths, caption="%s  %s" % (d["label"], R(d["caption"])), aligns=aligns)
    return kit


def build(md_path, out_dir=None, config_path=None, tokens_path=None, want_pdf=False, log=print,
          out_name=None):
    """生成 Word，返回 {"docx": 路径, "pdf": 路径或 None, "numbered": 目录页码是否已回填, "problems": 提示}。

    源稿有错误时抛 BuildError，不产出文档。
    """
    tokens = load_tokens(tokens_path)
    cfg = load_config(start=md_path, path=config_path)
    with open(md_path, encoding="utf-8") as f:
        src = mdsrc.parse(f.read(), tokens)
    refs = precheck(src, md_path, tokens, cfg, for_word=True)
    if src.errors:
        raise BuildError(src.problems)
    meta = resolve_meta(src, cfg)
    base = os.path.dirname(os.path.abspath(md_path))
    out_dir = out_dir or base
    out_path = os.path.join(out_dir, out_name or output_name(meta, cfg))
    headings = [b for b in src.blocks if b.kind == "heading"]
    labels = [(b.data["level"], _heading_label(b)) for b in headings]
    anchors = ["_TocS%04d" % i for i in range(1, len(labels) + 1)]

    def entries(pages):
        return [(lvl, label, pg, a) for (lvl, label), pg, a in zip(labels, pages, anchors)]

    pdf_out, numbered = None, False
    with tempfile.TemporaryDirectory() as tmp:
        draft = os.path.join(tmp, "draft.docx")
        pages = [""] * len(labels)
        final_pdf = None
        try:
            if not render.find_soffice():
                raise render.RenderError("没找到 LibreOffice（soffice 命令）")
            for attempt in range(4):
                _assemble(src, refs, meta, tokens, base, entries(pages), True).save(draft)
                final_pdf = render.docx_to_pdf(draft, os.path.join(tmp, "pass%d.pdf" % attempt))
                outline = render.pdf_outline(final_pdf)
                got = [t for _, t, _ in outline]
                want = [" ".join(label.split()) for _, label in labels]
                if got != want:
                    raise render.RenderError("PDF 书签与标题对不上（书签 %d 条，标题 %d 条）" % (len(got), len(want)))
                new_pages = [str(p) for _, _, p in outline]
                if new_pages == pages:
                    numbered = True
                    break
                pages = new_pages
            else:
                raise render.RenderError("目录页码排了几遍没有稳定下来")
        except (render.RenderError, ImportError) as e:
            log("提示：目录页码没有回填（%s）。用 Word 打开成品时按提示更新域，目录页码会自动生成。" % e)
            _assemble(src, refs, meta, tokens, base, entries([""] * len(labels)), False).save(draft)
            final_pdf = None
        os.makedirs(out_dir, exist_ok=True)
        shutil.copyfile(draft, out_path)
        if want_pdf:
            if final_pdf:
                pdf_out = os.path.splitext(out_path)[0] + ".pdf"
                shutil.copyfile(final_pdf, pdf_out)
            else:
                log("提示：没有产出 PDF，需要先装 LibreOffice。")
    return {"docx": out_path, "pdf": pdf_out, "numbered": numbered, "problems": src.problems,
            "counts": {"标题": len(labels), "图": sum(1 for b in src.blocks if b.kind == "figure"),
                       "表": 1 + sum(1 for b in src.blocks if b.kind == "table")}}
