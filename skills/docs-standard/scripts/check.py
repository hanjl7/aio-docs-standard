# /// script
# requires-python = ">=3.10"
# dependencies = ["python-docx>=1.1", "pyyaml>=6"]
# ///
# -*- coding: utf-8 -*-
"""按规范校验 Word 成品或 Markdown 源稿。

用法：
    uv run check.py 文件.docx [文件2.md …] [--word] [--config docs-standard.yml] [--strict]

.docx 核对页面、封面、修订记录、页眉页脚、标题编号、字体字号、表格、图与题注；
.md 核对文件骨架、标识表、修订记录、标题编号、表格、图、引用与指令。
--word 表示这份 .md 要拿去生成 Word，再多查几项（每张表有表题、图片是 PNG 或 JPG、不含 mermaid）。
有「错误」时退出码为 1；加 --strict 后有「提示」也算不通过。
"""
import argparse
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docstd import builder, check_docx, mdsrc  # noqa: E402
from docstd.tokens import load_config, load_tokens  # noqa: E402


def check_md(path, tokens, cfg, for_word):
    with open(path, encoding="utf-8") as f:
        src = mdsrc.parse(f.read(), tokens)
    builder.precheck(src, path, tokens, cfg, for_word=for_word)
    return [(level, "第 %d 行" % line, msg) for line, level, msg in src.problems]


def main():
    ap = argparse.ArgumentParser(description="按规范校验 Word 成品或 Markdown 源稿")
    ap.add_argument("files", nargs="+", help=".docx 或 .md 文件")
    ap.add_argument("--word", action="store_true", help=".md 按「要生成 Word 的源稿」来查")
    ap.add_argument("--config", help="项目配置 docs-standard.yml，默认从文件所在目录向上找")
    ap.add_argument("--strict", action="store_true", help="有提示也算不通过")
    args = ap.parse_args()
    tokens = load_tokens()
    failed = False
    for path in args.files:
        ext = os.path.splitext(path)[1].lower()
        cfg = load_config(start=path, path=args.config)
        if ext == ".docx":
            findings = check_docx.check(path, tokens, cfg)
        elif ext == ".md":
            findings = check_md(path, tokens, cfg, args.word)
        else:
            sys.exit("只认 .docx 与 .md：%s" % path)
        errors = sum(1 for f in findings if f[0] == mdsrc.ERROR)
        hints = len(findings) - errors
        print(path)
        for level, where, msg in sorted(findings, key=lambda f: f[0] != mdsrc.ERROR):
            print("  %s  %s  %s" % (level, where, msg))
        print("  合计：错误 %d 条，提示 %d 条%s" % (errors, hints, "" if findings else "，符合规范"))
        failed = failed or errors > 0 or (args.strict and hints > 0)
    sys.exit(1 if failed else 0)


if __name__ == "__main__":
    main()
