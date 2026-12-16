# /// script
# requires-python = ">=3.10"
# dependencies = ["python-docx>=1.1", "pyyaml>=6", "pymupdf>=1.24"]
# ///
# -*- coding: utf-8 -*-
"""把 Markdown 源稿生成规范版式的 Word。

用法：
    uv run build_docx.py 源稿.md [--out 输出目录] [--config docs-standard.yml] [--pdf] [--png 目录]

源稿写法见规范第 3 章。源稿有错误时逐条列出、不出文档；改内容一律改源稿后重新生成，
不直接改成品 Word，下次生成会覆盖。
--pdf 同时留一份 PDF；--png 把每一页渲染成图片放到指定目录，供逐页核对版面。
这两项与目录页码回填都要本机装有 LibreOffice（soffice 命令）。
"""
import argparse
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docstd import builder, render  # noqa: E402


def main():
    ap = argparse.ArgumentParser(description="Markdown 源稿生成规范版式 Word")
    ap.add_argument("source", help="Markdown 源稿")
    ap.add_argument("--out", help="输出目录，默认与源稿同目录")
    ap.add_argument("--config", help="项目配置 docs-standard.yml，默认从源稿目录向上找")
    ap.add_argument("--pdf", action="store_true", help="同时输出 PDF")
    ap.add_argument("--png", metavar="目录", help="把每一页渲染成 PNG 放到这个目录")
    args = ap.parse_args()
    try:
        result = builder.build(args.source, out_dir=args.out, config_path=args.config,
                               want_pdf=args.pdf or bool(args.png))
    except builder.BuildError as e:
        for line, level, msg in e.problems:
            print("  %s  第 %d 行  %s" % (level, line, msg))
        sys.exit("生成失败：%s，改完再生成。" % e)
    for line, level, msg in result["problems"]:
        print("  %s  第 %d 行  %s" % (level, line, msg))
    c = result["counts"]
    print("生成：%s（标题 %d 个，图 %d 张，表 %d 张，目录页码%s）" % (
        result["docx"], c["标题"], c["图"], c["表"], "已回填" if result["numbered"] else "待 Word 更新"))
    if result["pdf"]:
        if args.png:
            pages = render.pdf_to_png(result["pdf"], args.png)
            print("页面图片：%s（%d 页）" % (args.png, len(pages)))
        if args.pdf:
            print("PDF：%s" % result["pdf"])
        else:
            os.remove(result["pdf"])


if __name__ == "__main__":
    main()
