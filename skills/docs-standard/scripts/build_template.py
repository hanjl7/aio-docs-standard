# /// script
# requires-python = ">=3.10"
# dependencies = ["python-docx>=1.1", "pyyaml>=6", "pymupdf>=1.24"]
# ///
# -*- coding: utf-8 -*-
"""重新生成 Word 空白模板 assets/交付文档模板.docx。

用法：
    uv run build_template.py

模板由 assets/template/交付文档模板.md 按 tokens.yml 生成。改了 tokens.yml 或模板里的说明文字之后跑一遍，
再把新的模板与改动一起提交。
"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docstd import builder  # noqa: E402

ASSETS = os.path.normpath(os.path.join(HERE, "..", "assets"))


def main():
    try:
        result = builder.build(os.path.join(ASSETS, "template", "交付文档模板.md"), out_dir=ASSETS,
                               out_name="交付文档模板.docx")
    except builder.BuildError as e:
        for line, level, msg in e.problems:
            print("  %s  第 %d 行  %s" % (level, line, msg))
        sys.exit("模板生成失败：%s" % e)
    print("生成：%s（目录页码%s）" % (result["docx"], "已回填" if result["numbered"] else "待 Word 更新"))


if __name__ == "__main__":
    main()
