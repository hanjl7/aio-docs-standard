# -*- coding: utf-8 -*-
"""配套工具的测试。

    uv run --with pytest --with python-docx --with pyyaml --with pymupdf pytest tests -q

装了 LibreOffice 时走目录页码回填这条路，没装时走「留给 Word 更新」那条路，两条路都要通过。
"""
import os
import sys
import zipfile

import pytest
from docx import Document
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SKILL = os.path.join(ROOT, "skills", "docs-standard")
sys.path.insert(0, os.path.join(SKILL, "scripts"))

from docstd import builder, check_docx, mdsrc, render  # noqa: E402
from docstd.mdsrc import ERROR  # noqa: E402
from docstd.tokens import load_config, load_tokens, text_width_cm  # noqa: E402

TOKENS = load_tokens()
EXAMPLE = os.path.join(SKILL, "examples", "需求规格说明书.md")
SPEC = os.path.join(SKILL, "spec", "交付文档格式规范.md")
TEMPLATE_SRC = os.path.join(SKILL, "assets", "template", "交付文档模板.md")
TEMPLATE = os.path.join(SKILL, "assets", "交付文档模板.docx")


def errors(findings):
    """Word 校验结果 [(级别, 位置, 说明)] 里的错误说明。"""
    return [msg for level, _, msg in findings if level == ERROR]


def source_errors(src):
    """源稿问题 [(行号, 级别, 说明)] 里的错误说明。"""
    return [msg for _, level, msg in src.problems if level == ERROR]


def check_source(path, text=None, for_word=True, cfg=None):
    if text is None:
        with open(path, encoding="utf-8") as f:
            text = f.read()
    src = mdsrc.parse(text, TOKENS)
    builder.precheck(src, path, TOKENS, cfg or load_config(start=path), for_word=for_word)
    return src


@pytest.fixture(scope="session")
def example_docx(tmp_path_factory):
    out = tmp_path_factory.mktemp("example")
    return builder.build(EXAMPLE, out_dir=str(out), log=lambda *_: None)["docx"]


# ---------------------------------------------------------------------- 生成的文档符合规范

def test_generated_example_passes_the_checker(example_docx):
    assert os.path.basename(example_docx) == "DEMO_需求规格说明书_V0.2.docx"
    assert check_docx.check(example_docx, TOKENS, load_config(start=EXAMPLE)) == []


def test_build_without_libreoffice_still_conforms(tmp_path, monkeypatch):
    monkeypatch.setattr(render, "find_soffice", lambda: None)
    result = builder.build(EXAMPLE, out_dir=str(tmp_path), log=lambda *_: None)
    assert result["numbered"] is False
    assert errors(check_docx.check(result["docx"], TOKENS, load_config(start=EXAMPLE))) == []


@pytest.mark.parametrize("path", [EXAMPLE, SPEC, TEMPLATE_SRC])
def test_shipped_sources_follow_the_standard(path):
    assert check_source(path).problems == []


def test_shipped_template_follows_the_standard():
    assert errors(check_docx.check(TEMPLATE, TOKENS, load_config(start=TEMPLATE_SRC))) == []


# ---------------------------------------------------------------------- 校验脚本抓得出偏差

def _heading(doc, text):
    return next(p for p in doc.paragraphs if p.text == text)


def _mutate_margin(doc):
    doc.sections[0].left_margin = Cm(3.17)


def _mutate_heading_number(doc):
    _heading(doc, "1.1. 项目概述").runs[0].text = "1.1 项目概述"


def _mutate_heading_size(doc):
    _heading(doc, "1. 前言").runs[0].font.size = Pt(18)


def _mutate_heading_skip(doc):
    _heading(doc, "1.3. 项目目标").runs[0].text = "1.5. 项目目标"


def _mutate_header_fill(doc):
    shd = doc.tables[2].rows[0].cells[0]._tc.find(".//" + qn("w:shd"))
    shd.set(qn("w:fill"), "12368B")


def _mutate_table_number(doc):
    _heading(doc, "表2  项目目标").runs[0].text = "表9  项目目标"


def _mutate_caption_above(doc):
    cap = _heading(doc, "表2  项目目标")
    tbl = doc.tables[2]._tbl
    cap._p.getparent().remove(cap._p)
    tbl.addprevious(cap._p)


def _mutate_body_font(doc):
    p = next(p for p in doc.paragraphs if p.text.startswith("设备巡检平台（以下简称"))
    rpr = p.runs[0]._r.get_or_add_rPr()
    rfonts = rpr.makeelement(qn("w:rFonts"), {qn("w:eastAsia"): "黑体"})
    rpr.insert(0, rfonts)


def _mutate_footer(doc):
    fp = doc.sections[0].footer.paragraphs[0]
    for r in list(fp.runs):
        fp._p.remove(r._r)
    fp.add_run("第 2 页 / 共 12 页")


def _mutate_cover_version(doc):
    _heading(doc, "V0.2").runs[0].text = "V9.9"


def _mutate_figure_number(doc):
    _heading(doc, "图2-1  整体业务架构图").runs[0].text = "图1-1  整体业务架构图"


def _mutate_cover_table_style(doc):
    doc.tables[0].style = doc.styles["规范表格"]   # 带表头格式的样式会把信息表第一行整行染灰加粗


def _mutate_red_text(doc):
    from docx.shared import RGBColor
    p = next(p for p in doc.paragraphs if p.text.startswith("设备巡检平台（以下简称"))
    p.runs[0].font.color.rgb = RGBColor(0xFF, 0, 0)


@pytest.mark.parametrize("mutate, expected", [
    (_mutate_margin, "左边距应为 2.5 cm"),
    (_mutate_heading_number, "二级标题写成"),
    (_mutate_heading_size, "一级标题字号应为 16 磅"),
    (_mutate_heading_skip, "二级标题编号应为 1.3."),
    (_mutate_header_fill, "表头行用浅灰底"),
    (_mutate_table_number, "表号应为 表2"),
    (_mutate_caption_above, "表题要放在表格下方"),
    (_mutate_body_font, "正文的中文字体应为宋体"),
    (_mutate_footer, "页码与总页数要用域"),
    (_mutate_cover_version, "封面版本号 V9.9 与信息表里的 V0.2 不一致"),
    (_mutate_figure_number, "图号应为 图2-1"),
    (_mutate_red_text, "正文应为黑色"),
    (_mutate_cover_table_style, "信息表只有左列是灰底"),
])
def test_checker_reports_deviation(example_docx, tmp_path, mutate, expected):
    doc = Document(example_docx)
    mutate(doc)
    out = str(tmp_path / os.path.basename(example_docx))
    doc.save(out)
    found = errors(check_docx.check(out, TOKENS, load_config(start=EXAMPLE)))
    assert any(expected in msg for msg in found), found


# ---------------------------------------------------------------------- Markdown 源稿

def _example_text():
    with open(EXAMPLE, encoding="utf-8") as f:
        return f.read()


def test_one_numbering_slip_is_reported_once():
    text = _example_text().replace("### 1.3 项目目标", "### 1.4 项目目标").replace(
        "### 1.4 术语、定义、缩略语", "### 1.5 术语、定义、缩略语")
    numbering = [m for m in source_errors(check_source(EXAMPLE, text)) if "编号应为" in m]
    assert numbering == ["节编号应为 1.3，这里写的是 1.4"]


def test_revision_table_must_end_with_document_version():
    text = _example_text().replace("| 文档版本 | V0.2 |", "| 文档版本 | V0.3 |")
    assert "文档版本是 V0.3，修订记录最后一行却是 V0.2" in source_errors(check_source(EXAMPLE, text))


def test_broken_reference_and_missing_image_are_errors():
    text = _example_text().replace("{表:项目目标}", "{表:不存在的表}").replace(
        "images/整体业务架构图.png", "images/没有这张图.png")
    found = source_errors(check_source(EXAMPLE, text))
    assert "引用了不存在的表：不存在的表" in found
    assert "图片文件不存在：images/没有这张图.png" in found


MINIMAL = """# 示例系统 · 设计说明书

| 项 | 内容 |
|---|---|
| 文档编号 | DEMO-HLD-2026-01 |
| 文档版本 | V0.1 |
| 编制日期 | 2026-01-01 |
| 文档状态 | 草稿 |

**修订记录**

| 版本 | 日期 | 修订人 | 修订内容 |
|---|---|---|---|
| V0.1 | 2026-01-01 | 项目组 | 初稿 |

## 1. 总则

| 项 | 约定 |
|---|---|
| 时间格式 | `yyyy-MM-dd` |

```mermaid
erDiagram
    A ||--o{ B : has
```
"""


def test_captions_and_mermaid_are_only_required_for_word(tmp_path):
    path = str(tmp_path / "设计说明书.md")
    cfg = load_config()
    assert source_errors(check_source(path, MINIMAL, for_word=False, cfg=cfg)) == []
    found = source_errors(check_source(path, MINIMAL, for_word=True, cfg=cfg))
    assert any("每张表都要有表题" in m for m in found)
    assert any("mermaid" in m for m in found)


def test_forbidden_words_come_from_project_config(tmp_path):
    cfg = dict(load_config(), forbidden_words=["总则"])
    found = source_errors(check_source(str(tmp_path / "x.md"), MINIMAL, for_word=False, cfg=cfg))
    assert "出现了项目禁用词「总则」" in found


# ---------------------------------------------------------------------- 参数与规范正文一致

def _token(path):
    node = TOKENS
    for part in path.split("."):
        node = node[int(part)] if part.isdigit() else node[part]
    return node


def test_spec_parameter_appendix_matches_tokens():
    src = check_source(SPEC)
    table = next(b for b in src.blocks if b.kind == "table" and b.data["caption"] == "样式参数")
    assert len(table.data["rows"]) >= 30
    for name, value, _ in table.data["rows"]:
        actual = _token(name.strip("`"))
        if isinstance(actual, (int, float)):
            assert float(value) == float(actual), name
        else:
            assert value == actual, name


@pytest.mark.parametrize("header, rows", [
    (["序号", "名称"], [["1", "短"]]),
    (["a", "b", "c", "d", "e", "f", "g", "h"], [["x" * 40] + ["1"] * 7]),
    (["字段名", "类型", "约束说明"], [["计划编号", "文本", "格式 PLAN-YYYYMM-序号，唯一，不可修改，创建后由系统生成"]]),
])
def test_auto_widths_fill_the_text_width(header, rows):
    total = text_width_cm(TOKENS)
    widths = builder.auto_widths(header, rows, total)
    assert abs(sum(widths) - total) < 0.05
    assert min(widths) >= builder.MIN_COL_CM - 0.05


# ---------------------------------------------------------------------- PDF 渲染

def test_font_substitution_leaves_body_text_alone(example_docx, tmp_path):
    out = str(tmp_path / "sub.docx")
    render._substitute_fonts(TEMPLATE, out, {"宋体": "Songti SC"})
    with zipfile.ZipFile(out) as z:
        body, styles = z.read("word/document.xml").decode("utf-8"), z.read("word/styles.xml").decode("utf-8")
    assert "正文用小四号宋体" in body          # 正文里提到的字体名不动
    assert 'w:eastAsia="Songti SC"' in styles  # 字体属性换掉
    assert 'w:eastAsia="宋体"' not in styles


# ---------------------------------------------------------------------- 两套插件清单

def test_claude_and_codex_manifests_agree():
    import json

    def load(*parts):
        with open(os.path.join(ROOT, *parts), encoding="utf-8") as f:
            return json.load(f)

    claude, codex = load(".claude-plugin", "plugin.json"), load(".codex-plugin", "plugin.json")
    assert claude["name"] == codex["name"]
    assert claude["version"] == codex["version"]      # 版本不同步，其中一边的用户就停在旧版
    for market in (load(".claude-plugin", "marketplace.json"), load(".agents", "plugins", "marketplace.json")):
        assert [p["name"] for p in market["plugins"]] == [claude["name"]]
    assert os.path.isfile(os.path.join(ROOT, codex["skills"].strip("./"), "docs-standard", "SKILL.md"))


# ---------------------------------------------------------------------- 文档类型档案

def test_doctype_profiles_point_at_real_spec_sections():
    import re
    with open(os.path.join(SKILL, "SKILL.md"), encoding="utf-8") as f:
        listed = re.findall(r"`(doctypes/\w+\.md)`", f.read())
    assert len(listed) == 5
    sections = {b.data["number"] for b in check_source(SPEC).blocks if b.kind == "heading"}
    for rel in listed:
        with open(os.path.join(SKILL, rel), encoding="utf-8") as f:
            cited = re.findall(r"规范 (\d+\.\d+) 节", f.read())
        assert cited, rel                       # 每份档案都要指到规范里的骨架
        assert set(cited) <= sections, (rel, cited)
