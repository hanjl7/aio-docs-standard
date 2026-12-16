# -*- coding: utf-8 -*-
"""用 LibreOffice 把 .docx 排成 PDF：取各标题所在页码回填目录，也用来出 PDF 与核对版面。

macOS 上没有「宋体」「黑体」这些 Windows 字体名，LibreOffice 会换成别的字体甚至方框。
这里只在临时副本里把字体名换成本机有的同类字体再转换，成品 .docx 不动。
换字体后的 PDF 分页与 Word 可能差一页上下，在 Word 里右键目录「更新域」即可对齐。
"""
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile

MAC_FONTS = {"宋体": "Songti SC", "黑体": "Heiti SC", "楷体": "Kaiti SC", "仿宋": "STFangsong",
             "微软雅黑": "PingFang SC", "等线": "PingFang SC"}
MAC_FONTS_CONF = """<?xml version="1.0"?>
<!DOCTYPE fontconfig SYSTEM "fonts.dtd">
<fontconfig>
  <dir>/System/Library/Fonts</dir>
  <dir>/System/Library/Fonts/Supplemental</dir>
  <dir>/Library/Fonts</dir>
  <dir>~/Library/Fonts</dir>
  <cachedir>{cache}</cachedir>
</fontconfig>
"""


class RenderError(Exception):
    pass


def find_soffice():
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    for p in ("/opt/homebrew/bin/soffice", "/Applications/LibreOffice.app/Contents/MacOS/soffice",
              r"C:\Program Files\LibreOffice\program\soffice.exe"):
        if os.path.isfile(p):
            return p
    return None


def _substitute_fonts(src, dst, mapping):
    """只换字体属性里的字体名（rFonts 与字体表），正文里提到的「宋体」两个字不动。"""
    names = "|".join(map(re.escape, mapping))
    tag = re.compile(r"<w:rFonts\b[^>]*>|<w:font w:name=\"(?:%s)\"" % names)
    value = re.compile(r"\"(%s)\"" % names)

    def fix(m):
        return value.sub(lambda v: '"%s"' % mapping[v.group(1)], m.group(0))

    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("word/") and item.filename.endswith(".xml"):
                data = tag.sub(fix, data.decode("utf-8")).encode("utf-8")
            zout.writestr(item, data)


def docx_to_pdf(docx, pdf_path):
    """转 PDF，写到 pdf_path。没装 LibreOffice 时抛 RenderError。"""
    soffice = find_soffice()
    if not soffice:
        raise RenderError("没找到 LibreOffice（soffice 命令）")
    with tempfile.TemporaryDirectory() as tmp:
        copy = os.path.join(tmp, "render.docx")
        env = dict(os.environ)
        if sys.platform == "darwin":
            _substitute_fonts(docx, copy, MAC_FONTS)
            conf = os.path.join(tmp, "fonts.conf")
            with open(conf, "w", encoding="utf-8") as f:
                f.write(MAC_FONTS_CONF.format(cache=os.path.join(tmp, "fc-cache")))
            env["FONTCONFIG_FILE"] = conf
        else:
            shutil.copyfile(docx, copy)
        profile = "file:///" + os.path.join(tmp, "profile").replace(os.sep, "/").lstrip("/")
        try:
            subprocess.run([soffice, "--headless", "-env:UserInstallation=" + profile, "--convert-to", "pdf",
                            "--outdir", tmp, copy], check=True, stdout=subprocess.DEVNULL,
                           stderr=subprocess.DEVNULL, env=env, timeout=300)
        except (OSError, subprocess.SubprocessError) as e:
            raise RenderError("LibreOffice 转 PDF 失败：%s" % e)
        out = os.path.join(tmp, "render.pdf")
        if not os.path.isfile(out):
            raise RenderError("LibreOffice 没有产出 PDF")
        os.makedirs(os.path.dirname(os.path.abspath(pdf_path)), exist_ok=True)
        shutil.copyfile(out, pdf_path)
    return pdf_path


def pdf_outline(pdf_path):
    """PDF 书签（即各级标题）：[(级别, 标题, 页码)]。"""
    import pymupdf
    with pymupdf.open(pdf_path) as pdf:
        return [(lvl, re.sub(r"\s+", " ", title).strip(), page) for lvl, title, page in pdf.get_toc()]


def pdf_to_png(pdf_path, out_dir, pages=None, dpi=80):
    """把指定页渲染成 PNG，返回文件路径列表。pages 从 1 起，省略时全部。"""
    import pymupdf
    os.makedirs(out_dir, exist_ok=True)
    stem = os.path.splitext(os.path.basename(pdf_path))[0]
    out = []
    with pymupdf.open(pdf_path) as pdf:
        for no in pages or range(1, pdf.page_count + 1):
            if 1 <= no <= pdf.page_count:
                path = os.path.join(out_dir, "%s-p%02d.png" % (stem, no))
                pdf[no - 1].get_pixmap(dpi=dpi).save(path)
                out.append(path)
    return out
