#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
generate_docx.py — 根据 content.json 和格式配置生成公文 Word 文档
用法: python generate_docx.py --content content.json --format formats/default.json --output 输出文件.docx
"""

import argparse
import json
import platform
import shutil
import subprocess
import sys
from pathlib import Path

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


ALIGNMENT_MAP = {
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "left": WD_ALIGN_PARAGRAPH.LEFT,
}

# fonts/ 目录中的字体文件名 → 字体显示名称映射
# 字体显示名称 → fonts/ 目录中的文件名
# 同一文件可有多个别名（版头有时用"小标宋简体"，有时用"方正小标宋简体"）
BUNDLED_FONT_MAP = {
    "仿宋_GB2312":   "仿宋_GB2312.ttf",   # 含下划线为正式名
    "仿宋GB2312":    "仿宋_GB2312.ttf",
    "楷体_GB2312":   "楷体_GB2312.ttf",   # 含下划线为正式名
    "楷体GB2312":    "楷体_GB2312.ttf",
    "方正小标宋简体": "方正小标宋简.TTF",
    "方正小标宋简":  "方正小标宋简.TTF",
    "小标宋简体":    "方正小标宋简.TTF",   # 版头别名
}

# 脚本所在目录的上一级即项目根目录
_SCRIPT_DIR = Path(__file__).parent
_FONTS_DIR = _SCRIPT_DIR.parent / "fonts"


def get_bundled_fonts() -> dict[str, Path]:
    """返回 fonts/ 目录中可用的字体：{显示名: 文件路径}"""
    available = {}
    if _FONTS_DIR.is_dir():
        for font_name, filename in BUNDLED_FONT_MAP.items():
            path = _FONTS_DIR / filename
            if path.exists():
                available[font_name] = path
    return available


def install_fonts_linux(font_paths: list[Path]) -> bool:
    """在 Linux/WSL 环境下将字体复制到 ~/.fonts/ 并刷新字体缓存"""
    dest_dir = Path.home() / ".fonts"
    dest_dir.mkdir(exist_ok=True)
    copied = []
    for src in font_paths:
        dest = dest_dir / src.name
        if not dest.exists():
            shutil.copy2(src, dest)
            copied.append(src.name)
    if copied:
        subprocess.run(["fc-cache", "-f"], capture_output=True)
        print(f"[字体] 已安装到 ~/.fonts/：{', '.join(copied)}")
    return True


def check_fonts(fmt: dict) -> None:
    """检测格式配置中引用的字体，优先使用 fonts/ 目录中的内置字体。
    Linux/WSL 环境下自动将内置字体安装到用户字体目录。"""
    fonts_needed: set[str] = set()
    fonts_needed.add(fmt.get("title", {}).get("font", ""))
    fonts_needed.add(fmt.get("body", {}).get("font", ""))
    fonts_needed.add(fmt.get("header", {}).get("issuing_authority_font", ""))
    for h in fmt.get("headings", {}).values():
        fonts_needed.add(h.get("font", ""))
    fonts_needed.discard("")

    bundled = get_bundled_fonts()
    system = platform.system()

    fonts_to_install = []
    for font in fonts_needed:
        if font in bundled:
            fonts_to_install.append(bundled[font])
        # Windows：直接引用字体名，Word 会从系统或文档中解析

    if fonts_to_install and system in ("Linux",):
        install_fonts_linux(fonts_to_install)

    # 检查未覆盖的字体
    missing = fonts_needed - set(bundled.keys()) - {"黑体", "宋体", "微软雅黑"}
    if missing and system == "Linux":
        print(f"[警告] 以下字体未内置，Word 渲染时将使用替代字体：{', '.join(missing)}", file=sys.stderr)
    elif missing and system == "Windows":
        print(f"[提示] 以下字体需在 Windows 中手动安装：{', '.join(missing)}", file=sys.stderr)


def set_paragraph_format(para, cfg: dict, indent_emu: int = 0) -> None:
    """设置段落格式：对齐、行距、缩进、段前段后"""
    pf = para.paragraph_format
    alignment = cfg.get("alignment", "justify")
    pf.alignment = ALIGNMENT_MAP.get(alignment, WD_ALIGN_PARAGRAPH.JUSTIFY)

    rule = cfg.get("line_spacing_rule")
    if rule == "exact":
        from docx.enum.text import WD_LINE_SPACING
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(cfg.get("line_spacing_pt", 29))
    elif rule == "multiple":
        from docx.enum.text import WD_LINE_SPACING
        pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        pf.line_spacing = cfg.get("line_spacing_pt", 1.0)

    pf.space_before = Pt(cfg.get("space_before_pt", 0))
    pf.space_after = Pt(cfg.get("space_after_pt", 0))

    if indent_emu:
        pf.first_line_indent = indent_emu


def set_run_font(run, font_name: str, size_pt: int, bold: bool = False, color_hex: str = None) -> None:
    """设置 run 的字体、字号、加粗、颜色"""
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)
    if color_hex and color_hex != "black":
        if color_hex == "red":
            run.font.color.rgb = RGBColor(0xC0, 0x00, 0x00)
        else:
            r, g, b = int(color_hex[0:2], 16), int(color_hex[2:4], 16), int(color_hex[4:6], 16)
            run.font.color.rgb = RGBColor(r, g, b)


def add_separator_line(doc: Document, width_pt: float, color: str = "C00000") -> None:
    """添加水平分隔线（通过段落底部边框实现），color 为六位十六进制颜色"""
    color = color.lstrip("#").upper()
    para = doc.add_paragraph()
    pPr = para._element.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(int(width_pt * 8)))
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), color)
    pBdr.append(bottom)
    pPr.append(pBdr)
    para.paragraph_format.space_before = Pt(0)
    para.paragraph_format.space_after = Pt(0)


def apply_page_setup(doc: Document, page_cfg: dict) -> None:
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(page_cfg.get("margin_top_cm", 3.7))
    section.bottom_margin = Cm(page_cfg.get("margin_bottom_cm", 3.5))
    section.left_margin = Cm(page_cfg.get("margin_left_cm", 2.8))
    section.right_margin = Cm(page_cfg.get("margin_right_cm", 2.6))
    section.header_distance = Cm(page_cfg.get("header_distance_cm", 2.5))
    section.footer_distance = Cm(page_cfg.get("footer_distance_cm", 2.5))


def add_header(doc: Document, header_cfg: dict, issuing_authority: str) -> None:
    """添加版头：发文机关名称"""
    if not issuing_authority:
        return
    header = doc.sections[0].header
    para = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = para.add_run(issuing_authority)
    set_run_font(
        run,
        header_cfg.get("issuing_authority_font", "小标宋简体"),
        header_cfg.get("issuing_authority_size", 22),
        color_hex=header_cfg.get("issuing_authority_color", "red"),
    )


def add_footer_page_number(doc: Document, footer_cfg: dict) -> None:
    """添加页脚页码"""
    if not footer_cfg.get("page_number", True):
        return
    footer = doc.sections[0].footer
    para = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    para.alignment = ALIGNMENT_MAP.get(footer_cfg.get("page_number_alignment", "center"), WD_ALIGN_PARAGRAPH.CENTER)
    fmt = footer_cfg.get("page_number_format", "— {n} —")
    prefix, suffix = (fmt.split("{n}") + [""])[:2]

    if prefix:
        run = para.add_run(prefix)
        set_run_font(run, footer_cfg.get("page_number_font", "仿宋GB2312"), footer_cfg.get("page_number_size", 14))

    fldChar1 = OxmlElement("w:fldChar")
    fldChar1.set(qn("w:fldCharType"), "begin")
    instrText = OxmlElement("w:instrText")
    instrText.text = " PAGE "
    fldChar2 = OxmlElement("w:fldChar")
    fldChar2.set(qn("w:fldCharType"), "end")
    run_page = para.add_run()
    run_page._r.append(fldChar1)
    run_page._r.append(instrText)
    run_page._r.append(fldChar2)
    set_run_font(run_page, footer_cfg.get("page_number_font", "仿宋GB2312"), footer_cfg.get("page_number_size", 14))

    if suffix:
        run = para.add_run(suffix)
        set_run_font(run, footer_cfg.get("page_number_font", "仿宋GB2312"), footer_cfg.get("page_number_size", 14))


def add_table(doc: Document, block: dict, fmt: dict) -> None:
    """生成表格，支持列宽、边框、表头/正文行格式"""
    headers = block.get("headers", [])
    rows = block.get("rows", [])
    caption = block.get("caption", "")
    col_count = len(headers) if headers else (len(rows[0]) if rows else 0)
    if col_count == 0:
        return

    # 表格标题（Caption 样式）：方正小标宋简体 22pt 居中，行距固定29磅，段后12磅
    if caption:
        cs = fmt.get("custom_styles", {}).get("Caption", {})
        caption_cfg = {
            "font": cs.get("font", "方正小标宋简体"),
            "size": cs.get("size", 22),
            "bold": cs.get("bold", False),
            "alignment": cs.get("alignment", "center"),
            "line_spacing_rule": cs.get("line_spacing_rule", "exact"),
            "line_spacing_pt": cs.get("line_spacing_pt", 29),
            "space_before_pt": cs.get("space_before_pt", 0),
            "space_after_pt": cs.get("space_after_pt", 12),
        }
        para = doc.add_paragraph()
        set_paragraph_format(para, caption_cfg)
        run = para.add_run(caption)
        set_run_font(run, caption_cfg["font"], caption_cfg["size"], bold=caption_cfg["bold"])

    table = doc.add_table(rows=0, cols=col_count)

    # 从 fmt.tables 取第一个匹配的格式配置（按列数匹配）
    tbl_fmts = fmt.get("tables", [])
    tbl_cfg = next((t for t in tbl_fmts if t.get("cols") == col_count), tbl_fmts[0] if tbl_fmts else {})

    hr_cfg = tbl_cfg.get("header_row", {})
    br_cfg = tbl_cfg.get("body_row", {})
    col_widths = tbl_cfg.get("column_widths_cm", [])
    borders_cfg = tbl_cfg.get("borders", {})

    # 设置表格布局为固定列宽（确保列宽生效）
    tbl_pr = table._element.find(qn("w:tblPr"))
    if tbl_pr is None:
        tbl_pr = OxmlElement("w:tblPr")
        table._element.insert(0, tbl_pr)
    tbl_layout = OxmlElement("w:tblLayout")
    tbl_layout.set(qn("w:type"), "fixed")
    tbl_pr.append(tbl_layout)

    # 设置表格级边框
    if borders_cfg:
        tbl_pr = table._element.find(qn("w:tblPr"))
        tbl_borders = OxmlElement("w:tblBorders")
        for side, binfo in borders_cfg.items():
            el = OxmlElement(f"w:{side}")
            el.set(qn("w:val"), binfo.get("style", "single"))
            el.set(qn("w:sz"), str(int(binfo.get("size_pt", 1) * 8)))
            color = binfo.get("color", "auto").lstrip("#")
            el.set(qn("w:color"), color if color != "auto" else "auto")
            tbl_borders.append(el)
        tbl_pr.append(tbl_borders)

    def fill_row(row_el, texts: list, cfg: dict) -> None:
        font = cfg.get("font", "仿宋_GB2312")
        size = cfg.get("size", 12)
        bold = cfg.get("bold", False)
        color_hex = cfg.get("color", "").lstrip("#") or None
        bg = cfg.get("background", "").lstrip("#") or None
        alignment = cfg.get("alignment", "center")
        for ci, cell in enumerate(row_el.cells):
            text = texts[ci] if ci < len(texts) else ""
            para = cell.paragraphs[0]
            para.alignment = ALIGNMENT_MAP.get(alignment, WD_ALIGN_PARAGRAPH.CENTER)
            run = para.add_run(str(text))
            set_run_font(run, font, size, bold=bold, color_hex=color_hex)
            # 列宽
            if col_widths and ci < len(col_widths) and col_widths[ci]:
                tcPr = cell._element.find(qn("w:tcPr"))
                if tcPr is None:
                    tcPr = OxmlElement("w:tcPr")
                    cell._element.insert(0, tcPr)
                # 移除旧 tcW 再写入，避免重复
                for old in tcPr.findall(qn("w:tcW")):
                    tcPr.remove(old)
                tcW = OxmlElement("w:tcW")
                twips = int(col_widths[ci] / 2.54 * 1440)
                tcW.set(qn("w:w"), str(twips))
                tcW.set(qn("w:type"), "dxa")
                tcPr.insert(0, tcW)
            # 背景色
            if bg:
                tcPr = cell._element.find(qn("w:tcPr"))
                if tcPr is None:
                    tcPr = OxmlElement("w:tcPr")
                    cell._element.insert(0, tcPr)
                shd = OxmlElement("w:shd")
                shd.set(qn("w:val"), "clear")
                shd.set(qn("w:color"), "auto")
                shd.set(qn("w:fill"), bg.upper())
                tcPr.append(shd)

    # 表头行
    if headers:
        hrow = table.add_row()
        fill_row(hrow, headers, hr_cfg if hr_cfg else {"font": "黑体", "size": 12, "bold": False, "alignment": "center"})

    # 数据行
    for row_data in rows:
        drow = table.add_row()
        fill_row(drow, row_data, br_cfg if br_cfg else {"font": "仿宋_GB2312", "size": 12, "alignment": "center"})


def int_to_chinese(num: int) -> str:
    """将正整数转换为常见中文数字表示。"""
    if num <= 0:
        return str(num)

    digits = "零一二三四五六七八九"
    units = ["", "十", "百", "千"]
    parts = []
    num_str = str(num)
    length = len(num_str)

    for idx, ch in enumerate(num_str):
        digit = int(ch)
        unit = units[length - idx - 1]
        if digit == 0:
            if parts and parts[-1] != "零":
                parts.append("零")
            continue
        parts.append(digits[digit] + unit)

    result = "".join(parts).rstrip("零")
    result = result.replace("一十", "十", 1)
    while "零零" in result:
        result = result.replace("零零", "零")
    return result


def get_numbering_prefix(numbering_type: str, index: int) -> str:
    """返回标题编号前缀，index 从 0 开始"""
    number = index + 1
    if numbering_type == "chinese":
        return int_to_chinese(number) + "、"
    elif numbering_type == "chinese_bracket":
        return f"（{int_to_chinese(number)}）"
    elif numbering_type == "arabic_dot":
        return f"{number}."
    return ""


def build_document(content: dict, fmt: dict) -> Document:
    doc = Document()

    apply_page_setup(doc, fmt.get("page", {}))

    header_cfg = fmt.get("header", {})
    issuing_authority = content.get("issuing_authority", "")
    add_header(doc, header_cfg, issuing_authority)

    # 版头分隔线仅在有发文机关时添加（党政公文红线）
    if issuing_authority and header_cfg.get("separator_line", True):
        sep_color = header_cfg.get("separator_color", "C00000")
        add_separator_line(doc, header_cfg.get("separator_line_width_pt", 2), color=sep_color)

    doc_number = content.get("doc_number", "")
    if doc_number:
        num_cfg = fmt.get("doc_number", {})
        para = doc.add_paragraph()
        set_paragraph_format(para, num_cfg)
        run = para.add_run(doc_number)
        set_run_font(run, num_cfg.get("font", "仿宋GB2312"), num_cfg.get("size", 16))

    title_cfg = fmt.get("title", {})
    body_cfg = fmt.get("body", {})
    indent_emu = int(body_cfg.get("size", 16) * body_cfg.get("first_line_indent_chars", 2) * 12700)

    title_text = content.get("title", "")
    if title_text:
        para = doc.add_paragraph()
        set_paragraph_format(para, title_cfg)
        run = para.add_run(title_text)
        title_color = title_cfg.get("color", "").lstrip("#") or None
        set_run_font(run, title_cfg.get("font", "方正小标宋简体"), title_cfg.get("size", 22),
                     bold=title_cfg.get("bold", False), color_hex=title_color)

    h_counters = {"h1": 0, "h2": 0, "h3": 0}
    headings_cfg = fmt.get("headings", {})

    for block in content.get("body", []):
        block_type = block.get("type", "paragraph")
        text = block.get("text", "")

        if block_type == "paragraph":
            para = doc.add_paragraph()
            set_paragraph_format(para, body_cfg, indent_emu=indent_emu)
            run = para.add_run(text)
            set_run_font(run, body_cfg.get("font", "仿宋GB2312"), body_cfg.get("size", 16))

        elif block_type in ("h1", "h2", "h3"):
            h_cfg = headings_cfg.get(block_type, {})
            numbering_type = h_cfg.get("numbering", "")
            idx = h_counters[block_type]
            prefix = get_numbering_prefix(numbering_type, idx)
            h_counters[block_type] += 1
            if block_type == "h1":
                h_counters["h2"] = 0
                h_counters["h3"] = 0
            elif block_type == "h2":
                h_counters["h3"] = 0

            para = doc.add_paragraph()
            # 优先使用 List Paragraph 自定义样式的行距等设置
            lp_cfg = fmt.get("custom_styles", {}).get("List Paragraph", {})
            merged_cfg = {**lp_cfg, **h_cfg} if lp_cfg else h_cfg
            set_paragraph_format(para, merged_cfg, indent_emu=indent_emu)
            run = para.add_run(prefix + text)
            color_hex = h_cfg.get("color", "").lstrip("#") or None
            set_run_font(run, h_cfg.get("font", "黑体"), h_cfg.get("size", 16),
                         bold=h_cfg.get("bold", False), color_hex=color_hex)

        elif block_type == "section":
            # 章节标题：使用 List Paragraph 自定义样式（黑体/左对齐/首行缩进），文本已含编号
            lp_cfg = fmt.get("custom_styles", {}).get("List Paragraph", {})
            if not lp_cfg:
                lp_cfg = {"font": "黑体", "size": 16, "alignment": "left",
                          "line_spacing_rule": "exact", "line_spacing_pt": 29}
            para = doc.add_paragraph()
            set_paragraph_format(para, lp_cfg, indent_emu=indent_emu)
            run = para.add_run(text)
            color_hex = lp_cfg.get("color", "").lstrip("#") or None
            set_run_font(run, lp_cfg.get("font", "黑体"), lp_cfg.get("size", 16),
                         bold=lp_cfg.get("bold", False), color_hex=color_hex)

        elif block_type == "subtitle":
            # 副标题：居中，优先使用 fmt["subtitle"] 配置，回退到 body_cfg
            subtitle_cfg = fmt.get("subtitle", {})
            merged_sub = {**body_cfg, "alignment": "center", **subtitle_cfg}
            para = doc.add_paragraph()
            set_paragraph_format(para, merged_sub)
            run = para.add_run(text)
            set_run_font(
                run,
                merged_sub.get("font", body_cfg.get("font", "仿宋_GB2312")),
                merged_sub.get("size", body_cfg.get("size", 16)),
                bold=merged_sub.get("bold", False),
            )

        elif block_type == "date_line":
            # 日期/机构行：左对齐，正文格式，无首行缩进
            para = doc.add_paragraph()
            dl_cfg = {**body_cfg, "alignment": "left"}
            set_paragraph_format(para, dl_cfg, indent_emu=0)
            run = para.add_run(text)
            set_run_font(run, body_cfg.get("font", "仿宋_GB2312"), body_cfg.get("size", 16))

        elif block_type == "mixed":
            # 混合样式段落：支持 runs 数组，每个 run 可独立设 bold/font/size
            # 用于"序号+标题至冒号加粗、冒号后正文不加粗"等局部加粗场景
            # runs 格式：[{"text": "...", "bold": true/false, "font": "可选", "size": 可选}, ...]
            para = doc.add_paragraph()
            set_paragraph_format(para, body_cfg, indent_emu=indent_emu)
            for run_spec in block.get("runs", []):
                run_text = run_spec.get("text", "")
                run_bold = run_spec.get("bold", False)
                run_font = run_spec.get("font", body_cfg.get("font", "仿宋_GB2312"))
                run_size = run_spec.get("size", body_cfg.get("size", 16))
                r = para.add_run(run_text)
                set_run_font(r, run_font, run_size, bold=run_bold)

        elif block_type == "table":
            add_table(doc, block, fmt)

        elif block_type == "page_break":
            # 分页符
            para = doc.add_paragraph()
            run = para.add_run()
            run._r.append(OxmlElement("w:br"))
            run._r[-1].set(qn("w:type"), "page")
            para.paragraph_format.space_before = Pt(0)
            para.paragraph_format.space_after = Pt(0)

        elif block_type == "separator":
            # 将分隔线作为上一段落的底部边框，避免产生额外空行
            sep_color = block.get("color", "000000").lstrip("#").upper()
            sep_width = block.get("width_pt", 1.0)
            target_para = doc.paragraphs[-1] if doc.paragraphs else None
            if target_para is not None:
                pPr = target_para._element.get_or_add_pPr()
                pBdr = pPr.find(qn("w:pBdr"))
                if pBdr is None:
                    pBdr = OxmlElement("w:pBdr")
                    pPr.append(pBdr)
                bottom = OxmlElement("w:bottom")
                bottom.set(qn("w:val"), "single")
                bottom.set(qn("w:sz"), str(int(sep_width * 8)))
                bottom.set(qn("w:space"), "1")
                bottom.set(qn("w:color"), sep_color)
                pBdr.append(bottom)
            else:
                add_separator_line(doc, sep_width, color=sep_color)

    attachment_cfg = fmt.get("attachment", {})
    for att in content.get("attachments", []):
        para = doc.add_paragraph()
        set_paragraph_format(para, body_cfg)
        run = para.add_run(attachment_cfg.get("prefix", "附件：") + att)
        set_run_font(run, attachment_cfg.get("label_font", "仿宋GB2312"),
                     attachment_cfg.get("label_size", 16))

    sig_cfg = fmt.get("signature", {})
    signature = content.get("signature", "")
    date = content.get("date", "")
    if signature or date:
        for line in filter(None, [signature, date]):
            para = doc.add_paragraph()
            set_paragraph_format(para, sig_cfg)
            run = para.add_run(line)
            set_run_font(run, sig_cfg.get("font", "仿宋GB2312"), sig_cfg.get("size", 16))

    subject_cfg = fmt.get("subject_line", {})
    subject_words = content.get("subject_words", [])
    if subject_words:
        para = doc.add_paragraph()
        set_paragraph_format(para, body_cfg)
        run = para.add_run(subject_cfg.get("prefix", "主题词：") + "  ".join(subject_words))
        set_run_font(run, subject_cfg.get("font", "仿宋GB2312"), subject_cfg.get("size", 16))

    add_footer_page_number(doc, fmt.get("footer", {}))

    return doc


def main():
    parser = argparse.ArgumentParser(description="生成公文 Word 文档")
    parser.add_argument("--content", required=True, help="content.json 路径")
    parser.add_argument("--format", required=True, help="格式配置 JSON 路径")
    parser.add_argument("--output", required=True, help="输出 .docx 文件路径")
    args = parser.parse_args()

    content_path = Path(args.content)
    format_path = Path(args.format)
    output_path = Path(args.output)

    if not content_path.exists():
        print(f"[错误] content 文件不存在: {content_path}", file=sys.stderr)
        sys.exit(1)
    if not format_path.exists():
        print(f"[错误] 格式配置文件不存在: {format_path}", file=sys.stderr)
        sys.exit(1)

    with open(content_path, encoding="utf-8") as f:
        content = json.load(f)
    with open(format_path, encoding="utf-8") as f:
        fmt = json.load(f)

    check_fonts(fmt)
    doc = build_document(content, fmt)
    doc.save(output_path)
    print(f"[完成] 文档已生成：{output_path.resolve()}")


if __name__ == "__main__":
    main()
