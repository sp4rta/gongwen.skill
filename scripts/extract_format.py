#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
extract_format.py — 从现有 Word 文档提取格式配置，保存为 formats/<名称>.json

提取内容：
  - 页面设置（页边距、页眉页脚距离）
  - 正文段落格式（字体、字号、行距、缩进、对齐）
  - 各级标题格式（含字体颜色）
  - 自定义段落样式（List Paragraph / Caption 等）
  - 表格格式（表头/正文行样式、列宽、表格级边框）
  - 字体颜色
"""

import argparse
import json
import sys
from collections import Counter
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn


ALIGNMENT_REVERSE = {
    WD_ALIGN_PARAGRAPH.JUSTIFY: "justify",
    WD_ALIGN_PARAGRAPH.CENTER: "center",
    WD_ALIGN_PARAGRAPH.RIGHT: "right",
    WD_ALIGN_PARAGRAPH.LEFT: "left",
    None: "justify",
}

FONT_NAME_NORMALIZE = {
    "仿宋 GB2312": "仿宋_GB2312",
    "仿宋GB2312": "仿宋_GB2312",
    "楷体 GB2312": "楷体_GB2312",
    "楷体GB2312": "楷体_GB2312",
    "方正小标宋简": "方正小标宋简体",
    "小标宋简体": "方正小标宋简体",
}


def normalize_font(name: str) -> str:
    return FONT_NAME_NORMALIZE.get(name, name)


def emu_to_cm(emu) -> float:
    return round(emu / 914400 * 2.54, 2) if emu else 0.0


def emu_to_pt(emu) -> float:
    return round(emu / 12700, 1) if emu else 0.0


def twips_to_cm(twips) -> float:
    """Word 列宽单位 twips（twentieths of a point）转厘米"""
    return round(int(twips) / 1440 * 2.54, 2) if twips else 0.0


def get_run_color(run) -> str | None:
    try:
        if run.font.color and run.font.color.type is not None:
            rgb = str(run.font.color.rgb)
            if rgb not in ("000000", "auto", ""):
                return rgb
    except Exception:
        pass
    return None


def get_font_info(para) -> dict:
    info = {"font": "", "size": 0, "bold": False, "color": None}
    for run in para.runs:
        if not run.text.strip():
            continue
        name = run.font.name or ""
        rPr = run._element.rPr
        if rPr is not None:
            rf = rPr.find(qn("w:rFonts"))
            if rf is not None:
                ea = rf.get(qn("w:eastAsia"))
                if ea:
                    name = ea
        info["font"] = normalize_font(name)
        info["size"] = int(emu_to_pt(run.font.size)) if run.font.size else 0
        info["bold"] = bool(run.font.bold)
        info["color"] = get_run_color(run)
        break
    return info


def get_paragraph_size(para) -> int:
    sizes = []
    for run in para.runs:
        if run.text.strip() and run.font.size:
            sizes.append(int(emu_to_pt(run.font.size)))
    return max(sizes) if sizes else 0


def extract_paragraph_cfg(para) -> dict:
    pf = para.paragraph_format
    fi = get_font_info(para)

    line_spacing_pt = 0.0
    line_spacing_rule = "auto"
    if pf.line_spacing is not None:
        line_spacing_pt = round(emu_to_pt(pf.line_spacing), 1)
        from docx.enum.text import WD_LINE_SPACING
        if pf.line_spacing_rule == WD_LINE_SPACING.EXACTLY:
            line_spacing_rule = "exact"

    cfg: dict = {
        "font": fi["font"],
        "size": fi["size"],
        "bold": fi["bold"],
        "alignment": ALIGNMENT_REVERSE.get(pf.alignment, "justify"),
        "line_spacing_rule": line_spacing_rule,
        "line_spacing_pt": line_spacing_pt,
        "space_before_pt": round(emu_to_pt(pf.space_before), 1) if pf.space_before else 0,
        "space_after_pt": round(emu_to_pt(pf.space_after), 1) if pf.space_after else 0,
    }
    if fi["color"]:
        cfg["color"] = f"#{fi['color']}"
    if pf.first_line_indent:
        size_pt = fi["size"] if fi["size"] > 0 else 16
        cfg["first_line_indent_chars"] = round(emu_to_pt(pf.first_line_indent) / size_pt, 1)
    return cfg


def detect_title_paragraph(doc) -> object | None:
    """用启发式规则选择最可能的文档标题段落。"""
    candidates = []
    for idx, para in enumerate(doc.paragraphs[:12]):
        text = para.text.strip()
        if not text:
            continue

        pf = para.paragraph_format
        alignment = ALIGNMENT_REVERSE.get(pf.alignment, "justify")
        size = get_paragraph_size(para)
        text_len = len("".join(text.split()))
        score = (
            1 if alignment == "center" else 0,
            1 if 6 <= text_len <= 40 else 0,
            size,
            -idx,
        )
        candidates.append((score, para))

    if not candidates:
        return None
    return max(candidates, key=lambda item: item[0])[1]


def get_cell_shading(cell) -> str | None:
    shd = cell._element.find(".//" + qn("w:shd"))
    if shd is not None:
        fill = shd.get(qn("w:fill"))
        if fill and fill.upper() not in ("AUTO", "FFFFFF", ""):
            return f"#{fill.upper()}"
    return None


def extract_table_borders(tbl_element) -> dict:
    """提取表格级别边框（优先于单元格边框）"""
    borders = {}
    tbl_pr = tbl_element.find(qn("w:tblPr"))
    if tbl_pr is None:
        return borders
    tbl_borders = tbl_pr.find(qn("w:tblBorders"))
    if tbl_borders is None:
        return borders
    for side in ("top", "bottom", "left", "right", "insideH", "insideV"):
        el = tbl_borders.find(qn(f"w:{side}"))
        if el is not None:
            val = el.get(qn("w:val"), "")
            sz = el.get(qn("w:sz"), "0")
            color = el.get(qn("w:color"), "auto")
            if val and val not in ("none", "nil"):
                borders[side] = {
                    "style": val,
                    "size_pt": round(int(sz) / 8, 1),
                    "color": f"#{color}" if color != "auto" else "auto",
                }
    return borders


def extract_column_widths(table) -> list[float]:
    """提取表格各列宽度（厘米）"""
    widths = []
    if not table.rows:
        return widths
    for cell in table.rows[0].cells:
        tcPr = cell._element.find(qn("w:tcPr"))
        if tcPr is not None:
            w_el = tcPr.find(qn("w:tcW"))
            if w_el is not None:
                w_type = w_el.get(qn("w:type"), "dxa")
                w_val = w_el.get(qn("w:w"), "0")
                if w_type == "dxa":
                    widths.append(twips_to_cm(w_val))
                    continue
        widths.append(0.0)
    return widths


def extract_table_format(table) -> dict:
    result: dict = {
        "rows": len(table.rows),
        "cols": len(table.columns),
        "style": table.style.name if table.style else "Normal Table",
        "column_widths_cm": extract_column_widths(table),
        "borders": extract_table_borders(table._element),
        "header_row": {},
        "body_row": {},
    }

    if table.rows:
        for cell in table.rows[0].cells:
            for para in cell.paragraphs:
                if para.runs:
                    fi = get_font_info(para)
                    pf = para.paragraph_format
                    cell_info: dict = {
                        "font": fi["font"],
                        "size": fi["size"],
                        "bold": fi["bold"],
                        "alignment": ALIGNMENT_REVERSE.get(pf.alignment, "center"),
                    }
                    if fi["color"]:
                        cell_info["color"] = f"#{fi['color']}"
                    bg = get_cell_shading(cell)
                    if bg:
                        cell_info["background"] = bg
                    result["header_row"] = cell_info
                    break
            if result["header_row"]:
                break

    if len(table.rows) > 1:
        for cell in table.rows[1].cells:
            for para in cell.paragraphs:
                if para.runs:
                    fi = get_font_info(para)
                    pf = para.paragraph_format
                    cell_info = {
                        "font": fi["font"],
                        "size": fi["size"],
                        "bold": fi["bold"],
                        "alignment": ALIGNMENT_REVERSE.get(pf.alignment, "left"),
                    }
                    if fi["color"]:
                        cell_info["color"] = f"#{fi['color']}"
                    bg = get_cell_shading(cell)
                    if bg:
                        cell_info["background"] = bg
                    result["body_row"] = cell_info
                    break
            if result["body_row"]:
                break

    return result


def extract_body_format(body_paras: list) -> dict:
    if not body_paras:
        return {
            "font": "仿宋_GB2312", "size": 16, "alignment": "justify",
            "first_line_indent_chars": 2, "line_spacing_rule": "exact",
            "line_spacing_pt": 29, "space_before_pt": 0, "space_after_pt": 0,
        }
    font_counter: Counter = Counter()
    for p in body_paras:
        fi = get_font_info(p)
        if fi["font"]:
            font_counter[fi["font"]] += 1

    best_font = font_counter.most_common(1)[0][0] if font_counter else ""
    for para in body_paras:
        fi = get_font_info(para)
        pf = para.paragraph_format
        alignment = ALIGNMENT_REVERSE.get(pf.alignment, "justify")
        if fi["font"] == best_font and alignment != "center":
            cfg = extract_paragraph_cfg(para)
            cfg["first_line_indent_chars"] = cfg.get("first_line_indent_chars", 2)
            return cfg

    cfg = extract_paragraph_cfg(body_paras[0])
    cfg["first_line_indent_chars"] = cfg.get("first_line_indent_chars", 2)
    return cfg


def extract_from_docx(docx_path: Path, format_name: str, description: str = "") -> dict:
    doc = Document(str(docx_path))
    section = doc.sections[0]

    result: dict = {
        "name": format_name,
        "description": description or f"从 {docx_path.name} 提取的格式",
        "page": {
            "paper_size": "A4",
            "margin_top_cm": emu_to_cm(section.top_margin),
            "margin_bottom_cm": emu_to_cm(section.bottom_margin),
            "margin_left_cm": emu_to_cm(section.left_margin),
            "margin_right_cm": emu_to_cm(section.right_margin),
            "header_distance_cm": emu_to_cm(section.header_distance),
            "footer_distance_cm": emu_to_cm(section.footer_distance),
        },
        "header": {
            "issuing_authority_font": "小标宋简体",
            "issuing_authority_size": 22,
            "issuing_authority_color": "red",
            "separator_line": True,
            "separator_line_width_pt": 2,
        },
        "doc_number": {"font": "仿宋_GB2312", "size": 16, "alignment": "center"},
        "title": {
            "font": "方正小标宋简体", "size": 22, "bold": False,
            "alignment": "center", "space_before_pt": 0, "space_after_pt": 0,
        },
        "subject_line": {"font": "仿宋_GB2312", "size": 16, "prefix": "主题词："},
        "body": {},
        "headings": {"h1": {}, "h2": {}, "h3": {}},
        # 自定义样式
        "custom_styles": {},
        "tables": [],
        "footer": {
            "page_number": True,
            "page_number_font": "仿宋_GB2312",
            "page_number_size": 14,
            "page_number_alignment": "center",
            "page_number_format": "— {n} —",
        },
        "attachment": {"label_font": "仿宋_GB2312", "label_size": 16, "prefix": "附件："},
        "signature": {"font": "仿宋_GB2312", "size": 16, "alignment": "right", "date_format": "〇年〇月〇日"},
    }

    # 标准标题样式名
    heading_map = {
        "Heading 1": "h1", "Heading 2": "h2", "Heading 3": "h3",
        "标题 1": "h1", "标题 2": "h2", "标题 3": "h3",
    }
    # 正文样式白名单（含自定义名称）
    body_style_names = {"Normal", "正文", "", "正文（首行缩进2字符）", "Body Text", "正文缩进"}
    # 需要提取的自定义样式
    custom_style_targets = {"List Paragraph", "Caption"}

    body_paras = []
    custom_style_samples: dict[str, list] = {}

    for para in doc.paragraphs:
        style_name = para.style.name if para.style else ""
        text = para.text.strip()
        if not text:
            continue

        if style_name in heading_map:
            key = heading_map[style_name]
            if not result["headings"][key]:
                cfg = extract_paragraph_cfg(para)
                cfg.update({
                    "numbering": "chinese" if key == "h1" else (
                        "chinese_bracket" if key == "h2" else "arabic_dot"),
                    "numbering_format": "一、二、三" if key == "h1" else (
                        "（一）（二）（三）" if key == "h2" else "1. 2. 3."),
                })
                result["headings"][key] = cfg

        elif style_name in body_style_names:
            body_paras.append(para)

        elif style_name in custom_style_targets:
            custom_style_samples.setdefault(style_name, []).append(para)

    result["body"] = extract_body_format(body_paras)

    # 提取自定义样式
    for style_name, paras in custom_style_samples.items():
        result["custom_styles"][style_name] = extract_paragraph_cfg(paras[0])

    # 提取文档标题完整格式，避免简单取首段导致误判为机关名或文号
    title_para = detect_title_paragraph(doc)
    if title_para is not None and title_para.runs:
        cfg = extract_paragraph_cfg(title_para)
        result["title"].update(cfg)

    # 补全未提取到的标题
    defaults = {
        "h1": {"font": "黑体", "size": 16, "bold": False, "alignment": "justify",
               "numbering": "chinese", "numbering_format": "一、二、三",
               "line_spacing_rule": "exact", "line_spacing_pt": 29},
        "h2": {"font": "楷体_GB2312", "size": 16, "bold": False, "alignment": "justify",
               "numbering": "chinese_bracket", "numbering_format": "（一）（二）（三）",
               "line_spacing_rule": "exact", "line_spacing_pt": 29},
        "h3": {"font": "仿宋_GB2312", "size": 16, "bold": True, "alignment": "justify",
               "numbering": "arabic_dot", "numbering_format": "1. 2. 3.",
               "line_spacing_rule": "exact", "line_spacing_pt": 29},
    }
    for k, v in defaults.items():
        if not result["headings"][k]:
            result["headings"][k] = v

    # 提取表格格式
    for i, table in enumerate(doc.tables):
        tbl_fmt = extract_table_format(table)
        tbl_fmt["table_index"] = i
        result["tables"].append(tbl_fmt)

    return result


def print_summary(fmt: dict) -> None:
    print("\n===== 格式提取摘要 =====")
    print(f"名称：{fmt['name']}")
    p = fmt["page"]
    print(f"页边距：上{p['margin_top_cm']}cm 下{p['margin_bottom_cm']}cm "
          f"左{p['margin_left_cm']}cm 右{p['margin_right_cm']}cm")
    body = fmt.get("body", {})
    print(f"正文：{body.get('font','')} {body.get('size','')}磅 "
          f"行距{body.get('line_spacing_pt','')}磅 对齐:{body.get('alignment','')}")
    for k in ("h1", "h2", "h3"):
        h = fmt["headings"].get(k, {})
        c = f" 颜色:{h['color']}" if h.get("color") else ""
        print(f"{k}：{h.get('font','')} {h.get('size','')}磅 "
              f"加粗:{h.get('bold',False)} 编号:{h.get('numbering','')}{c}")
    if fmt.get("title", {}).get("color"):
        print(f"文档标题颜色：{fmt['title']['color']}")
    cs = fmt.get("custom_styles", {})
    if cs:
        print(f"\n自定义样式（{len(cs)}个）：")
        for sname, cfg in cs.items():
            print(f"  [{sname}] {cfg.get('font','')} {cfg.get('size','')}磅 "
                  f"对齐:{cfg.get('alignment','')} 行距:{cfg.get('line_spacing_pt','')}磅")
    tables = fmt.get("tables", [])
    if tables:
        print(f"\n表格（共{len(tables)}个）：")
        for t in tables:
            hr = t.get("header_row", {})
            br = t.get("body_row", {})
            cols = t.get("column_widths_cm", [])
            borders = t.get("borders", {})
            print(f"  表格{t['table_index']+1}（{t['rows']}行×{t['cols']}列）")
            print(f"    列宽(cm)：{cols}")
            if borders:
                b = next(iter(borders.values()))
                print(f"    边框：{b.get('style','')} {b.get('size_pt','')}pt")
            print(f"    表头：{hr.get('font','')} {hr.get('size','')}磅 对齐:{hr.get('alignment','')}")
            print(f"    正文：{br.get('font','')} {br.get('size','')}磅 对齐:{br.get('alignment','')}")
    print("========================\n")


def main():
    parser = argparse.ArgumentParser(description="从现有 Word 文档提取格式配置")
    parser.add_argument("--input", required=True, help="源 .docx 文件路径")
    parser.add_argument("--output", required=True, help="输出格式 JSON 路径")
    parser.add_argument("--name", default="", help="格式名称")
    parser.add_argument("--description", default="", help="格式描述")
    args = parser.parse_args()

    input_path = Path(args.input)
    output_path = Path(args.output)

    if not input_path.exists():
        print(f"[错误] 文件不存在: {input_path}", file=sys.stderr)
        sys.exit(1)

    format_name = args.name or input_path.stem
    fmt = extract_from_docx(input_path, format_name, args.description)
    print_summary(fmt)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    with open(output_path, "w", encoding="utf-8") as f:
        json.dump(fmt, f, ensure_ascii=False, indent=2)

    print(f"[完成] 格式配置已保存：{output_path.resolve()}")


if __name__ == "__main__":
    main()
