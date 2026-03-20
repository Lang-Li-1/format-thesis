#!/usr/bin/env python3
"""
毕业论文一键排版工具 (format-thesis)

功能模块：
  1. format   — 论文正文格式化（字体、字号、行距、缩进、图表标题、页面设置）
  2. toc      — 生成目录页（三级标题、点线前导符、页码估算）
  3. references — 添加参考文献（GB/T 7714-2015）及交叉引用
  4. fix-toc  — 修复目录悬挂缩进（修改 TOC 样式定义）

使用方法：
  python thesis_formatter.py --input 论文.docx
  python thesis_formatter.py --input 论文.docx --only format
  python thesis_formatter.py --input 论文.docx --only references --references refs.json
  python thesis_formatter.py --input 论文.docx --config config.json

配置文件 (JSON) 可覆盖排版参数，参见 examples/config.json。
"""

import re
import copy
import os
import sys
import json
import shutil
import zipfile
import argparse
from docx import Document
from docx.shared import Pt, Cm, Emu, Inches, Twips
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
from lxml import etree


# ================================================================
#  默认排版配置
# ================================================================

DEFAULT_CONFIG = {
    # 页面设置
    "page": {
        "top_margin_cm": 2.54,
        "bottom_margin_cm": 2.54,
        "left_margin_cm": 3.17,
        "right_margin_cm": 3.17,
    },
    # 字号映射
    "font_size": {
        "三号": 16,
        "小三号": 15,
        "四号": 14,
        "小四号": 12,
        "五号": 10.5,
        "小五号": 9,
    },
    # 内容区域宽度 (cm)，用于图片缩放
    "content_width_cm": 14.66,
    # 目录右侧制表位 (cm)
    "toc_right_tab_cm": 16,
    # 各级标题样式
    "heading_styles": {
        "chapter": {
            "cn_font": "黑体", "en_font": "Times New Roman",
            "size": "三号", "bold": True,
            "alignment": "center",
            "space_before_pt": 24, "space_after_pt": 18,
            "page_break_before": True,
        },
        "section": {
            "cn_font": "黑体", "en_font": "Times New Roman",
            "size": "小四号", "bold": True,
            "alignment": "left",
            "space_before_pt": 6, "space_after_pt": 6,
        },
        "subsection": {
            "cn_font": "黑体", "en_font": "Times New Roman",
            "size": "小四号", "bold": False,
            "alignment": "left",
            "space_before_pt": 6, "space_after_pt": 6,
        },
    },
    # 正文样式
    "body_style": {
        "cn_font": "宋体", "en_font": "Times New Roman",
        "size": "小四号", "bold": False,
        "line_spacing": 1.5,
        "first_line_indent_pt": 24,
    },
    # 图标题
    "figure_caption_style": {
        "cn_font": "宋体", "en_font": "Times New Roman",
        "size": "五号", "bold": False,
        "alignment": "center",
    },
    # 表标题
    "table_caption_style": {
        "cn_font": "黑体", "en_font": "Times New Roman",
        "size": "五号", "bold": True,
        "alignment": "center",
    },
    # 摘要标题
    "abstract_title_style": {
        "cn_font": "黑体", "en_font": "Times New Roman",
        "size": "三号", "bold": True,
        "alignment": "center",
    },
    # 关键词标签
    "keywords_label_style": {
        "cn_font": "黑体", "en_font": "Times New Roman",
        "size": "四号", "bold": True,
    },
    # 目录条目样式
    "toc_styles": {
        "level1": {"cn_font": "黑体", "en_font": "Times New Roman", "bold": True},
        "level2": {"cn_font": "宋体", "en_font": "Times New Roman", "bold": False},
        "level3": {"cn_font": "宋体", "en_font": "Times New Roman", "bold": False},
    },
    # 三线表
    "table_style": {
        "header_cn_font": "黑体",
        "body_cn_font": "宋体",
        "en_font": "Times New Roman",
        "size": "五号",
    },
}


def load_config(config_path=None):
    """加载配置，合并用户配置与默认配置"""
    config = json.loads(json.dumps(DEFAULT_CONFIG))  # deep copy
    if config_path and os.path.exists(config_path):
        with open(config_path, 'r', encoding='utf-8') as f:
            user_config = json.load(f)
        _deep_merge(config, user_config)
        print(f"已加载配置: {config_path}")
    return config


def _deep_merge(base, override):
    """递归合并字典"""
    for key, val in override.items():
        if key in base and isinstance(base[key], dict) and isinstance(val, dict):
            _deep_merge(base[key], val)
        else:
            base[key] = val


def get_font_size(config, name):
    """根据配置获取字号"""
    pt_val = config["font_size"].get(name, 12)
    return Pt(pt_val)


# ================================================================
#  通用工具函数
# ================================================================

def set_font_east_asia(run, font_name):
    """设置 run 的中文（东亚）字体"""
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")} />')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), font_name)


def set_run_font(run, cn_font='宋体', en_font='Times New Roman', size=None, bold=False):
    """统一设置 run 的中英文字体、字号、加粗"""
    run.font.name = en_font
    set_font_east_asia(run, cn_font)
    if size is not None:
        run.font.size = size
    run.font.bold = bold


def set_paragraph_format(para, alignment=None, line_spacing=None,
                         space_before=None, space_after=None,
                         first_line_indent=None, page_break_before=False):
    """设置段落格式"""
    pf = para.paragraph_format
    if alignment is not None:
        pf.alignment = alignment
    if line_spacing is not None:
        pf.line_spacing = line_spacing
    if space_before is not None:
        pf.space_before = space_before
    if space_after is not None:
        pf.space_after = space_after
    if first_line_indent is not None:
        pf.first_line_indent = first_line_indent
    pf.page_break_before = page_break_before


def format_all_runs(para, cn_font='宋体', en_font='Times New Roman', size=None, bold=False):
    """对段落中的所有 run 统一设置字体"""
    for run in para.runs:
        set_run_font(run, cn_font, en_font, size, bold)


def set_line_spacing_exact(para, spacing_value):
    """设置行距倍数"""
    pPr = para._element.get_or_add_pPr()
    spacing = pPr.find(qn('w:spacing'))
    if spacing is None:
        spacing = parse_xml(f'<w:spacing {nsdecls("w")} />')
        pPr.append(spacing)
    line_val = int(240 * spacing_value)
    spacing.set(qn('w:line'), str(line_val))
    spacing.set(qn('w:lineRule'), 'auto')


def clear_outline_level(para):
    """清除段落的大纲级别"""
    pPr = para._element.get_or_add_pPr()
    outline_lvl = pPr.find(qn('w:outlineLvl'))
    if outline_lvl is not None:
        pPr.remove(outline_lvl)


def add_page_break_before(para):
    """在段落前添加分页符"""
    pPr = para._element.get_or_add_pPr()
    page_break = parse_xml(f'<w:pageBreakBefore {nsdecls("w")} w:val="true"/>')
    pPr.append(page_break)


ALIGNMENT_MAP = {
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}


def get_alignment(name):
    """从字符串获取对齐方式枚举"""
    return ALIGNMENT_MAP.get(name, WD_ALIGN_PARAGRAPH.LEFT)


def identify_paragraph_type(text):
    """识别段落类型"""
    stripped = text.strip()
    if not stripped:
        return 'empty'
    if stripped == '摘要':
        return 'abstract_title_cn'
    if stripped == 'Abstract':
        return 'abstract_title_en'
    if stripped.startswith('关键词'):
        return 'keywords_cn'
    if stripped.startswith('Key words') or stripped.startswith('Keywords'):
        return 'keywords_en'
    if re.match(r'^表\s*\d', stripped):
        return 'table_caption'
    if re.match(r'^图\s*\d', stripped):
        return 'figure_caption'
    # 一级标题: "1 绪论", "2 相关工作" 等
    if re.match(r'^\d{1}\s+\S', stripped) and not re.match(r'^\d+\.\d', stripped):
        return 'chapter'
    # 二级标题: "1.1 背景"
    if re.match(r'^\d+\.\d+\s+\S', stripped) and not re.match(r'^\d+\.\d+\.\d', stripped):
        return 'section'
    # 三级标题: "1.1.1 xxx"
    if re.match(r'^\d+\.\d+\.\d+\s+\S', stripped):
        return 'subsection'
    if re.match(r'^[（\(]\d+[）\)]', stripped):
        return 'item'
    return 'body'


# ================================================================
#  模块一：正文格式化
# ================================================================

def get_paragraph_images(para):
    """获取段落中所有的图片"""
    images = []
    for drawing in para._element.findall('.//' + qn('wp:inline')):
        images.append(('inline', drawing))
    for drawing in para._element.findall('.//' + qn('wp:anchor')):
        images.append(('anchor', drawing))
    return images


def resize_image_to_width(drawing_element, target_width_emu):
    """将图片缩放到指定宽度，保持宽高比"""
    extent = drawing_element.find(qn('wp:extent'))
    if extent is None:
        return
    cx = int(extent.get('cx', 0))
    cy = int(extent.get('cy', 0))
    if cx <= 0:
        return
    scale = target_width_emu / cx
    new_cx = int(target_width_emu)
    new_cy = int(cy * scale)
    extent.set('cx', str(new_cx))
    extent.set('cy', str(new_cy))
    for ext in drawing_element.findall('.//' + qn('a:ext')):
        ecx = int(ext.get('cx', 0))
        ecy = int(ext.get('cy', 0))
        if ecx > 0:
            escale = target_width_emu / ecx
            ext.set('cx', str(new_cx))
            ext.set('cy', str(int(ecy * escale)))


def insert_paragraph_after(para, text, style=None):
    """在指定段落后插入新段落"""
    new_p = parse_xml(f'<w:p {nsdecls("w")}/>')
    para._element.addnext(new_p)
    from docx.text.paragraph import Paragraph
    new_para = Paragraph(new_p, para._element.getparent())
    if text:
        new_para.add_run(text)
    return new_para


def determine_figure_chapter(para_index, paragraphs):
    """根据图片所在上下文推断所属章节号"""
    for j in range(para_index - 1, -1, -1):
        text = paragraphs[j].text.strip()
        m = re.match(r'^(\d{1})\s+', text)
        if m:
            return m.group(1)
        m2 = re.match(r'^(\d+)\.\d', text)
        if m2:
            return m2.group(1)
    return '1'


def guess_caption_name(img_para_idx, paragraphs):
    """根据图片周围的上下文猜测图的标题名"""
    for j in range(img_para_idx - 1, max(img_para_idx - 10, -1), -1):
        text = paragraphs[j].text.strip()
        m = re.match(r'^\d+\.\d+(?:\.\d+)?\s+(.+)', text)
        if m:
            return f'{m.group(1)}图'
    return '示意图'


def format_table(table, config):
    """格式化表格为三线表"""
    ts = config["table_style"]
    size = get_font_size(config, ts["size"])
    for i, row in enumerate(table.rows):
        for cell in row.cells:
            for para in cell.paragraphs:
                if i == 0:
                    format_all_runs(para, cn_font=ts["header_cn_font"],
                                    en_font=ts["en_font"], size=size, bold=True)
                else:
                    format_all_runs(para, cn_font=ts["body_cn_font"],
                                    en_font=ts["en_font"], size=size, bold=False)
                para.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
                set_line_spacing_exact(para, 1.25)


def format_document(doc, config):
    """模块一：正文格式化"""
    print("\n" + "=" * 60)
    print("模块一：正文格式化")
    print("=" * 60)

    # 1. 页面设置
    page = config["page"]
    for section in doc.sections:
        section.top_margin = Cm(page["top_margin_cm"])
        section.bottom_margin = Cm(page["bottom_margin_cm"])
        section.left_margin = Cm(page["left_margin_cm"])
        section.right_margin = Cm(page["right_margin_cm"])
    print(f"  [ok] 页面设置 (A4, {page['top_margin_cm']}/{page['left_margin_cm']}cm)")

    # 2. 查找缺失图标题并补充
    paragraphs = list(doc.paragraphs)
    image_paras = []

    for i, para in enumerate(paragraphs):
        images = get_paragraph_images(para)
        if images:
            has_caption = False
            for j in range(i + 1, min(i + 3, len(paragraphs))):
                next_text = paragraphs[j].text.strip()
                if re.match(r'^图\s*\d', next_text):
                    has_caption = True
                    break
                if next_text and not re.match(r'^图', next_text):
                    break
            image_paras.append((i, has_caption, images))

    chapter_fig_count = {}
    for i, para in enumerate(paragraphs):
        m = re.match(r'^图\s*(\d+)[-\.](\d+)', para.text.strip())
        if m:
            ch = m.group(1)
            fn = int(m.group(2))
            if ch not in chapter_fig_count:
                chapter_fig_count[ch] = 0
            chapter_fig_count[ch] = max(chapter_fig_count[ch], fn)

    all_figures = []
    for idx, has_caption, images in image_paras:
        chapter = determine_figure_chapter(idx, paragraphs)
        if has_caption:
            for j in range(idx + 1, min(idx + 3, len(paragraphs))):
                next_text = paragraphs[j].text.strip()
                if re.match(r'^图\s*\d', next_text):
                    m = re.match(r'^图\s*\d+[-\.]\d+\s*(.*)', next_text)
                    caption_name = m.group(1) if m else next_text
                    all_figures.append((idx, 'existing', chapter, caption_name, j))
                    break
        else:
            caption_name = guess_caption_name(idx, paragraphs)
            all_figures.append((idx, 'missing', chapter, caption_name, None))

    chapter_counter = {}
    captions_to_add = []
    captions_to_update = []

    for fig_info in all_figures:
        idx, fig_type, chapter, caption_name, caption_para_idx = fig_info
        if chapter not in chapter_counter:
            chapter_counter[chapter] = 0
        chapter_counter[chapter] += 1
        fig_num = chapter_counter[chapter]
        new_caption = f'图 {chapter}-{fig_num} {caption_name}'
        if fig_type == 'missing':
            captions_to_add.append((idx, new_caption))
        else:
            captions_to_update.append((caption_para_idx, new_caption))

    for caption_para_idx, new_caption in captions_to_update:
        para = paragraphs[caption_para_idx]
        for run in para.runs:
            run.text = ''
        if para.runs:
            para.runs[0].text = new_caption
        else:
            para.add_run(new_caption)

    for img_para_idx, caption_text in reversed(captions_to_add):
        img_para = paragraphs[img_para_idx]
        insert_paragraph_after(img_para, caption_text)

    paragraphs = list(doc.paragraphs)
    print(f"  [ok] 图标题处理 (更新 {len(captions_to_update)} 个, 新增 {len(captions_to_add)} 个)")

    # 3. 调整所有图片尺寸
    target_width = int(Cm(config["content_width_cm"]))
    img_count = 0
    for para in paragraphs:
        images = get_paragraph_images(para)
        for img_type, drawing in images:
            resize_image_to_width(drawing, target_width)
            img_count += 1
        if images:
            para.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
            para.paragraph_format.first_line_indent = Pt(0)
    print(f"  [ok] 图片尺寸调整 ({img_count} 张)")

    # 4. 段落格式化
    hs = config["heading_styles"]
    bs = config["body_style"]
    ats = config["abstract_title_style"]
    kls = config["keywords_label_style"]
    fcs = config["figure_caption_style"]
    tcs = config["table_caption_style"]

    context = 'abstract_cn'
    for i, para in enumerate(paragraphs):
        text = para.text
        ptype = identify_paragraph_type(text)

        if ptype == 'abstract_title_cn':
            context = 'abstract_cn'
        elif ptype == 'abstract_title_en':
            context = 'abstract_en'
        elif ptype == 'chapter':
            context = 'body'

        if ptype in ('abstract_title_cn', 'abstract_title_en'):
            format_all_runs(para, cn_font=ats["cn_font"], en_font=ats["en_font"],
                            size=get_font_size(config, ats["size"]), bold=ats["bold"])
            set_paragraph_format(para, alignment=get_alignment(ats["alignment"]),
                                 space_before=Pt(0), space_after=Pt(0),
                                 first_line_indent=Pt(0))
            set_line_spacing_exact(para, 1.5)
            if ptype == 'abstract_title_en':
                add_page_break_before(para)

        elif ptype in ('keywords_cn', 'keywords_en'):
            sep = '：' if ptype == 'keywords_cn' else ':'
            keyword_text = text.strip()
            if sep in keyword_text:
                label, content = keyword_text.split(sep, 1)
            elif ':' in keyword_text:
                label, content = keyword_text.split(':', 1)
            elif '：' in keyword_text:
                label, content = keyword_text.split('：', 1)
            else:
                label, content = keyword_text, ''
            out_sep = '：' if ptype == 'keywords_cn' else ': '
            for run in para.runs:
                run.text = ''
            if para.runs:
                para.runs[0].text = label + out_sep
                set_run_font(para.runs[0], cn_font=kls["cn_font"], en_font=kls["en_font"],
                             size=get_font_size(config, kls["size"]), bold=kls["bold"])
                if content:
                    new_run = para.add_run(content.strip())
                    set_run_font(new_run, cn_font=bs["cn_font"], en_font=bs["en_font"],
                                 size=get_font_size(config, bs["size"]), bold=False)
            else:
                run1 = para.add_run(label + out_sep)
                set_run_font(run1, cn_font=kls["cn_font"], en_font=kls["en_font"],
                             size=get_font_size(config, kls["size"]), bold=kls["bold"])
                if content:
                    run2 = para.add_run(content.strip())
                    set_run_font(run2, cn_font=bs["cn_font"], en_font=bs["en_font"],
                                 size=get_font_size(config, bs["size"]), bold=False)
            set_paragraph_format(para, alignment=WD_ALIGN_PARAGRAPH.LEFT,
                                 space_before=Pt(12), space_after=Pt(0),
                                 first_line_indent=Pt(0))
            set_line_spacing_exact(para, 1.5)

        elif ptype == 'chapter':
            s = hs["chapter"]
            format_all_runs(para, cn_font=s["cn_font"], en_font=s["en_font"],
                            size=get_font_size(config, s["size"]), bold=s["bold"])
            set_paragraph_format(para, alignment=get_alignment(s["alignment"]),
                                 space_before=Pt(s["space_before_pt"]),
                                 space_after=Pt(s["space_after_pt"]),
                                 first_line_indent=Pt(0))
            set_line_spacing_exact(para, 1.5)
            if s.get("page_break_before", False):
                add_page_break_before(para)

        elif ptype == 'section':
            s = hs["section"]
            format_all_runs(para, cn_font=s["cn_font"], en_font=s["en_font"],
                            size=get_font_size(config, s["size"]), bold=s["bold"])
            set_paragraph_format(para, alignment=get_alignment(s["alignment"]),
                                 space_before=Pt(s["space_before_pt"]),
                                 space_after=Pt(s["space_after_pt"]),
                                 first_line_indent=Pt(0))
            set_line_spacing_exact(para, 1.5)

        elif ptype == 'subsection':
            s = hs["subsection"]
            format_all_runs(para, cn_font=s["cn_font"], en_font=s["en_font"],
                            size=get_font_size(config, s["size"]), bold=s["bold"])
            set_paragraph_format(para, alignment=get_alignment(s["alignment"]),
                                 space_before=Pt(s["space_before_pt"]),
                                 space_after=Pt(s["space_after_pt"]),
                                 first_line_indent=Pt(0))
            set_line_spacing_exact(para, 1.5)

        elif ptype == 'table_caption':
            para.style = doc.styles['Normal']
            clear_outline_level(para)
            format_all_runs(para, cn_font=tcs["cn_font"], en_font=tcs["en_font"],
                            size=get_font_size(config, tcs["size"]), bold=tcs["bold"])
            set_paragraph_format(para, alignment=get_alignment(tcs["alignment"]),
                                 space_before=Pt(6), space_after=Pt(3),
                                 first_line_indent=Pt(0))
            set_line_spacing_exact(para, 1.25)

        elif ptype == 'figure_caption':
            para.style = doc.styles['Normal']
            clear_outline_level(para)
            format_all_runs(para, cn_font=fcs["cn_font"], en_font=fcs["en_font"],
                            size=get_font_size(config, fcs["size"]), bold=fcs["bold"])
            set_paragraph_format(para, alignment=get_alignment(fcs["alignment"]),
                                 space_before=Pt(3), space_after=Pt(6),
                                 first_line_indent=Pt(0))
            set_line_spacing_exact(para, 1.25)

        elif ptype in ('body', 'item'):
            format_all_runs(para, cn_font=bs["cn_font"], en_font=bs["en_font"],
                            size=get_font_size(config, bs["size"]), bold=bs["bold"])
            set_paragraph_format(para, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                                 first_line_indent=Pt(bs["first_line_indent_pt"]),
                                 space_before=Pt(0), space_after=Pt(0))
            set_line_spacing_exact(para, bs["line_spacing"])

        elif ptype == 'empty':
            images = get_paragraph_images(para)
            if not images:
                format_all_runs(para, cn_font=bs["cn_font"], en_font=bs["en_font"],
                                size=get_font_size(config, bs["size"]), bold=False)
                set_line_spacing_exact(para, bs["line_spacing"])

    print("  [ok] 段落格式化完成")

    # 5. 表格格式化
    for table in doc.tables:
        format_table(table, config)
        tbl = table._tbl
        tblPr = tbl.find(qn('w:tblPr'))
        if tblPr is None:
            tblPr = parse_xml(f'<w:tblPr {nsdecls("w")} />')
            tbl.insert(0, tblPr)
        borders_xml = f'''
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="single" w:sz="12" w:space="0" w:color="000000"/>
            <w:left w:val="none" w:sz="0" w:space="0" w:color="000000"/>
            <w:bottom w:val="single" w:sz="12" w:space="0" w:color="000000"/>
            <w:right w:val="none" w:sz="0" w:space="0" w:color="000000"/>
            <w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>
            <w:insideV w:val="none" w:sz="0" w:space="0" w:color="000000"/>
        </w:tblBorders>
        '''
        existing_borders = tblPr.find(qn('w:tblBorders'))
        if existing_borders is not None:
            tblPr.remove(existing_borders)
        tblPr.append(parse_xml(borders_xml))
    print(f"  [ok] 表格格式化 ({len(doc.tables)} 个)")


# ================================================================
#  模块二：生成目录
# ================================================================

def collect_headings(doc):
    """收集所有标题段落"""
    headings = []
    heading_pattern = re.compile(r'^(\d+(?:\.\d+){0,2})\s+(.+)$')

    for i, p in enumerate(doc.paragraphs):
        text = p.text.strip()
        if not text:
            continue
        m = heading_pattern.match(text)
        if m:
            num_part = m.group(1)
            dots = num_part.count('.')
            level = min(dots + 1, 3)
            headings.append((level, text, i))

    # 检查是否已有"参考文献"章节
    for i, p in enumerate(doc.paragraphs):
        if p.text.strip() == '参考文献':
            headings.append((1, '参考文献', i))
            break

    return headings


def find_toc_insert_position(doc):
    """自动查找目录插入位置（在第一个一级标题之前）"""
    for i, p in enumerate(doc.paragraphs):
        text = p.text.strip()
        if re.match(r'^\d{1}\s+\S', text) and not re.match(r'^\d+\.\d', text):
            return i
    # fallback: 在英文摘要后
    for i, p in enumerate(doc.paragraphs):
        if p.text.strip().startswith('Key words') or p.text.strip().startswith('Keywords'):
            return i + 1
    return 0


def estimate_page_numbers(headings, doc):
    """根据段落位置粗略估算页码"""
    total_paras = len(doc.paragraphs)
    if total_paras == 0:
        return {}

    # 找出所有一级标题位置，假设均匀分配页面
    chapter_indices = [idx for level, text, idx in headings if level == 1]
    if not chapter_indices:
        return {idx: 1 for _, _, idx in headings}

    # 估算每页大约 6 个段落（粗略值，可通过配置调整）
    PARAS_PER_PAGE = 6
    # 目录本身大约占 2 页
    TOC_PAGES = 2

    page_map = {}
    for level, text, para_idx in headings:
        estimated_page = TOC_PAGES + 1 + para_idx // PARAS_PER_PAGE
        page_map[para_idx] = estimated_page

    return page_map


def create_toc_paragraph(body, ref_para, level, text, page_num, config):
    """创建一个目录条目段落"""
    right_tab_twips = int(config["toc_right_tab_cm"] * 567)

    new_p = parse_xml(f'<w:p {nsdecls("w")}></w:p>')
    pPr = etree.SubElement(new_p, qn('w:pPr'))

    # 制表位
    tabs = etree.SubElement(pPr, qn('w:tabs'))
    tab = etree.SubElement(tabs, qn('w:tab'))
    tab.set(qn('w:val'), 'right')
    tab.set(qn('w:leader'), 'dot')
    tab.set(qn('w:pos'), str(right_tab_twips))

    # 行距 1.5 倍
    spacing = etree.SubElement(pPr, qn('w:spacing'))
    spacing.set(qn('w:line'), '360')
    spacing.set(qn('w:lineRule'), 'auto')

    # 缩进
    if level >= 2:
        ind = etree.SubElement(pPr, qn('w:ind'))
        indent_twips = (level - 1) * 480
        ind.set(qn('w:left'), str(indent_twips))

    # 根据级别选择样式
    toc_styles = config["toc_styles"]
    level_key = f"level{level}" if f"level{level}" in toc_styles else "level3"
    style = toc_styles[level_key]
    font_east_asia = style.get("cn_font", "宋体")
    is_bold = style.get("bold", False)

    # 文本 Run
    run1 = etree.SubElement(new_p, qn('w:r'))
    rPr1 = etree.SubElement(run1, qn('w:rPr'))
    rFonts1 = etree.SubElement(rPr1, qn('w:rFonts'))
    rFonts1.set(qn('w:ascii'), style.get("en_font", "Times New Roman"))
    rFonts1.set(qn('w:hAnsi'), style.get("en_font", "Times New Roman"))
    rFonts1.set(qn('w:eastAsia'), font_east_asia)
    sz1 = etree.SubElement(rPr1, qn('w:sz'))
    sz1.set(qn('w:val'), '24')
    szCs1 = etree.SubElement(rPr1, qn('w:szCs'))
    szCs1.set(qn('w:val'), '24')
    if is_bold:
        etree.SubElement(rPr1, qn('w:b'))

    t1 = etree.SubElement(run1, qn('w:t'))
    t1.set(qn('xml:space'), 'preserve')
    t1.text = text

    # Tab Run
    run_tab = etree.SubElement(new_p, qn('w:r'))
    etree.SubElement(run_tab, qn('w:tab'))

    # 页码 Run
    run2 = etree.SubElement(new_p, qn('w:r'))
    rPr2 = etree.SubElement(run2, qn('w:rPr'))
    rFonts2 = etree.SubElement(rPr2, qn('w:rFonts'))
    rFonts2.set(qn('w:ascii'), 'Times New Roman')
    rFonts2.set(qn('w:hAnsi'), 'Times New Roman')
    rFonts2.set(qn('w:eastAsia'), '宋体')
    sz2 = etree.SubElement(rPr2, qn('w:sz'))
    sz2.set(qn('w:val'), '24')
    szCs2 = etree.SubElement(rPr2, qn('w:szCs'))
    szCs2.set(qn('w:val'), '24')
    t2 = etree.SubElement(run2, qn('w:t'))
    t2.text = str(page_num)

    ref_para.addprevious(new_p)
    return new_p


def create_toc_title(body, ref_para):
    """创建 '目录' 标题段落"""
    new_p = parse_xml(f'<w:p {nsdecls("w")}></w:p>')
    pPr = etree.SubElement(new_p, qn('w:pPr'))
    jc = etree.SubElement(pPr, qn('w:jc'))
    jc.set(qn('w:val'), 'center')
    spacing = etree.SubElement(pPr, qn('w:spacing'))
    spacing.set(qn('w:after'), '200')

    run = etree.SubElement(new_p, qn('w:r'))
    rPr = etree.SubElement(run, qn('w:rPr'))
    rFonts = etree.SubElement(rPr, qn('w:rFonts'))
    rFonts.set(qn('w:ascii'), '黑体')
    rFonts.set(qn('w:hAnsi'), '黑体')
    rFonts.set(qn('w:eastAsia'), '黑体')
    sz = etree.SubElement(rPr, qn('w:sz'))
    sz.set(qn('w:val'), '32')
    szCs = etree.SubElement(rPr, qn('w:szCs'))
    szCs.set(qn('w:val'), '32')
    etree.SubElement(rPr, qn('w:b'))
    t = etree.SubElement(run, qn('w:t'))
    t.text = '目  录'

    ref_para.addprevious(new_p)
    return new_p


def generate_toc(doc, config):
    """模块二：生成目录页"""
    print("\n" + "=" * 60)
    print("模块二：生成目录页")
    print("=" * 60)

    body = doc.element.body
    headings = collect_headings(doc)
    print(f"  找到 {len(headings)} 个标题")

    page_map = estimate_page_numbers(headings, doc)

    # 自动查找插入位置
    insert_idx = find_toc_insert_position(doc)
    insert_before_para = doc.paragraphs[insert_idx]._element
    print(f"  目录将插入到段落 {insert_idx} 之前")

    create_toc_title(body, insert_before_para)

    for level, text, para_idx in headings:
        page = page_map.get(para_idx, 1)
        create_toc_paragraph(body, insert_before_para, level, text, page, config)

    # 在目录后添加分页符
    new_p = parse_xml(f'<w:p {nsdecls("w")}><w:r><w:br w:type="page"/></w:r></w:p>')
    insert_before_para.addprevious(new_p)

    print("  [ok] 目录页生成完成")
    print("  注意: 页码为估算值，请在 Word 中手动修正")


# ================================================================
#  模块三：添加参考文献
# ================================================================

_bookmark_id_counter = 100


def get_next_bookmark_id():
    global _bookmark_id_counter
    _bookmark_id_counter += 1
    return str(_bookmark_id_counter)


def add_bookmark_around_run(run, bookmark_name):
    bm_id = get_next_bookmark_id()
    bm_start = parse_xml(
        f'<w:bookmarkStart {nsdecls("w")} w:id="{bm_id}" w:name="{bookmark_name}"/>'
    )
    bm_end = parse_xml(
        f'<w:bookmarkEnd {nsdecls("w")} w:id="{bm_id}"/>'
    )
    run._element.addprevious(bm_start)
    run._element.addnext(bm_end)


def create_hyperlink(paragraph, bookmark_name, display_text):
    """创建指向书签的上标蓝色超链接"""
    hyperlink = etree.SubElement(paragraph._element, qn('w:hyperlink'))
    hyperlink.set(qn('w:anchor'), bookmark_name)
    hyperlink.set(qn('w:history'), '1')

    new_run = etree.SubElement(hyperlink, qn('w:r'))
    rPr = etree.SubElement(new_run, qn('w:rPr'))
    rFonts = etree.SubElement(rPr, qn('w:rFonts'))
    rFonts.set(qn('w:ascii'), 'Times New Roman')
    rFonts.set(qn('w:hAnsi'), 'Times New Roman')
    rFonts.set(qn('w:eastAsia'), '宋体')
    sz = etree.SubElement(rPr, qn('w:sz'))
    sz.set(qn('w:val'), '18')
    szCs = etree.SubElement(rPr, qn('w:szCs'))
    szCs.set(qn('w:val'), '18')
    vertAlign = etree.SubElement(rPr, qn('w:vertAlign'))
    vertAlign.set(qn('w:val'), 'superscript')
    color = etree.SubElement(rPr, qn('w:color'))
    color.set(qn('w:val'), '0000FF')
    u = etree.SubElement(rPr, qn('w:u'))
    u.set(qn('w:val'), 'single')
    t = etree.SubElement(new_run, qn('w:t'))
    t.set(qn('xml:space'), 'preserve')
    t.text = display_text


def add_superscript_text(paragraph, text):
    new_run = etree.SubElement(paragraph._element, qn('w:r'))
    rPr = etree.SubElement(new_run, qn('w:rPr'))
    rFonts = etree.SubElement(rPr, qn('w:rFonts'))
    rFonts.set(qn('w:ascii'), 'Times New Roman')
    rFonts.set(qn('w:hAnsi'), 'Times New Roman')
    rFonts.set(qn('w:eastAsia'), '宋体')
    sz = etree.SubElement(rPr, qn('w:sz'))
    sz.set(qn('w:val'), '18')
    szCs = etree.SubElement(rPr, qn('w:szCs'))
    szCs.set(qn('w:val'), '18')
    vertAlign = etree.SubElement(rPr, qn('w:vertAlign'))
    vertAlign.set(qn('w:val'), 'superscript')
    t = etree.SubElement(new_run, qn('w:t'))
    t.set(qn('xml:space'), 'preserve')
    t.text = text


def insert_single_citation(paragraph, ref_num):
    """在段落末尾插入 [n] 上标超链接"""
    add_superscript_text(paragraph, "[")
    create_hyperlink(paragraph, f"_Ref{ref_num}", str(ref_num))
    add_superscript_text(paragraph, "]")


def set_hanging_indent(paragraph, left_cm, hanging_cm):
    """设置悬挂缩进"""
    pPr = paragraph._element.get_or_add_pPr()
    ind = pPr.find(qn('w:ind'))
    if ind is None:
        ind = parse_xml(f'<w:ind {nsdecls("w")}/>')
        pPr.append(ind)
    ind.set(qn('w:left'), str(int(left_cm * 567)))
    ind.set(qn('w:hanging'), str(int(hanging_cm * 567)))


def load_references(refs_path):
    """从 JSON 文件加载参考文献和引用位置"""
    with open(refs_path, 'r', encoding='utf-8') as f:
        data = json.load(f)
    references = data.get("references", [])
    citations = data.get("citations", [])
    return references, citations


def add_references(doc, config, refs_path=None):
    """模块三：添加参考文献及交叉引用"""
    print("\n" + "=" * 60)
    print("模块三：添加参考文献 (GB/T 7714-2015)")
    print("=" * 60)

    if refs_path is None:
        print("  [跳过] 未提供参考文献文件 (--references)")
        print("  提示: 创建 JSON 文件并用 --references 指定，格式见 examples/references.json")
        return

    if not os.path.exists(refs_path):
        print(f"  [错误] 参考文献文件不存在: {refs_path}")
        return

    references, citations = load_references(refs_path)
    if not references:
        print("  [跳过] 参考文献列表为空")
        return

    total_paras = len(doc.paragraphs)

    # 添加参考文献章节
    heading_para = doc.add_paragraph()
    heading_para.style = doc.styles['Heading 1']
    heading_run = heading_para.add_run("参考文献")
    heading_run.font.size = Pt(16)
    heading_run.font.bold = True
    heading_run.font.name = '黑体'
    heading_run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
    heading_para.alignment = WD_ALIGN_PARAGRAPH.CENTER

    body_size = get_font_size(config, config["body_style"]["size"])

    for i, ref_text in enumerate(references, 1):
        para = doc.add_paragraph()
        para.paragraph_format.line_spacing = 1.5
        set_hanging_indent(para, 1.2, 1.2)

        bracket_end = ref_text.index(']') + 1
        label = ref_text[:bracket_end]
        body = ref_text[bracket_end:]

        label_run = para.add_run(label)
        label_run.font.size = body_size
        label_run.font.name = 'Times New Roman'
        label_run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
        add_bookmark_around_run(label_run, f"_Ref{i}")

        body_run = para.add_run(body)
        body_run.font.size = body_size
        body_run.font.name = 'Times New Roman'
        body_run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

    print(f"  [ok] 已添加 {len(references)} 条参考文献")

    # 插入交叉引用
    if citations:
        cited_refs = set()
        for citation in citations:
            para_idx = citation["paragraph"]
            ref_num = citation["reference"]
            if para_idx >= total_paras:
                continue
            para = doc.paragraphs[para_idx]
            if not para.text.strip():
                continue
            insert_single_citation(para, ref_num)
            cited_refs.add(ref_num)

        print(f"  [ok] 已插入 {len(cited_refs)} 处交叉引用")
        uncited = sorted(set(range(1, len(references) + 1)) - cited_refs)
        if uncited:
            print(f"  未自动引用: {uncited} (可在 Word 中手动添加)")
    else:
        print("  [提示] 未提供引用位置，跳过交叉引用插入")


# ================================================================
#  模块四：修复目录悬挂缩进
# ================================================================

W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
W_PREFIX = '{' + W_NS + '}'
XML_NS = {'w': W_NS}


def detect_toc_style_ids(xml_bytes):
    """自动检测 TOC 相关样式的 styleId"""
    root = etree.fromstring(xml_bytes)
    toc_styles = {}

    for style in root.findall('.//w:style', XML_NS):
        style_id = style.get(f'{W_PREFIX}styleId', '')
        name_elem = style.find('w:name', XML_NS)
        if name_elem is not None:
            name_val = name_elem.get(f'{W_PREFIX}val', '').lower()
            if name_val == 'toc 1':
                toc_styles[style_id] = {'left': '0', 'firstLine': '0'}
            elif name_val == 'toc 2':
                toc_styles[style_id] = {'left': '420', 'firstLine': '0'}
            elif name_val == 'toc 3':
                toc_styles[style_id] = {'left': '840', 'firstLine': '0'}

    return toc_styles


def fix_toc_styles_xml(xml_bytes, toc_indent):
    """修复 styles.xml 中 TOC 样式的缩进"""
    root = etree.fromstring(xml_bytes)
    changes = 0

    for style in root.findall('.//w:style', XML_NS):
        style_id = style.get(f'{W_PREFIX}styleId', '')
        if style_id not in toc_indent:
            continue

        indent_spec = toc_indent[style_id]
        pPr = style.find('w:pPr', XML_NS)
        if pPr is None:
            pPr = etree.SubElement(style, f'{W_PREFIX}pPr')

        ind = pPr.find('w:ind', XML_NS)
        if ind is None:
            ind = etree.SubElement(pPr, f'{W_PREFIX}ind')

        for attr in ['hanging', 'hangingChars', 'firstLineChars', 'firstLine',
                      'left', 'leftChars']:
            full_attr = f'{W_PREFIX}{attr}'
            if full_attr in ind.attrib:
                del ind.attrib[full_attr]

        ind.set(f'{W_PREFIX}left', indent_spec['left'])
        ind.set(f'{W_PREFIX}firstLine', indent_spec['firstLine'])
        changes += 1

    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True), changes


def fix_toc_document_xml(xml_bytes, toc_indent):
    """修复 document.xml 中 TOC 段落的内联缩进"""
    root = etree.fromstring(xml_bytes)
    changes = 0

    for p in root.findall('.//w:p', XML_NS):
        pPr = p.find('w:pPr', XML_NS)
        if pPr is None:
            continue
        pStyle = pPr.find('w:pStyle', XML_NS)
        if pStyle is None:
            continue
        style_val = pStyle.get(f'{W_PREFIX}val', '')
        if style_val not in toc_indent:
            continue

        indent_spec = toc_indent[style_val]
        ind = pPr.find('w:ind', XML_NS)
        if ind is None:
            ind = etree.SubElement(pPr, f'{W_PREFIX}ind')

        for attr in ['hanging', 'hangingChars', 'firstLineChars', 'firstLine',
                      'left', 'leftChars']:
            full_attr = f'{W_PREFIX}{attr}'
            if full_attr in ind.attrib:
                del ind.attrib[full_attr]

        ind.set(f'{W_PREFIX}left', indent_spec['left'])
        ind.set(f'{W_PREFIX}firstLine', indent_spec['firstLine'])
        changes += 1

    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True), changes


def fix_toc_indent(input_path, output_path):
    """模块四：修复目录悬挂缩进（直接操作 docx ZIP 包）"""
    print("\n" + "=" * 60)
    print("模块四：修复目录悬挂缩进")
    print("=" * 60)

    temp_file = output_path + '.tmp'

    # 先读取 styles.xml 自动检测 TOC 样式 ID
    with zipfile.ZipFile(input_path, 'r') as zin:
        if 'word/styles.xml' in zin.namelist():
            styles_data = zin.read('word/styles.xml')
            toc_indent = detect_toc_style_ids(styles_data)
        else:
            toc_indent = {}

    if not toc_indent:
        print("  [跳过] 未检测到 TOC 样式，可能文档中没有目录")
        return

    print(f"  检测到 {len(toc_indent)} 个 TOC 样式: {list(toc_indent.keys())}")

    with zipfile.ZipFile(input_path, 'r') as zin:
        with zipfile.ZipFile(temp_file, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)

                if item.filename == 'word/styles.xml':
                    data, n = fix_toc_styles_xml(data, toc_indent)
                    print(f"  [ok] styles.xml: 修复 {n} 个 TOC 样式")

                elif item.filename == 'word/document.xml':
                    data, n = fix_toc_document_xml(data, toc_indent)
                    print(f"  [ok] document.xml: 修复 {n} 个 TOC 段落")

                zout.writestr(item, data)

    shutil.move(temp_file, output_path)
    print("  [ok] 目录缩进修复完成")


# ================================================================
#  主程序
# ================================================================

def main():
    parser = argparse.ArgumentParser(
        description='毕业论文一键排版工具 — 自动格式化 Word (.docx) 论文',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例:
  %(prog)s --input 论文.docx                          # 运行全部模块
  %(prog)s --input 论文.docx --only format            # 仅排版正文
  %(prog)s --input 论文.docx --only references --references refs.json
  %(prog)s --input 论文.docx --config my_config.json  # 使用自定义配置
        """)
    parser.add_argument('--input', '-i', required=True,
                        help='输入 docx 文件路径')
    parser.add_argument('--output', '-o', default=None,
                        help='输出 docx 文件路径（默认覆盖输入文件）')
    parser.add_argument('--config', '-c', default=None,
                        help='排版配置 JSON 文件路径')
    parser.add_argument('--references', '-r', default=None,
                        help='参考文献 JSON 文件路径')
    parser.add_argument('--only', choices=['format', 'toc', 'references', 'fix-toc'],
                        help='仅运行指定模块')
    parser.add_argument('--no-backup', action='store_true',
                        help='不创建备份文件')
    args = parser.parse_args()

    input_path = args.input
    output_path = args.output or input_path

    if not os.path.exists(input_path):
        print(f"错误：文件不存在: {input_path}")
        sys.exit(1)

    # 加载配置
    config = load_config(args.config)

    # 创建备份
    if not args.no_backup:
        backup_path = input_path.replace('.docx', '_backup.docx')
        shutil.copy2(input_path, backup_path)
        print(f"备份已创建: {backup_path}")

    print(f"输入文件: {input_path}")
    print(f"输出文件: {output_path}")

    run_all = args.only is None

    if run_all or args.only == 'format':
        doc = Document(input_path)
        format_document(doc, config)
        doc.save(output_path)
        input_path = output_path

    if run_all or args.only == 'toc':
        doc = Document(input_path)
        generate_toc(doc, config)
        doc.save(output_path)
        input_path = output_path

    if run_all or args.only == 'references':
        doc = Document(input_path)
        add_references(doc, config, args.references)
        doc.save(output_path)
        input_path = output_path

    if run_all or args.only == 'fix-toc':
        fix_toc_indent(input_path, output_path)

    print("\n" + "=" * 60)
    print("全部完成！")
    print("=" * 60)
    print(f"输出文件: {output_path}")


if __name__ == '__main__':
    main()
