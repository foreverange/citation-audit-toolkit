#!/usr/bin/env python3
"""
通用「研究成果引用评价」多模板 PPT 自动生成工具 (ppt_templates.py)

支持从标准 JSON 配置文件（可结合本工具导出的高层次施引明细填写）一键生成 4 种不同风格的 16:9 PPT：
  1. academic_2card      : 经典单页学术评审范例风（顶部高层次学者汇总表 + 底部双学者卡片主展示）
  2. academic_4grid      : 高密度单页 2x2 四学者矩阵（顶部紧凑表 + 底部 4 张精炼学者评价卡）
  3. executive_dashboard : 现代数据大屏双栏风（左列 KPI 指标卡 + 学术引用地图/统计图，右列 3 条顶尖学者背书条）
  4. multi_slide_deck    : 多页完整汇报套版（P1 影响力总览与引用地图 -> P2 完整学者汇总表 -> P3+ 自动分页 2x2 证据卡）

支持可选 `--base-pptx` 继承任意高校/机构母版；支持自动嵌入真实学者头像与原论文裁剪图（严格按原始宽高比等比缩放，0% 畸变），
也支持纯文字结构化卡片（无需提前截屏即可直接出稿）。评述与引语内用 `**关键词**` 即可自动渲染为红色加粗高亮。

用法：
  python ppt_templates.py --config examples/sample_ppt_config.json --template academic_2card --out outputs/demo_2card.pptx
  python ppt_templates.py --config examples/sample_ppt_config.json --template all --out-dir outputs/demo_ppts
"""

import argparse
import json
import math
import re
from pathlib import Path
from typing import List, Optional

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

C_NAVY = RGBColor(0x13, 0x2F, 0x57)
C_BLUE = RGBColor(0x1E, 0x4E, 0x8C)
C_ACCENT = RGBColor(0x25, 0x63, 0xEB)
C_SKY = RGBColor(0xDC, 0xEB, 0xF7)
C_BEIGE = RGBColor(0xF3, 0xF1, 0xE8)
C_ROW_ALT = RGBColor(0xF4, 0xF8, 0xFD)
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
C_TEXT = RGBColor(0x1F, 0x29, 0x37)
C_MUTED = RGBColor(0x52, 0x5E, 0x6E)
C_BORDER = RGBColor(0xC5, 0xD3, 0xE2)
C_RED = RGBColor(0xC0, 0x00, 0x00)
C_GOLD = RGBColor(0xB4, 0x53, 0x09)
C_TEAL = RGBColor(0x0D, 0x94, 0x88)
C_DARK_CARD = RGBColor(0x0F, 0x23, 0x42)

FONT_ZH = "Microsoft YaHei"
FONT_EN = "Times New Roman"

TEMPLATES = ("academic_2card", "academic_4grid", "executive_dashboard", "multi_slide_deck")


def disable_shadow(shape):
    shape.shadow.inherit = False
    spPr = shape._element.spPr
    for old in spPr.findall(qn("a:effectLst")):
        spPr.remove(old)
    spPr.append(OxmlElement("a:effectLst"))


def set_cell_border(cell, color_hex="BFCEE0", width_emu="6350"):
    tcPr = cell._tc.get_or_add_tcPr()
    for edge in ("lnL", "lnR", "lnT", "lnB"):
        for old in tcPr.findall(qn(f"a:{edge}")):
            tcPr.remove(old)
        ln = OxmlElement(f"a:{edge}")
        ln.set("w", width_emu)
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        sf = OxmlElement("a:solidFill")
        clr = OxmlElement("a:srgbClr")
        clr.set("val", color_hex)
        sf.append(clr)
        ln.append(sf)
        tcPr.append(ln)


def add_rect(slide, x, y, w, h, fill_rgb=None, line_rgb=None, line_pt=0.75, rounded=False):
    st = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(st, Inches(x), Inches(y), Inches(w), Inches(h))
    disable_shadow(sh)
    if fill_rgb is not None:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill_rgb
    else:
        sh.fill.background()
    if line_rgb is not None:
        sh.line.color.rgb = line_rgb
        sh.line.width = Pt(line_pt)
    else:
        sh.line.fill.background()
    return sh


def add_rich_paragraph(tf, text: str, font_size: float, color=C_TEXT, bold=False, italic=False,
                       font_name=FONT_ZH, align=PP_ALIGN.LEFT, hi_color=C_RED, first_para=True, space_after=2):
    """支持 `**文本**` 语法自动标红加粗，其余保持正常样式。"""
    p = tf.paragraphs[0] if first_para else tf.add_paragraph()
    p.alignment = align
    p.space_after = Pt(space_after)
    p.space_before = Pt(0)
    parts = re.split(r"(\*\*.*?\*\*)", text or "")
    for part in parts:
        if not part:
            continue
        is_hi = part.startswith("**") and part.endswith("**") and len(part) > 4
        clean = part[2:-2] if is_hi else part
        run = p.add_run()
        run.text = clean
        run.font.name = font_name
        run.font.size = Pt(font_size)
        run.font.bold = True if (bold or is_hi) else False
        run.font.italic = italic
        run.font.color.rgb = hi_color if is_hi else color


def add_picture_fit(slide, img_path: Path, x, y, max_w, max_h):
    """严格按原始像素宽高比等比缩放插入图片（确保 0.00% 畸变）。"""
    with Image.open(img_path) as im:
        iw, ih = im.size
    ratio = min(max_w / iw, max_h / ih)
    w, h = iw * ratio, ih * ratio
    px = x + (max_w - w) / 2.0
    py = y + (max_h - h) / 2.0
    return slide.shapes.add_picture(str(img_path), Inches(px), Inches(py), width=Inches(w), height=Inches(h))


def new_presentation(base_pptx: Optional[Path] = None) -> Presentation:
    if base_pptx and base_pptx.exists():
        prs = Presentation(str(base_pptx))
        # 清空已有演示页，仅保留母版与布局
        while len(prs.slides) > 0:
            rId = prs.slides._sldIdLst[0].rId
            prs.part.drop_rel(rId)
            del prs.slides._sldIdLst[0]
        return prs
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    return prs


def add_blank_slide(prs: Presentation):
    blank = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[-1]
    return prs.slides.add_slide(blank)


def draw_header(slide, title: str, subtitle: str = "", dark: bool = False):
    if dark:
        add_rect(slide, 0, 0, 13.333, 7.5, fill_rgb=RGBColor(0x0B, 0x19, 0x2F))
        add_rect(slide, 0, 0, 13.333, 0.92, fill_rgb=C_DARK_CARD)
        add_rect(slide, 0, 0.92, 13.333, 0.04, fill_rgb=C_ACCENT)
        t_col, s_col = C_WHITE, RGBColor(0xBF, 0xDB, 0xFE)
    else:
        add_rect(slide, 0, 0, 13.333, 0.08, fill_rgb=C_NAVY)
        add_rect(slide, 0.42, 0.88, 12.49, 0.025, fill_rgb=C_BLUE)
        t_col, s_col = C_NAVY, C_MUTED

    tb = slide.shapes.add_textbox(Inches(0.42), Inches(0.16), Inches(12.49), Inches(0.66))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
    add_rich_paragraph(tf, title, 22, color=t_col, bold=True, first_para=True, space_after=1)
    if subtitle:
        add_rich_paragraph(tf, subtitle, 10.5, color=s_col, first_para=False, space_after=0)


def draw_summary_table(slide, rows: List[dict], x, y, w, h, font_pt=9.0):
    n_rows = len(rows) + 1
    tbl_shape = slide.shapes.add_table(n_rows, 4, Inches(x), Inches(y), Inches(w), Inches(h))
    tbl = tbl_shape.table
    col_ws = [w * 0.17, w * 0.27, w * 0.44, w * 0.12]
    for i, cw in enumerate(col_ws):
        tbl.columns[i].width = Inches(cw)

    headers = ["引用学者", "学术头衔 / 国际顶级奖项", "代表性施引论文（期刊 / 会议）", "对应成果"]
    for c, htxt in enumerate(headers):
        cell = tbl.cell(0, c)
        cell.fill.solid()
        cell.fill.fore_color.rgb = C_NAVY
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_cell_border(cell, "132F57")
        tf = cell.text_frame
        tf.word_wrap = True
        add_rich_paragraph(tf, htxt, font_pt + 0.5, color=C_WHITE, bold=True, align=PP_ALIGN.CENTER, first_para=True, space_after=0)

    for r_idx, item in enumerate(rows, 1):
        bg = C_ROW_ALT if r_idx % 2 == 0 else C_WHITE
        vals = [
            item.get("scholar", ""),
            item.get("title_badge", ""),
            item.get("paper", ""),
            item.get("target", ""),
        ]
        for c, val in enumerate(vals):
            cell = tbl.cell(r_idx, c)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            set_cell_border(cell, "D1DCE8")
            tf = cell.text_frame
            tf.word_wrap = True
            tf.margin_left = tf.margin_right = Inches(0.06)
            tf.margin_top = tf.margin_bottom = Inches(0.02)
            al = PP_ALIGN.CENTER if c in (0, 3) else PP_ALIGN.LEFT
            add_rich_paragraph(tf, val, font_pt, color=C_NAVY if c == 0 else C_TEXT, bold=(c == 0), align=al, first_para=True, space_after=0)


def draw_scholar_card(slide, card: dict, x, y, w, h, compact: bool = False, base_dir: Optional[Path] = None):
    """绘制经典范例风学者卡片（左：头像+米色简介+蓝底评述；右：蓝斜体会议年+题名+原文截屏/高亮引句+参考文献）。"""
    add_rect(slide, x, y, w, h, fill_rgb=C_WHITE, line_rgb=C_BORDER, line_pt=0.75)

    left_w = w * (0.43 if not compact else 0.44)
    right_x = x + left_w + 0.10
    right_w = w - left_w - 0.18
    pad = 0.08

    # 1. 左上：头像框 + 米色简介框
    bio_h = min(1.08, h * (0.36 if compact else 0.34))
    av_w = min(0.82, bio_h * 0.78)
    portrait = card.get("portrait_path") or ""
    p_file = (base_dir / portrait) if (portrait and base_dir) else (Path(portrait) if portrait else None)
    if p_file and p_file.is_file():
        add_picture_fit(slide, p_file, x + pad, y + pad, av_w, bio_h)
    else:
        av = add_rect(slide, x + pad, y + pad, av_w, bio_h, fill_rgb=C_NAVY)
        initials = "".join(w_[0] for w_ in (card.get("scholar") or "S").split()[:2]).upper()
        add_rich_paragraph(av.text_frame, initials, 14 if compact else 18, color=C_WHITE, bold=True, align=PP_ALIGN.CENTER, first_para=True, space_after=0)
        av.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE

    bio_x = x + pad + av_w + 0.06
    bio_w = left_w - pad - av_w - 0.10
    bio_box = add_rect(slide, bio_x, y + pad, bio_w, bio_h, fill_rgb=C_BEIGE)
    btf = bio_box.text_frame
    btf.word_wrap = True
    btf.margin_left = btf.margin_right = Inches(0.06)
    btf.margin_top = btf.margin_bottom = Inches(0.04)
    add_rich_paragraph(btf, card.get("scholar", ""), 11.5 if compact else 13.5, color=C_NAVY, bold=True, font_name=FONT_EN, first_para=True, space_after=2)
    for b in (card.get("bio_bullets") or [])[:3]:
        add_rich_paragraph(btf, f"• {b}", 8.0 if compact else 9.5, color=C_TEXT, first_para=False, space_after=1)

    # 2. 左下：蓝底中文重点评述框
    cmt_y = y + pad + bio_h + 0.07
    cmt_h = h - (pad + bio_h + 0.07) - pad
    cmt_box = add_rect(slide, x + pad, cmt_y, left_w - pad - 0.04, cmt_h, fill_rgb=C_SKY)
    ctf = cmt_box.text_frame
    ctf.word_wrap = True
    ctf.vertical_anchor = MSO_ANCHOR.MIDDLE
    ctf.margin_left = ctf.margin_right = Inches(0.08)
    ctf.margin_top = ctf.margin_bottom = Inches(0.06)
    add_rich_paragraph(ctf, card.get("zh_summary", ""), 9.2 if compact else 11.2, color=C_TEXT, first_para=True, space_after=0)

    # 3. 右侧：会议/期刊蓝斜体 + 论文题名 + 原文引句（或真实截屏）+ 参考文献
    cur_y = y + pad
    tb_hd = slide.shapes.add_textbox(Inches(right_x), Inches(cur_y), Inches(right_w), Inches(0.58 if compact else 0.78))
    htf = tb_hd.text_frame
    htf.word_wrap = True
    htf.margin_left = htf.margin_right = htf.margin_top = htf.margin_bottom = 0
    add_rich_paragraph(htf, card.get("venue_year", ""), 11.0 if compact else 13.5, color=RGBColor(0x00, 0x33, 0xCC), bold=True, italic=True, font_name=FONT_EN, align=PP_ALIGN.CENTER, first_para=True, space_after=1)
    add_rich_paragraph(htf, card.get("paper_title", ""), 8.5 if compact else 10.2, color=C_TEXT, bold=True, font_name=FONT_EN, align=PP_ALIGN.CENTER, first_para=False, space_after=0)
    if card.get("paper_authors") and not compact:
        add_rich_paragraph(htf, card.get("paper_authors", ""), 8.0, color=C_MUTED, font_name=FONT_EN, align=PP_ALIGN.CENTER, first_para=False, space_after=0)

    cur_y += (0.56 if compact else 0.80)
    rem_h = (y + h - pad) - cur_y
    snip = card.get("snippet_image") or ""
    s_file = (base_dir / snip) if (snip and base_dir) else (Path(snip) if snip else None)
    if s_file and s_file.is_file():
        add_picture_fit(slide, s_file, right_x, cur_y, right_w, rem_h)
    else:
        q_h = rem_h * 0.72
        q_box = add_rect(slide, right_x, cur_y, right_w, q_h, fill_rgb=RGBColor(0xFA, 0xFC, 0xFF), line_rgb=C_RED, line_pt=1.2)
        qtf = q_box.text_frame
        qtf.word_wrap = True
        qtf.vertical_anchor = MSO_ANCHOR.MIDDLE
        qtf.margin_left = qtf.margin_right = Inches(0.08)
        qtf.margin_top = qtf.margin_bottom = Inches(0.04)
        add_rich_paragraph(qtf, card.get("verbatim_quote", ""), 8.2 if compact else 9.8, color=C_TEXT, font_name=FONT_EN, first_para=True, space_after=0)

        ref_y = cur_y + q_h + 0.04
        ref_h = rem_h - q_h - 0.04
        tb_ref = slide.shapes.add_textbox(Inches(right_x), Inches(ref_y), Inches(right_w), Inches(ref_h))
        rtf = tb_ref.text_frame
        rtf.word_wrap = True
        rtf.margin_left = rtf.margin_right = rtf.margin_top = rtf.margin_bottom = 0
        add_rich_paragraph(rtf, card.get("ref_line", ""), 7.0 if compact else 8.2, color=C_MUTED, font_name=FONT_EN, first_para=True, space_after=0)


def build_academic_2card(cfg: dict, base_dir: Path, base_pptx: Optional[Path]) -> Presentation:
    prs = new_presentation(base_pptx)
    slide = add_blank_slide(prs)
    draw_header(slide, cfg.get("slide_title", "研究成果引用评价"), cfg.get("slide_subtitle", ""))
    rows = (cfg.get("table_rows") or [])[:8]
    if rows:
        draw_summary_table(slide, rows, 0.42, 1.00, 12.49, 2.55, font_pt=8.8)
    cards = (cfg.get("cards") or [])[:2]
    card_w = (12.49 - 0.22) / 2.0
    for idx, c in enumerate(cards):
        draw_scholar_card(slide, c, 0.42 + idx * (card_w + 0.22), 3.70, card_w, 3.48, compact=False, base_dir=base_dir)
    return prs


def build_academic_4grid(cfg: dict, base_dir: Path, base_pptx: Optional[Path]) -> Presentation:
    prs = new_presentation(base_pptx)
    slide = add_blank_slide(prs)
    draw_header(slide, cfg.get("slide_title", "研究成果引用评价（高密度四人展示）"), cfg.get("slide_subtitle", ""))
    rows = (cfg.get("table_rows") or [])[:6]
    if rows:
        draw_summary_table(slide, rows, 0.42, 0.98, 12.49, 1.88, font_pt=8.2)
    cards = (cfg.get("cards") or [])[:4]
    cw = (12.49 - 0.20) / 2.0
    ch = (4.30 - 0.14) / 2.0
    for idx, c in enumerate(cards):
        r, col = divmod(idx, 2)
        draw_scholar_card(slide, c, 0.42 + col * (cw + 0.20), 2.98 + r * (ch + 0.14), cw, ch, compact=True, base_dir=base_dir)
    return prs


def build_executive_dashboard(cfg: dict, base_dir: Path, base_pptx: Optional[Path]) -> Presentation:
    prs = new_presentation(base_pptx)
    slide = add_blank_slide(prs)
    draw_header(slide, cfg.get("slide_title", "研究成果国际学术影响力总览"), cfg.get("slide_subtitle", ""), dark=True)

    # 左列：2x2 KPI 卡片 + 学术引用地图/统计图区域
    kpis = (cfg.get("kpis") or [
        {"value": "500+", "label": "Google Scholar 累计他引"},
        {"value": "35+", "label": "覆盖国家 / 地区"},
        {"value": "90+", "label": "院士 / Fellow / 顶奖得主"},
        {"value": "100%", "label": "核心他引原文实测核验"},
    ])[:4]
    kw, kh = 2.48, 1.05
    for idx, k in enumerate(kpis):
        r, c = divmod(idx, 2)
        kx = 0.42 + c * (kw + 0.14)
        ky = 1.12 + r * (kh + 0.12)
        box = add_rect(slide, kx, ky, kw, kh, fill_rgb=C_DARK_CARD, line_rgb=RGBColor(0x2B, 0x4C, 0x7E), line_pt=1.0, rounded=True)
        tf = box.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = tf.margin_right = Inches(0.12)
        add_rich_paragraph(tf, str(k.get("value", "")), 24, color=RGBColor(0x60, 0xA5, 0xFA), bold=True, align=PP_ALIGN.CENTER, first_para=True, space_after=2)
        add_rich_paragraph(tf, str(k.get("label", "")), 9.5, color=RGBColor(0xCB, 0xD5, 0xE1), align=PP_ALIGN.CENTER, first_para=False, space_after=0)

    map_y, map_h, map_w = 3.50, 3.68, 5.10
    map_box = add_rect(slide, 0.42, map_y, map_w, map_h, fill_rgb=C_WHITE, line_rgb=RGBColor(0x2B, 0x4C, 0x7E), line_pt=1.0, rounded=True)
    map_img = cfg.get("map_image") or ""
    m_file = (base_dir / map_img) if (map_img and base_dir) else (Path(map_img) if map_img else None)
    if m_file and m_file.is_file():
        add_picture_fit(slide, m_file, 0.48, map_y + 0.06, map_w - 0.12, map_h - 0.12)
    else:
        mtf = map_box.text_frame
        mtf.word_wrap = True
        mtf.vertical_anchor = MSO_ANCHOR.MIDDLE
        add_rich_paragraph(mtf, "学术引用地图 / 统计图占位区\n（在 config 中指定 map_image 指向 build_citation_map.py --png 导出的高清 PNG 即可自动嵌入）", 10.5, color=C_MUTED, align=PP_ALIGN.CENTER, first_para=True)

    # 右列：3 条顶尖学者背书条
    cards = (cfg.get("cards") or [])[:3]
    rx, rw = 5.76, 7.15
    stripe_cols = [C_GOLD, C_TEAL, C_ACCENT]
    sh_h = (6.06 - 0.24) / max(1, len(cards))
    for idx, c in enumerate(cards):
        sy = 1.12 + idx * (sh_h + 0.12)
        add_rect(slide, rx, sy, rw, sh_h, fill_rgb=C_DARK_CARD, line_rgb=RGBColor(0x2B, 0x4C, 0x7E), line_pt=0.9, rounded=True)
        add_rect(slide, rx, sy, 0.10, sh_h, fill_rgb=stripe_cols[idx % len(stripe_cols)])
        tb = slide.shapes.add_textbox(Inches(rx + 0.22), Inches(sy + 0.10), Inches(rw - 0.34), Inches(sh_h - 0.18))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        head = f"{c.get('scholar', '')}  |  {' · '.join((c.get('bio_bullets') or [])[:2])}  [{c.get('venue_year', '')}]"
        add_rich_paragraph(tf, head, 11.0, color=RGBColor(0xFD, 0xE6, 0x8A), bold=True, first_para=True, space_after=4)
        add_rich_paragraph(tf, c.get("zh_summary", ""), 10.0, color=C_WHITE, hi_color=RGBColor(0xFB, 0x71, 0x85), first_para=False, space_after=4)
        add_rich_paragraph(tf, f"“{(c.get('verbatim_quote') or '').replace('**', '')[:230]}”", 8.8, color=RGBColor(0xCB, 0xD5, 0xE1), italic=True, font_name=FONT_EN, first_para=False, space_after=0)
    return prs


def build_multi_slide_deck(cfg: dict, base_dir: Path, base_pptx: Optional[Path]) -> Presentation:
    prs = new_presentation(base_pptx)
    # Slide 1: Executive Overview
    s1 = add_blank_slide(prs)
    draw_header(s1, cfg.get("slide_title", "研究成果引用评价报告"), cfg.get("slide_subtitle", ""))
    kpis = (cfg.get("kpis") or [])[:4]
    if kpis:
        kw = (12.49 - 0.45) / len(kpis)
        for i, k in enumerate(kpis):
            bx = add_rect(s1, 0.42 + i * (kw + 0.15), 1.08, kw, 1.08, fill_rgb=C_ROW_ALT, line_rgb=C_BORDER, rounded=True)
            tf = bx.text_frame
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            add_rich_paragraph(tf, str(k.get("value", "")), 22, color=C_NAVY, bold=True, align=PP_ALIGN.CENTER, first_para=True, space_after=1)
            add_rich_paragraph(tf, str(k.get("label", "")), 9.5, color=C_MUTED, align=PP_ALIGN.CENTER, first_para=False, space_after=0)
    map_img = cfg.get("map_image") or ""
    m_file = (base_dir / map_img) if (map_img and base_dir) else (Path(map_img) if map_img else None)
    if m_file and m_file.is_file():
        add_picture_fit(s1, m_file, 0.42, 2.32, 12.49, 4.86)
    else:
        ph = add_rect(s1, 0.42, 2.32, 12.49, 4.86, fill_rgb=RGBColor(0xF8, 0xFA, 0xFC), line_rgb=C_BORDER, rounded=True)
        ph.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        add_rich_paragraph(ph.text_frame, "此处自动展示全球引用地图 / 四联影响力统计图（传入 map_image 即可嵌入）", 12, color=C_MUTED, align=PP_ALIGN.CENTER, first_para=True)

    # Slide 2: Full High-Tier Scholar Summary Table
    rows = cfg.get("table_rows") or []
    if rows:
        s2 = add_blank_slide(prs)
        draw_header(s2, "高层次学者他引汇总一览", f"共列示 {len(rows)} 项代表性国际权威学者引用")
        draw_summary_table(s2, rows[:14], 0.42, 1.05, 12.49, 6.10, font_pt=9.5)

    # Slide 3+: Paginated 2x2 Scholar Evidence Cards
    cards = cfg.get("cards") or []
    per_page = 4
    total_pages = max(1, math.ceil(len(cards) / per_page))
    for pg in range(total_pages):
        chunk = cards[pg * per_page: (pg + 1) * per_page]
        if not chunk:
            continue
        sl = add_blank_slide(prs)
        draw_header(sl, f"代表性正面引文实证卡片（{pg + 1}/{total_pages}）", "每条均附原文实测引用句与参考文献来源")
        cw = (12.49 - 0.22) / 2.0
        ch = (6.10 - 0.18) / 2.0
        for idx, c in enumerate(chunk):
            r, col = divmod(idx, 2)
            draw_scholar_card(sl, c, 0.42 + col * (cw + 0.22), 1.05 + r * (ch + 0.18), cw, ch, compact=False, base_dir=base_dir)
    return prs


BUILDERS = {
    "academic_2card": build_academic_2card,
    "academic_4grid": build_academic_4grid,
    "executive_dashboard": build_executive_dashboard,
    "multi_slide_deck": build_multi_slide_deck,
}


def main():
    ap = argparse.ArgumentParser(description="多模板研究成果引用评价 PPT 自动生成器")
    ap.add_argument("--config", required=True, help="输入 JSON 配置文件路径（参考 examples/sample_ppt_config.json）")
    ap.add_argument("--template", choices=list(TEMPLATES) + ["all"], default="academic_2card", help="选择 PPT 模板风格（或 all 一次性生成 4 套）")
    ap.add_argument("--out", default="", help="单模板输出 .pptx 路径")
    ap.add_argument("--out-dir", default="", help="当 --template all 时的输出目录")
    ap.add_argument("--base-pptx", default="", help="可选：复用本地机构/高校 PPT 母版路径")
    args = ap.parse_args()

    cfg_path = Path(args.config).resolve()
    cfg = json.loads(cfg_path.read_text(encoding="utf-8"))
    base_pptx = Path(args.base_pptx) if args.base_pptx else None

    targets = list(TEMPLATES) if args.template == "all" else [args.template]
    for tpl in targets:
        prs = BUILDERS[tpl](cfg, cfg_path.parent, base_pptx)
        if args.template == "all":
            out_dir = Path(args.out_dir) if args.out_dir else (cfg_path.parent / "generated_ppts")
            out_dir.mkdir(parents=True, exist_ok=True)
            out_p = out_dir / f"citation_eval_{tpl}.pptx"
        else:
            out_p = Path(args.out) if args.out else cfg_path.with_name(f"{cfg_path.stem}_{tpl}.pptx")
            out_p.parent.mkdir(parents=True, exist_ok=True)
        prs.save(str(out_p))
        print(f"Saved PPT [{tpl:19s}] ({len(prs.slides)} slide(s)): {out_p} ({out_p.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    main()
