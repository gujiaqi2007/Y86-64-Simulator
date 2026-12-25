#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成 PJ 汇报 PPT（16:9，13 页）。

用法：
    python tools/build_ppt.py
输出：
    pre-Y86-64-CPU模拟器.pptx
"""

from __future__ import annotations

import os

import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from build_script import SECTIONS  # noqa: E402

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "pre-Y86-64-CPU模拟器.pptx")

# ---------------------------------------------------------------- 视觉常量
INK = RGBColor(0x14, 0x21, 0x3D)        # 深海军蓝：标题
BODY = RGBColor(0x39, 0x43, 0x55)       # 正文深灰
GRAY = RGBColor(0x6B, 0x76, 0x8A)       # 次要信息
BLUE = RGBColor(0x2A, 0x6F, 0xDB)       # 强调蓝
BLUE_L = RGBColor(0xE8, 0xEF, 0xFB)     # 浅蓝底
ORANGE = RGBColor(0xD9, 0x4F, 0x1A)     # 强调橙
ORANGE_L = RGBColor(0xFD, 0xEC, 0xE4)
GREEN = RGBColor(0x2E, 0x7D, 0x32)
GREEN_L = RGBColor(0xE8, 0xF3, 0xE9)
LIGHT = RGBColor(0xF3, 0xF5, 0xF9)
LINE = RGBColor(0xD8, 0xDE, 0xE8)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

FONT = "Microsoft YaHei"
MONO = "Consolas"

W, H = 13.333, 7.5
MARGIN = 0.7


def _set_ea(run, name):
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = rPr.makeelement(qn("a:ea"), {})
        rPr.append(ea)
    ea.set("typeface", name)
    cs = rPr.find(qn("a:cs"))
    if cs is None:
        cs = rPr.makeelement(qn("a:cs"), {})
        rPr.append(cs)
    cs.set("typeface", name)


def textbox(slide, left, top, width, height, *, anchor=MSO_ANCHOR.TOP):
    box = slide.shapes.add_textbox(Inches(left), Inches(top),
                                   Inches(width), Inches(height))
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    return box


def para(tf, text, *, size=18, bold=False, color=BODY, font=FONT,
         align=PP_ALIGN.LEFT, space_before=0, space_after=0,
         line_spacing=1.15, first=False, italic=False):
    p = tf.paragraphs[0] if first else tf.add_paragraph()
    p.alignment = align
    p.space_before = Pt(space_before)
    p.space_after = Pt(space_after)
    p.line_spacing = line_spacing
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    run.font.name = font
    _set_ea(run, font)
    return p


def rect(slide, left, top, width, height, *, fill=WHITE, line=None,
         line_width=1.0, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.04):
    shp = slide.shapes.add_shape(shape, Inches(left), Inches(top),
                                 Inches(width), Inches(height))
    if shp.shape_type == MSO_SHAPE.ROUNDED_RECTANGLE:
        try:
            shp.adjustments[0] = radius
        except IndexError:
            pass
    if fill is None:
        shp.fill.background()
    else:
        shp.fill.solid()
        shp.fill.fore_color.rgb = fill
    if line is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line
        shp.line.width = Pt(line_width)
    shp.shadow.inherit = False
    tf = shp.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.10)
    tf.margin_right = Inches(0.10)
    tf.margin_top = Inches(0.04)
    tf.margin_bottom = Inches(0.04)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    return shp


def arrow(slide, left, top, width, height, color=BLUE):
    shp = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(left),
                                 Inches(top), Inches(width), Inches(height))
    shp.fill.solid()
    shp.fill.fore_color.rgb = color
    shp.line.fill.background()
    shp.shadow.inherit = False
    return shp


def slide_header(slide, kicker, title, page):
    textbox(slide, MARGIN, 0.34, 11.0, 0.3).text_frame.paragraphs[0]
    kb = textbox(slide, MARGIN, 0.30, 11.2, 0.32)
    para(kb.text_frame, kicker, size=11, bold=True, color=BLUE, first=True)
    tb = textbox(slide, MARGIN, 0.62, W - 2 * MARGIN, 0.72)
    para(tb.text_frame, title, size=27, bold=True, color=INK, first=True,
         line_spacing=1.0)
    rule = rect(slide, MARGIN, 1.40, 0.85, 0.045, fill=BLUE,
                shape=MSO_SHAPE.RECTANGLE)
    rule.line.fill.background()

    # 页脚
    ft = textbox(slide, MARGIN, H - 0.42, 8.0, 0.25)
    para(ft.text_frame, "Y86-64 CPU 模拟器 · 计算机系统基础 2026 秋",
         size=9, color=GRAY, first=True)
    pn = textbox(slide, W - MARGIN - 0.6, H - 0.42, 0.6, 0.25)
    para(pn.text_frame, f"{page:02d}", size=9, color=GRAY,
         align=PP_ALIGN.RIGHT, first=True)


def notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


def add_table(slide, rows, cols, left, top, width, height,
              col_widths=None, row_height=None):
    shape = slide.shapes.add_table(rows, cols, Inches(left), Inches(top),
                                   Inches(width), Inches(height))
    table = shape.table
    table.first_row = True
    table.horz_banding = False
    if col_widths:
        for i, w in enumerate(col_widths):
            table.columns[i].width = Inches(w)
    if row_height:
        for i in range(rows):
            table.rows[i].height = Inches(row_height)
    return table


def fill_cell(cell, text, *, size=11, bold=False, color=BODY,
              fill=None, align=PP_ALIGN.LEFT, font=FONT,
              anchor=MSO_ANCHOR.MIDDLE):
    if fill is not None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill
    else:
        cell.fill.solid()
        cell.fill.fore_color.rgb = WHITE
    cell.margin_left = Inches(0.09)
    cell.margin_right = Inches(0.07)
    cell.margin_top = Inches(0.03)
    cell.margin_bottom = Inches(0.03)
    cell.vertical_anchor = anchor
    tf = cell.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = 1.0
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = font
    _set_ea(run, font)


def main():
    prs = Presentation()
    prs.slide_width = Inches(W)
    prs.slide_height = Inches(H)
    blank = prs.slide_layouts[6]

    # ================================================================ 01 封面
    s = prs.slides.add_slide(blank)
    band = rect(s, 0, 0, W, 0.16, fill=INK, shape=MSO_SHAPE.RECTANGLE)
    band.line.fill.background()
    kicker = textbox(s, MARGIN, 1.05, 11.0, 0.3)
    para(kicker.text_frame, "复旦大学 · 计算机系统基础（2026 秋）· 课程项目",
         size=13, color=GRAY, first=True)
    title = textbox(s, MARGIN, 1.55, 11.5, 1.2)
    para(title.text_frame, "Y86-64 CPU 模拟器", size=54, bold=True,
         color=INK, first=True, line_spacing=1.0)
    sub = textbox(s, MARGIN, 2.85, 11.0, 0.5)
    para(sub.text_frame, "六阶段顺序执行 · Python 实现 · 21 / 21 用例通过",
         size=20, color=BLUE, first=True)
    line = rect(s, MARGIN, 3.55, 3.2, 0.03, fill=LINE, shape=MSO_SHAPE.RECTANGLE)
    line.line.fill.background()

    who = textbox(s, MARGIN, 3.85, 11.0, 0.45)
    para(who.text_frame, "姓名：____________     学号：____________     2026 年 12 月",
         size=15, color=BODY, first=True)

    # 六个阶段小标签
    stages = ["fetch", "decode", "execute", "memory", "write back", "update PC"]
    x = MARGIN
    for i, name in enumerate(stages):
        chip = rect(s, x, 5.55, 1.72, 0.52, fill=LIGHT, line=None, radius=0.18)
        para(chip.text_frame, name, size=12, bold=True, color=GRAY,
             align=PP_ALIGN.CENTER, first=True)
        if i < 5:
            ar = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x + 1.75),
                                    Inches(5.73), Inches(0.22), Inches(0.16))
            ar.fill.solid()
            ar.fill.fore_color.rgb = RGBColor(0xB9, 0xC2, 0xD2)
            ar.line.fill.background()
            ar.shadow.inherit = False
        x += 2.02

    note = textbox(s, MARGIN, 6.35, 11.5, 0.35)
    para(note.text_frame, "一条指令走完一圈，才轮到下一条——这就是“顺序执行 / 单周期”。",
         size=13, color=GRAY, first=True)

    # ================================================================ 02 项目概览
    s = prs.slides.add_slide(blank)
    slide_header(s, "01 · 项目概览", "写一个“假装自己是 CPU”的程序", 2)

    left = textbox(s, MARGIN, 1.78, 5.55, 4.6)
    tf = left.text_frame
    items = [
        ("输入", "一份 .yo 文件：地址 + 机器码"),
        ("执行", "六个阶段，一条指令走一圈"),
        ("输出", "PC、寄存器、内存、条件码、STAT"),
        ("判分", "与 answer/*.json 逐字段比对"),
    ]
    first = True
    for tag, desc in items:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.space_before = Pt(16)
        p.line_spacing = 1.1
        r1 = p.add_run()
        r1.text = tag + "　"
        r1.font.size = Pt(17)
        r1.font.bold = True
        r1.font.color.rgb = BLUE
        r1.font.name = FONT
        _set_ea(r1, FONT)
        r2 = p.add_run()
        r2.text = desc
        r2.font.size = Pt(16)
        r2.font.color.rgb = BODY
        r2.font.name = FONT
        _set_ea(r2, FONT)

    # 右侧：六阶段流程
    panel = rect(s, 6.55, 1.72, 6.05, 4.55, fill=LIGHT, line=None, radius=0.02)
    panel.text_frame.text = ""
    steps = [
        ("fetch", "拆出 icode / rA / rB / valC"),
        ("decode", "读寄存器，定写回端口"),
        ("execute", "ALU / 地址 / 栈指针 / 条件"),
        ("memory", "六类指令读写内存"),
        ("write_back", "最多写两个寄存器"),
        ("update_pc", "唯一的 PC 出口"),
    ]
    y = 1.95
    for i, (name, desc) in enumerate(steps):
        box = rect(s, 6.80, y, 5.55, 0.55, fill=WHITE, line=LINE, radius=0.12)
        para(box.text_frame, name, size=13, bold=True, color=BLUE, first=True)
        d = textbox(s, 8.55, y + 0.10, 3.7, 0.35)
        para(d.text_frame, desc, size=12, color=BODY, first=True)
        if i < 5:
            ar = arrow(s, 9.35, y + 0.58, 0.16, 0.14,
                       color=RGBColor(0xB9, 0xC2, 0xD2))
            ar.rotation = 90
        y += 0.72

    # ================================================================ 03 指令分类
    s = prs.slides.add_slide(blank)
    slide_header(s, "02 · 指令分类", "12 类指令，按功能分成 5 组", 3)

    tbl = add_table(s, 6, 4, MARGIN, 1.62, 11.93, 4.55,
                    col_widths=[1.75, 3.55, 3.55, 3.08],
                    row_height=0.60)
    headers = ["分组", "指令", "共同点", "主要用到的阶段"]
    for j, h in enumerate(headers):
        fill_cell(tbl.cell(0, j), h, size=12, bold=True, color=WHITE,
                  fill=INK, align=PP_ALIGN.CENTER)
    rows = [
        ("数据传送", "rrmovq · irmovq\nrmmovq · mrmovq",
         "不碰条件码；访存要先算地址", "decode → write_back\n（访存 + memory）"),
        ("算术逻辑", "addq · subq\nandq · xorq",
         "唯一会写 OF / SF / ZF 的指令", "execute（ALU）\n+ write_back"),
        ("跳转", "jmp + 6 种条件跳转",
         "不写寄存器、不写内存，只改 PC", "fetch + update_pc"),
        ("栈操作", "pushq · popq",
         "%rsp 既是源、又是目的", "execute 算指针\n+ memory"),
        ("过程调用", "call · ret",
         "压/弹返回地址 + 跳转", "六个阶段都有动作"),
    ]
    for i, row in enumerate(rows, start=1):
        bg = WHITE if i % 2 == 1 else LIGHT
        for j, val in enumerate(row):
            fill_cell(tbl.cell(i, j), val, size=11,
                      bold=(j == 0), color=INK if j == 0 else BODY, fill=bg,
                      align=PP_ALIGN.LEFT)

    foot = textbox(s, MARGIN, 6.35, 11.9, 0.4)
    tf = foot.text_frame
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = "另加 halt、nop 两个“不做事”的。"
    r.font.size = Pt(13)
    r.font.bold = True
    r.font.color.rgb = ORANGE
    r.font.name = FONT
    _set_ea(r, FONT)
    r2 = p.add_run()
    r2.text = "五组走的是同一条六阶段通路，区别只在于哪个阶段有活干。"
    r2.font.size = Pt(13)
    r2.font.color.rgb = GRAY
    r2.font.name = FONT
    _set_ea(r2, FONT)

    # ================================================================ 04 六阶段表
    s = prs.slides.add_slide(blank)
    slide_header(s, "03 · 数据通路", "每条指令在六个阶段里做什么", 4)

    tbl = add_table(s, 8, 7, 0.55, 1.58, 12.23, 4.62,
                    col_widths=[1.35, 1.72, 1.55, 1.95, 1.95, 1.95, 1.76],
                    row_height=0.56)
    heads = ["指令", "fetch", "decode", "execute", "memory", "write back", "update PC"]
    for j, h in enumerate(heads):
        fill_cell(tbl.cell(0, j), h, size=11.5, bold=True, color=WHITE,
                  fill=INK, align=PP_ALIGN.CENTER)
    body = [
        ("irmovq", "valC=V\nvalP+10", "—", "valE = valC", "—", "rB ← valE", "valP"),
        ("rmmovq", "valC=D\nvalP+10", "rA, rB", "valE = valB+valC", "M[valE] ← valA", "—", "valP"),
        ("OPq", "valP+2", "rA, rB", "ALU\n更新 CC", "—", "rB ← valE", "valP"),
        ("jne", "valC=Dest\nvalP+9", "—", "cond = 测试", "—", "—", "cond ? valC\n: valP"),
        ("call", "valC=Dest\nvalP+9", "rsp", "valE = rsp-8", "M[valE] ← valP", "rsp ← valE", "valC"),
        ("ret", "valP+1", "rsp", "valE = rsp+8", "valM ← M[rsp]", "rsp ← valE", "valM"),
        ("popq", "valP+2", "rsp", "valE = rsp+8", "valM ← M[rsp]", "rsp←valE\nrA←valM", "valP"),
    ]
    for i, row in enumerate(body, start=1):
        bg = WHITE if i % 2 == 1 else LIGHT
        for j, val in enumerate(row):
            fill_cell(tbl.cell(i, j), val, size=10.5,
                      bold=(j == 0),
                      color=BLUE if j == 0 else BODY, fill=bg,
                      align=PP_ALIGN.CENTER if j == 0 else PP_ALIGN.LEFT,
                      font=MONO if 0 < j and val not in ("—",) else FONT)

    hint = textbox(s, MARGIN, 6.42, 11.9, 0.35)
    para(hint.text_frame, "读法：沿着一行从左到右，就是这条指令在数据通路里走过的六站；"
                          "“—”表示该阶段没有动作。",
         size=12, color=GRAY, first=True)

    # ================================================================ 05 call 实例
    s = prs.slides.add_slide(blank)
    slide_header(s, "04 · 数据流实例", "一条指令的数据流：call main", 5)

    left = textbox(s, MARGIN, 1.62, 4.3, 0.35)
    para(left.text_frame, "asum.yo @ 0x00a，执行前 rsp = 0x200", size=13,
         color=GRAY, first=True)

    tbl = add_table(s, 7, 2, MARGIN, 2.05, 7.0, 4.35,
                    col_widths=[1.45, 5.55], row_height=0.58)
    fill_cell(tbl.cell(0, 0), "阶段", size=11.5, bold=True, color=WHITE,
              fill=INK, align=PP_ALIGN.CENTER)
    fill_cell(tbl.cell(0, 1), "发生了什么", size=11.5, bold=True, color=WHITE,
              fill=INK)
    steps = [
        ("fetch", "读出 9 字节指令，valC = 0x38（main 的地址），valP = 0x13"),
        ("decode", "srcB = %rsp，valB = 0x200"),
        ("execute", "valE = 0x200 − 8 = 0x1f8"),
        ("memory", "M[0x1f8] ← 0x13　（返回地址入栈）"),
        ("write_back", "%rsp ← 0x1f8"),
        ("update_pc", "PC ← 0x38　（跳到 main）"),
    ]
    for i, (k, v) in enumerate(steps, start=1):
        bg = WHITE if i % 2 == 1 else LIGHT
        fill_cell(tbl.cell(i, 0), k, size=11, bold=True, color=BLUE, fill=bg,
                  font=MONO, align=PP_ALIGN.CENTER)
        fill_cell(tbl.cell(i, 1), v, size=10.5, color=BODY, fill=bg, font=MONO)

    # 右侧栈示意
    stack_lbl = textbox(s, 8.2, 1.95, 4.4, 0.3)
    para(stack_lbl.text_frame, "栈的变化", size=12, bold=True, color=GRAY, first=True)

    top_box = rect(s, 8.25, 2.35, 4.25, 0.75, fill=WHITE, line=LINE, radius=0.08)
    para(top_box.text_frame, "0x200  ← %rsp（执行前）", size=12, color=GRAY,
         align=PP_ALIGN.CENTER, first=True)

    mid = rect(s, 8.25, 3.28, 4.25, 1.0, fill=BLUE_L, line=BLUE, radius=0.08)
    tf = mid.text_frame
    para(tf, "0x1f8", size=13, bold=True, color=BLUE, first=True,
         align=PP_ALIGN.CENTER)
    para(tf, "0x13　返回地址", size=12, color=BODY, align=PP_ALIGN.CENTER)

    bot = rect(s, 8.25, 4.46, 4.25, 0.75, fill=WHITE, line=LINE, radius=0.08)
    para(bot.text_frame, "0x1f0", size=12, color=GRAY, align=PP_ALIGN.CENTER,
         first=True)

    note2 = textbox(s, 8.25, 5.45, 4.3, 1.2)
    tf = note2.text_frame
    para(tf, "六个阶段各自只做一件事，", size=12, color=GRAY, first=True)
    para(tf, "返回地址就是 memory 阶段顺手写进栈的。", size=12, color=GRAY)

    # ================================================================ 06 印象 1
    s = prs.slides.add_slide(blank)
    slide_header(s, "05 · 印象深刻 ①", "subq 到底是“谁减谁”", 6)

    # 现象 → 定位 → 结论
    y = 1.68
    items = [
        ("现象", "asum 期望 34 条指令，我的版本跑了 2557 条", ORANGE),
        ("定位", "先比状态条数，再找第一个不一致的状态：rsi 应为 3，实际是 −3", BLUE),
        ("根因", "减法写成了 valA − valB，而 Y86 规定是 valB − valA", ORANGE),
    ]
    for tag, text, color in items:
        chip = rect(s, MARGIN, y, 0.95, 0.44, fill=color, line=None, radius=0.3)
        para(chip.text_frame, tag, size=12, bold=True, color=WHITE,
             align=PP_ALIGN.CENTER, first=True)
        t = textbox(s, MARGIN + 1.15, y, 5.75, 0.62)
        para(t.text_frame, text, size=13, color=BODY, first=True, line_spacing=1.1)
        y += 0.86

    code_panel = rect(s, 7.85, 1.70, 4.85, 2.55, fill=RGBColor(0x1B, 0x1F, 0x2B),
                      line=None, radius=0.03)
    tf = code_panel.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    lines = [
        ("✗  result = valA - valB", RGBColor(0xFF, 0x8A, 0x80)),
        ("✓  result = valB - valA", RGBColor(0x8C, 0xE9, 0x9A)),
        ("", WHITE),
        ("✓  OF = (b^a) & (b^result)", RGBColor(0x8C, 0xE9, 0x9A)),
        ("       的最高位", RGBColor(0x8C, 0xE9, 0x9A)),
    ]
    first = True
    for text, color in lines:
        para(tf, text, size=11.5, color=color, font=MONO, first=first)
        first = False

    takeaway = rect(s, 7.85, 4.45, 4.85, 1.55, fill=ORANGE_L, line=None, radius=0.08)
    tf = takeaway.text_frame
    para(tf, "为什么值得讲", size=12, bold=True, color=ORANGE, first=True)
    para(tf, "编码里 rA 和 rB 的角色并不对称：", size=12, color=BODY)
    para(tf, "减法不满足交换律，位置写错就是另一个程序。", size=12, color=BODY)

    fix = textbox(s, MARGIN, 4.55, 6.6, 1.5)
    tf = fix.text_frame
    para(tf, "改法很小，但影响很大", size=12, bold=True, color=GRAY, first=True)
    para(tf, "一行运算 + 一行溢出判断，", size=12, color=BODY)
    para(tf, "改完 asum 立刻从 2557 条回到 34 条。", size=12, color=BODY)

    # ================================================================ 07 印象 2
    s = prs.slides.add_slide(blank)
    slide_header(s, "05 · 印象深刻 ②", "报错之后，那条指令还要“收尾”", 7)

    code = textbox(s, MARGIN, 1.62, 6.0, 0.9)
    tf = code.text_frame
    para(tf, "prog10：", size=12, color=GRAY, first=True)
    para(tf, "xorq %rsp,%rsp　→　pushq %rax　（写到 −8 号地址）",
         size=13, color=INK, font=MONO)

    # 阶段时间线
    chips = [
        ("fetch", GREEN_L, GREEN), ("decode", GREEN_L, GREEN),
        ("execute", GREEN_L, GREEN), ("memory", ORANGE_L, ORANGE),
        ("write_back", GREEN_L, GREEN), ("update_pc", LIGHT, GRAY),
    ]
    x = MARGIN
    for i, (name, bg, fg) in enumerate(chips):
        box = rect(s, x, 2.38, 1.78, 0.60, fill=bg, line=fg, radius=0.12)
        para(box.text_frame, name, size=11.5, bold=True, color=fg,
             align=PP_ALIGN.CENTER, first=True)
        x += 1.98

    lab1 = textbox(s, MARGIN + 3 * 1.98, 3.05, 1.9, 0.3)
    para(lab1.text_frame, "▲ 置 STAT = ADR", size=10.5, bold=True, color=ORANGE,
         first=True)
    lab2 = textbox(s, MARGIN + 4 * 1.98, 3.05, 1.9, 0.3)
    para(lab2.text_frame, "▲ 仍然执行", size=10.5, bold=True, color=GREEN,
         first=True)
    lab3 = textbox(s, MARGIN + 5 * 1.98, 3.05, 1.9, 0.3)
    para(lab3.text_frame, "▲ 跳过", size=10.5, bold=True, color=GRAY, first=True)

    result = rect(s, MARGIN, 3.55, 6.05, 2.05, fill=LIGHT, line=None, radius=0.03)
    tf = result.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    para(tf, "观测到的终态", size=12, bold=True, color=BLUE, first=True)
    para(tf, "STAT = 3（ADR）　PC = 0xC", size=13, color=INK, font=MONO)
    para(tf, "%rsp = −8　（栈指针的递减生效了）", size=13, color=INK, font=MONO)
    para(tf, "内存：没有写入", size=13, color=INK, font=MONO)

    right = rect(s, 7.05, 3.55, 5.58, 2.05, fill=WHITE, line=LINE, radius=0.03)
    tf = right.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.22)
    tf.margin_right = Inches(0.18)
    para(tf, "一开始觉得“不合理”：既然地址非法，", size=11.5, color=GRAY,
         first=True)
    para(tf, "为什么 %rsp 还是被改了？", size=11.5, color=GRAY)
    para(tf, "后来想通了：真实流水线里，访存报异常时，", size=11.5, color=BODY)
    para(tf, "写回的数据已经在路上，硬件不会撤回。", size=11.5, color=BODY)
    para(tf, "所以主循环：memory → write_back → 查 STAT → update_pc",
         size=10.5, color=BLUE, font=MONO)

    # ================================================================ 08 印象 3
    s = prs.slides.add_slide(blank)
    slide_header(s, "05 · 印象深刻 ③", "两条“怪规定”，其实不用写 if", 8)

    panels = [
        ("pushq %rsp", "压入的是旧值", [
            "decode 阶段就把 %rsp 读进 valA",
            "execute 只把 valB−8 算成地址",
            "不会回头修改 valA",
            "所以写进内存的天然是旧值",
        ], 0.7, BLUE, BLUE_L),
        ("popq %rsp", "内存值覆盖栈指针", [
            "先写 E 口：%rsp ← valE（旧值 +8）",
            "再写 M 口：rA ← valM（弹出的值）",
            "rA 恰好是 %rsp 时，后写的赢",
            "所以覆盖不需要特判",
        ], 6.85, ORANGE, ORANGE_L),
    ]
    for title_text, sub_text, lines, left, color, bg in panels:
        card = rect(s, left, 1.70, 5.8, 3.05, fill=bg, line=None, radius=0.03)
        card.text_frame.text = ""
        tb = textbox(s, left + 0.3, 1.90, 5.2, 0.45)
        tf = tb.text_frame
        p = tf.paragraphs[0]
        r = p.add_run()
        r.text = title_text
        r.font.size = Pt(19)
        r.font.bold = True
        r.font.color.rgb = color
        r.font.name = MONO
        _set_ea(r, MONO)
        s2 = textbox(s, left + 0.3, 2.38, 5.2, 0.3)
        para(s2.text_frame, sub_text, size=13, bold=True, color=BODY, first=True)

        body = textbox(s, left + 0.3, 2.85, 5.2, 1.8)
        tf = body.text_frame
        first = True
        for line in lines:
            para(tf, "· " + line, size=13, color=BODY, first=first,
                 space_before=0 if first else 7)
            first = False

    bottom = rect(s, 0.7, 5.10, 11.93, 1.15, fill=WHITE, line=None,
                  shape=MSO_SHAPE.RECTANGLE)
    bottom.text_frame.text = ""
    rule = rect(s, 0.7, 5.10, 0.06, 1.15, fill=BLUE, shape=MSO_SHAPE.RECTANGLE)
    rule.line.fill.background()
    tb = textbox(s, 1.0, 5.28, 11.4, 0.8)
    tf = tb.text_frame
    para(tf, "结论：规范里看起来要特判的两条，在正确的数据通路里是自然结果。",
         size=15, bold=True, color=INK, first=True)
    para(tf, "写模拟器时最爽的一刻，就是发现“不用写 if”。", size=12,
         color=GRAY)

    # ================================================================ 09 演示程序
    s = prs.slides.add_slide(blank)
    slide_header(s, "06 · 现场演示", "演示程序：asum.yo —— 数组求和", 9)

    # 左：地址地图
    map_lbl = textbox(s, MARGIN, 1.62, 4.0, 0.3)
    para(map_lbl.text_frame, "内存布局", size=11, bold=True, color=GRAY, first=True)

    entries = [
        ("0x000", "入口：设置栈指针，call main", LIGHT, INK),
        ("0x013", "halt", LIGHT, INK),
        ("0x018", "array：4 个 8 字节整数", BLUE_L, BLUE),
        ("0x038", "main：传参、调用 sum", LIGHT, INK),
        ("0x056", "sum：指针 + 计数循环", BLUE_L, BLUE),
        ("0x200", "栈顶（向下增长）", LIGHT, INK),
    ]
    y = 1.98
    for addr, desc, bg, fg in entries:
        box = rect(s, MARGIN, y, 6.0, 0.5, fill=bg, line=LINE, radius=0.06)
        tf = box.text_frame
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        r = p.add_run()
        r.text = addr + "　"
        r.font.size = Pt(11)
        r.font.bold = True
        r.font.name = MONO
        r.font.color.rgb = fg
        _set_ea(r, MONO)
        r2 = p.add_run()
        r2.text = desc
        r2.font.size = Pt(11)
        r2.font.color.rgb = BODY
        r2.font.name = FONT
        _set_ea(r2, FONT)
        y += 0.60

    # 右：程序功能
    card = rect(s, 7.15, 1.95, 5.5, 2.30, fill=LIGHT, line=None, radius=0.03)
    tf = card.text_frame
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_left = Inches(0.25)
    tf.margin_top = Inches(0.22)
    para(tf, "做什么", size=12, bold=True, color=BLUE, first=True)
    para(tf, "把 4 个 8 字节整数加起来：", size=12.5, color=BODY)
    para(tf, "main 把 array 和 4 放进 rdi、rsi，", size=12.5, color=BODY)
    para(tf, "call sum；sum 用 rdi 当指针、", size=12.5, color=BODY)
    para(tf, "rsi 当计数器，循环 4 次累加到 rax。", size=12.5, color=BODY)
    para(tf, "", size=6)
    para(tf, "结果　rax = 188 899 839 028 173", size=13, bold=True, color=GREEN,
         font=MONO)

    steps = textbox(s, 7.15, 4.45, 5.5, 1.2)
    tf = steps.text_frame
    para(tf, "为什么选它", size=11, bold=True, color=GRAY, first=True)
    para(tf, "五个候选里最长、结构最完整：", size=11.5, color=BODY)
    para(tf, "两次调用 + 一个循环 + 两次返回，控制流最丰富。", size=11.5, color=BODY)

    # ================================================================ 10 运行演示
    s = prs.slides.add_slide(blank)
    slide_header(s, "06 · 现场演示", "现场运行：四条命令", 10)

    cmd_card = rect(s, MARGIN, 1.62, 6.45, 3.75, fill=RGBColor(0x1B, 0x1F, 0x2B),
                    line=None, radius=0.03)
    tf = cmd_card.text_frame
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_left = Inches(0.25)
    tf.margin_top = Inches(0.18)
    cmds = [
        ("$ python test.py", RGBColor(0x9C, 0xD8, 0xFF)),
        ("  → 21 个用例全部通过", RGBColor(0xB8, 0xC4, 0xD6)),
        ("", WHITE),
        ("$ python cpu.py test/asum.yo -o out.json", RGBColor(0x9C, 0xD8, 0xFF)),
        ("  → 34 个状态，最后 STAT=2", RGBColor(0xB8, 0xC4, 0xD6)),
        ("", WHITE),
        ("$ python tools/trace.py test/asum.yo", RGBColor(0x9C, 0xD8, 0xFF)),
        ("  → 一条指令一行的执行轨迹", RGBColor(0xB8, 0xC4, 0xD6)),
        ("", WHITE),
        ("$ python test_extra.py", RGBColor(0x9C, 0xD8, 0xFF)),
        ("  → 6 个边界用例全部通过", RGBColor(0xB8, 0xC4, 0xD6)),
    ]
    first = True
    for text, color in cmds:
        para(tf, text, size=13, color=color, font=MONO, first=first,
             space_before=0 if text else 6)
        first = False

    # 右：实际输出
    out_lbl = textbox(s, 7.35, 1.60, 5.0, 0.3)
    para(out_lbl.text_frame, "实际输出（节选）", size=11, bold=True, color=GRAY,
         first=True)
    out = rect(s, 7.35, 1.95, 5.3, 3.42, fill=LIGHT, line=LINE, radius=0.03)
    tf = out.text_frame
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_left = Inches(0.18)
    tf.margin_top = Inches(0.12)
    lines = [
        "[PASS ] asum  (34 条指令)",
        "[PASS ] asumr (63 条指令)",
        "[PASS ] prog9  (4 条指令)",
        "[PASS ] prog10 (3 条指令)",
        "全部 21 个测试通过 ✓",
        "",
        " 10  0x087  jne loop  → 0x077",
        " 30  0x087  jne loop  → 0x090",
        " 31  0x090  ret       → 0x055",
        " 32  0x055  ret       → 0x013",
        " 33  0x013  halt",
    ]
    first = True
    for line in lines:
        color = GREEN if "PASS" in line or "✓" in line else BODY
        para(tf, line, size=11, color=color, font=MONO, first=first)
        first = False

    tip = textbox(s, MARGIN, 5.60, 11.9, 0.4)
    tf = tip.text_frame
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = "用 -o 存文件：PowerShell 的 “>” 可能写成 UTF-16，JSON 会读不了。"
    r.font.size = Pt(10.5)
    r.font.bold = True
    r.font.color.rgb = ORANGE
    r.font.name = FONT
    _set_ea(r, FONT)
    r2 = p.add_run()
    r2.text = "   python cpu.py test/asum.yo -o out.json"
    r2.font.size = Pt(10.5)
    r2.font.color.rgb = GRAY
    r2.font.name = MONO
    _set_ea(r2, MONO)

    # ================================================================ 11 控制流
    s = prs.slides.add_slide(blank)
    slide_header(s, "06 · 现场演示", "控制流：三次“拐弯”", 11)

    rows = [
        ("①", "jmp test", "0x06E", "0x087", "PC ← valC",
         "无条件，直接从循环头部跳到 test", BLUE, BLUE_L),
        ("②", "jne loop", "0x087", "0x077 / 0x090", "PC ← valC / valP",
         "前四次 rsi≠0 跳回循环体，第五次 rsi=0 落空", ORANGE, ORANGE_L),
        ("③", "ret", "0x090", "0x055 → 0x013", "PC ← valM",
         "两次返回：先回 main，再回程序入口", GREEN, GREEN_L),
    ]
    y = 1.68
    for num, name, src, dst, rule, desc, color, bg in rows:
        card = rect(s, MARGIN, y, 11.93, 1.15, fill=bg, line=None, radius=0.06)
        card.text_frame.text = ""

        badge = rect(s, MARGIN + 0.18, y + 0.30, 0.52, 0.52, fill=color,
                     line=None, radius=0.5)
        para(badge.text_frame, num, size=15, bold=True, color=WHITE,
             align=PP_ALIGN.CENTER, first=True)

        nm = textbox(s, MARGIN + 0.9, y + 0.16, 1.6, 0.35)
        para(nm.text_frame, name, size=12.5, bold=True, color=color,
             font=MONO, first=True)

        path = textbox(s, MARGIN + 0.9, y + 0.58, 4.6, 0.35)
        tf = path.text_frame
        p = tf.paragraphs[0]
        for text, mono, c in ((src, True, INK), ("  →  ", False, GRAY),
                              (dst, True, INK)):
            r = p.add_run()
            r.text = text
            r.font.size = Pt(12)
            r.font.bold = mono
            r.font.color.rgb = c
            r.font.name = MONO if mono else FONT
            _set_ea(r, MONO if mono else FONT)

        rule_box = rect(s, 5.95, y + 0.28, 1.85, 0.5, fill=WHITE, line=color,
                        radius=0.15)
        para(rule_box.text_frame, rule, size=10, bold=True, color=color,
             font=MONO, align=PP_ALIGN.CENTER, first=True)

        d = textbox(s, 8.05, y + 0.30, 4.4, 0.7)
        para(d.text_frame, desc, size=11, color=BODY, first=True)
        y += 1.30

    foot = textbox(s, MARGIN, 5.75, 11.9, 0.55)
    tf = foot.text_frame
    para(tf, "其余所有指令：PC ← valP（顺序执行）。", size=11.5, color=GRAY,
         first=True)
    para(tf, "三次拐弯，正好对应 update_pc 里的三行代码。", size=12, bold=True,
         color=INK)

    # ================================================================ 12 六阶段
    s = prs.slides.add_slide(blank)
    slide_header(s, "07 · 阶段实现", "六个阶段，每个都能细讲", 12)

    cards = [
        ("fetch", "取指", "PC → 内存", "拆 icode / rA / rB / valC",
         "icode, valC, valP", "PC 越界 → ADR；0xFF → INS"),
        ("decode", "译码", "指令码 + 寄存器堆", "定 src/dst，读两个操作数",
         "valA, valB, dstE, dstM", "RNONE 当 0；pushq 的 srcB 是 rsp"),
        ("execute", "执行", "valA, valB, valC", "ALU / 地址 / 栈指针 / 条件",
         "valE, cond, CC", "subq 是 valB−valA；只有 OPq 写 CC"),
        ("memory", "访存", "valE, valA", "六类指令读写内存",
         "valM / 内存", "越界 → ADR；读返回 0、写丢弃"),
        ("write_back", "写回", "dstE, dstM, valE, valM", "先 E 口、后 M 口，最多写两个",
         "寄存器堆", "ADR 后仍执行；E 口先于 M 口"),
        ("update_pc", "更新 PC", "icode, cond, valP/C/M", "按指令类型选下一个 PC",
         "PC", "STAT ≠ AOK 时 PC 冻结"),
    ]
    positions = [(0.7, 1.62), (4.85, 1.62), (9.0, 1.62),
                 (0.7, 3.55), (4.85, 3.55), (9.0, 3.55)]
    for (name, cn, inp, action, outp, edge), (x, y) in zip(cards, positions):
        card = rect(s, x, y, 3.7, 1.72, fill=WHITE, line=LINE, radius=0.03)
        card.text_frame.text = ""
        nb = textbox(s, x + 0.2, y + 0.13, 3.3, 0.32)
        tf = nb.text_frame
        p = tf.paragraphs[0]
        r = p.add_run()
        r.text = name
        r.font.size = Pt(14)
        r.font.bold = True
        r.font.name = MONO
        r.font.color.rgb = BLUE
        _set_ea(r, MONO)
        r2 = p.add_run()
        r2.text = "　" + cn
        r2.font.size = Pt(11)
        r2.font.color.rgb = GRAY
        r2.font.name = FONT
        _set_ea(r2, FONT)

        body = textbox(s, x + 0.2, y + 0.50, 3.3, 1.1)
        tf = body.text_frame
        para(tf, "输入　" + inp, size=9.5, color=GRAY, first=True)
        para(tf, "动作　" + action, size=10, color=BODY, space_before=2)
        para(tf, "输出　" + outp, size=9.5, color=GREEN, space_before=2)
        para(tf, "边界　" + edge, size=9, color=ORANGE, space_before=2)

    foot = textbox(s, MARGIN, 5.55, 11.9, 0.75)
    tf = foot.text_frame
    para(tf, "每个阶段的“输入 → 动作 → 输出 → 边界”都已准备成一页备份。",
         size=12, color=GRAY, first=True)
    para(tf, "您指定哪个，我就按这个结构展开讲。", size=13, bold=True, color=INK)

    # ================================================================ 13 结果
    s = prs.slides.add_slide(blank)
    slide_header(s, "08 · 结果", "验证与小结", 13)

    stats = [
        ("21 / 21", "官方用例全通过", GREEN),
        ("6 / 6", "自写边界用例", BLUE),
        ("≈ 3 s", "全套回归耗时", ORANGE),
    ]
    x = MARGIN
    for value, label, color in stats:
        card = rect(s, x, 1.75, 3.75, 1.55, fill=LIGHT, line=None, radius=0.06)
        card.text_frame.text = ""
        v = textbox(s, x, 1.95, 3.75, 0.7)
        para(v.text_frame, value, size=32, bold=True, color=color,
             align=PP_ALIGN.CENTER, first=True)
        l = textbox(s, x, 2.70, 3.75, 0.35)
        para(l.text_frame, label, size=11.5, color=GRAY,
             align=PP_ALIGN.CENTER, first=True)
        x += 3.95

    quote = textbox(s, MARGIN, 3.75, 11.9, 1.6)
    tf = quote.text_frame
    para(tf, "六阶段不是六段互不相干的代码，", size=22, bold=True, color=INK,
         first=True, line_spacing=1.2)
    para(tf, "而是同一条数据通路上的六个工位。", size=22, bold=True, color=INK,
         line_spacing=1.2)

    end = textbox(s, MARGIN, 5.55, 11.9, 0.6)
    para(end.text_frame, "谢谢各位老师，请提问。", size=16, color=GRAY, first=True)

    # 演讲备注 = 讲稿正文，按页顺序写入，保证与 docs/讲稿.md 一致
    for slide, (_time, _page, _title, text) in zip(prs.slides, SECTIONS):
        slide.notes_slide.notes_text_frame.text = text

    prs.save(OUT)
    print("saved:", OUT, "slides:", len(prs.slides))


if __name__ == "__main__":
    main()
