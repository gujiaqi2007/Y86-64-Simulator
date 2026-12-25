#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成汇报 PPT（简版）。

设计原则：白底、左对齐、只用一种强调色，不放彩色卡片、不放 kikker 小标签，
标题写成平常说话的样子，内容尽量用真实数字和真实代码。

用法：python tools/build_ppt2.py
输出：pre-Y86-64-CPU模拟器.pptx（11 页）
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
from pptx.util import Inches, Pt

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "pre-Y86-64-CPU模拟器.pptx")

WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BLACK = RGBColor(0x1A, 0x1A, 0x1A)
GRAY = RGBColor(0x66, 0x66, 0x66)
LIGHT_GRAY = RGBColor(0x99, 0x99, 0x99)
BLUE = RGBColor(0x2F, 0x5D, 0x8A)
RED = RGBColor(0xB2, 0x3A, 0x2E)
PURPLE = RGBColor(0x6B, 0x4C, 0x9A)
CODE_BG = RGBColor(0xF6, 0xF6, 0xF4)
HAIR = RGBColor(0xE2, 0xE2, 0xE2)

FONT = "Microsoft YaHei"
MONO = "Consolas"

W, H = 13.333, 7.5
M = 0.85


def _ea(run, name):
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = rPr.makeelement(qn(tag), {})
            rPr.append(el)
        el.set("typeface", name)


def grid(slide, x, y, w, col_widths, header, rows, *, row_h=0.62, size=10.5):
    """无边框、无底纹的表格：只靠留白和对齐分层。"""
    shape = slide.shapes.add_table(len(rows) + 1, len(header), Inches(x),
                                   Inches(y), Inches(w),
                                   Inches(row_h * (len(rows) + 1)))
    tbl = shape.table
    tbl.first_row = True
    tbl.horz_banding = False

    tblPr = tbl._tbl.tblPr
    style = tblPr.find(qn("a:tableStyleId"))
    if style is None:
        style = tblPr.makeelement(qn("a:tableStyleId"), {})
        tblPr.append(style)
    style.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"   # No Style, No Grid

    for i, cw in enumerate(col_widths):
        tbl.columns[i].width = Inches(cw)
    for r in range(len(rows) + 1):
        tbl.rows[r].height = Inches(row_h)

    def put(cell, text, *, bold=False, color=BLACK, font=FONT,
            align=PP_ALIGN.LEFT):
        cell.margin_left = Inches(0.06)
        cell.margin_right = Inches(0.04)
        cell.margin_top = Inches(0.02)
        cell.margin_bottom = Inches(0.02)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.fill.solid()
        cell.fill.fore_color.rgb = WHITE
        p = cell.text_frame.paragraphs[0]
        p.alignment = align
        run = p.add_run()
        run.text = text
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = color
        run.font.name = font
        _ea(run, font)

    for j, h in enumerate(header):
        put(tbl.cell(0, j), h, bold=True, color=GRAY)
    for i, row in enumerate(rows, start=1):
        for j, val in enumerate(row):
            put(tbl.cell(i, j), val, bold=(j == 0),
                color=BLUE if j == 0 else BLACK,
                font=FONT if j == 0 else MONO)
    return tbl


def tb(slide, x, y, w, h, anchor=MSO_ANCHOR.TOP):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    return box


def line(tf, text, *, size=18, color=BLACK, bold=False, font=FONT,
         first=False, before=0, after=0, spacing=1.25, align=PP_ALIGN.LEFT):
    p = tf.paragraphs[0] if first else tf.add_paragraph()
    p.alignment = align
    p.space_before = Pt(before)
    p.space_after = Pt(after)
    p.line_spacing = spacing
    if text:
        r = p.add_run()
        r.text = text
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = color
        r.font.name = font
        _ea(r, font)
    return p


def mixed(tf, parts, *, size=18, first=False, before=0, after=0,
          spacing=1.25):
    """parts: [(text, color, bold, font), ...] 拼一行。"""
    p = tf.paragraphs[0] if first else tf.add_paragraph()
    p.space_before = Pt(before)
    p.space_after = Pt(after)
    p.line_spacing = spacing
    for text, color, bold, font in parts:
        r = p.add_run()
        r.text = text
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = color
        r.font.name = font
        _ea(r, font)
    return p


def code_block(slide, x, y, w, h, lines, *, size=12.5):
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y),
                                Inches(w), Inches(h))
    bg.fill.solid()
    bg.fill.fore_color.rgb = CODE_BG
    bg.line.fill.background()
    bg.shadow.inherit = False
    # 去掉自选图形自带的主题样式（否则会带阴影/描边，像模板）
    style = bg._element.find(qn("p:style"))
    if style is not None:
        bg._element.remove(style)

    box = tb(slide, x + 0.22, y + 0.14, w - 0.35, h - 0.16)
    tf = box.text_frame
    first = True
    for text, color in lines:
        line(tf, text, size=size, color=color, font=MONO, first=first,
             spacing=1.3)
        first = False


def title(slide, text, page, sub=None):
    box = tb(slide, M, 0.62, W - 2 * M, 0.7)
    line(box.text_frame, text, size=28, bold=True, first=True, spacing=1.1)
    if sub:
        b = tb(slide, M, 1.24, W - 2 * M, 0.4)
        line(b.text_frame, sub, size=17, color=GRAY, first=True)
    num = tb(slide, W - M - 0.5, H - 0.55, 0.5, 0.3)
    line(num.text_frame, str(page), size=10, color=LIGHT_GRAY,
         align=PP_ALIGN.RIGHT, first=True)


def notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


def sec(i):
    return SECTIONS[i][3]


def main():
    prs = Presentation()
    prs.slide_width = Inches(W)
    prs.slide_height = Inches(H)
    blank = prs.slide_layouts[6]

    # ---------------------------------------------------------------- 1 封面
    s = prs.slides.add_slide(blank)
    b = tb(s, M, 2.45, 10, 0.35)
    line(b.text_frame, "计算机系统基础 · 2026 秋 · 课程项目", size=13,
         color=GRAY, first=True)

    b = tb(s, M, 2.95, 11.2, 1.0)
    line(b.text_frame, "Y86-64 CPU 模拟器", size=46, bold=True, first=True,
         spacing=1.0)

    b = tb(s, M, 4.35, 11.2, 0.4)
    line(b.text_frame, "姓名 ______________　　学号 ______________　　2026 年 12 月",
         size=14, color=GRAY, first=True)
    notes(s, sec(0))

    # ---------------------------------------------------------------- 2 在干什么
    s = prs.slides.add_slide(blank)
    title(s, "流程简述", 2)

    left = tb(s, M, 1.72, 6.15, 4.7)
    tf = left.text_frame
    line(tf, "输入：一份 .yo，每行是地址加机器码。", first=True, spacing=1.45,
         size=17)
    line(tf, "程序从 0 号地址装进内存，也从 0 开始执行。", before=10,
         spacing=1.45, size=17)
    line(tf, "一条指令走完六个阶段，才轮到下一条。", before=10, spacing=1.45,
         size=17)
    line(tf, "每走完一条，记一次完整状态：", before=10, spacing=1.45, size=17)
    line(tf, "　PC、15 个寄存器、内存、CC、STAT。", spacing=1.4, size=16,
         color=GRAY)
    line(tf, "输出 JSON 数组，长度就是执行了多少条指令。", before=10,
         spacing=1.45, size=17)

    code_block(s, 7.45, 1.72, 5.05, 1.35, [
        ("0x000: 30f4000200000000 | irmovq", GRAY),
        ("0x00a: 8038000000000000 | call main", GRAY),
        ("0x013: 00               | halt", GRAY),
    ], size=11)

    code_block(s, 7.45, 3.30, 5.05, 2.05, [
        ('"PC": 19, "STAT": 2,', GRAY),
        ('"CC": {"OF": 0, "SF": 0, "ZF": 1},', GRAY),
        ('"REG": {"rax": 188899839028173,', GRAY),
        ('        "rsp": 512, ...},', GRAY),
        ('"MEM": {"24": 55835426829, ...}', GRAY),
    ], size=11)

    notes(s, sec(1))

    # ---------------------------------------------------------------- 3 分类
    s = prs.slides.add_slide(blank)
    title(s, "阐述分类", 3)

    rows = [
        ("停机 / 空操作", "halt  nop", "不算数、不搬数据：halt 停住，nop 只让 PC 前进"),
        ("数据传送", "rrmovq  irmovq  rmmovq  mrmovq", "不改 CC；irmovq 带 8 字节立即数，长 10 字节"),
        ("算术逻辑", "addq  subq  andq  xorq", "唯一改 OF/SF/ZF；结果写回 rB；subq 是 rB − rA"),
        ("跳转", "jmp  jle  jl  je  jne  jge  jg", "编码 0x70–0x76，9 字节；只改 PC"),
        ("栈", "pushq  popq", "push：rsp 减 8 再写；pop：先读，再加 8"),
        ("过程调用", "call  ret", "call 压 valP（下一条地址）；ret 弹给 PC"),
    ]
    y = 1.66
    for name, ins, desc in rows:
        b = tb(s, M, y, 1.85, 0.4)
        line(b.text_frame, name, size=15.5, bold=True, color=BLUE, first=True)
        b = tb(s, M + 1.95, y, 4.55, 0.4)
        line(b.text_frame, ins, size=12.5, color=BLACK, font=MONO, first=True)
        b = tb(s, M + 6.55, y, 5.05, 0.62)
        line(b.text_frame, desc, size=12.5, color=GRAY, first=True, spacing=1.2)
        y += 0.72

    b = tb(s, M, 6.15, 11.5, 0.4)
    line(b.text_frame, "六组加起来正好十二类：两个不做事、四个搬数据、一个算、一个跳、两个动栈、两个调函数。",
         size=13, color=GRAY, first=True)
    notes(s, sec(2))

    # ---------------------------------------------------------------- 4 数据流
    s = prs.slides.add_slide(blank)
    title(s, "数据怎么走", 4)

    header = ["类别", "fetch", "decode", "execute", "memory",
              "write back", "update PC"]
    rows = [
        ("停机 / 空操作", "icode 0/1", "—", "—", "—", "—", "halt / nop"),
        ("传送", "valC 进", "读 rA", "valE = valA 或 valC", "—",
         "rB ← valE", "valP"),
        ("访存", "valC = 偏移", "读 rB", "valE = valB + valC", "读 / 写内存",
         "rA ← valM", "valP"),
        ("运算", "—", "读 rA、rB", "ALU，写 CC", "—",
         "rB ← valE", "valP"),
        ("跳转", "valC = 目标", "—", "cond = 测试", "—",
         "—", "cond ? valC : valP"),
        ("栈", "—", "读 rsp", "valE = rsp ± 8", "写 / 读栈",
         "rsp ← valE", "valP"),
        ("调用", "valC = 目标", "读 rsp", "valE = rsp − 8 / + 8",
         "写 valP / 读地址", "rsp ← valE", "valC / valM"),
    ]
    grid(s, M, 1.66, 11.63,
         [1.45, 1.4, 1.2, 2.05, 2.3, 1.45, 1.78],
         header, rows, row_h=0.5, size=10)

    b = tb(s, M, 5.85, 11.6, 0.8)
    tf = b.text_frame
    line(tf, "空格 = 这一步没有动作。六类各挑一条的具体数字，在下一页。",
         size=13, color=GRAY, first=True, spacing=1.35)
    notes(s, sec(3))

    # ---------------------------------------------------------------- 5 例子
    s = prs.slides.add_slide(blank)
    title(s, "每类挑一条", 5)

    examples = [
        ("nop", "PC 0x014 → 0x015", "只让 PC 前进一格，别的都不动"),
        ("irmovq $10,%rdx", "rdx ← 10", "valP = 0x00a，条件码不变"),
        ("mrmovq (%rdi),%r10", "r10 ← M[0x18]", "rdi = 0x18，读出 55835426829"),
        ("addq %r10,%rax", "rax ← rax + r10", "同时更新 ZF、SF、OF"),
        ("jne loop", "PC ← 0x077", "cond 成立才跳，否则落 0x090"),
        ("pushq %rax", "rsp 0x200 → 0x1f8", "M[0x1f8] ← rax"),
        ("call main", "PC ← 0x38", "valP = 0x13 先入栈"),
    ]
    y = 1.78
    for ins, effect, note in examples:
        b = tb(s, M, y, 3.15, 0.4)
        line(b.text_frame, ins, size=12.5, color=BLACK, font=MONO, first=True)
        b = tb(s, M + 3.3, y, 2.95, 0.4)
        line(b.text_frame, effect, size=12.5, color=BLUE, font=MONO,
             first=True)
        b = tb(s, M + 6.45, y, 5.2, 0.4)
        line(b.text_frame, note, size=12, color=GRAY, first=True)
        y += 0.62

    b = tb(s, M, 6.35, 11.5, 0.35)
    line(b.text_frame, "nop 和 irmovq 取自 prog1，其余取自 asum.yo。", size=11.5,
         color=GRAY, first=True)
    notes(s, sec(4))

    # ---------------------------------------------------------------- 6 subq
    s = prs.slides.add_slide(blank)
    title(s, "印象深刻的地方", 6, "subq 到底是 rB − rA")

    left = tb(s, M, 2.0, 6.4, 4.2)
    tf = left.text_frame
    mixed(tf, [("现象　", GRAY, False, FONT),
               ("asum 该跑 34 条，我跑了 2557 条", BLACK, False, FONT)],
          first=True, spacing=1.5)
    mixed(tf, [("定位　", GRAY, False, FONT),
               ("第 14 个状态：rsi 应该是 3，实际是 −3", BLACK, False, FONT)],
          before=14, spacing=1.5)
    mixed(tf, [("原因　", GRAY, False, FONT),
               ("subq 写成 valA − valB；OF 的判据也跟着写反", BLACK, False, FONT)],
          before=14, spacing=1.5)

    code_block(s, 7.6, 2.05, 4.95, 1.8, [
        ("✗  result = valA - valB", RED),
        ("✓  result = valB - valA", BLACK),
        ("", BLACK),
        ("✓  OF = (b^a) & (b^result)", BLACK),
    ], size=12)

    b = tb(s, M, 5.75, 6.4, 0.9)
    tf = b.text_frame
    line(tf, "改完就回到 34 条。", size=15, color=GRAY, first=True)
    line(tf, "计数器从 4 开始往上加，循环永远停不下来。",
         size=15, color=GRAY, before=6, spacing=1.3)
    notes(s, sec(5))

    # ---------------------------------------------------------------- 6 ADR
    s = prs.slides.add_slide(blank)
    title(s, "印象深刻的地方", 7, "报错之后，写回仍然执行")

    b = tb(s, M, 1.95, 11.5, 0.4)
    line(b.text_frame, "prog10：xorq %rsp,%rsp　→　pushq %rax　（要写地址 −8）",
         size=14, color=BLACK, font=MONO, first=True)

    left = tb(s, M, 2.6, 6.3, 2.6)
    tf = left.text_frame
    line(tf, "最后的状态是：", size=15, color=GRAY, first=True)
    line(tf, "STAT = 3（ADR）　PC = 0xC", size=15, font=MONO, before=8)
    line(tf, "%rsp = −8（0xFFFF FFFF FFFF FFF8）", size=14, font=MONO, before=4)
    line(tf, "内存没写：write_long 越界只置 ADR", size=14, color=GRAY, before=4)

    right = tb(s, 7.35, 2.6, 5.1, 2.8)
    tf = right.text_frame
    line(tf, "一开始我觉得不合理：地址都非法了，为什么栈指针还改了？",
         size=15, color=GRAY, first=True, spacing=1.4)
    line(tf, "后来想明白，访存报错的时候，写回的数据已经在路上了，撤不回来。",
         size=15, color=GRAY, before=10, spacing=1.4)

    b = tb(s, M, 5.35, 11.5, 1.1)
    tf = b.text_frame
    line(tf, "所以主循环的顺序是：", size=14, color=GRAY, first=True)
    line(tf, "memory → write_back → 查 STAT → update_pc",
         size=14, font=MONO, before=4)
    line(tf, "STAT 不是 AOK，update_pc 直接 return，PC 就停在 0xC。",
         size=13, color=GRAY, before=4)
    notes(s, sec(6))

    # ---------------------------------------------------------------- 7 栈
    s = prs.slides.add_slide(blank)
    title(s, "印象深刻的地方", 8, "两条栈的规定，不用写 if")

    left = tb(s, M, 2.05, 5.5, 3.4)
    tf = left.text_frame
    line(tf, "pushq %rsp", size=20, bold=True, color=BLUE, font=MONO, first=True)
    line(tf, "压的是旧值。", size=16, before=10)
    line(tf, "decode：srcA = rA、srcB = rsp，valA 就是旧的 rsp",
         size=14, color=GRAY, before=6, spacing=1.35)
    line(tf, "execute：valE = valB − 8，只算地址，不回写 valA",
         size=14, color=GRAY, spacing=1.35)

    right = tb(s, 7.1, 2.05, 5.4, 3.4)
    tf = right.text_frame
    line(tf, "popq %rsp", size=20, bold=True, color=BLUE, font=MONO, first=True)
    line(tf, "弹出的值盖掉栈指针。", size=16, before=10)
    line(tf, "decode：srcA = srcB = rsp；write_back：dstE = rsp、dstM = rA",
         size=14, color=GRAY, before=6, spacing=1.35)
    line(tf, "先写 E 口（rsp + 8），再写 M 口（弹出的值），后写的赢。",
         size=14, color=GRAY, spacing=1.35)

    b = tb(s, M, 5.65, 11.5, 0.9)
    tf = b.text_frame
    line(tf, "规范里看着要特判，其实是数据通路的顺序自然保证的。",
         size=15, color=GRAY, first=True)
    notes(s, sec(7))

    # ---------------------------------------------------------------- 8 asum
    s = prs.slides.add_slide(blank)
    title(s, "asum.yo", 9, "0x018 起四个 8 字节整数，main 调 sum 求和")

    layout = [
        ("0x000", "设 rsp = 0x200"),
        ("0x00a", "call main（返回地址 0x013）"),
        ("0x013", "halt"),
        ("0x018", "array：四个 8 字节整数"),
        ("0x038", "main：传参，call sum"),
        ("0x056", "sum：指针 + 计数循环"),
        ("0x200", "栈顶（向下增长）"),
    ]
    y = 1.95
    for addr, desc in layout:
        b = tb(s, M, y, 1.25, 0.4)
        line(b.text_frame, addr, size=12.5, color=BLUE, font=MONO, first=True)
        b = tb(s, M + 1.35, y, 5.3, 0.4)
        line(b.text_frame, desc, size=12.5, color=BLACK, first=True)
        y += 0.58

    b = tb(s, 7.75, 1.95, 4.75, 2.9)
    tf = b.text_frame
    line(tf, "main：rdi = array，rsi = 4，call sum", size=12, color=GRAY,
         first=True, spacing=1.4)
    line(tf, "sum：取 *rdi 加到 rax，rdi 加 8、rsi 减 1",
         size=12, color=GRAY, before=10, spacing=1.4)
    line(tf, "rsi 不为 0 就继续循环", size=12, color=GRAY, spacing=1.4)
    line(tf, "结果：rax = 188899839028173", size=13, color=BLACK, before=14)

    notes(s, sec(8))

    # ---------------------------------------------------------------- 9 跑
    s = prs.slides.add_slide(blank)
    title(s, "程序演示", 10)

    b = tb(s, M, 1.62, 6.2, 0.4)
    line(b.text_frame, "asum.yo：0x18 起 4 个整数，main → sum，循环 4 次。",
         size=13, color=GRAY, first=True)

    code_block(s, M, 2.15, 6.2, 2.95, [
        ("$ python test.py", BLACK),
        ("  全部 21 个测试通过 ✓", GRAY),
        ("", BLACK),
        ("$ python cpu.py test/asum.yo -o out.json", BLACK),
        ("  已写入 out.json（34 个状态）", GRAY),
        ("", BLACK),
        ("$ python tools/trace.py test/asum.yo", BLACK),
        ("  一条指令一行的执行轨迹", GRAY),
    ], size=11.5)

    b = tb(s, 7.55, 1.62, 4.9, 0.4)
    line(b.text_frame, "轨迹最后几行：", size=13, color=GRAY, first=True)

    code_block(s, 7.55, 2.15, 4.9, 1.95, [
        ("10  0x087  jne loop → 0x077", BLACK),
        ("30  0x087  jne loop → 0x090", BLACK),
        ("31  0x090  ret      → 0x055", BLACK),
        ("32  0x055  ret      → 0x013", BLACK),
        ("33  0x013  halt", BLACK),
    ], size=11.5)

    b = tb(s, M, 5.45, 11.5, 0.8)
    tf = b.text_frame
    line(tf, "34 个状态，最后 STAT = 2，rax = 188899839028173。",
         size=15, color=BLACK, first=True)
    line(tf, "−o 让 Python 自己写 UTF-8；PowerShell 的 > 有时会写成 UTF-16。",
         size=13, color=GRAY, before=6)
    notes(s, sec(9))

    # ---------------------------------------------------------------- 9 控制流
    s = prs.slides.add_slide(blank)
    title(s, "控制流分析", 11)

    rows = [
        ("jmp test", "0x06E → 0x087", "PC ← valC"),
        ("jne loop", "0x087 → 0x077（前四次）\n0x087 → 0x090（第五次）", "PC ← valC / valP"),
        ("ret", "0x090 → 0x055 → 0x013", "PC ← valM"),
    ]
    y = 1.8
    for name, path, rule in rows:
        b = tb(s, M, y, 2.0, 0.4)
        line(b.text_frame, name, size=16, bold=True, color=BLUE, font=MONO,
             first=True)
        b = tb(s, M + 2.15, y, 6.1, 0.8)
        line(b.text_frame, path, size=14, font=MONO, first=True, spacing=1.3)
        b = tb(s, 7.9, y, 3.9, 0.4)
        line(b.text_frame, rule, size=13, color=GRAY, font=MONO, first=True)
        y += 1.15

    b = tb(s, M, 5.55, 11.5, 0.9)
    tf = b.text_frame
    line(tf, "jne 执行五次（首判一次 + 回跳四次），循环体跑四次；ZF 由 subq 设置。",
         size=15, color=GRAY, first=True)
    line(tf, "其余指令都是 PC ← valP。", size=15, color=GRAY, before=6)
    notes(s, sec(10))

    # ---------------------------------------------------------------- 10 阶段
    s = prs.slides.add_slide(blank)
    title(s, "阶段实现", 12)

    items = [
        ("fetch", "按 PC 取字节，拆 icode、ifun、rA、rB、valC",
         "valP = PC + 长度；PC 越界 ADR，0xFF 判 INS"),
        ("decode", "定 srcA / srcB、dstE / dstM",
         "读出 valA、valB；RNONE 当 0"),
        ("execute", "ALU 运算，或算地址、栈指针、跳转目标",
         "只有 OPq 写 OF / SF / ZF"),
        ("memory", "六类指令读写内存",
         "越界置 ADR；读返回 0、写丢弃"),
        ("write_back", "最多写两个寄存器（E 口、M 口）",
         "E 口先于 M 口；ADR 之后仍执行"),
        ("update_pc", "唯一的 PC 出口",
         "STAT ≠ AOK 就冻住；jXX 看 cond"),
    ]
    y = 1.72
    for name, main_text, extra in items:
        b = tb(s, M, y, 2.2, 0.4)
        line(b.text_frame, name, size=15, color=BLUE, font=MONO, first=True)
        b = tb(s, M + 2.3, y - 0.02, 9.2, 0.62)
        tf2 = b.text_frame
        line(tf2, main_text, size=14, color=BLACK, first=True, spacing=1.1)
        line(tf2, extra, size=11, color=GRAY, before=2, spacing=1.1)
        y += 0.72

    b = tb(s, M, 6.25, 11.5, 0.4)
    line(b.text_frame, "每个阶段都按输入、动作、输出、边界准备过，您指哪个我展开。",
         size=14, color=GRAY, first=True)
    notes(s, sec(11))

    # ---------------------------------------------------------------- 11 结尾
    s = prs.slides.add_slide(blank)
    b = tb(s, M, 2.15, 11.2, 0.5)
    line(b.text_frame, "21 个测试全过，另外补了 6 个边界用例。",
         size=22, first=True)

    b = tb(s, M, 2.85, 11.2, 0.5)
    line(b.text_frame, "六个阶段共用一条数据通路，只是每个阶段做的事不同。",
         size=18, color=GRAY, first=True)

    b = tb(s, M, 4.75, 11.2, 0.6)
    line(b.text_frame, "谢谢，请提问。", size=24, first=True)
    num = tb(s, W - M - 0.5, H - 0.55, 0.5, 0.3)
    line(num.text_frame, "13", size=10, color=LIGHT_GRAY,
         align=PP_ALIGN.RIGHT, first=True)
    notes(s, sec(12))

    # ---------------------------------------------------------------- 附：按类别的六阶段
    categories = [
        ("① 停机 / 空操作", [("halt", RED), ("nop", BLUE)], [
            ("取指", [(RED, "halt 读 1 字节，icode = 0"),
                      (BLUE, "nop 读 1 字节，icode = 1")]),
            ("译码", [(PURPLE, "没有寄存器操作数")]),
            ("执行", [(PURPLE, "不动 ALU")]),
            ("访存", [(PURPLE, "不读写内存")]),
            ("写回", [(PURPLE, "不写寄存器")]),
            ("更新 PC", [(RED, "halt：不更新，PC 停在原地"),
                        (BLUE, "nop：PC ← valP")]),
        ], [("halt", ["0x013 → STAT = 2", "PC 仍停在 0x013"]),
            ("nop", ["0x014 → 0x015", "只前进 1 字节"])]),

        ("② 寄存器传送", [("rrmovq / cmov", RED), ("irmovq", BLUE)], [
            ("取指", [(RED, "rrmovq：2 字节，valP = PC+2"),
                      (BLUE, "irmovq：10 字节，valC = 立即数")]),
            ("译码", [(RED, "valA = R[rA]"),
                      (BLUE, "没有源寄存器，valA 记 0")]),
            ("执行", [(RED, "valE = valA（cmov 另算 cond）"),
                      (BLUE, "valE = valC")]),
            ("访存", [(PURPLE, "没有")]),
            ("写回", [(RED, "rB ← valE；cmov 不成立不写"),
                      (BLUE, "rB ← valC")]),
            ("更新 PC", [(PURPLE, "PC ← valP")]),
        ], [("rrmovq %rsp,%rax", ["rax ← 0x100", "valP = 0x00c"]),
            ("irmovq $10,%rdx", ["rdx ← 10", "valP = 0x00a"])]),

        ("③ 访存", [("rmmovq", RED), ("mrmovq", BLUE)], [
            ("取指", [(PURPLE, "都是 10 字节，valC = 8 字节偏移")]),
            ("译码", [(RED, "valA = R[rA]，valB = R[rB]（基址）"),
                      (BLUE, "valB = R[rB]（基址）")]),
            ("执行", [(PURPLE, "valE = valB + valC")]),
            ("访存", [(RED, "M[valE] ← valA"),
                      (BLUE, "valM ← M[valE]")]),
            ("写回", [(BLUE, "rA ← valM（rmmovq 不写寄存器）")]),
            ("更新 PC", [(PURPLE, "PC ← valP")]),
        ], [("rmmovq %rcx,0(%rdx)", ["M[0x80] ← 3", "写回没有动作"]),
            ("mrmovq (%rdi),%r10", ["r10 ← M[0x18]", "读出 55835426829"])]),

        ("④ 算术逻辑", [("addq / subq / andq / xorq", RED)], [
            ("取指", [(PURPLE, "2 字节，valP = PC + 2")]),
            ("译码", [(PURPLE, "valA = R[rA]，valB = R[rB]")]),
            ("执行", [(RED, "valE = valB − valA（subq），或相加/与/异或"),
                      (BLUE, "顺手写 ZF、SF、OF；and、xor 的 OF 恒为 0")]),
            ("访存", [(PURPLE, "没有")]),
            ("写回", [(PURPLE, "rB ← valE")]),
            ("更新 PC", [(PURPLE, "PC ← valP")]),
        ], [("addq %r10,%rax", ["rax 0 → 55835426829", "ZF=0 SF=0 OF=0"]),
            ("subq %r9,%rsi", ["rsi 4 → 3", "ZF=0，jne 才跳"])]),

        ("⑤ 跳转", [("jmp", RED), ("条件跳转 jXX", BLUE)], [
            ("取指", [(PURPLE, "9 字节，valC = 目标地址")]),
            ("译码", [(PURPLE, "不读寄存器")]),
            ("执行", [(RED, "cond = 1"), (BLUE, "cond 看 ZF、SF、OF")]),
            ("访存", [(PURPLE, "没有")]),
            ("写回", [(PURPLE, "没有")]),
            ("更新 PC", [(RED, "PC ← valC"), (BLUE, "cond ? valC : valP")]),
        ], [("jne loop", ["0x087 → 0x077", "条件成立才跳"]),
            ("第五次", ["rsi = 0，不跳", "落到 0x090"])]),

        ("⑥ 栈操作", [("pushq / call", RED), ("popq / ret", BLUE),
                    ("共用", PURPLE)], [
            ("取指", [(PURPLE, "pushq/popq 取 rA，valP = PC+2"),
                      (PURPLE, "call 取 valC，valP = PC+9；ret 1 字节")]),
            ("译码", [(PURPLE, "四条都把旧 %rsp 读入 valB"),
                      (RED, "pushq 的 valA 取 R[rA]"),
                      (BLUE, "popq / ret 的 valA 取旧 %rsp")]),
            ("执行", [(RED, "pushq/call：valE = valB − 8"),
                      (BLUE, "popq/ret：valE = valB + 8")]),
            ("访存", [(RED, "写新栈顶：pushq 写 valA，call 写 valP"),
                      (BLUE, "popq/ret 从旧栈顶读 valM")]),
            ("写回", [(PURPLE, "E 口用 valE 更新 %rsp"),
                      (BLUE, "popq 还用 M 口写回 rA")]),
            ("更新 PC", [(PURPLE, "pushq/popq 用 valP 顺序执行"),
                        (RED, "call 跳到 valC"), (BLUE, "ret 用 valM 返回")]),
        ], [("call main", ["rsp 0x200 → 0x1f8", "M[0x1f8] ← 0x13"]),
            ("pushq %rbx", ["rsp 0x1e0 → 0x1d8", "M[0x1d8] ← rbx"])]),
    ]

    page_no = 14
    for title_text, legend, stages, examples in categories:
        s = prs.slides.add_slide(blank)
        b = tb(s, M, 0.55, 11.2, 0.6)
        line(b.text_frame, title_text, size=25, bold=True, first=True)

        # 图例
        x = M
        for name, color in legend:
            bar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x),
                                     Inches(1.32), Inches(0.28), Inches(0.06))
            bar.fill.solid()
            bar.fill.fore_color.rgb = color
            bar.line.fill.background()
            style = bar._element.find(qn("p:style"))
            if style is not None:
                bar._element.remove(style)
            lb = tb(s, x + 0.36, 1.18, 2.2, 0.3)
            line(lb.text_frame, name, size=10.5, color=color, first=True)
            x += 2.6

        # 六阶段：行高随 bullet 数量走，条目少的页面自动拉开间距
        heights = [0.30 * len(b) + 0.12 for _, b in stages]
        used = sum(heights)
        avail = 6.55 - 1.72
        extra = max(0.0, min(0.30, (avail - used) / max(1, len(stages) - 1)))

        y = 1.72
        for st, bullets in stages:
            b = tb(s, M, y + 0.03, 1.4, 0.3)
            line(b.text_frame, st, size=11.5, bold=True, color=BLACK,
                 first=True)
            yy = y
            for color, text in bullets:
                bar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                         Inches(M + 1.48), Inches(yy + 0.06),
                                         Inches(0.05), Inches(0.17))
                bar.fill.solid()
                bar.fill.fore_color.rgb = color
                bar.line.fill.background()
                style = bar._element.find(qn("p:style"))
                if style is not None:
                    bar._element.remove(style)
                bb = tb(s, M + 1.62, yy, 5.75, 0.3)
                line(bb.text_frame, text, size=10, color=BLACK, first=True,
                     spacing=1.05)
                yy += 0.30
            y = yy + 0.12 + extra

        # 右侧例子
        ey = 1.78
        for name, lines_ in examples:
            eb = tb(s, 8.55, ey, 4.35, 0.3)
            line(eb.text_frame, name, size=10.5, color=BLUE, font=MONO,
                 first=True)
            ey += 0.32
            for text in lines_:
                eb = tb(s, 8.55, ey, 4.35, 0.3)
                line(eb.text_frame, text, size=11, color=GRAY, first=True)
                ey += 0.3
            ey += 0.35

        num = tb(s, W - M - 0.5, H - 0.55, 0.5, 0.3)
        line(num.text_frame, str(page_no), size=10, color=LIGHT_GRAY,
             align=PP_ALIGN.RIGHT, first=True)
        notes(s, f"附页：{title_text}。按取指、译码、执行、访存、写回、更新 PC 六段讲。")
        page_no += 1

    # ---------------------------------------------------------------- 附：asum.yo 逐行
    asum_pages = [
        ("asum.yo（上）", "入口和数组：0x000–0x037", [
            ("0x000", ".pos 0", "把下一条放到地址 0，不占字节"),
            ("0x000", "irmovq stack,%rsp", "rsp ← 0x200；这条长 10 字节"),
            ("0x00a", "call main", "压 0x013，PC ← 0x038"),
            ("0x013", "halt", "停机，PC 停在 0x013"),
            ("0x018", ".align 8", "对齐到 8 的倍数，这里不占字节"),
            ("0x018", "array: .quad 0x000d000d000d", "第一个：55,835,426,829"),
            ("0x020", ".quad 0x00c000c000c0", "第二个：824,646,303,936"),
            ("0x028", ".quad 0x0b000b000b00", "第三个：12,094,812,457,728"),
            ("0x030", ".quad 0xa000a000a000", "第四个：175,924,544,839,680"),
        ]),
        ("asum.yo（下）", "main 和 sum：0x038–0x200", [
            ("0x038", "irmovq array,%rdi", "rdi ← 0x018，数组首地址"),
            ("0x042", "irmovq $4,%rsi", "rsi ← 4，元素个数"),
            ("0x04c", "call sum", "压 0x055，PC ← 0x056"),
            ("0x055", "ret", "弹 0x013，PC ← 0x013"),
            ("0x056", "irmovq $8,%r8", "r8 ← 8，指针步长"),
            ("0x060", "irmovq $1,%r9", "r9 ← 1，计数步长"),
            ("0x06a", "xorq %rax,%rax", "rax ← 0，ZF ← 1"),
            ("0x06c", "andq %rsi,%rsi", "值不变，按 rsi 设 ZF"),
            ("0x06e", "jmp test", "PC ← 0x087，先判断"),
            ("0x077", "mrmovq (%rdi),%r10", "r10 ← M[rdi]"),
            ("0x081", "addq %r10,%rax", "rax += r10，更新 CC"),
            ("0x083", "addq %r8,%rdi", "rdi += 8，指针后移"),
            ("0x085", "subq %r9,%rsi", "rsi -= 1，更新 ZF"),
            ("0x087", "jne loop", "ZF=0 跳回 0x077"),
            ("0x090", "ret", "弹 0x055，PC ← 0x055"),
            ("0x200", "stack:", "栈从 0x200 往下长"),
        ]),
    ]

    for title_text, sub_text, rows in asum_pages:
        s = prs.slides.add_slide(blank)
        b = tb(s, M, 0.55, 11.2, 0.6)
        line(b.text_frame, title_text, size=24, bold=True, first=True)
        b = tb(s, M, 1.05, 11.2, 0.32)
        line(b.text_frame, sub_text, size=12, color=GRAY, first=True)

        y = 1.52
        for addr, asm, effect in rows:
            b = tb(s, M, y, 1.05, 0.32)
            line(b.text_frame, addr, size=10, color=BLUE, font=MONO,
                 first=True)
            b = tb(s, M + 1.15, y, 3.7, 0.32)
            line(b.text_frame, asm, size=10, color=BLACK, font=MONO,
                 first=True)
            b = tb(s, M + 4.95, y, 6.7, 0.32)
            line(b.text_frame, effect, size=10, color=GRAY, first=True)
            y += 0.31

        num = tb(s, W - M - 0.5, H - 0.55, 0.5, 0.3)
        line(num.text_frame, str(page_no), size=10, color=LIGHT_GRAY,
             align=PP_ALIGN.RIGHT, first=True)
        notes(s, f"附页：{title_text}。逐行说明，TA 问哪条就指哪行。")
        page_no += 1

    try:
        prs.save(OUT)
        print("saved:", OUT, "slides:", len(prs.slides))
    except PermissionError:
        # 文件正被 PowerPoint / WPS 打开时，先存成另一个名字
        alt = OUT.replace(".pptx", "-new.pptx")
        prs.save(alt)
        print("原文件被占用，已保存为:", alt, "slides:", len(prs.slides))


if __name__ == "__main__":
    main()
