"""把 asum.yo 逐行讲解做进 PPT（第 26–27 页）和讲稿（附录 E）。"""

import os

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# ============================================================ PPT
p = os.path.join(BASE, "tools", "build_ppt2.py")
s = open(p, encoding="utf-8").read()

anchor = "    try:\n        prs.save(OUT)"
assert anchor in s

BLOCK = '''    # ---------------------------------------------------------------- 附：asum.yo 逐行
    asum_pages = [
        ("asum.yo（上）", "入口和数组：0x000–0x037", [
            ("0x000", ".pos 0", "把下一条放到地址 0，不占字节"),
            ("0x000", "irmovq stack,%rsp", "rsp ← 0x200；这条长 10 字节"),
            ("0x00a", "call main", "压 0x013，PC ← 0x038"),
            ("0x013", "halt", "停机，PC 停在 0x013"),
            ("0x018", ".align 8", "对齐到 8 的倍数，这里不占字节"),
            ("0x018", "array: .quad 0x000d000d000d", "第一个元素：55,835,426,829"),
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

    page_no = 26
    for title_text, sub_text, rows in asum_pages:
        s = prs.slides.add_slide(blank)
        b = tb(s, M, 0.55, 11.2, 0.6)
        line(b.text_frame, title_text, size=24, bold=True, first=True)
        b = tb(s, M, 1.08, 11.2, 0.32)
        line(b.text_frame, sub_text, size=12, color=GRAY, first=True)

        y = 1.58
        for addr, asm, effect in rows:
            b = tb(s, M, y, 1.05, 0.32)
            line(b.text_frame, addr, size=10.5, color=BLUE, font=MONO,
                 first=True)
            b = tb(s, M + 1.15, y, 3.7, 0.32)
            line(b.text_frame, asm, size=10.5, color=BLACK, font=MONO,
                 first=True)
            b = tb(s, M + 4.95, y, 6.7, 0.32)
            line(b.text_frame, effect, size=10.5, color=GRAY, first=True)
            y += 0.32

        num = tb(s, W - M - 0.5, H - 0.55, 0.5, 0.3)
        line(num.text_frame, str(page_no), size=10, color=LIGHT_GRAY,
             align=PP_ALIGN.RIGHT, first=True)
        notes(s, f"附页：{title_text}。逐行说明，TA 问哪条就指哪行。")
        page_no += 1

''' + anchor

s = s.replace(anchor, BLOCK, 1)
open(p, "w", encoding="utf-8").write(s)
print("PPT 已加两页 asum 逐行")

# ============================================================ 讲稿附录 E
q = os.path.join(BASE, "tools", "build_script.py")
t = open(q, encoding="utf-8").read()

anchor2 = '''    for tip in tips:
        add_par(doc, "· " + tip, size=10.5, color=INK, space_after=4,
                line=1.45)'''
assert anchor2 in t

EXTRA = anchor2 + '''

    add_heading(doc, "附录 E · asum.yo 逐行", size=15, color=INK)
    add_par(doc, "左边地址、中间汇编、右边执行效果。TA 让你讲这个程序时，照这张表走。",
            size=10, color=GRAY, space_after=6)

    asum_rows = [
        ("0x000", ".pos 0", "把下一条放到地址 0"),
        ("0x000", "irmovq stack,%rsp", "rsp ← 0x200"),
        ("0x00a", "call main", "压 0x013，PC ← 0x038"),
        ("0x013", "halt", "停机，PC 停在 0x013"),
        ("0x018", ".align 8", "对齐，不占字节"),
        ("0x018", "array: .quad 0x000d000d000d", "第一个元素"),
        ("0x020", ".quad 0x00c000c000c0", "第二个元素"),
        ("0x028", ".quad 0x0b000b000b00", "第三个元素"),
        ("0x030", ".quad 0xa000a000a000", "第四个元素"),
        ("0x038", "irmovq array,%rdi", "rdi ← 0x018"),
        ("0x042", "irmovq $4,%rsi", "rsi ← 4"),
        ("0x04c", "call sum", "压 0x055，PC ← 0x056"),
        ("0x055", "ret", "弹 0x013，PC ← 0x013"),
        ("0x056", "irmovq $8,%r8", "r8 ← 8，指针步长"),
        ("0x060", "irmovq $1,%r9", "r9 ← 1，计数步长"),
        ("0x06a", "xorq %rax,%rax", "rax ← 0，ZF ← 1"),
        ("0x06c", "andq %rsi,%rsi", "值不变，按 rsi 设 ZF"),
        ("0x06e", "jmp test", "PC ← 0x087"),
        ("0x077", "mrmovq (%rdi),%r10", "r10 ← M[rdi]"),
        ("0x081", "addq %r10,%rax", "rax += r10，更新 CC"),
        ("0x083", "addq %r8,%rdi", "rdi += 8"),
        ("0x085", "subq %r9,%rsi", "rsi -= 1，更新 ZF"),
        ("0x087", "jne loop", "ZF=0 跳回 0x077"),
        ("0x090", "ret", "弹 0x055，PC ← 0x055"),
        ("0x200", "stack:", "栈从 0x200 往下长"),
    ]
    t4 = doc.add_table(rows=1, cols=3)
    t4.style = "Table Grid"
    for i, h in enumerate(["地址", "汇编", "执行效果"]):
        cell = t4.rows[0].cells[i]
        cell.text = ""
        set_font(cell.paragraphs[0].add_run(h), size=9.5, bold=True)
    for addr, asm, effect in asum_rows:
        row = t4.add_row()
        row.cells[0].width = Cm(1.6)
        row.cells[1].width = Cm(6.4)
        row.cells[2].width = Cm(8.0)
        for i, val in enumerate([addr, asm, effect]):
            cell = row.cells[i]
            cell.text = ""
            set_font(cell.paragraphs[0].add_run(val), size=9,
                     font="Consolas" if i < 2 else FONT)

    add_par(doc, "三个容易被问的点：为什么先把 8 和 1 装进 r8、r9（Y86 没有寄存器加立即数）；"
                 "andq %rsi,%rsi 为什么这么写（只为设 ZF，相当于比较）；"
                 "jmp test 为什么在循环体前面（先判断，等于 while）。",
            size=10, color=GRAY, space_before=8, line=1.5)'''

t = t.replace(anchor2, EXTRA, 1)
open(q, "w", encoding="utf-8").write(t)
print("讲稿已加附录 E")
