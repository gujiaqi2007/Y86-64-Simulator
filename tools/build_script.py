#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成汇报讲稿（DOCX + Markdown），内容同源。

用法：python tools/build_script.py
输出：docs/讲稿.docx、docs/讲稿.md
"""

from __future__ import annotations

import os
import re

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DOCX = os.path.join(BASE, "docs", "讲稿.docx")
MD = os.path.join(BASE, "docs", "讲稿.md")

INK = RGBColor(0x14, 0x21, 0x3D)
BLUE = RGBColor(0x2A, 0x6F, 0xDB)
ORANGE = RGBColor(0xD9, 0x4F, 0x1A)
GRAY = RGBColor(0x6B, 0x76, 0x8A)
GREEN = RGBColor(0x2E, 0x7D, 0x32)

FONT = "Microsoft YaHei"

# ============================================================== 正文（念稿）
SECTIONS = [
    ("", "第 1 页", "开场",
     "老师好，我讲 Y86-64 模拟器，代码在 cpu.py，六个阶段各一个函数，21 个测试能过。"),

    ("", "第 2 页", "流程简述",
     "先说程序在干什么。输入是 .yo，每行一个地址加一串机器码；从 0 号地址开始，"
     "一条指令依次走取指、译码、执行、访存、写回、更新 PC 这六步，才轮到下一条；"
     "每走完一条记一次状态，最后输出 JSON 数组，长度就是执行了多少条指令。"),

    ("", "第 3 页", "阐述分类",
     "十二类指令，我按用途分成六组。"
     "第一组是 halt 和 nop，不算数、也不搬数据：halt 让机器停在这一条，"
     "nop 只是让 PC 往前走一步。"
     "第二组搬数据：rrmovq 在寄存器之间搬，irmovq 把指令里的常数写进寄存器，"
     "rmmovq 和 mrmovq 跟内存打交道；这组不改条件码，irmovq 带八字节立即数，"
     "所以长十字节。"
     "第三组算数：addq、subq、andq、xorq，结果写回第二个寄存器，"
     "也只有它们改 OF、SF、ZF。"
     "第四组跳转：从 jmp 到 jg 一共七种，编码 0x70 到 0x76，只改 PC。"
     "第五组栈：pushq 和 popq，都动 rsp，一个减八一个加八。"
     "第六组 call 和 ret，一个压返回地址再跳，一个把栈顶弹给 PC。"
     "六组加起来正好十二类。"),

    ("", "第 4 页", "数据怎么走",
     "这一页横着是六个阶段，竖着是六类指令，格子里是这一步的动作，空格就是没动作。"
     "传送类只在取指、译码、写回有活干；访存类多一个 memory；"
     "运算类在执行阶段顺手把条件码写了；跳转类只在取指和更新 PC 动手；"
     "栈和调用两头都在动，中间靠 memory 读写栈。"
     "空着的那几格很说明问题：没有访存这一步，就不会碰内存。"),

    ("", "第 5 页", "每类挑一条",
     "每条挑一个例子，nop 和 irmovq 取自 prog1，其余取自 asum。"
     "nop 在 0x014，执行完 PC 变 0x015，别的都不动。"
     "irmovq $10,%rdx 把 10 写进 rdx，valP 是 0x00a，条件码不变。"
     "mrmovq (%rdi),%r10 时 rdi 是 0x18，执行阶段算出地址 0x18，"
     "访存读出 55835426829，写回进 r10。"
     "addq %r10,%rax 把两个寄存器相加，结果回 rax，顺手更新 ZF、SF、OF。"
     "jne loop 只看 cond，成立就把 PC 设成 0x077，否则落到 0x090。"
     "pushq %rax 先把 rsp 从 0x200 减到 0x1f8，再把 rax 写进去。"
     "call main 把下一条地址 0x13 压栈，再跳到 0x38。"),

    ("", "第 6 页", "印象深刻的地方（一）",
     "第一处是 subq 写反了。asum 该跑 34 条，我跑了 2557 条，差两个数量级。"
     "我去找第 14 个状态，rsi 该是 3，实际是 -3。原因是 subq 我写成 valA 减 valB，"
     "规范是 valB 减 valA；连 OF 的判据也要跟着反。改完就回到 34 条。"
     "这件事的教训是：先怀疑指令，别先怀疑测试。"),

    ("", "第 7 页", "印象深刻的地方（二）",
     "第二处是报错之后它还要收尾。prog10 把 rsp 清零再 pushq，等于往 -8 写。"
     "访存置 ADR，但写回照跑，所以 rsp 是 -8、内存没写、PC 停在 0xC。"
     "想通之后觉得合理：真实流水线里访存报错，写回的数据已经上路了。"),

    ("", "第 8 页", "印象深刻的地方（三）",
     "第三处是栈的两条规定，看着要特判，其实不用。"
     "push 压旧值，因为译码先把 rsp 读进 valA，执行只算地址；"
     "pop 覆盖栈指针，因为写回先 E 口、后 M 口。"),

    ("", "第 9 页", "asum.yo",
     "最后两页是这个程序的逐行表：左边地址、中间汇编、右边是这一行执行完的效果，我们从 0x000 走到 0x200。"
     "0x000 的 irmovq 把 stack 的地址 0x200 装进 rsp，这条长 10 字节；"
     "0x00a 的 call 把下一条 0x013 压栈，PC 跳到 main 的 0x038；"
     "0x013 是 halt，程序最后就停在这里。"
     "0x018 是 .align 8，让下一个地址对齐到 8；接着四个 .quad 各占 8 字节，"
     "分别在 0x018、0x020、0x028、0x030，一共 32 字节，正好排在 main 前面。"
     "四个数换成十进制是 558 亿、8246 亿、12 万亿和 175 万亿，加起来就是最后的结果。"
     "0x038 的 irmovq 把数组首地址 0x18 放进 rdi；0x042 把个数 4 放进 rsi；"
     "0x04c 的 call sum 把返回地址 0x055 压栈；0x055 的 ret 等 sum 回来后弹回 0x013。"
     "0x056 和 0x060 两条 irmovq 把常数 8 和 1 放进 r8、r9，因为 Y86 没有寄存器加立即数；"
     "0x06a 的 xorq 把 rax 清零，顺便 ZF 置 1；"
     "0x06c 的 andq %rsi,%rsi 值不变，只为按 rsi 重设条件码；0x06e 的 jmp 跳到 0x087。"
     "这条 andq 看着没用，其实是进入循环前那次判断的依据。"
     "0x077 的 mrmovq 读 M[rdi] 到 r10；0x081 的 addq 把它加到 rax；"
     "0x083 给 rdi 加 8；0x085 给 rsi 减 1；0x087 的 jne 看 ZF，"
     "前四次跳回 0x077，第五次 rsi 为 0，不跳。"
     "循环体每轮就四件事：读一个数、加进 rax、指针后移、计数减一，跳转只是决定还回不回去。"
     "0x090 的 ret 弹出 0x055 回到 main，main 的 0x055 ret 再弹 0x013 回入口，"
     "0x013 halt；0x200 的 stack 只是标号，栈从这里往下长。"
     "栈上先压 0x013、再压 0x055，两次 ret 依次弹出，所以 rsp 最后又回到 0x200。"),


    ("", "第 10 页", "程序演示",
     "跑三条命令：test.py 二十一个用例全过；cpu.py 输出三十四个状态，最后 STAT 等于 2；"
     "trace.py 一条指令一行，每行是第几条、PC、指令、下一条 PC，以及改了哪些寄存器；"
     "call 压栈、循环四次、两次返回，一眼就能看到。"
     "结果是 188899839028173，和数组四个数加起来一样。"),

    ("", "第 11 页", "控制流分析",
     "轨迹里能看清控制流拐了三次。jmp test 从 0x6e 跳到 0x87，PC 取 valC。"
     "jne loop 执行五次：前四次 rsi 不为零，跳回 0x77；第五次 rsi 减到 0，就不跳了，"
     "落到 0x90，PC 取 valP。进循环前 rsi 是 4，所以循环体正好四次。"
     "ret 从栈顶取 0x55 回 main，再取 0x13 回入口，PC 取 valM。"
     "三次拐弯，正好对应 update_pc 里的三行。"),

    ("", "第 12 页", "阶段实现",
     "最后是阶段实现，六个函数都在 cpu.py 里。"
     "fetch 读 PC 处一个字节，拆成 icode 和 ifun，再按表读 rA、rB 和立即数，算出 valP；"
     "PC 越界置 ADR，0xFF 判 INS。"
     "decode 定 srcA、srcB 和两个写回端口 dstE、dstM，把值读进 valA、valB，"
     "没有源寄存器就填零。"
     "execute 分四类：运算走 ALU 并写条件码，访存算 valB 加 valC，栈算 rsp 加减八，"
     "跳转算 cond。"
     "memory 只碰六类指令，读写都过 read_long 和 write_long，越界只置 ADR，"
     "不让 Python 抛异常。"
     "write_back 先 E 口后 M 口，最多写两个寄存器，ADR 之后仍然执行。"
     "update_pc 先看 STAT，再按类型选 valC、valP、valM，是唯一的 PC 出口。"
     "边界也都在各个函数里：fetch 遇到非法 ifun 同样判 INS，memory 的越界统一在 "
     "read_long 和 write_long 里处理，所以负数地址和超出末尾是同一种情况。"
     "您挑一个，我按输入、动作、输出、边界展开。"),

    ("", "第 13 页", "收尾",
     "就讲到这，谢谢老师。"),
]
INSTR_PARAS = [
    ("halt（停机）",
     "取指读到 icode 0，置 STAT = HLT 直接返回；译码、执行、访存、写回都不做；"
     "更新 PC 也不做，PC 停在这条指令上。"),
    ("nop（空操作）",
     "取指 1 字节，valP = PC + 1；中间四段都没有动作；更新 PC 时 PC ← valP，只前进一个字节。"),
    ("rrmovq（寄存器传送）",
     "取指 2 字节，valP = PC + 2；译码读 rA 得 valA；执行 valE = valA，cmov 还要算 cond；"
     "访存没有；写回 cond 成立才写 rB；PC ← valP。例：rrmovq %rsp,%rax，rax ← 0x100。"),
    ("irmovq（常数送寄存器）",
     "取指读 10 字节，立即数进 valC，valP = PC + 10；译码没有源寄存器（rA = F）；"
     "执行 valE = valC；访存没有；写回 rB ← valE；PC ← valP。例：irmovq $10,%rdx，rdx ← 10。"),
    ("rmmovq（寄存器写内存）",
     "取指 10 字节，偏移进 valC；译码读 rA（数据）和 rB（基址）；执行 valE = valB + valC；"
     "访存 M[valE] ← valA；写回没有；PC ← valP。例：rmmovq %rcx,0(%rdx)，M[0x80] ← 3。"),
    ("mrmovq（内存读寄存器）",
     "取指 10 字节；译码只读基址 rB；执行 valE = valB + valC；访存 valM ← M[valE]；"
     "写回 rA ← valM；PC ← valP。注意 rA 才是目的。"
     "例：mrmovq (%rdi),%r10，r10 ← 55835426829。"),
    ("OPq（算术逻辑）",
     "取指 2 字节；译码读 rA、rB；执行做 ALU，结果进 valE，同时更新 ZF、SF、OF，"
     "andq、xorq 的 OF 清零；访存没有；写回 rB ← valE；PC ← valP。subq 算的是 rB − rA。"),
    ("jXX（条件跳转）",
     "取指 9 字节，目标进 valC；译码不读寄存器；执行算 cond；访存、写回都没有；"
     "更新 PC 时 cond 成立取 valC，否则 valP。例：jne 成立跳 0x077，不成立落 0x090。"),
    ("call（过程调用）",
     "取指 9 字节，目标进 valC，valP = PC + 9；译码读 rsp 进 valB；执行 valE = rsp − 8；"
     "访存把 valP 写进 M[valE]；写回 rsp ← valE；PC ← valC。"),
    ("ret（过程返回）",
     "取指 1 字节；译码 srcA、srcB 都是 rsp；执行 valE = rsp + 8；访存 valM ← M[valA]；"
     "写回 rsp ← valE；PC ← valM，返回地址来自内存。"),
    ("pushq（压栈）",
     "取指 2 字节，读 rA；译码 srcA = rA、srcB = rsp；执行 valE = rsp − 8；"
     "访存 M[valE] ← valA；写回 rsp ← valE；PC ← valP。pushq %rsp 压的是旧值。"),
    ("popq（弹栈）",
     "取指 2 字节；译码 srcA = srcB = rsp；执行 valE = rsp + 8；访存 valM ← M[valA]；"
     "写回先 rsp ← valE、再 rA ← valM；PC ← valP。popq %rsp 时内存值覆盖栈指针。"),
]


def _stamp(seconds):
    return f"{int(seconds) // 60}:{int(seconds) % 60:02d}"


def apply_timing():
    """按字数估时长（每秒 4 个汉字，每个英文记号 0.45 秒），重算时间戳。"""
    total = 0.0
    for i, (_old, page, title, text) in enumerate(SECTIONS):
        cjk = len(re.findall(r"[\u4e00-\u9fff]", text))
        latin = len(re.findall(r"[A-Za-z0-9_]+", text))
        dur = max(8.0, cjk / 4.0 + latin * 0.45)
        SECTIONS[i] = (f"{_stamp(total)}–{_stamp(total + dur)}", page, title, text)
        total += dur
    return total


# ============================================================== 附录 A：六阶段
STAGES = [
    ("fetch（取指）",
     "fetch 的输入是 PC 和内存。第一步先检查 PC 是否落在 0 到 0x1000 之间，越界直接置 ADR 返回。"
     "第二步读 PC 处的一个字节，高四位是 icode，低四位是 ifun。如果 icode 是 0，说明是 halt，"
     "置 HLT 返回，PC 不动。然后查 INSTR_LEN 表拿到这条指令的长度，算出 valP 等于 PC 加长度；"
     "如果指令带寄存器字节，再读一个字节拆成 rA 和 rB；如果带常数字段，再读 8 字节小端整数到 valC。"
     "输出是 icode、ifun、rA、rB、valC、valP。"
     "边界有三个：PC 越界是 ADR；icode 或 ifun 非法，比如 0xFF，是 INS；"
     "指令跨过内存末尾时，read_long 会拦住并置 ADR。"
     "一个设计点：PC 在 fetch 里不前进，只算 valP，真正的更新留给 update_pc。"),

    ("decode（译码）",
     "decode 的输入是 icode、rA、rB 和寄存器堆。它做两件事。"
     "第一件是决定读哪两个寄存器：OPq 读 rA 和 rB；mrmovq 把 rB 当基址；"
     "pushq 的 srcA 是 rA、srcB 是 rsp；popq 和 ret 两个源都是 rsp；call 只读 rsp。"
     "第二件是决定写回端口：dstE 给算术结果和传送结果，dstM 给内存读出的值；"
     "popq 两个端口都用，所以它可能一次写两个寄存器。"
     "然后按 srcA、srcB 把值读进 valA、valB，没有源寄存器的一侧直接填 0，"
     "这样 execute 里不用再写判断。边界主要是 RNONE 的处理，以及 pushq 为什么 srcB 是 rsp。"),

    ("execute（执行）",
     "execute 的输入是 icode、ifun、valA、valB、valC 和条件码，输出是 valE、cond，"
     "以及可能被更新的条件码。它把指令分成四类算法：OPq 走 ALU；访存指令算 valB 加 valC；"
     "栈和 call、ret 算 rsp 减 8 或者加 8；跳转把 valC 当目标，同时算出 cond。"
     "两个细节：subq 算的是 valB 减 valA，因为 ALU 的 A 端接 valA、B 端接 valB；"
     "OF 的判据是操作数同号而结果异号，and 和 xor 直接把 OF 清零。"
     "另外只有 OPq 会写条件码，cmov 和 jXX 只读不写。"),

    ("memory_stage（访存）",
     "memory 阶段只处理六类指令：rmmovq 把 valA 写到地址 valE；mrmovq 从 valE 读出 valM；"
     "pushq 把 valA 写到 valE，这里的 valA 是压栈前的旧 rsp；popq 从 valA 读出 valM；"
     "call 把 valP 写进 valE；ret 从 valA 读出返回地址。"
     "所有读写都走 read_long 和 write_long 这两个函数，边界检查只写一次："
     "地址不在 0 到 0x1000 之间，或者 8 个字节会跨出末尾，就置 ADR，读返回 0、写直接丢弃。"
     "所以负数地址、太大地址、跨末尾三种情况是同一套处理。"
     "这个阶段报 ADR 之后，写回还会执行，这就是 prog10 那个现象的原因。"),

    ("write_back（写回）",
     "write back 的输入是 dstE、dstM、valE、valM 和 cond，做的是把值写回寄存器堆，最多写两个。"
     "先写 E 口，条件是 cond 成立，cmov 不成立时就跳过；再写 M 口。"
     "这个顺序很关键：popq 的 dstE 是 rsp、dstM 是 rA，当 rA 也是 rsp 时，"
     "后写的 M 口会覆盖先写的 E 口，于是自动满足 popq %rsp 用内存值覆盖栈指针的规定。"
     "另一个边界是 ADR：即使 memory 阶段已经置了 ADR，write back 仍然执行，"
     "这样 pushq 越界的时候 rsp 的递减依然生效。"),

    ("update_pc（更新 PC）",
     "update PC 的输入是 icode、cond、valP、valC、valM 和 STAT，输出只有一个 PC。"
     "第一步先看 STAT，不是 AOK 就直接返回，PC 冻结，所以异常和停机都停在本条指令的地址上。"
     "然后按指令类型选：jXX 看 cond，成立取 valC，不成立取 valP；call 取 valC；"
     "ret 取 valM；其余全部取 valP。它是整个程序里唯一写 PC 的地方，"
     "所以控制流只有这一个出口，讲控制流其实就是在讲这个函数里的三行。"),
]

# ============================================================== 附录 C：追问速答
QA = [
    ("为什么用 Python？",
     "六阶段是纯逻辑，Python 表达最直接；每条指令开销可以忽略，21 个用例 3 秒跑完。"),
    ("单周期和多周期有什么区别？",
     "单周期每条指令固定走完六个阶段、CPI 等于 1；多周期把一条指令拆成多个时钟周期，复用同一套硬件。"),
    ("PC 为什么不在 fetch 里加？",
     "统一在 update_pc 改，异常时 PC 自然停在本条指令；跳转和顺序执行在 fetch 里没有任何区别。"),
    ("0xFF 为什么判 INS 不是 ADR？",
     "地址是合法的，错的是操作码，所以是非法指令 INS；只有地址越界才是 ADR。"),
    ("指令跨过内存末尾怎么办？",
     "read_long 检查 addr+8 是否不超过 0x1000，越界就置 ADR 并返回 0，不会读到一半。"),
    ("为什么 ADR 之后 rsp 还减了 8？",
     "write_back 无条件执行，对应真实流水线里访存异常时写回数据已经在路上，撤不回来。"),
    ("pushq %rsp 为什么压的是旧值？",
     "valA 在 decode 阶段就取好了，execute 只算 valE 等于 rsp 减 8，没有回写 valA。"),
    ("popq %rsp 为什么能覆盖？",
     "write_back 先写 E 口 rsp、再写 M 口 rA，rA 就是 rsp 时后写的赢。"),
    ("哪条指令一次写两个寄存器？",
     "popq，写 rsp 和 rA；普通指令最多写一个。"),
    ("条件码什么时候更新？",
     "只有 OPq 里的 add、sub、and、xor 更新；cmov 和 jXX 只读不写。"),
    ("cmov 条件不成立时还读寄存器吗？",
     "读，decode 照常读，只是 write_back 不写；硬件上不会省这一步。"),
    ("ret 的地址是从哪来的？",
     "memory 阶段用 valA 当地址读内存，valA 是弹栈前的 rsp，读出来的 valM 就是返回地址。"),
    ("为什么内存是 4 KiB？",
     "和 CS:APP 自带的模拟器一致，测试程序的栈顶一般不超过 0x200；这个常量改一行就能扩。"),
    ("输出里的 MEM 为什么包含程序本身？",
     "内存快照就是整块内存的非零 8 字节字，程序被装在地址 0，自然在里面。"),
    ("输出里为什么有负数？",
     "按小端解释成 64 位有符号十进制，最高位是 1 就是负数。"),
    ("和真实 CPU 差在哪？",
     "没有流水线、没有冒险和转发、没有 cache 和中断，是 ISA 级的功能模拟。"),
]

STAGE_LINES = {
    "fetch（取指）": "cpu.py 第 147–205 行",
    "decode（译码）": "cpu.py 第 207–244 行",
    "execute（执行）": "cpu.py 第 289–318 行（辅助 _alu 246–268、_cond 270–287）",
    "memory_stage（访存）": "cpu.py 第 320–342 行",
    "write_back（写回）": "cpu.py 第 344–361 行",
    "update_pc（更新 PC）": "cpu.py 第 363–382 行",
}


DEMO_CMDS = [
    ("cd /d D:\\...\\y86-64-simulator", "进入项目目录（换成你的实际路径）"),
    ("python test.py", "21 行 PASS，最后一行“全部 21 个测试通过”"),
    ("python cpu.py test\\asum.yo -o out.json", "生成 34 个状态的 JSON"),
    ("python -c \"import json;d=json.load(open('out.json'));"
     "print(len(d), d[-1]['STAT'], d[-1]['REG']['rax'])\"",
     "应输出：34 2 188899839028173"),
    ("python tools\\trace.py test\\asum.yo", "34 行执行轨迹"),
    ("python test_extra.py", "补充测试全部通过（6 个用例）"),
]


# ============================================================== DOCX 工具
def set_font(run, size=11.5, bold=False, color=INK, font=FONT):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = font
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = rPr.makeelement(qn("w:rFonts"), {})
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), font)
    rFonts.set(qn("w:hAnsi"), font)
    rFonts.set(qn("w:eastAsia"), font)


def add_par(doc, text="", *, size=11.5, bold=False, color=INK,
            space_before=0, space_after=6, line=1.5,
            align=WD_ALIGN_PARAGRAPH.LEFT, indent=0):
    p = doc.add_paragraph()
    p.alignment = align
    fmt = p.paragraph_format
    fmt.space_before = Pt(space_before)
    fmt.space_after = Pt(space_after)
    fmt.line_spacing = line
    if indent:
        fmt.first_line_indent = Cm(indent)
    if text:
        set_font(p.add_run(text), size=size, bold=bold, color=color)
    return p


def add_rich(doc, parts, *, size=11.5, space_before=0, space_after=6,
             line=1.5):
    p = doc.add_paragraph()
    fmt = p.paragraph_format
    fmt.space_before = Pt(space_before)
    fmt.space_after = Pt(space_after)
    fmt.line_spacing = line
    for text, bold, color in parts:
        set_font(p.add_run(text), size=size, bold=bold, color=color)
    return p


def add_heading(doc, text, *, size=14, color=BLUE, space_before=14):
    p = doc.add_paragraph()
    fmt = p.paragraph_format
    fmt.space_before = Pt(space_before)
    fmt.space_after = Pt(6)
    fmt.line_spacing = 1.2
    set_font(p.add_run(text), size=size, bold=True, color=color)
    return p


def add_rule(doc):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    pPr = p._p.get_or_add_pPr()
    pbdr = pPr.makeelement(qn("w:pBdr"), {})
    bottom = pPr.makeelement(qn("w:bottom"), {})
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "D8DEE8")
    pbdr.append(bottom)
    pPr.append(pbdr)


def _to_sec(text):
    mm, ss = text.strip().split(":")
    return int(mm) * 60 + int(ss)


def block_summary():
    """把 11 段合并成评分点的四块，并算出每块时长。"""
    blocks = [("分类与数据流", 2, 4), ("印象深刻", 5, 7),
              ("演示与控制流", 8, 10), ("阶段实现", 11, 11)]
    parts = []
    for name, a, b in blocks:
        start = _to_sec(SECTIONS[a][0].split("–")[0])
        end = _to_sec(SECTIONS[b][0].split("–")[1])
        dur = end - start
        pages = f"第 {a + 1} 页" if a == b else f"第 {a + 1}–{b + 1} 页"
        parts.append(f"{name}（{pages}，{dur // 60} 分 {dur % 60:02d}）")
    return "、".join(parts)


def sec_durations():
    """按每段的起止时间算时长，避免手写和正文不一致。"""
    def to_sec(text):
        mm, ss = text.strip().split(":")
        return int(mm) * 60 + int(ss)

    out = []
    for time_range, *_rest in SECTIONS:
        a, b = time_range.split("–")
        out.append(f"{to_sec(b) - to_sec(a)} s")
    return out


def build_docx(cjk, latin, minutes, total):
    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.left_margin = Cm(2.2)
    section.right_margin = Cm(2.2)
    section.top_margin = Cm(2.0)
    section.bottom_margin = Cm(2.0)

    style = doc.styles["Normal"]
    style.font.name = FONT
    style.font.size = Pt(11.5)
    style.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)

    add_par(doc, "Y86-64 CPU 模拟器 · 汇报讲稿", size=22, bold=True,
            color=INK, space_after=4)
    add_par(doc, f"正文约 {cjk} 个汉字 + {latin} 个英文记号，按正常语速约 "
                 f"{int(total) // 60} 分 {int(total) % 60:02d} 秒（含停顿）。"
                 "方括号【】里是动作提示，不用念。",
            size=10.5, color=GRAY, space_after=2)
    add_par(doc, "所有数字都可以按自己的语速微调；附录 A、B、C 不在正文里念，是被提问时用的。"
                 "PPT 第 14–19 页按类别讲六个阶段，第 20–21 页是 asum 的逐行表。",
            size=10.5, color=GRAY, space_after=10)
    add_rule(doc)

    # 时间分配表
    add_heading(doc, "时间分配", size=13)
    add_par(doc, "按评分点分四块：" + block_summary() + "。",
            size=10, color=GRAY, space_after=6, line=1.4)
    table = doc.add_table(rows=1, cols=4)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    heads = ["时间", "页码", "内容", "时长"]
    widths = [Cm(3.0), Cm(3.0), Cm(8.2), Cm(2.4)]
    for i, (h, w) in enumerate(zip(heads, widths)):
        cell = table.rows[0].cells[i]
        cell.width = w
        cell.text = ""
        set_font(cell.paragraphs[0].add_run(h), size=10.5, bold=True,
                 color=INK)

    durations = sec_durations()
    for (time_range, page, title, _text), dur in zip(SECTIONS, durations):
        row = table.add_row()
        pagenum = " ".join(page.split()[:2]) + " 页"
        for i, val in enumerate([time_range, pagenum, title, dur]):
            cell = row.cells[i]
            cell.width = widths[i]
            cell.text = ""
            set_font(cell.paragraphs[0].add_run(val), size=10, color=INK)

    add_rule(doc)
    add_heading(doc, "正文", size=13)

    for time_range, page, title, text in SECTIONS:
        p = doc.add_paragraph()
        fmt = p.paragraph_format
        fmt.space_before = Pt(12)
        fmt.space_after = Pt(2)
        fmt.line_spacing = 1.2
        set_font(p.add_run(f"【{time_range}】"), size=10, bold=True,
                 color=ORANGE)
        set_font(p.add_run(f"  {page} · {title}"), size=10, bold=True,
                 color=GRAY)
        add_par(doc, text, size=12, space_after=8, line=1.6)

    # 附录 A
    doc.add_page_break()
    add_heading(doc, "附录 A · 被抽到某个阶段时，照着这四步讲", size=15,
                color=INK, space_before=0)
    add_par(doc, "每个阶段都按“输入 → 做什么 → 输出 → 边界”的顺序说，"
                 "最后补一句设计上的关键点。以下每段约 1 分钟，现场挑一个讲即可。",
            size=10.5, color=GRAY)
    for name, text in STAGES:
        add_heading(doc, name, size=12.5, space_before=10)
        add_par(doc, "代码位置：" + STAGE_LINES.get(name, ""), size=9.5,
                color=GRAY, space_after=2)
        add_par(doc, text, size=11.5, line=1.55)

    # 附录 B
    add_heading(doc, "附录 B · 现场演示操作卡", size=15, color=INK)
    add_par(doc, "建议顺序：先在 PPT 上讲“这个程序做什么”，再切终端跑，最后回到第 11 页讲控制流。"
                 "全程 40 秒左右，不要边敲边解释。",
            size=10.5, color=GRAY)

    t2 = doc.add_table(rows=1, cols=2)
    t2.style = "Table Grid"
    for i, h in enumerate(["命令（cmd / PowerShell 均可用）", "预期输出"]):
        cell = t2.rows[0].cells[i]
        cell.text = ""
        set_font(cell.paragraphs[0].add_run(h), size=10.5, bold=True)
    for cmd, expect in DEMO_CMDS:
        row = t2.add_row()
        row.cells[0].width = Cm(9.6)
        row.cells[1].width = Cm(6.4)
        for i, val in enumerate([cmd, expect]):
            cell = row.cells[i]
            cell.text = ""
            set_font(cell.paragraphs[0].add_run(val), size=9.5,
                     font="Consolas" if i == 0 else FONT)

    add_par(doc, "存文件统一用 “-o”：PowerShell 的 “>” 可能把输出写成 UTF-16，"
                 "JSON 会读不了；管道写法也等价：",
            size=10.5, color=ORANGE, space_before=8, bold=True)
    p = doc.add_paragraph()
    set_font(p.add_run("Get-Content test/asum.yo | python cpu.py > out.json"),
             size=10, color=INK, font="Consolas")

    add_par(doc, "应急方案：如果现场环境跑不起来，直接打开 demo/asum.trace.txt，"
                 "它是提前生成好的 34 行轨迹，照第 11 页讲控制流即可。",
            size=10.5, color=GRAY, space_before=6)

    # 附录 C
    add_heading(doc, "附录 C · 常见追问速答", size=15, color=INK)
    for q, a in QA:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.3
        set_font(p.add_run("Q　" + q), size=10.5, bold=True, color=BLUE)
        p2 = doc.add_paragraph()
        p2.paragraph_format.space_after = Pt(0)
        p2.paragraph_format.line_spacing = 1.4
        set_font(p2.add_run("A　" + a), size=10.5, color=INK)

    # 附录 D
    add_heading(doc, "附录 D · 控场提示", size=15, color=INK)
    tips = [
        "每个数字都可以慢半拍说出来，尤其是 34、2557、-8、0x1f8 这几个，"
        "它们是“你真的做过”的证据。",
        "讲分类那张表时不要逐行念指令名，按五组各说一句共同点就够，"
        "把时间留给后面的演示和阶段讲解。",
        "被 TA 打断提问很正常，先答完再问“我继续往下？”；"
        "如果问题超出准备范围，就说“这块我回去再确认”。",
        "演示时如果输出滚动太快，可以先按 Ctrl+C，用 trace 的静态输出讲，"
        "或者直接打开 demo/asum.trace.txt。",
        "最后 30 秒一定要留出来，宁可少讲一句，也不要超时被叫停。",
    ]
    for tip in tips:
        add_par(doc, "· " + tip, size=10.5, color=INK, space_after=4,
                line=1.45)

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
            size=10, color=GRAY, space_before=8, line=1.5)

    add_heading(doc, "附录 F · 12 条指令逐条讲法", size=15, color=INK)
    add_par(doc, "按 PPT 第 14–19 页的六阶段顺序，每条 3～5 句；TA 点名哪条就照这段说。",
            size=10, color=GRAY, space_after=6)
    for name, text in INSTR_PARAS:
        add_par(doc, name, size=11, bold=True, color=BLUE, space_before=8,
                space_after=2)
        add_par(doc, text, size=10.5, space_after=2, line=1.5)


    try:
        doc.save(DOCX)
    except PermissionError:
        alt = DOCX.replace(".docx", "-new.docx")
        doc.save(alt)
        print("原文件被占用，讲稿已保存为:", alt)
        return


# ============================================================== Markdown
def build_md(cjk, latin, minutes, total):
    lines = [
        "# Y86-64 CPU 模拟器 · 汇报讲稿",
        "",
        f"正文约 **{cjk} 个汉字 + {latin} 个英文记号**，按正常语速约 **{int(total) // 60} 分 {int(total) % 60:02d} 秒**（含停顿）。"
        "方括号【】里是动作提示，不用念出来。附录 A/B/C 不在正文里念，是被提问时用的。"
        "PPT 第 14–19 页按类别讲六个阶段，第 20–21 页是 asum 的逐行表。",
        "",
        "## 时间分配",
        "",
        "| 时间 | 页码 | 内容 | 时长 |",
        "| --- | --- | --- | --- |",
    ]
    durations = sec_durations()
    for (time_range, page, title, _text), dur in zip(SECTIONS, durations):
        lines.append(f"| {time_range} | {" ".join(page.split()[:2]) + " 页"} | {title} | {dur} |")

    lines += ["", "> 按评分点分四块：" + block_summary() + "。", ""]
    lines += ["---", "", "## 正文", ""]
    for time_range, page, title, text in SECTIONS:
        lines.append(f"**【{time_range}】{page} · {title}**")
        lines.append("")
        lines.append(text)
        lines.append("")

    lines += ["---", "", "## 附录 A · 被抽到某个阶段时怎么讲", "",
              "每个阶段按“输入 → 做什么 → 输出 → 边界”说，最后补一句设计关键点。"
              "每段约 1 分钟。", ""]
    for name, text in STAGES:
        lines.append(f"### {name}")
        lines.append("")
        lines.append(f"*代码位置：{STAGE_LINES.get(name, '')}*")
        lines.append("")
        lines.append(text)
        lines.append("")

    lines += ["---", "", "## 附录 B · 现场演示操作卡", "",
              "先在 PPT 上讲程序做什么，再切终端跑，最后回第 11 页讲控制流；"
              "全程 40 秒左右，不要边敲边解释。", "",
              "| 命令 | 预期输出 |", "| --- | --- |"]
    for cmd, expect in DEMO_CMDS:
        lines.append(f"| `{cmd}` | {expect} |")
    lines += ["",
              "PowerShell 不支持 `<` 重定向，第三条写成：",
              "",
              "```powershell",
              "Get-Content test/asum.yo | python cpu.py > out.json",
              "```",
              "",
              "应急方案：若现场环境跑不起来，直接打开 `demo/asum.trace.txt`，"
              "它是提前生成好的 34 行轨迹。",
              ""]

    lines += ["---", "", "## 附录 C · 常见追问速答", ""]
    for q, a in QA:
        lines.append(f"**Q　{q}**")
        lines.append("")
        lines.append(f"A　{a}")
        lines.append("")

    lines += ["---", "", "## 附录 D · 控场提示", "",
              "- 数字慢半拍说：34、2557、-8、0x1f8 是“真的做过”的证据。",
              "- 讲分类不要逐条念指令名，按五组各说一句共同点。",
              "- 被打断先答完，再问一句“我继续往下？”。",
              "- 输出滚太快就打开 `demo/asum.trace.txt` 讲静态轨迹。",
              "- 最后 30 秒一定留出来，宁可少讲一句也不要超时。",
              ""]

    lines += ["---", "", "## 附录 F · 12 条指令逐条讲法", ""]
    for name, text in INSTR_PARAS:
        lines += [f"**{name}**", "", text, ""]

    with open(MD, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


def main():
    total = apply_timing()
    texts = [text for *_rest, text in SECTIONS]
    cjk = sum(len(re.findall(r"[\u4e00-\u9fff]", t)) for t in texts)
    latin = sum(len(re.findall(r"[A-Za-z0-9_]+", t)) for t in texts)
    minutes = cjk / 240 + latin * 0.35 / 60

    build_docx(cjk, latin, minutes, total)
    build_md(cjk, latin, minutes, total)
    print(f"正文 {cjk} 个汉字 + {latin} 个英文记号，约 {minutes:.1f} 分钟")
    print("saved:", DOCX)
    print("saved:", MD)


if __name__ == "__main__":
    main()
