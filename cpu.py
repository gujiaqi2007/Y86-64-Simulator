#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Y86-64 顺序执行（单周期）CPU 模拟器。

用法::

    python cpu.py test/asum.yo             # 直接把 .yo 文件写在后面
    python cpu.py test/asum.yo -o out.json # 结果写进文件（UTF-8，无 BOM）
    python cpu.py < test/asum.yo           # 从标准输入读（测试脚本用这种）

提示：不要用 PowerShell 的 ">" 保存输出（可能写成 UTF-16），用 -o 更稳。

输入：从标准输入读入 ``.yo`` 文本（每行形如 ``0x000: 30f2... | asm``）。
输出：JSON 数组，每个元素是「执行完一条指令后」的完整机器状态。

六阶段划分与 CS:APP 第四章一致：
    fetch -> decode -> execute -> memory_stage -> write_back -> update_pc
"""

from __future__ import annotations

import argparse
import json
import re
import struct
import sys

# --------------------------------------------------------------------------
# 常量
# --------------------------------------------------------------------------

# 状态码（与 CS:APP 一致）
AOK, HLT, ADR, INS = 1, 2, 3, 4

# 内存大小：地址空间 [0, 0x1000)。越界访问一律触发 ADR。
MEMORY_SIZE = 0x1000

# 寄存器
RNONE = 0xF          # 0xF 表示「没有寄存器」
RSP = 4              # %rsp 的编号
NUM_REGS = 15
REG_NAMES = [
    "rax", "rcx", "rdx", "rbx", "rsp", "rbp", "rsi", "rdi",
    "r8", "r9", "r10", "r11", "r12", "r13", "r14",
]

MASK64 = (1 << 64) - 1
SIGN_BIT = 1 << 63

# 指令码（icode）：指令字节的高 4 位
I_HALT, I_NOP, I_RRMOVQ, I_IRMOVQ, I_RMMOVQ = 0x0, 0x1, 0x2, 0x3, 0x4
I_MRMOVQ, I_OPQ, I_JXX, I_CALL, I_RET = 0x5, 0x6, 0x7, 0x8, 0x9
I_PUSHQ, I_POPQ = 0xA, 0xB

# 每条指令的字节长度
INSTR_LEN = {
    I_NOP: 1, I_HALT: 1, I_RRMOVQ: 2, I_IRMOVQ: 10, I_RMMOVQ: 10,
    I_MRMOVQ: 10, I_OPQ: 2, I_JXX: 9, I_CALL: 9, I_RET: 1,
    I_PUSHQ: 2, I_POPQ: 2,
}

# 带寄存器字节（rA|rB）的指令
HAS_REGLDS = {I_RRMOVQ, I_IRMOVQ, I_RMMOVQ, I_MRMOVQ,
              I_OPQ, I_PUSHQ, I_POPQ}
# 带 8 字节常数字段（valC）的指令
HAS_IMM = {I_IRMOVQ, I_RMMOVQ, I_MRMOVQ, I_JXX, I_CALL}

# 每类指令允许的 ifun 范围（用于判断非法指令）
IFUN_RANGE = {
    I_RRMOVQ: range(0, 7),   # rrmovq + 6 种 cmov
    I_OPQ:    range(0, 4),   # add/sub/and/xor
    I_JXX:    range(0, 7),   # jmp + 6 种条件跳转
}

# .yo 中形如 "0x000: 30f2... | asm" 的行（字节之间允许有空格）
LINE_RE = re.compile(
    r"^\s*(0x[0-9a-fA-F]+)\s*:\s*((?:[0-9a-fA-F]{2}\s*)*)(?:\||$)")


def to_signed64(value: int) -> int:
    """把 64 位无符号整数解释为十进制有符号整数。"""
    value &= MASK64
    return value - (1 << 64) if value & SIGN_BIT else value


class Simulator:
    """顺序执行的 Y86-64 处理器。

    所有阶段共享同一组「流水线寄存器」（self.icode / self.valA / ...），
    这正是课本图 4-23 里那些寄存器的作用：每个阶段读出上阶段的产物、
    写入自己产生的值，下一个阶段再接着用。
    """

    def __init__(self) -> None:
        # ---- 程序员可见状态 ----
        self.mem = bytearray(MEMORY_SIZE)   # 内存，按字节寻址
        self.reg = [0] * NUM_REGS           # 15 个通用寄存器
        self.OF = 0                         # 条件码
        self.SF = 0
        self.ZF = 1
        self.PC = 0                         # 程序计数器
        self.STAT = AOK                     # 机器状态

        # ---- 阶段之间的中间值（对应课本的流水线寄存器）----
        self.icode = I_NOP      # 指令码
        self.ifun = 0           # 功能码
        self.rA = RNONE         # 源寄存器 A
        self.rB = RNONE         # 源/目的寄存器 B
        self.valC = 0           # 常数字段
        self.valP = 0           # 下一条指令地址
        self.srcA = RNONE
        self.srcB = RNONE
        self.valA = 0
        self.valB = 0
        self.valE = 0           # ALU 输出
        self.valM = 0           # 内存读出值
        self.cond = 1           # 条件跳转/条件传送是否成立
        self.dstE = RNONE       # 写回端口 E 的目标
        self.dstM = RNONE       # 写回端口 M 的目标

    # ------------------------------------------------------------------
    # 存储器访问：越界一律置 ADR，读返回 0，写被丢弃
    # ------------------------------------------------------------------

    def read_byte(self, addr: int) -> int:
        if 0 <= addr < MEMORY_SIZE:
            return self.mem[addr]
        self.STAT = ADR
        return 0

    def read_long(self, addr: int) -> int:
        if 0 <= addr and addr + 8 <= MEMORY_SIZE:
            return int.from_bytes(self.mem[addr:addr + 8], "little")
        self.STAT = ADR
        return 0

    def write_long(self, addr: int, value: int) -> None:
        if 0 <= addr and addr + 8 <= MEMORY_SIZE:
            self.mem[addr:addr + 8] = (value & MASK64).to_bytes(8, "little")
        else:
            self.STAT = ADR

    # ------------------------------------------------------------------
    # 阶段 1：取指
    # ------------------------------------------------------------------

    def fetch(self) -> None:
        """从 PC 处读出指令字节，拆出 icode/ifun/rA/rB/valC，算出 valP。

        三种异常都在这里可能发生：
          * PC 越界（取指地址超出内存）      -> ADR
          * 操作码非法（如 0xFF）           -> INS
          * 读到 halt 指令                  -> HLT
        异常/停机时立即返回，后续阶段不再执行，PC 也保持在本条指令的地址上。
        """
        # 1) 取指地址必须落在内存内
        if not (0 <= self.PC < MEMORY_SIZE):
            self.STAT = ADR
            return

        # 2) 取指令字节，一字节 = icode(高 4 位) | ifun(低 4 位)
        byte0 = self.read_byte(self.PC)
        if self.STAT != AOK:            # 理论上到不了这里，保险起见
            return
        self.icode, self.ifun = byte0 >> 4, byte0 & 0xF

        # 3) halt：停机，PC 不再前进
        if self.icode == I_HALT:
            if self.ifun != 0:
                self.STAT = INS
            else:
                self.STAT = HLT
            return

        # 4) 未知的 icode 一律视为非法指令
        if self.icode not in INSTR_LEN:
            self.STAT = INS
            return

        # 5) 已知指令但 ifun 非法，同样是非法指令
        allowed = IFUN_RANGE.get(self.icode)
        if allowed is not None:
            if self.ifun not in allowed:
                self.STAT = INS
                return
        elif self.ifun != 0:
            self.STAT = INS
            return

        # 6) 读寄存器字节与常数字段
        self.rA = self.rB = RNONE
        self.valC = 0
        self.valP = self.PC + INSTR_LEN[self.icode]

        p = self.PC + 1
        if self.icode in HAS_REGLDS:
            regbyte = self.read_byte(p)
            p += 1
            self.rA, self.rB = regbyte >> 4, regbyte & 0xF
        if self.icode in HAS_IMM:
            self.valC = self.read_long(p)

    # ------------------------------------------------------------------
    # 阶段 2：译码
    # ------------------------------------------------------------------

    def decode(self) -> None:
        """确定读哪两个寄存器（srcA/srcB）、写哪几个寄存器（dstE/dstM），
        并把源寄存器的值取到 valA/valB。

        某一侧没有源寄存器时，直接把该侧的值当成 0，这样 execute 阶段
        可以不加判断地把它送进 ALU。
        """
        icode = self.icode
        self.srcA = RNONE
        self.srcB = RNONE
        self.dstE = RNONE
        self.dstM = RNONE

        if icode in (I_RRMOVQ, I_RMMOVQ, I_OPQ):
            self.srcA, self.srcB = self.rA, self.rB
        elif icode == I_MRMOVQ:
            self.srcB = self.rB
        elif icode == I_PUSHQ:
            self.srcA, self.srcB = self.rA, RSP
        elif icode in (I_POPQ, I_RET):
            self.srcA = self.srcB = RSP
        elif icode == I_CALL:
            self.srcB = RSP

        # 写回端口：E 端口给 ALU 结果，M 端口给内存读出值
        if icode in (I_RRMOVQ, I_IRMOVQ, I_OPQ):
            self.dstE = self.rB
        elif icode in (I_PUSHQ, I_CALL, I_RET, I_POPQ):
            self.dstE = RSP
        if icode in (I_MRMOVQ, I_POPQ):
            self.dstM = self.rA

        self.valA = 0 if self.srcA == RNONE else self.reg[self.srcA]
        self.valB = 0 if self.srcB == RNONE else self.reg[self.srcB]

    # ------------------------------------------------------------------
    # 阶段 3：执行
    # ------------------------------------------------------------------

    def _alu(self, ifun: int, a: int, b: int) -> int:
        """执行 addq/subq/andq/xorq，并更新条件码。

        注意操作数顺序：Y86-64 中 ``subq rA, rB`` 计算的是 ``valB - valA``，
        即 ALU 的 A 端接 valA、B 端接 valB，减法做的是 B - A。
        """
        if ifun == 0:                       # addq:  valB + valA
            result = (a + b) & MASK64
            self.OF = 1 if ((a ^ result) & (b ^ result)) & SIGN_BIT else 0
        elif ifun == 1:                     # subq:  valB - valA
            result = (b - a) & MASK64
            self.OF = 1 if ((b ^ a) & (b ^ result)) & SIGN_BIT else 0
        elif ifun == 2:                     # andq
            result = a & b
            self.OF = 0
        else:                               # xorq
            result = a ^ b
            self.OF = 0

        self.ZF = 1 if result == 0 else 0
        self.SF = 1 if result & SIGN_BIT else 0
        return result

    @staticmethod
    def _cond(ifun: int, OF: int, SF: int, ZF: int) -> int:
        """根据 ifun 与条件码判断「是否满足条件」。

        ifun: 0 无条件 / 1 le / 2 l / 3 e / 4 ne / 5 ge / 6 g
        """
        if ifun == 0:
            return 1
        if ifun == 1:
            return int(ZF or (SF ^ OF))
        if ifun == 2:
            return int(SF ^ OF)
        if ifun == 3:
            return int(ZF)
        if ifun == 4:
            return int(not ZF)
        if ifun == 5:
            return int(not (SF ^ OF))
        return int((not ZF) and (not (SF ^ OF)))

    def execute(self) -> None:
        """ALU 运算 / 计算访存地址 / 增减栈指针 / 计算跳转目标，设置 cond。"""
        icode, ifun = self.icode, self.ifun
        self.valE = 0
        self.cond = 1

        if icode == I_RRMOVQ:                       # rrmovq / cmovXX
            self.valE = self.valA
            self.cond = self._cond(ifun, self.OF, self.SF, self.ZF)
        elif icode == I_IRMOVQ:                     # irmovq
            self.valE = self.valC
        elif icode in (I_RMMOVQ, I_MRMOVQ):         # 访存指令：算有效地址
            self.valE = (self.valB + self.valC) & MASK64
        elif icode == I_OPQ:                        # 4 种算术/逻辑指令
            self.valE = self._alu(ifun, self.valA, self.valB)
        elif icode == I_JXX:                        # 跳转：目标是 valC
            self.valE = self.valC
            self.cond = self._cond(ifun, self.OF, self.SF, self.ZF)
        elif icode == I_CALL:                       # 压返回地址
            self.valE = (self.valB - 8) & MASK64
        elif icode == I_RET:                        # 弹返回地址
            self.valE = (self.valB + 8) & MASK64
        elif icode == I_PUSHQ:                      # 压栈
            self.valE = (self.valB - 8) & MASK64
        elif icode == I_POPQ:                       # 弹栈
            self.valE = (self.valB + 8) & MASK64

    # ------------------------------------------------------------------
    # 阶段 4：访存
    # ------------------------------------------------------------------

    def memory_stage(self) -> None:
        """写内存 / 读内存。这里出现的越界会把 STAT 置为 ADR。"""
        icode = self.icode

        if icode == I_RMMOVQ:
            self.write_long(self.valE, self.valA)
        elif icode == I_MRMOVQ:
            self.valM = self.read_long(self.valE)
        elif icode == I_PUSHQ:
            # 注意：valA 是 decode 阶段读到的「压栈前」的旧值，
            # 所以 pushq %rsp 压入的正是旧栈指针。
            self.write_long(self.valE, self.valA)
        elif icode == I_POPQ:
            # valA 仍是弹栈前的栈顶地址
            self.valM = self.read_long(self.valA)
        elif icode == I_CALL:
            self.write_long(self.valE, self.valP)   # 返回地址入栈
        elif icode == I_RET:
            self.valM = self.read_long(self.valA)   # 返回地址出栈

    # ------------------------------------------------------------------
    # 阶段 5：写回
    # ------------------------------------------------------------------

    def write_back(self) -> None:
        """把 valE / valM 写回寄存器堆（最多写两个寄存器）。

        写回目标由 decode 阶段算好的 dstE/dstM 决定；先写 E 口、再写 M 口。
        这个顺序正是 ``popq %rsp`` 能正确工作的原因：E 口把栈指针加 8，
        M 口随后把从内存弹出的值覆盖上去。

        即使 memory_stage 已经把 STAT 置为 ADR，本阶段照常执行，这样
        pushq 在栈溢出时 %rsp 的递减仍然会生效（与课本流水线一致）。
        """
        if self.dstE != RNONE and self.cond:
            self.reg[self.dstE] = self.valE
        if self.dstM != RNONE:
            self.reg[self.dstM] = self.valM

    # ------------------------------------------------------------------
    # 阶段 6：更新 PC
    # ------------------------------------------------------------------

    def update_pc(self) -> None:
        """按指令类型决定下一条指令的地址。STAT 不为 AOK 时 PC 冻结。"""
        if self.STAT != AOK:
            return
        icode = self.icode

        if icode == I_JXX:
            self.PC = self.valE if self.cond else self.valP
        elif icode == I_CALL:
            self.PC = self.valC
        elif icode == I_RET:
            self.PC = self.valM
        elif icode == I_HALT:
            pass
        else:
            self.PC = self.valP

    # ------------------------------------------------------------------
    # 状态快照与主循环
    # ------------------------------------------------------------------

    def snapshot(self) -> dict:
        """把当前机器状态整理成题目要求的 JSON 结构。"""
        # 一次把整块内存按小端 64 位有符号整数解开（比逐字节拼接快得多）
        words = struct.unpack(f"<{MEMORY_SIZE // 8}q", self.mem)
        mem = {str(i * 8): value for i, value in enumerate(words) if value}

        return {
            "CC": {"OF": self.OF, "SF": self.SF, "ZF": self.ZF},
            "MEM": mem,
            "PC": self.PC,
            "REG": {name: to_signed64(self.reg[i])
                    for i, name in enumerate(REG_NAMES)},
            "STAT": self.STAT,
        }

    def run(self) -> list:
        """一条指令一条指令地跑，直到停机或异常；每条指令结束记录一次状态。"""
        states = []
        while True:
            self.fetch()
            if self.STAT == AOK:
                self.decode()
                self.execute()
                self.memory_stage()
                self.write_back()
            if self.STAT == AOK:
                self.update_pc()

            states.append(self.snapshot())

            if self.STAT != AOK:
                break
        return states

    # ------------------------------------------------------------------
    # 输入
    # ------------------------------------------------------------------

    def load_program(self, text: str) -> None:
        """解析 .yo 文件，把机器码装进内存。"""
        for line in text.splitlines():
            m = LINE_RE.match(line)
            if not m:
                continue
            addr = int(m.group(1), 16)
            hexstr = "".join(m.group(2).split())     # 去掉字节之间的空白
            if not hexstr:
                continue
            data = bytes.fromhex(hexstr)
            if addr < 0 or addr + len(data) > MEMORY_SIZE:
                continue
            self.mem[addr:addr + len(data)] = data


def main() -> None:
    # 三种用法都支持：
    #   python cpu.py test/asum.yo            （直接把文件名写在后面）
    #   python cpu.py test/asum.yo -o out.json（结果写进文件，UTF-8 无 BOM）
    #   python cpu.py < test/asum.yo          （从标准输入读，测试脚本用的就是这种）
    parser = argparse.ArgumentParser(description="Y86-64 顺序执行模拟器")
    parser.add_argument("file", nargs="?", help=".yo 文件；省略则从标准输入读")
    parser.add_argument("-o", "--out", help="把 JSON 写进这个文件（默认打印到屏幕）")
    args = parser.parse_args()

    if args.file:
        with open(args.file, encoding="utf-8") as f:
            text = f.read()
    elif sys.stdin.isatty():
        parser.print_usage(sys.stderr)
        print("例如：python cpu.py test/asum.yo", file=sys.stderr)
        return
    else:
        text = sys.stdin.read()

    sim = Simulator()
    sim.load_program(text)
    states = sim.run()

    if args.out:
        # 用 Python 自己写文件：固定 UTF-8、不带 BOM。
        # （Windows PowerShell 的 ">" 可能写成 UTF-16，导致 JSON 解析失败）
        with open(args.out, "w", encoding="utf-8", newline="\n") as f:
            json.dump(states, f, indent=4, sort_keys=True)
            f.write("\n")
        print(f"已写入 {args.out}（{len(states)} 个状态）", file=sys.stderr)
    else:
        json.dump(states, sys.stdout, indent=4, sort_keys=True)
        sys.stdout.write("\n")


if __name__ == "__main__":
    main()
