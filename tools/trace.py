#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""打印一条指令一行的执行轨迹，便于讲解控制流（汇报演示用）。

用法: python tools/trace.py test/asum.yo [--all]
      --all  额外打印每条指令执行后的寄存器变化
"""

from __future__ import annotations

import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from cpu import Simulator  # noqa: E402

ASM_RE = re.compile(r"^\s*(0x[0-9a-fA-F]+)\s*:\s*[0-9a-fA-F]+\s*\|\s*(.*)$")


def parse_asm(path: str) -> dict:
    table = {}
    with open(path, encoding="utf-8") as f:
        for line in f:
            m = ASM_RE.match(line)
            if m:
                table[int(m.group(1), 16)] = m.group(2).strip()
    return table


def main() -> None:
    if len(sys.argv) < 2:
        print(__doc__)
        return
    path = sys.argv[1]
    show_all = "--all" in sys.argv

    asm = parse_asm(path)
    with open(path, encoding="utf-8") as f:
        sim = Simulator()
        sim.load_program(f.read())

    print(f"{'#':>3} {'PC':>6}  {'指令':<28} {'->PC':>6}  {'STAT':<4} 变化")
    print("-" * 96)

    step = 0
    prev = sim.snapshot()
    while True:
        start_pc = sim.PC
        sim.fetch()
        if sim.STAT == 1:
            sim.decode()
            sim.execute()
            sim.memory_stage()
            sim.write_back()
        if sim.STAT == 1:
            sim.update_pc()
        cur = sim.snapshot()

        changes = []
        for name, value in cur["REG"].items():
            if value != prev["REG"][name]:
                changes.append(f"{name}={value}")
        added = {k: v for k, v in cur["MEM"].items() if prev["MEM"].get(k) != v}
        for addr, value in sorted(added.items(), key=lambda kv: int(kv[0])):
            changes.append(f"mem[{int(addr):#x}]={value}")
        if not show_all:
            changes = changes[:6]

        stat_name = {1: "AOK", 2: "HLT", 3: "ADR", 4: "INS"}.get(cur["STAT"], "?")
        text = asm.get(start_pc, "")
        print(f"{step:>3} {start_pc:>6}  {text[:28]:<28} {cur['PC']:>6}  "
              f"{stat_name:<4} {', '.join(changes)}")

        prev = cur
        step += 1
        if cur["STAT"] != 1:
            break

    print(f"\n共 {step} 条指令，结束状态 STAT={cur['STAT']}，PC={cur['PC']}")


if __name__ == "__main__":
    main()
