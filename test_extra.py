#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""补充测试：覆盖公开测试集没考到的 26Fall 边界语义。

这些用例的期望值由 Y86-64 规范手工推演得到（不是拿模拟器自己生成），
重点覆盖：
  * 执行到 .byte 0xFF -> INS
  * 取指地址越界 -> ADR
  * popq %rsp 的覆盖语义
  * 负地址访存 -> ADR
  * 条件传送不成立时不写寄存器
  * 加法溢出时的 OF/SF/ZF

用法: python test_extra.py
"""

from __future__ import annotations

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from cpu import Simulator  # noqa: E402

BASE = os.path.dirname(os.path.abspath(__file__))

AOK, HLT, ADR, INS = 1, 2, 3, 4

# 每个用例：[(状态序号, {字段: 期望值}), ...]
# 字段可以是 PC / STAT，也可以是寄存器名；CC 用 "OF"/"SF"/"ZF"。
EXPECT = {
    "ins": [
        (0, {"PC": 10, "STAT": AOK, "rax": 1}),
        (1, {"PC": 10, "STAT": INS, "rax": 1, "rdx": 0}),
    ],
    "fetch-oob": [
        (0, {"PC": 0x2000, "STAT": AOK}),
        (1, {"PC": 0x2000, "STAT": ADR}),
    ],
    "popq-rsp": [
        (2, {"PC": 0x16, "STAT": AOK, "rsp": 0xF8}),
        (3, {"PC": 0x18, "STAT": AOK, "rsp": 0xDEADBEEF}),
    ],
    "mem-adr": [
        (0, {"PC": 2, "STAT": AOK, "rax": 0}),
        (1, {"PC": 2, "STAT": ADR}),
    ],
    "cmov-not-taken": [
        (2, {"PC": 0xE, "STAT": AOK, "rbx": 1}),
    ],
    "flags-overflow": [
        (2, {"PC": 0x16, "STAT": AOK, "rax": -9223372036854775808,
             "OF": 1, "SF": 1, "ZF": 0}),
    ],
}

# 额外的手工断言（内存内容等）
MEM_CHECK = [
    # popq-rsp：pushq 把 0xdeadbeef 写到 0x100-8 = 0xF8
    ("popq-rsp", 3, 0xF8, 0xDEADBEEF),
]


def main() -> int:
    failures = []
    for name, checks in EXPECT.items():
        path = os.path.join(BASE, "tests_extra", name + ".yo")
        sim = Simulator()
        with open(path, encoding="utf-8") as f:
            sim.load_program(f.read())
        states = sim.run()

        for index, fields in checks:
            if index >= len(states):
                failures.append(f"{name}: 只有 {len(states)} 个状态，缺少第 {index} 个")
                continue
            state = states[index]
            for key, want in fields.items():
                if key in ("OF", "SF", "ZF"):
                    got = state["CC"][key]
                elif key in state["REG"]:
                    got = state["REG"][key]
                else:
                    got = state[key]
                if got != want:
                    failures.append(
                        f"{name}[{index}].{key}: got {got}, want {want}")

    for name, index, addr, want in MEM_CHECK:
        sim = Simulator()
        with open(os.path.join(BASE, "tests_extra", name + ".yo"),
                  encoding="utf-8") as f:
            sim.load_program(f.read())
        states = sim.run()
        got = states[index]["MEM"].get(str(addr))
        if got != want:
            failures.append(f"{name}[{index}].MEM[{addr}]: got {got}, want {want}")

    if failures:
        for line in failures:
            print("[FAIL]", line)
        print(f"\n{len(failures)} 处不符")
        return 1

    print(f"补充测试全部通过（{len(EXPECT)} 个用例）✓")
    return 0


if __name__ == "__main__":
    sys.exit(main())
