#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""自动测试：跑 test/ 下所有 .yo，与 answer/ 下的期望输出逐字段比对。

用法::

    python test.py                      # 默认用 "python cpu.py"
    python test.py --bin ./cpu          # 用 C/可执行文件
    python test.py -v                   # 失败时打印完整差异

退出码 0 表示全部通过。
"""

from __future__ import annotations

import argparse
import difflib
import json
import os
import pprint
import subprocess
import sys

BASE = os.path.dirname(os.path.abspath(__file__))


def normalize(states):
    """把 MEM 的 key 统一成字符串，方便比较（不同 JSON 库行为不一致）。"""
    for state in states:
        state["MEM"] = {str(k): v for k, v in state["MEM"].items()}
    return states


def load_answer(path):
    with open(path, encoding="utf-8") as f:
        return normalize(json.load(f))


def run_simulator(cmd, test_file):
    with open(test_file, "rb") as fin:
        proc = subprocess.run(
            cmd, stdin=fin, stdout=subprocess.PIPE,
            stderr=subprocess.PIPE, timeout=30, cwd=BASE,
        )
    if proc.returncode != 0:
        raise RuntimeError(
            f"模拟器退出码 {proc.returncode}\n{proc.stderr.decode(errors='replace')[:2000]}"
        )
    try:
        return normalize(json.loads(proc.stdout.decode()))
    except json.JSONDecodeError as exc:
        raise RuntimeError(f"输出不是合法 JSON: {exc}\n"
                           f"{proc.stdout.decode(errors='replace')[:2000]}")


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--bin", default=None,
                        help='运行模拟器的命令，如 "python cpu.py" 或 ./cpu')
    parser.add_argument("-v", "--verbose", action="store_true",
                        help="失败时打印完整输出与期望")
    args = parser.parse_args()

    if args.bin:
        cmd = args.bin.split()
    else:
        cmd = [sys.executable, os.path.join(BASE, "cpu.py")]

    tests = sorted(f[:-3] for f in os.listdir(os.path.join(BASE, "test"))
                   if f.endswith(".yo"))
    failed = []
    for name in tests:
        try:
            got = run_simulator(cmd, os.path.join(BASE, "test", name + ".yo"))
        except Exception as exc:                      # noqa: BLE001
            print(f"[ERROR] {name}: {exc}")
            failed.append(name)
            continue

        want = load_answer(os.path.join(BASE, "answer", name + ".json"))
        if got == want:
            print(f"[PASS ] {name}  ({len(got)} 条指令)")
        else:
            print(f"[FAIL ] {name}  (got {len(got)} states, want {len(want)})")
            failed.append(name)
            if args.verbose:
                print("--- diff (got -> want) ---")
                print("\n".join(difflib.unified_diff(
                    pprint.pformat(got).splitlines(),
                    pprint.pformat(want).splitlines(),
                    "got", "want", lineterm="", n=2)))

    print()
    if failed:
        print(f"{len(failed)}/{len(tests)} 个测试未通过: {', '.join(failed)}")
        return 1
    print(f"全部 {len(tests)} 个测试通过 ✓")
    return 0


if __name__ == "__main__":
    sys.exit(main())
