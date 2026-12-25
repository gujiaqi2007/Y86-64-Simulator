"""Print the first differing state (field by field) for each failing test."""
import json
import os
import subprocess
import sys

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PY = sys.executable


def load(path):
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def norm(states):
    for s in states:
        s["MEM"] = {str(k): v for k, v in s["MEM"].items()}
    return states


for name in sorted(f[:-3] for f in os.listdir(os.path.join(BASE, "test")) if f.endswith(".yo")):
    with open(os.path.join(BASE, "test", name + ".yo"), "rb") as fin:
        out = subprocess.run([PY, os.path.join(BASE, "cpu.py")], stdin=fin,
                             capture_output=True, timeout=30).stdout
    got = norm(json.loads(out))
    want = norm(load(os.path.join(BASE, "answer", name + ".json")))
    if got == want:
        continue
    print(f"### {name}: got {len(got)} states, want {len(want)}")
    shown = 0
    for i in range(min(len(got), len(want))):
        g, w = got[i], want[i]
        diffs = []
        if g["PC"] != w["PC"]:
            diffs.append(f"PC {g['PC']} != {w['PC']}")
        if g["STAT"] != w["STAT"]:
            diffs.append(f"STAT {g['STAT']} != {w['STAT']}")
        if g["CC"] != w["CC"]:
            diffs.append(f"CC {g['CC']} != {w['CC']}")
        for reg in w["REG"]:
            if g["REG"][reg] != w["REG"][reg]:
                diffs.append(f"{reg} {g['REG'][reg]} != {w['REG'][reg]}")
        if g["MEM"] != w["MEM"]:
            keys = sorted(set(g["MEM"]) | set(w["MEM"]), key=int)
            md = [f"mem[{k}] {g['MEM'].get(k)} != {w['MEM'].get(k)}"
                  for k in keys if g["MEM"].get(k) != w["MEM"].get(k)]
            diffs.append("; ".join(md[:6]))
        if diffs:
            print(f"  state {i}: " + " | ".join(diffs))
            shown += 1
            if shown >= 3:
                break
    print()
