"""扩写讲稿到 7 分钟，并让时间戳按字数自动算，避免手写和正文对不上。"""

import os
import re

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
path = os.path.join(BASE, "tools", "build_script.py")
s = open(path, encoding="utf-8").read()

NEW = '''SECTIONS = [
    ("", "第 1 页", "开场",
     "老师好，我讲 Y86-64 模拟器，代码在 cpu.py，六个阶段各一个函数，21 个测试能过。"),

    ("", "第 2 页", "流程简述",
     "先说程序在干什么。输入是 .yo，每行一个地址加一串机器码；从 0 号地址开始，"
     "一条指令依次走取指、译码、执行、访存、写回、更新 PC 这六步，才轮到下一条；"
     "每走完一条记一次状态，最后输出 JSON 数组，长度就是执行了多少条指令。"),

    ("", "第 3 页", "阐述分类",
     "十二类指令，我按用途分成五组来记。"
     "搬数据的有四条：rrmovq 在寄存器之间搬，irmovq 把指令里的常数写进寄存器，"
     "rmmovq 和 mrmovq 跟内存打交道。这一组的共同点是不碰条件码；"
     "两条访存的要先算地址，irmovq 带八字节立即数，所以长十字节，其余传送指令只有两字节。"
     "算数的四条是 addq、subq、andq、xorq，结果统一写回第二个寄存器，"
     "也只有它们会改 OF、SF、ZF。"
     "跳转有七条，从 jmp 到 jg，编码 0x70 到 0x76，它们不写寄存器也不写内存，只改 PC。"
     "栈是 pushq 和 popq，都动 rsp，一个减八一个加八。"
     "call 和 ret 可以看成一件事的两半：call 把返回地址压栈再跳，ret 把栈顶弹给 PC。"
     "再加上 halt 和 nop，正好十二类。"),

    ("", "第 4 页", "数据怎么走",
     "光分类还不够，这一页把五类指令在六个阶段里的动作摊开：横着是阶段，竖着是类别，"
     "空格就表示这一步没动作。"
     "传送类最简单：取指把常数放进 valC，译码读 rA，执行把 valA 或 valC 送进 valE，"
     "访存没有动作，写回写进 rB，PC 前进两个或十个字节。"
     "访存类多一步：取指把偏移放进 valC，译码读基址 rB，执行算 valB 加 valC；"
     "rmmovq 在访存把 valA 写进内存，写回不动寄存器；mrmovq 反过来，访存读出 valM，"
     "写回写进 rA。"
     "运算类在访存那一格是空的：译码读两个源，执行做 ALU 顺手写条件码，写回写进 rB。"
     "跳转类只在两头有动作：取指把目标放进 valC，执行只算 cond，访存和写回都不碰，"
     "更新 PC 时成立取 valC、不成立取 valP。"
     "栈和调用两头都动：译码读 rsp，执行算出 rsp 加减八，访存写栈或读栈，"
     "写回再把新 rsp 写回去；ret 的 PC 来自 valM，call 的来自 valC。"
     "拿 call main 对一下：0x200 减 8 得到 0x1f8，把 0x13 写进去，rsp 改成 0x1f8，"
     "PC 跳到 0x38。"),

    ("", "第 5 页", "印象深刻的地方（一）",
     "第一处是 subq 写反了。asum 该跑 34 条，我跑了 2557 条，差两个数量级。"
     "我去找第 14 个状态，rsi 该是 3，实际是 -3。原因是 subq 我写成 valA 减 valB，"
     "规范是 valB 减 valA；连 OF 的判据也要跟着反。改完就回到 34 条。"
     "这件事的教训是：先怀疑指令，别先怀疑测试。"),

    ("", "第 6 页", "印象深刻的地方（二）",
     "第二处是报错之后它还要收尾。prog10 把 rsp 清零再 pushq，等于往 -8 写。"
     "访存置 ADR，但写回照跑，所以 rsp 是 -8、内存没写、PC 停在 0xC。"
     "想通之后觉得合理：真实流水线里访存报错，写回的数据已经上路了。"),

    ("", "第 7 页", "印象深刻的地方（三）",
     "第三处是栈的两条规定，看着要特判，其实不用。"
     "push 压旧值，因为译码先把 rsp 读进 valA，执行只算地址；"
     "pop 覆盖栈指针，因为写回先 E 口、后 M 口。"),

    ("", "第 8 页", "程序演示",
     "演示用 asum.yo，五个候选里它最长。0x18 起放了四个整数，main 把首地址和个数放进 "
     "rdi、rsi，然后 call sum；sum 用 rdi 当指针、rsi 当计数器，循环四次累加到 rax。"
     "跑三条命令：test.py 二十一个用例全过；cpu.py 输出三十四个状态，最后 STAT 等于 2；"
     "trace.py 一条指令一行，每行是第几条、PC、指令、下一条 PC，以及改了哪些寄存器。"
     "结果是 188899839028173，和数组四个数加起来一样。"),

    ("", "第 9 页", "控制流分析",
     "轨迹里能看清控制流拐了三次。jmp test 从 0x6e 跳到 0x87，PC 取 valC。"
     "jne loop 执行五次：前四次 rsi 不为零，跳回 0x77；第五次 rsi 减到 0，就不跳了，"
     "落到 0x90，PC 取 valP。进循环前 rsi 是 4，所以循环体正好四次。"
     "ret 从栈顶取 0x55 回 main，再取 0x13 回入口，PC 取 valM。"
     "三次拐弯，正好对应 update_pc 里的三行。"),

    ("", "第 10 页", "阶段实现",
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
     "您挑一个，我按输入、动作、输出、边界展开。"),

    ("", "第 11 页", "收尾",
     "就讲到这，谢谢老师。"),
]


def _stamp(seconds):
    return f"{int(seconds) // 60}:{int(seconds) % 60:02d}"


def apply_timing():
    """按字数估算时长（每秒 4 个汉字，每个英文记号 0.45 秒），重新生成时间戳。"""
    total = 0.0
    for i, (_old, page, title, text) in enumerate(SECTIONS):
        cjk = len(re.findall(r"[\\u4e00-\\u9fff]", text))
        latin = len(re.findall(r"[A-Za-z0-9_]+", text))
        dur = max(8.0, cjk / 4.0 + latin * 0.45)
        SECTIONS[i] = (f"{_stamp(total)}–{_stamp(total + dur)}", page, title, text)
        total += dur
    return total
'''

start = s.index("SECTIONS = [")
end = s.index("# ============================================================== 附录 A：六阶段")
s = s[:start] + NEW + "\n\n" + s[end:]

# main 里先算时间戳
old_main = '''def main():
    texts = [text for *_rest, text in SECTIONS]'''
new_main = '''def main():
    total = apply_timing()
    texts = [text for *_rest, text in SECTIONS]'''
assert old_main in s
s = s.replace(old_main, new_main)

# 用算出来的总时长覆盖表头里的固定说法
s = s.replace('f"{minutes:.1f} 分钟；加上停顿和切换约 7 分半。方括号【】里是动作提示，不用念。"',
              'f"{minutes:.1f} 分钟，加上停顿约 {total/60:.0f} 分半。方括号【】里是动作提示，不用念。"')
s = s.replace('f"正文约 {cjk} 个汉字 + {latin} 个英文记号，按正常语速约 **{minutes:.1f} 分钟**，加上停顿与切换约 **7 分半**。"',
              'f"正文约 {cjk} 个汉字 + {latin} 个英文记号，按正常语速约 **{minutes:.1f} 分钟**，加上停顿约 **{total/60:.1f} 分钟**。"')

# 函数签名和调用都带上 total
s = s.replace("def build_docx(cjk, latin, minutes):",
              "def build_docx(cjk, latin, minutes, total):")
s = s.replace("def build_md(cjk, latin, minutes):",
              "def build_md(cjk, latin, minutes, total):")
s = s.replace("build_docx(cjk, latin, minutes)", "build_docx(cjk, latin, minutes, total)")
s = s.replace("build_md(cjk, latin, minutes)", "build_md(cjk, latin, minutes, total)")

open(path, "w", encoding="utf-8").write(s)
print("讲稿已扩写并改为自动计时")
