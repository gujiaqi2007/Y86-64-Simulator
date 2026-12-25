# Y86-64 CPU 模拟器（Python）

[![Y86-64 Simulator Autograder](https://github.com/gujiaqi2007/Y86-64-Simulator/actions/workflows/grader.yml/badge.svg)](https://github.com/gujiaqi2007/Y86-64-Simulator/actions/workflows/grader.yml)

复旦大学《计算机系统基础》2026 秋季学期 PJ：用软件模拟一个顺序执行（单周期）的
Y86-64 处理器，严格按 CS:APP 第四章的六个阶段组织数据通路：

```
fetch → decode → execute → memory_stage → write_back → update_pc
```

程序从标准输入读入 `.yo`（带地址与机器码的汇编清单），每执行完一条指令就往标准输出
写一份完整的机器状态（JSON），直到 `halt` 或异常停机。

## 快速开始

```bash
python cpu.py test/prog1.yo             # 直接跑一个 .yo，结果打印到屏幕
python cpu.py test/asum.yo -o out.json  # 结果写进文件（UTF-8，无 BOM）
python test.py                       # 跑 test/ 下全部用例，与 answer/ 对拍
python test_extra.py                 # 26Fall 边界语义的补充用例
python tools/trace.py test/asum.yo   # 一条指令一行的执行轨迹（汇报演示用）
```

`cpu.py` 也支持从标准输入读（课程测试脚本用的就是这种，Windows 上 `<` 要换成管道）：

```bash
python cpu.py < test/prog1.yo
Get-Content test/prog1.yo | python cpu.py
```

> 存文件请用 `-o`，别用 PowerShell 的 `>`：有些 PowerShell 版本会把输出写成 UTF-16，
> 后面的 JSON 解析会直接报错。

`test.py` 也支持指定任意可执行文件，方便以后换成 C 版本：

```bash
python test.py --bin "./cpu"
python test.py --bin "python cpu.py" -v     # -v 打印第一个不一致状态的 diff
```

## 目录结构

```
y86-64-simulator/
├── cpu.py                        # 模拟器本体（六阶段，约 440 行）
├── test.py                       # 官方测试集对拍脚本
├── test_extra.py                 # 补充边界用例（INS / ADR / popq %rsp / OF ...）
├── test/ · answer/               # 测试程序与期望输出
├── tests_extra/                  # 补充用例的 .yo
├── pre-Y86-64-CPU模拟器.pptx      # 汇报 PPT（21 页：13 正文 + 8 附页）
├── demo/                         # 演示用的静态输出（应急材料）
├── docs/
│   ├── 术语表.md                  # 给初学者的名词解释（rax、OF、valE、栈……）
│   ├── 指令速查.md                # 每条指令把什么数据搬到哪 + 机器码例子
│   ├── 讲稿.docx / 讲稿.md        # 7 分半逐字稿 + 阶段答问 + 演示操作卡
│   ├── 实现详解.md                # 设计思路 + 逐阶段代码走查 + 指令/阶段对照表
│   └── 汇报准备.md                # 汇报编排与 Q&A 清单
└── tools/
    ├── trace.py                  # 执行轨迹打印
    ├── diff_states.py            # 定位第一个不一致的状态
    ├── build_ppt2.py             # 生成现在的 PPT（简版）
    ├── build_ppt.py              # 旧的彩色版（保留备查）
    └── build_script.py           # 生成讲稿（docx + md）
```

## 汇报材料

| 文件 | 说明 |
| --- | --- |
| `pre-Y86-64-CPU模拟器.pptx` | 24 页：前 12 页正文，后 12 页是每条指令的数据流附页 |
| `pre-旧版.pptx` | 之前那版彩色卡片风格，留个底，不需要可以删 |
| `docs/讲稿.docx` / `docs/讲稿.md` | 逐字稿（约 7 分钟）+ 六个阶段的答问稿 + 演示操作卡 + 追问速答 |
| `demo/asum.trace.txt` | 提前生成好的 34 行执行轨迹，现场环境出问题时的应急材料 |
| `demo/asum.json` | asum.yo 的完整输出，可用于对照 |

改完 PPT 内容后重新生成：

```bash
python tools/build_ppt2.py     # 新版（白底简版）
python tools/build_script.py   # 讲稿，会自动同步到 PPT 备注
```

提交前把 PPT 重命名为 `pre-姓名1-姓名2-姓名3.pptx`。改完内容可以重新生成：

```bash
python tools/build_ppt.py      # 需要 python-pptx
python tools/build_script.py   # 需要 python-docx
```

## 输入格式

`cpu.py` 只依赖 `.yo` 文件里「地址 + 机器码」两列，`|` 右侧的汇编与注释会被忽略：

```
0x000: 30f20a00000000000000 |   irmovq $10,%rdx
0x00a: 6020                 |   addq %rdx,%rax
0x014: 00                   |   halt
```

## 输出格式

一个 JSON 数组，第 *i* 个元素是「执行完第 *i* 条指令后」的机器状态：

```json
{
    "CC":   {"OF": 0, "SF": 0, "ZF": 0},
    "MEM":  {"0": 717360, "8": 16914579456},
    "PC":   25,
    "REG":  {"rax": 13, "rsp": 0, ...},
    "STAT": 1
}
```

约定（与 `answer/` 下的样例一致）：

- `REG` 包含全部 15 个寄存器，键名 `rax rcx rdx rbx rsp rbp rsi rdi r8..r14`；
- `MEM` 只列出**非零**的 8 字节对齐单元，地址是十进制字符串，值按小端解释为**有符号**十进制；
- `PC`、`STAT` 为十进制整数；`STAT`：1 AOK / 2 HLT / 3 ADR / 4 INS；
- 停机或异常的那条指令也会产生一个状态（PC 停在出错/停机指令的地址上）；
- 列表顺序 = 执行顺序。

## 实现要点

| 关注点 | 做法 |
| --- | --- |
| 阶段划分 | 六个方法对应六个组合逻辑块，阶段之间用 `self.icode / self.valA / ...` 这些「锁存器」传递数据 |
| 指令译码 | 指令字节高 4 位 `icode`、低 4 位 `ifun`；再按需读 1 字节 `rA|rB` 和 8 字节 `valC` |
| 异常 | `read_byte/read_long/write_*` 统一做边界检查，越界置 `ADR`；`fetch` 里判 `INS` / `HLT` / `ADR` |
| 停机 | `STAT != AOK` 时不再执行后续阶段、`update_pc` 直接返回，于是 PC 冻结在出错指令上 |
| 栈语义 | `pushq %rsp` 压入 decode 阶段读到的旧值；`popq` 先写 `%rsp+8` 再写弹出的值，天然实现「内存值覆盖栈指针」 |
| 性能 | 每条指令结束时用 `struct.unpack` 一次性解码整块内存，21 个测试全部跑完约 3 秒 |

## 已知假设

- 内存大小 `MEMORY_SIZE = 0x1000`（4 KiB），常量在 `cpu.py` 顶部，若课程测试用更大的地址空间只需改这一行；
- 只实现必做指令集（没有 `iaddq` 等扩展指令），非法 `icode` / 非法 `ifun` 一律判 `INS`。

## 测试数据来源

`test/` 与 `answer/` 取自课程公开仓库
[ICS-25Fall-FDU/PJ-Y86-64-Simulator](https://github.com/ICS-25Fall-FDU/PJ-Y86-64-Simulator)
（与 26Fall 的输入输出格式相同），用于本地回归；`tests_extra/` 是针对 26Fall 文档中
强调的边界语义另外手写的。
