#!/usr/bin/env python3
"""
跑评测集：一句话意图 → 模型给出的 ops 对不对。

量的是**选路**，不量 Excel 执行（那由 verify_excel_ops.py / verify_word_ops.py 在真机上验）。
所以不需要 Excel、不需要窗格、也不需要任何端点——工具派发换成读夹具。

会真实调用模型：**花钱、需要网络**。所以它不在 check.bat 门禁里，手动跑。

用法：
    python run_eval.py                 # 跑全集
    python run_eval.py -v              # 连未通过的原因一起打印
    python run_eval.py cases.json      # 换一个评测集

实现说明：真正干活的是 `officeai.exe eval`（ADR-032）。
原来这里打的是旧 Bridge 的 `/api/dev/eval`——那套已经退役，
而把评测留在"必须先起一个独立服务"上是没有道理的：
它本来就是纯计算，何必多一个进程。
"""

from __future__ import annotations

import argparse
import os
import subprocess
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
CLI = os.path.join(ROOT, "src", "OfficeAI.Cli", "bin", "Debug", "net472", "officeai.exe")


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("-v", "--verbose", action="store_true", help="打印未通过的原因")
    ap.add_argument("cases", nargs="?", help="评测集路径，默认 samples/cases/cases.json")
    args = ap.parse_args()

    if not os.path.exists(CLI):
        print(f"找不到 {CLI}", file=sys.stderr)
        print("先编译：dotnet build src\\OfficeAI.Cli -c Debug", file=sys.stderr)
        return 2

    cmd = [CLI, "eval"]
    if args.verbose:
        cmd.append("-v")
    if args.cases:
        cmd.append(args.cases)

    # 直接透传：CLI 的退出码已经是 0 全过 / 3 有失败，不用在这里再判一次
    return subprocess.call(cmd)


if __name__ == "__main__":
    sys.exit(main())
