# -*- coding: utf-8 -*-
"""
一键重建 demo（模板 → 合成数据 → 底表 → 明细 → 有公式版）。

用法：
    python tools/build_demo.py            # 全流程（含 Excel 公式版，需 Windows+Excel）
    python tools/build_demo.py --no-formula   # 只跑到明细表，不需要 Excel
"""
from __future__ import annotations

import os
import shutil
import subprocess
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
YM = "202611"
DAY = "1118"


def run(cmd: list[str]) -> None:
    print("\n$", " ".join(cmd))
    r = subprocess.run(cmd, cwd=ROOT)
    if r.returncode != 0:
        sys.exit(r.returncode)


def main() -> None:
    no_formula = "--no-formula" in sys.argv

    out_dir = os.path.join(ROOT, "demo", YM, "输出")
    if os.path.isdir(out_dir):
        shutil.rmtree(out_dir)

    run([sys.executable, os.path.join("tools", "make_demo_template.py")])
    run([sys.executable, os.path.join("tools", "make_demo_data.py")])
    run([sys.executable, os.path.join("src", "init_basebook.py"), YM,
         "--template", os.path.join("templates", "demo_template.xlsx"),
         "--out", os.path.join("demo", YM)])
    args = [sys.executable, os.path.join("src", "run.py"),
            os.path.join("demo", YM, DAY),
            "--template", os.path.join("templates", "demo_template.xlsx")]
    if no_formula:
        args.append("--no-formula")
    run(args)

    print("\n[done] demo 已生成：demo/%s/输出/" % YM)


if __name__ == "__main__":
    main()
