# -*- coding: utf-8 -*-
"""
通时通次 —— 每日一键更新

双击「更新数据.bat」，或在命令行：
    python run.py                       # 自动找最新的日期文件夹
    python run.py D:\\...\\202611\\1118    # 指定日期文件夹
"""
from __future__ import annotations

import datetime as dt
import os
import re
import sys
import traceback

if hasattr(sys.stdout, "reconfigure") and not os.environ.get("PYTHONIOENCODING"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

import config as C
import core
import writer

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
TPL_DIR = os.path.join(ROOT, "templates")


def find_date_dir(arg: str | None) -> tuple[str, str]:
    """返回 (日期文件夹, YYYYMM)"""
    cands: list[str] = []
    if arg:
        cands.append(arg)
    cands.append(os.getcwd())
    if len(sys.argv) > 0:
        cands.append(os.path.dirname(os.path.abspath(sys.argv[0])))

    for c in cands:
        c = os.path.abspath(c)
        if not os.path.isdir(c):
            continue
        name = os.path.basename(c)
        if re.fullmatch(r"\d{4}", name):        # .../202611/1118
            month = os.path.basename(os.path.dirname(c))
            if re.fullmatch(r"\d{6}", month):
                return c, month
        if re.fullmatch(r"\d{6}", name):        # .../202611
            sub = _newest_subdir(c)
            if sub:
                return sub, name

    # 兜底：根目录下最新的 YYYYMM/MMDD
    months = sorted([d for d in os.listdir(ROOT)
                     if re.fullmatch(r"\d{6}", d) and os.path.isdir(os.path.join(ROOT, d))])
    for m in reversed(months):
        sub = _newest_subdir(os.path.join(ROOT, m))
        if sub:
            return sub, m
    raise RuntimeError("找不到日期文件夹（形如 202611\\1118）")


def _newest_subdir(month_dir: str) -> str | None:
    subs = [d for d in os.listdir(month_dir)
            if re.fullmatch(r"\d{4}", d) and os.path.isdir(os.path.join(month_dir, d))]
    if not subs:
        return None
    subs.sort()
    return os.path.join(month_dir, subs[-1])


def find_basebook(month_dir: str, ym: str) -> str:
    p = os.path.join(month_dir, C.BASEBOOK_NAME.format(ym=ym))
    if os.path.exists(p):
        return p
    raise FileNotFoundError(
        f"当月底表不存在：{p}\n先运行一次：python init_basebook.py {ym}")


def find_template(explicit: str | None = None) -> str:
    if explicit:
        if not os.path.exists(explicit):
            raise FileNotFoundError(f"指定的模板不存在：{explicit}")
        return os.path.abspath(explicit)
    if not os.path.isdir(TPL_DIR):
        raise FileNotFoundError(
            f"模板目录缺失：{TPL_DIR}\n"
            f"先执行 python tools/make_demo_template.py 生成演示模板，"
            f"或放入你自己的【有公式】模板工作簿。")
    cands = [f for f in os.listdir(TPL_DIR)
             if f.lower().endswith(".xlsx") and not f.startswith("~$")]
    if not cands:
        raise FileNotFoundError(f"模板目录里没有 .xlsx 文件：{TPL_DIR}")
    # 优先文件名带「模板 / template」的
    cands.sort(key=lambda f: (0 if ("模板" in f or "template" in f.lower()) else 1, f))
    return os.path.join(TPL_DIR, cands[0])


def parse_args(argv: list[str]) -> tuple[str | None, str | None, bool]:
    """返回 (日期文件夹, 模板路径, 是否跳过有公式版)"""
    date_arg = template = None
    no_formula = False
    i = 0
    while i < len(argv):
        a = argv[i]
        if a == "--template" and i + 1 < len(argv):
            template = argv[i + 1]; i += 2
        elif a == "--no-formula":
            no_formula = True; i += 1
        elif a.startswith("--"):
            i += 1
        else:
            if date_arg is None:
                date_arg = a
            i += 1
    return date_arg, template, no_formula


def main() -> int:
    arg, template, no_formula = parse_args(sys.argv[1:])
    log = core.log

    log("=" * 62)
    log("  通时通次 每日数据更新")
    log("=" * 62)

    date_dir, ym = find_date_dir(arg)
    month_dir = os.path.dirname(date_dir)
    log(f"数据源：{date_dir}")

    basebook = find_basebook(month_dir, ym)
    log(f"底表  ：{os.path.basename(basebook)}")

    base = core.load_basebook(basebook)
    log(f"花名册：{len(base.people)} 人")
    log("")

    src = core.load_sources(date_dir, base.names)
    log("")
    res = core.compute(base, src)
    log(f"数据截止：{res.cutoff}   当月工作日 {res.total_workdays} 天，"
        f"已过 {res.elapsed_workdays} 天")

    out_dir = os.path.join(month_dir, "输出")
    stamp = os.path.basename(date_dir).rjust(4, "0") if re.fullmatch(r"\d{4}", os.path.basename(date_dir)) else res.cutoff.strftime("%y%m%d")
    stamp = dt.date(int(ym[:4]), int(ym[4:]), int(stamp[2:])).strftime("%y%m%d")
    detail_path = os.path.join(out_dir, C.DETAIL_NAME.format(yymmdd=stamp))

    rows = [p for p in res.people if p.person.standard != "不考核" and not p.excluded]
    writer.write_detail(res, base, detail_path)
    log("")
    log(f"[完成] 明细表：{detail_path}")
    log(f"   共 {len(rows)} 人（已剔除「不考核」{sum(1 for p in res.people if p.person.standard == '不考核')} 人）")

    warn_t = [p for p in rows if p.warn_time == "是"]
    warn_c = [p for p in rows if p.warn_cnt == "是"]
    log(f"   通时预警 {len(warn_t)} 人，通次预警 {len(warn_c)} 人")

    # 有公式版
    fpath = os.path.join(out_dir, C.FORMULA_NAME.format(mmdd=stamp))
    if no_formula:
        log("")
        log("[跳过] --no-formula：不生成「有公式版」")
    else:
        log("")
        log("正在生成「有公式版」（需要调用本机 Excel，约 1-3 分钟）…")
        try:
            tpl = find_template(template)
            writer_formula_book = __import__("writer_formula").write_formula_book
            writer_formula_book(res, base, fpath, tpl)
            log(f"[完成] 有公式版：{fpath}")
        except Exception as e:
            log(f"[注意] 有公式版生成失败：{e}")
            log("   明细表已正常输出，可先使用明细表。")
            traceback.print_exc()

    if res.warnings:
        log("")
        log("--- 提示 ---")
        for w in res.warnings:
            log(f"  · {w}")

    log("")
    log("完成。")
    return 0


if __name__ == "__main__":
    try:
        code = main()
    except Exception as e:
        print()
        print("[失败] 运行失败：", e)
        traceback.print_exc()
        code = 1
    if len(sys.argv) == 1:
        print()
        input("按回车键退出…")
    sys.exit(code)
