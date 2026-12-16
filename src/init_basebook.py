# -*- coding: utf-8 -*-
"""
初始化某个月的「月度底表」。

用法：
    python src/init_basebook.py                        # 初始化当月（按系统日期）
    python src/init_basebook.py 202611                 # 指定月份
    python src/init_basebook.py 202611 --template templates/demo_template.xlsx --out demo/202611

底表只在每月初做一次，之后每天由 run.py 读取。
"""
from __future__ import annotations

import datetime as dt
import os
import sys
import warnings

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

import config as C
from core import (judge_standard, log, norm_name, to_date, to_float)

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TPL_DIR = os.path.join(ROOT, "templates")

HEAD_FILL = PatternFill("solid", fgColor="D9E2F3")
HEAD_FONT = Font(bold=True)


def style_header(ws, ncol: int, row: int = 1) -> None:
    for c in range(1, ncol + 1):
        cell = ws.cell(row, c)
        cell.fill = HEAD_FILL
        cell.font = HEAD_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")


def new_sheet(wb, title: str, headers: list[str], widths: list[int] | None = None):
    ws = wb.create_sheet(title)
    for i, h in enumerate(headers, 1):
        ws.cell(1, i, h)
    style_header(ws, len(headers))
    ws.freeze_panes = "A2"
    for i, w in enumerate(widths or [], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    return ws


def find_template(explicit: str | None = None) -> str:
    if explicit:
        if not os.path.exists(explicit):
            raise FileNotFoundError(f"指定的模板不存在：{explicit}")
        return os.path.abspath(explicit)
    if not os.path.isdir(TPL_DIR):
        raise FileNotFoundError(f"模板目录缺失：{TPL_DIR}")
    cands = [f for f in os.listdir(TPL_DIR) if f.lower().endswith(".xlsx")
             and not f.startswith("~$")]
    if not cands:
        raise FileNotFoundError(f"模板目录里没有 .xlsx 文件：{TPL_DIR}")
    cands.sort(key=lambda f: (0 if ("模板" in f or "template" in f.lower()) else 1, f))
    return os.path.join(TPL_DIR, cands[0])


def main() -> None:
    argv = sys.argv[1:]
    ym = template = out_dir = None
    i = 0
    while i < len(argv):
        a = argv[i]
        if a == "--template" and i + 1 < len(argv):
            template = argv[i + 1]; i += 2
        elif a == "--out" and i + 1 < len(argv):
            out_dir = argv[i + 1]; i += 2
        elif not a.startswith("--") and ym is None:
            ym = a; i += 1
        else:
            i += 1
    ym = ym or dt.date.today().strftime("%Y%m")
    year, month = int(ym[:4]), int(ym[4:6])
    month_first = dt.date(year, month, 1)

    base_dir = os.path.abspath(out_dir) if out_dir else os.path.join(ROOT, ym)
    out_path = os.path.join(base_dir, C.BASEBOOK_NAME.format(ym=ym))
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    if os.path.exists(out_path):
        log(f"底表已存在，将覆盖：{out_path}")

    tpl = find_template(template)
    log(f"参照模板：{os.path.basename(tpl)}")
    src_wb = openpyxl.load_workbook(tpl, data_only=True)

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # ---------------------------------------------------------- 说明
    ws = new_sheet(wb, "说明", ["项目", "内容"], [18, 90])
    notes = [
        ("用途", "本文件是当月通时通次的「手工数据底表」，每月初建立一次，日常不用改。"),
        ("每天要做的事", "① 在 xx月xx日 文件夹里放好当日导出；② 双击「更新数据.bat」。"),
        ("人员名单", "月初按最新花名册整体替换，顺序决定输出表的行顺序。"),
        ("微信", "从钉钉在线登记表整体覆盖粘贴（日期/姓名/微信通时/微信通次）。"),
        ("扣减-停机封号", "各区域 BP 提供的停机封号扣减天数，按人一行。"),
        ("扣减-本地推", "每天前一日的本地推值班人员，当日不考核通时通次。"),
        ("座机分机号", "每人月初的分机号，来自上月最后一天；月中变更由「座机分机号变更」导出自动接管。"),
        ("质检", "质检扣除的通时/通次，没有就留空。"),
        ("参数", "考核口径参数，改了立刻生效，一般不用动。"),
    ]
    for i, (k, v) in enumerate(notes, 2):
        ws.cell(i, 1, k)
        ws.cell(i, 2, v)
        ws.cell(i, 2).alignment = Alignment(wrap_text=True, vertical="top")

    # ---------------------------------------------------------- 参数
    ws = new_sheet(wb, "参数", ["参数", "值", "说明"], [26, 22, 60])
    params = [
        ("三级-通时/日", 127, "人均每日通时标准（分钟）"),
        ("三级-通次/日", 30, "人均每日通次标准（个）"),
        ("二级-通时/日", 95, ""),
        ("二级-通次/日", 20, ""),
        ("初级-通时/日", 61, ""),
        ("初级-通次/日", 10, ""),
        ("一刷-通时/日", 127, ""),
        ("一刷-通次/日", 200, ""),
        ("新人保护天数", 16, "月初距入职不足该天数 → 新人不考核"),
        ("转三级天数", 107, "入职满该天数 → 三级考核标准"),
        ("出差不考核阈值", 14.5, "当月出差天数超过该值不纳入预警"),
        ("预警差额阈值", -5, "通时/通次差额劣于该值才预警"),
        ("出勤通时容忍", 0.5, "每日出勤通时低于「日均-该值」判不达标"),
        ("约见折算", 2, "每 N 个民商主场约见折 1 天扣减"),
        ("法定节假日", "", "格式 2026-10-01,2026-10-02；无则留空"),
        ("调休上班日", "", "周末但需上班的日期，格式同上"),
        ("剔除已离职", "是", "是/否：最终离职日期已过的人员是否从考核名单剔除"),
    ]
    for i, (k, v, s) in enumerate(params, 2):
        ws.cell(i, 1, k)
        ws.cell(i, 2, v)
        ws.cell(i, 3, s)

    # ---------------------------------------------------------- 人员名单
    ws = new_sheet(wb, "人员名单",
                   ["区域", "小组", "姓名", "角色", "身份", "入职日期", "职级", "考核标准"],
                   [12, 20, 12, 14, 10, 12, 22, 16])
    r = 2
    for row in range(2, src_wb["人员名单"].max_row + 1):
        name = norm_name(src_wb["人员名单"].cell(row, 1).value)
        if not name:
            continue
        area = str(src_wb["人员名单"].cell(row, 2).value or "").strip()
        group = str(src_wb["人员名单"].cell(row, 3).value or "").strip()
        role = str(src_wb["人员名单"].cell(row, 5).value or "").strip()
        ident = str(src_wb["人员名单"].cell(row, 6).value or "").strip()
        hire = to_date(src_wb["人员名单"].cell(row, 7).value)
        grade = str(src_wb["人员名单"].cell(row, 8).value or "").strip()
        std = judge_standard(role, ident, grade, group, hire, month_first)
        ws.cell(r, 1, area); ws.cell(r, 2, group); ws.cell(r, 3, name)
        ws.cell(r, 4, role); ws.cell(r, 5, ident)
        if hire:
            ws.cell(r, 6, hire).number_format = "yyyy-mm-dd"
        ws.cell(r, 7, grade)
        ws.cell(r, 8, std)
        r += 1
    n_people = r - 2
    log(f"人员名单：{n_people} 人")

    # ---------------------------------------------------------- 微信
    ws = new_sheet(wb, "微信", ["日期", "姓名", "微信通时", "微信通次", "备注"],
                   [12, 12, 12, 12, 30])
    r = 2
    sw = src_wb["微信"]
    for row in range(3, sw.max_row + 1):
        d = to_date(sw.cell(row, 3).value)
        n = norm_name(sw.cell(row, 5).value)
        if not d or not n:
            continue
        ws.cell(r, 1, d).number_format = "yyyy-mm-dd"
        ws.cell(r, 2, n)
        ws.cell(r, 3, to_float(sw.cell(row, 6).value))
        ws.cell(r, 4, to_float(sw.cell(row, 7).value))
        ws.cell(r, 5, sw.cell(row, 8).value)
        r += 1
    log(f"微信登记：{r - 2} 条")

    # ---------------------------------------------------------- 停机封号
    ws = new_sheet(wb, "扣减-停机封号", ["姓名", "扣减天数", "备注"], [12, 12, 40])
    r = 2
    sw = src_wb["扣减"]
    for row in range(2, sw.max_row + 1):
        n = norm_name(sw.cell(row, 1).value)
        v = to_float(sw.cell(row, 2).value)
        if n and v:
            ws.cell(r, 1, n); ws.cell(r, 2, v); r += 1
    log(f"停机封号：{r - 2} 人")

    # ---------------------------------------------------------- 本地推
    ws = new_sheet(wb, "扣减-本地推", ["日期", "姓名", "备注"],
                   [12, 12, 40])
    r = 2
    for row in range(2, sw.max_row + 1):
        v = norm_name(sw.cell(row, 8).value)
        if v == "新人不考核":          # 该列下半段是「新人名单」，到此为止
            break
        if v:
            # 模板里「当日本地推」不带日期，视为数据截止日当天
            ws.cell(r, 2, v)
            r += 1
    log(f"本地推值班：{r - 2} 人")

    # ---------------------------------------------------------- 座机分机号
    ws = new_sheet(wb, "座机分机号", ["区域", "小组", "姓名", "月初分机号"],
                   [12, 20, 12, 14])
    r = 2
    sw = src_wb["座机分机号"]
    for row in range(2, sw.max_row + 1):
        n = norm_name(sw.cell(row, 3).value)
        if not n:
            continue
        ws.cell(r, 1, sw.cell(row, 1).value)
        ws.cell(r, 2, sw.cell(row, 2).value)
        ws.cell(r, 3, n)
        ext = sw.cell(row, 4).value          # 11/01 当天的分机号
        if ext not in (None, ""):
            ws.cell(r, 4, str(ext).strip())
        r += 1
    log(f"座机分机号：{r - 2} 人")

    # ---------------------------------------------------------- 质检
    ws = new_sheet(wb, "质检", ["姓名", "扣除通时", "扣除通次", "备注"],
                   [12, 12, 12, 40])
    sw = src_wb["质检"]
    r = 2
    for row in range(1, sw.max_row + 1):
        n = norm_name(sw.cell(row, 2).value)
        if n and (to_float(sw.cell(row, 6).value) or to_float(sw.cell(row, 7).value)):
            ws.cell(r, 1, n)
            ws.cell(r, 2, to_float(sw.cell(row, 6).value))
            ws.cell(r, 3, to_float(sw.cell(row, 7).value))
            r += 1
    log(f"质检扣减：{r - 2} 条")

    src_wb.close()
    wb.save(out_path)
    log(f"\n[完成] 底表已生成：{out_path}")
    log("   每月初只需要做一次；之后每天双击「更新数据.bat」。")


if __name__ == "__main__":
    main()
