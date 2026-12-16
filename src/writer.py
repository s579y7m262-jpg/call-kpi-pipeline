# -*- coding: utf-8 -*-
"""通时通次自动化 —— 输出 Excel"""
from __future__ import annotations

import datetime as dt
import os
import warnings

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

import config as C
from core import BaseBook, Result, log

THIN = Side(style="thin", color="B7C3D0")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEAD_FILL = PatternFill("solid", fgColor="1F4E79")
HEAD_FONT = Font(color="FFFFFF", bold=True, size=10)
WARN_FILL = PatternFill("solid", fgColor="FFC7CE")
SUB_FILL = PatternFill("solid", fgColor="DDEBF7")


def _hdr(ws, headers, row=1, widths=None):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row, i, h)
        c.fill = HEAD_FILL
        c.font = HEAD_FONT
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    ws.row_dimensions[row].height = 34
    for i, w in enumerate(widths or [], 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def _body(ws, r, values, warn_cols=(), num_fmt=None):
    for i, v in enumerate(values, 1):
        c = ws.cell(r, i, v)
        c.border = BORDER
        c.font = Font(size=10)
        if num_fmt and i in num_fmt:
            c.number_format = num_fmt[i]
        if i in warn_cols and v == "是":
            c.fill = WARN_FILL
            c.font = Font(size=10, color="9C0006", bold=True)


def _round(x, n=2):
    return None if x is None else round(x + 1e-12, n)


# ---------------------------------------------------------------- 无公式明细
def write_detail(res: Result, base: BaseBook, out_path: str) -> str:
    month = res.cutoff.month
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # ============ Sheet1 月度数据
    ws = wb.create_sheet(f"通时通次月度数据")
    headers = [
        "区域", "小组", "姓名", f"{month}月考核标准",
        "手机通时", "座机通时", "微信通时", "总通时",
        "手机通次", "座机通次", "微信通次", "总通次",
        "通时标准", "通次标准", "通时剩余", "通次剩余",
        "扣减天数", "通时是否预警", "通时差额", "通次是否预警", "通次差额",
    ]
    widths = [10, 18, 12, 15, 10, 10, 10, 9, 9, 9, 9, 8, 11, 11, 10, 10, 9, 12, 11, 12, 11]
    _hdr(ws, headers, 1, widths)
    ws.freeze_panes = "D2"

    rows = [p for p in res.people
            if p.person.standard != "不考核" and not p.excluded]
    r = 2
    for p in rows:
        _body(ws, r, [
            p.person.area, p.person.group, p.person.name, p.person.standard,
            _round(p.phone_time), _round(p.tel_time), _round(p.wx_time), p.total_time,
            p.phone_cnt, p.tel_cnt, p.wx_cnt, _round(p.total_cnt),
            _round(p.std_time), _round(p.std_cnt), _round(p.left_time), _round(p.left_cnt),
            _round(p.deduct_days), p.warn_time, p.gap_time, p.warn_cnt, p.gap_cnt,
        ], warn_cols=(18, 20), num_fmt={5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00",
                                        13: "#,##0.00", 14: "#,##0.00",
                                        15: "#,##0.00", 16: "#,##0.00", 17: "#,##0.00",
                                        19: "#,##0.00", 21: "#,##0.00"})
        r += 1

    # 合计行
    last = r - 1
    ws.cell(r, 1, "合计").font = Font(bold=True, size=10)
    for col in (5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 17):
        L = get_column_letter(col)
        c = ws.cell(r, col, f"=SUM({L}2:{L}{last})")
        c.font = Font(bold=True, size=10)
        c.number_format = "#,##0.00"
    for col in range(1, len(headers) + 1):
        ws.cell(r, col).fill = SUB_FILL
        ws.cell(r, col).border = BORDER
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{last}"

    # ============ Sheet2 每日出勤
    d = res.cutoff
    ws2 = wb.create_sheet(f"{d.month}月{d.day}日出勤")
    h2 = ["区域", "小组", "姓名", f"{month}月考核标准", "每日通时标准", "每日通次标准",
          "昨日通时", "昨日通次", "是否正常出勤正常考核",
          "通时是否达标", "通次是否达标", "整体是否达标", "月度是否预警"]
    _hdr(ws2, h2, 1, [10, 18, 12, 15, 12, 12, 10, 10, 18, 12, 12, 12, 12])
    ws2.freeze_panes = "D2"
    r = 2
    for p in res.people:
        if p.excluded:
            continue
        std = C.DAILY_STANDARD.get(p.person.standard, {"通时": 0, "通次": 0})
        _body(ws2, r, [
            p.person.area, p.person.group, p.person.name, p.person.standard,
            std["通时"], std["通次"], _round(p.day_time), _round(p.day_cnt),
            p.attend_ok, p.ok_time, p.ok_cnt, p.ok_all,
            "预警" if (p.warn_time == "是" or p.warn_cnt == "是") else "",
        ], warn_cols=(13,), num_fmt={7: "0.00", 8: "0.00"})
        r += 1

    # ============ Sheet3 座机分机号明细
    ws3 = wb.create_sheet("座机分机号明细")
    days = [dt.date(d.year, d.month, i) for i in range(1, d.day + 1)]
    h3 = ["区域", "小组", "姓名"] + [x.strftime("%Y-%m-%d") for x in days]
    _hdr(ws3, h3, 1, [10, 18, 12] + [11] * len(days))
    ws3.freeze_panes = "D2"
    r = 2
    for p in res.people:
        if p.excluded:
            continue
        vals = [p.person.area, p.person.group, p.person.name]
        for x in days:
            vals.append(_ext_on(base, res, p.person.name, x))
        _body(ws3, r, vals)
        r += 1

    # ============ Sheet4 数据取数规则
    ws4 = wb.create_sheet("数据取数规则")
    ws4.column_dimensions["A"].width = 3
    ws4.column_dimensions["B"].width = 22
    ws4.column_dimensions["C"].width = 105
    rules = [
        ("数据来源", [
            ("手机通时/通次", "EC 系统导出「工作电话」+「外部电话」联系记录，按联系人会话时长/次数汇总；同事之间通话需人工剔除"),
            ("座机通时/通次", "座机系统导出「通话记录」，按分机号匹配到人后汇总；座机数据无法自助查询，有疑问找数据组"),
            ("微信通时/通次", "钉钉在线登记表人工填报，只计微信语音通话；给客户发语音、文字聊天不算；直播只计主讲人"),
            ("扣减天数", "请假（不含调休）+ 出差 + 外出折天 + 停机封号 + 民商主场约见折算"),
            ("考核标准", "按职级、角色、身份、入职天数自动判定：新人/一刷/不考核/初级/二级/三级"),
        ]),
        ("计算公式", [
            ("总通时", "手机+座机+微信通时，减去质检扣除，向上取整（分钟）"),
            ("总通次", "手机+座机+微信通次，减去质检扣除（个）"),
            ("通时标准", "日均标准 × 当月工作日数 − 扣减天数 × 日均标准（不低于0）"),
            ("通次标准", "日均标准 × 当月工作日数 − 扣减天数 × 日均标准（不低于0）"),
            ("通时剩余", "通时标准 − 总通时，小于0按0计"),
            ("扣减天数", "请假天数 + 出差天数 + 外出时长÷8 + 停机封号天数 + 主场约见数÷2"),
        ]),
        ("预警规则", [
            ("应完成", "日均标准 ×（已过工作日 − 扣减天数）"),
            ("差额", "实际 − 应完成；差额优于 −5 显示「-」，否则显示具体差额"),
            ("预警判定", "差额 ≤ −5 判为「是」；当月出差天数 > 14.5 天不纳入预警"),
            ("用途", "月中被预警由组长提醒督促；整月未完成扣行为绩效工资"),
        ]),
        ("口径备注", [
            ("数据截止", f"本次数据截至 {d.strftime('%Y年%m月%d日')}，含当日"),
            ("工作日", f"当月工作日 {res.total_workdays} 天，已过 {res.elapsed_workdays} 天"),
            ("调休", "调休已计入出勤，不重复扣减考核天数"),
            ("出差特例", "出差天数大于15天的，考核标准改为「出差大于15天不考核」"),
        ]),
    ]
    r = 1
    for title, items in rules:
        c = ws4.cell(r, 2, title)
        c.font = Font(bold=True, size=11, color="1F4E79")
        r += 1
        for k, v in items:
            ws4.cell(r, 2, k).font = Font(bold=True, size=10)
            cell = ws4.cell(r, 3, v)
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            cell.font = Font(size=10)
            r += 1
        r += 1

    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    wb.save(out_path)
    wb.close()
    return out_path


def _ext_on(base: BaseBook, res: Result, name: str, d: dt.date) -> str:
    changes = res.src.ext_changes.get(name) if res.src else None
    applied = None
    if changes:
        for cd, ce in changes:
            if cd <= d:
                applied = ce
    ext = applied or base.extensions.get(name)
    return ext if ext else "无座机"
