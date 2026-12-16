# -*- coding: utf-8 -*-
"""
输出「有公式版」工作簿。

做法：复制模板 → 覆盖数据源 sheet → 用模板第 2 行的规范公式（R1C1 形态）
整列重写「通时通次核对 / 每日通时 / 每日通次 / 每日出勤」→ Excel 重算保存。

这样既保留了看板、排行榜、数据汇总的原公式与图表，
又顺手修掉了模板里逐月插行导致的公式错位（标准取错列、座机通次指向 EC 等）。
"""
from __future__ import annotations

import calendar
import datetime as dt
import os
import shutil
import time

import config as C
from core import BaseBook, Result, log

XL_A1, XL_R1C1 = 1, -4150
XL_CALC_MANUAL, XL_CALC_AUTO = -4135, -4105
XL_UP = -4162


def _col(idx: int) -> str:
    s = ""
    while idx:
        idx, r = divmod(idx - 1, 26)
        s = chr(65 + r) + s
    return s


class ExcelSession:
    def __init__(self):
        import pythoncom
        import win32com.client as win32
        pythoncom.CoInitialize()
        self.app = win32.DispatchEx("Excel.Application")
        self.app.Visible = False
        self.app.DisplayAlerts = False
        self.app.ScreenUpdating = False

    def open(self, path: str):
        return self.app.Workbooks.Open(os.path.abspath(path), UpdateLinks=0)
        # noqa

    def close(self):
        try:
            self.app.ScreenUpdating = True
            self.app.Quit()
        except Exception:
            pass


_EPOCH = dt.date(1899, 12, 30)


def _dt(v):
    """日期 -> Excel 序列号（float）。绕开 COM 的 UTC 时区偏移问题。"""
    if isinstance(v, dt.datetime):
        v = v.date()
    if isinstance(v, dt.date):
        return float((v - _EPOCH).days)
    return v


def _fmt_date(ws, rng: str) -> None:
    try:
        ws.Range(rng).NumberFormat = "yyyy-mm-dd"
    except Exception:
        pass


def _write_block(ws, top: int, left: int, data: list[list]) -> None:
    """把二维列表写入以 (top,left) 为左上角的区域。"""
    if not data:
        return
    nrow, ncol = len(data), max(len(r) for r in data)
    grid = [[_dt(x) for x in r] + [None] * (ncol - len(r)) for r in data]
    a = f"{_col(left)}{top}"
    b = f"{_col(left + ncol - 1)}{top + nrow - 1}"
    ws.Range(f"{a}:{b}").Value2 = tuple(tuple(r) for r in grid)


def _clear_below(ws, first_row: int, last_row: int, ncol: int) -> None:
    if last_row < first_row:
        return
    rng = ws.Range(f"A{first_row}:{_col(ncol)}{last_row}")
    try:
        rng.UnMerge()
    except Exception:
        pass
    try:
        rng.ClearContents()
    except Exception:
        pass


def _snapshot_row(ws, row: int, ncol: int) -> dict[int, str]:
    """在清空之前，先保存模板该行每一列的公式（A1 形态）。"""
    snap = {}
    for c in range(1, ncol + 1):
        f = ws.Cells(row, c).Formula
        if f and str(f).startswith("="):
            snap[c] = f
    return snap


def _apply_row(ws, app, snap: dict[int, str], src_row: int,
               first_row: int, last_row: int) -> None:
    """把快照里的公式整列填充（自动换算相对引用）。"""
    for c, f in snap.items():
        try:
            r1c1 = app.ConvertFormula(f, XL_A1, XL_R1C1, 0, ws.Cells(src_row, c))
        except Exception:
            continue
        if not r1c1:
            continue
        try:
            ws.Range(f"{_col(c)}{first_row}:{_col(c)}{last_row}").FormulaR1C1 = r1c1
        except Exception as e:
            log(f"      ! 列{_col(c)} 公式填充失败：{e}")


def _fill_formula_column(ws, app, col_idx: int, src_row: int,
                         first_row: int, last_row: int) -> None:
    """兼容旧调用：把 src_row 的公式整列填充。"""
    snap = _snapshot_row(ws, src_row, col_idx)
    _apply_row(ws, app, {col_idx: snap[col_idx]} if col_idx in snap else {},
               src_row, first_row, last_row)


# ------------------------------------------------------------------ 主流程
def write_formula_book(res: Result, base: BaseBook, out_path: str,
                       template: str) -> str:
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    shutil.copyfile(template, out_path)

    ses = ExcelSession()
    wb = None
    try:
        wb = ses.open(out_path)
        app = ses.app
        app.Calculation = XL_CALC_MANUAL

        # ---------------- 人员名单
        ws = wb.Worksheets("人员名单")
        rows = [[p.area, p.group, p.name, p.name, p.role, p.identity,
                 p.hire_date, p.grade] for p in base.people]
        _clear_below(ws, 2, max(ws.UsedRange.Rows.Count, len(rows) + 5), 8)
        _write_block(ws, 2, 1, rows)
        log("    · 人员名单")

        # ---------------- EC（手机）
        ws = wb.Worksheets("EC")
        ec_rows = []
        for (name, d), (sec, cnt) in sorted(res.src.ec.items(), key=lambda x: (x[0][1], x[0][0])):
            if d.month != res.cutoff.month:
                continue
            ec_rows.append([d, None, None, name, None, float(sec), float(cnt)])
        old = max(ws.UsedRange.Rows.Count, len(ec_rows) + 5)
        _clear_below(ws, 2, old, 15)
        _write_block(ws, 2, 1, ec_rows)
        log(f"    · EC {len(ec_rows)} 行")

        # ---------------- 座机
        ws = wb.Worksheets("座机（时间、分机和坐席记得分类）")
        ws2 = wb.Worksheets("座机分机号")
        ext_by_day = _ext_table(res, base)

        tel_rows = []
        for d, ext, seat, sec in res.src.tel:
            if d.month != res.cutoff.month:
                continue
            owner = _owner(ext_by_day, d, ext, seat)
            if not owner:
                continue
            tel_rows.append([d, None, None, owner, None, float(sec),
                             1.0 if sec > 0 else 0.0])
        old = max(ws.UsedRange.Rows.Count, len(tel_rows) + 5)
        _clear_below(ws, 2, old, 34)
        _write_block(ws, 2, 1, tel_rows)
        log(f"    · 座机 {len(tel_rows)} 行")

        # ---------------- 微信
        ws = wb.Worksheets("微信")
        wx_rows = [[None, None, d, None, n, float(t), float(c), None]
                   for d, n, t, c in sorted(base.wechat, key=lambda x: x[0])]
        old = max(ws.UsedRange.Rows.Count, len(wx_rows) + 5)
        _clear_below(ws, 3, old, 8)
        _write_block(ws, 3, 1, wx_rows)
        log(f"    · 微信 {len(wx_rows)} 行")

        # ---------------- 考勤
        ws = wb.Worksheets("考勤")
        att_rows = []
        for pr in res.people:
            a = res.src.attendance.get(pr.person.name)
            lv = a["请假明细"] if a else {}
            punch = a["逐日"].get(res.cutoff.day, "") if a else ""
            att_rows.append([
                pr.person.name,
                pr.d_leave, pr.d_travel, pr.d_outing, pr.d_stop, pr.d_meeting,
                pr.deduct_days,
                "不考核" if any(k in punch for k in ("假", "旷工", "出差", "缺卡",
                                                    "外出", "未排班")) else "正常考核",
                pr.person.name,
                a["部门"] if a else "", None, None, a["职位"] if a else "",
                None, None,
                a["应出勤"] if a else 0, a["实际出勤"] if a else 0,
                a["出差"] if a else 0, a["外出"] if a else 0,
                lv.get("事假", 0), lv.get("调休", 0), lv.get("病假", 0),
                lv.get("年假", 0), lv.get("产假", 0), lv.get("陪产假", 0),
                lv.get("婚假", 0), lv.get("丧假", 0), lv.get("哺乳假", 0),
                lv.get("流产假", 0), punch,
            ])
        old = max(ws.UsedRange.Rows.Count, len(att_rows) + 5)
        _clear_below(ws, 2, old, 30)
        _write_block(ws, 2, 1, att_rows)
        log(f"    · 考勤 {len(att_rows)} 行")

        # ---------------- 离职
        ws = wb.Worksheets("离职")
        rs_rows = [[n, None, None, None, None, None, None, None, None, None,
                    None, None, None, None, None, None, None, None, None, None,
                    None, None, None, None, None, None, None, None, None, None,
                    None, None, None, None, None, None, None, d]
                   for n, d in sorted(res.src.resign.items())]
        old = max(ws.UsedRange.Rows.Count, len(rs_rows) + 5)
        _clear_below(ws, 2, old, 38)
        _write_block(ws, 2, 1, rs_rows)
        log(f"    · 离职 {len(rs_rows)} 行")

        # ---------------- 扣减
        ws = wb.Worksheets("扣减")
        _clear_below(ws, 2, ws.UsedRange.Rows.Count + 1, 60)
        ded = [[n, v] for n, v in sorted(base.stop_deduct.items())]
        _write_block(ws, 2, 1, ded)
        mt = [[n, cnt / C.MEETING_PER_DAY] for n, cnt in sorted(res.src.meetings.items())]
        _write_block(ws, 2, 4, mt)
        push = [[n, 1] for (d, n) in sorted(base.push_duty, key=lambda x: str(x[1]))]
        ws.Cells(1, 8).Value = "当日本地推"
        _write_block(ws, 2, 8, push)
        ws.Cells(31, 8).Value = "新人不考核"
        newbies = [[p.name, 1] for p in base.people if p.standard == "新人不考核"]
        _write_block(ws, 32, 8, newbies)
        log(f"    · 扣减 停机{len(ded)} 主场{len(mt)} 本地推{len(push)} 新人{len(newbies)}")

        # ---------------- 座机分机号
        ndays = calendar.monthrange(res.cutoff.year, res.cutoff.month)[1]
        days = [dt.date(res.cutoff.year, res.cutoff.month, i)
                for i in range(1, ndays + 1)]
        ext_rows = []
        for p in base.people:
            r = [p.area, p.group, p.name]
            for d in days:
                r.append(_ext_on(res, base, p.name, d))
            ext_rows.append(r)
        old = max(ws2.UsedRange.Rows.Count, len(ext_rows) + 5)
        _clear_below(ws2, 2, old, 33)
        _write_block(ws2, 2, 1, ext_rows)
        for i, d in enumerate(days):
            ws2.Cells(1, 4 + i).Value = _dt(d)
        log(f"    · 座机分机号 {len(ext_rows)} 行 × {len(days)} 天")

        # ---------------- 质检
        ws = wb.Worksheets("质检")
        ws.Cells(1, 2).Value = "姓名"
        ws.Cells(1, 6).Value = "扣除通时"
        ws.Cells(1, 7).Value = "扣除通次"
        # B=姓名, C/D/E 留空, F=扣除通时, G=扣除通次（与核对表 SUMIF(质检!F/F) 对应）
        qc = [[n, None, None, None, base.qc_time.get(n, 0), base.qc_count.get(n, 0)]
              for n in sorted(set(base.qc_time) | set(base.qc_count))]
        _clear_below(ws, 2, ws.UsedRange.Rows.Count + 1, 11)
        _write_block(ws, 2, 2, qc) if qc else None

        # ---------------- 通时通次核对
        ws = wb.Worksheets("通时通次核对")
        ws_core = ws
        people = res.people
        n = len(people)
        last = 1 + n
        snap_core = _snapshot_row(ws, 2, 34)      # 先存模板规范公式
        _clear_below(ws, 2, max(ws.UsedRange.Rows.Count, last + 3), 34)

        vals = []
        for pr in people:
            vals.append([None, pr.person.area, pr.person.group, pr.person.name,
                         pr.person.standard])
        _write_block(ws, 2, 1, vals)

        # 考勤日历（AF:AG），1=工作日
        wds = set(_workdays(res, base))
        cal = [[dt.date(res.cutoff.year, res.cutoff.month, i),
                1 if dt.date(res.cutoff.year, res.cutoff.month, i) in wds else 0]
               for i in range(1, calendar.monthrange(res.cutoff.year, res.cutoff.month)[1] + 1)]
        _write_block(ws, 2, 32, cal)
        ws.Cells(1, 32).Value = None
        ws.Cells(1, 33).Value = "考勤日历"
        ws.Cells(1, 37).Value = "数据截止日"
        ws.Cells(1, 38).Value = _dt(res.cutoff)

        # 公式整列填充（用模板第 2 行的规范公式）
        snap_core = {c: f for c, f in snap_core.items() if c not in (2, 3, 4, 5)}
        _apply_row(ws, app, snap_core, 2, 2, last)
        # 标准/应完成列：覆盖模板的错位公式，兼容「一刷考核标准」（模板原公式未覆盖）
        month_idx = res.cutoff.month + 1   # 月标准表：AJ 为标签列，1 月从第 2 列开始

        def f_std(r, col_month, col_daily, month_rng, daily_rng, yishua_row):
            return (f"=IFERROR(MAX(0,VLOOKUP($E{r},{month_rng},{month_idx},0)"
                    f"-$R{r}*IF($E{r}=\"一刷考核标准\",$AK${yishua_row},"
                    f"VLOOKUP($E{r},{daily_rng},2,0))),0)")

        # 应完成量：用「数据截止日」而不是 TODAY()，
        # 这样事后打开历史文件也不会因为日期推进而漂移
        def f_due(r, daily_rng, yishua_row):
            return (f"=IFERROR(IF($E{r}=\"一刷考核标准\",$AK${yishua_row},"
                    f"VLOOKUP($E{r},{daily_rng},2,0))"
                    f"*(SUMIFS($AG:$AG,$AF:$AF,\"<=\"&$AL$1)-$R{r}),0)")

        colN = tuple((f_std(r, 14, 23, "$AJ$3:$AV$8", "$AJ$16:$AK$19", 23),)
                     for r in range(2, last + 1))
        colO = tuple((f_std(r, 15, 24, "$AJ$9:$AV$13", "$AJ$20:$AK$22", 24),)
                     for r in range(2, last + 1))
        colAD = tuple((f_due(r, "$AJ$17:$AK$19", 23),) for r in range(2, last + 1))
        colAE = tuple((f_due(r, "$AJ$20:$AK$22", 24),) for r in range(2, last + 1))
        ws.Range(f"N2:N{last}").Formula = colN
        ws.Range(f"O2:O{last}").Formula = colO
        ws.Range(f"AD2:AD{last}").Formula = colAD
        ws.Range(f"AE2:AE{last}").Formula = colAE
        log(f"    · 通时通次核对 {n} 行（公式已重刷，含一刷标准兼容）")

        # ---------------- 每日通时 / 每日通次
        for sheet_name, col_idx in (("每日通时", 6), ("每日通次", 6)):
            ws = wb.Worksheets(sheet_name)
            last_col = 37
            snap_day = _snapshot_row(ws, 2, last_col)
            _clear_below(ws, 2, max(ws.UsedRange.Rows.Count, last + 3), last_col)
            rows = [[None, None, x.person.area, x.person.group,
                     x.person.name, x.person.standard] for x in people]
            _write_block(ws, 2, 1, rows)
            snap_day = {c: f for c, f in snap_day.items() if c not in (3, 4, 5, 6)}
            _apply_row(ws, app, snap_day, 2, 2, last)
            for i, d in enumerate([dt.date(res.cutoff.year, res.cutoff.month, k)
                                   for k in range(1, calendar.monthrange(
                                       res.cutoff.year, res.cutoff.month)[1] + 1)]):
                ws.Cells(1, 8 + i).Value = _dt(d)
            ws.Cells(1, 2).Value = _dt(res.cutoff)
            log(f"    · {sheet_name} {n} 行")

        # ---------------- 每日出勤
        ws = wb.Worksheets("每日出勤")
        snap_att = _snapshot_row(ws, 2, 14)
        _clear_below(ws, 2, max(ws.UsedRange.Rows.Count, last + 3), 14)
        rows = [[None, None, x.person.name] for x in people]
        _write_block(ws, 2, 1, rows)
        snap_att = {c: f for c, f in snap_att.items() if c != 3}
        _apply_row(ws, app, snap_att, 2, 2, last)
        ws.Cells(1, 19).Value = _dt(res.cutoff)
        log(f"    · 每日出勤 {n} 行")

        # ---------------- 底部说明
        ws = wb.Worksheets("数据看板")
        try:
            ws.Cells(5, 16).Value = _dt(res.cutoff)
        except Exception:
            pass

        # 日期列格式
        try:
            _fmt_date(wb.Worksheets("EC"), f"A2:A{len(ec_rows) + 1}")
            _fmt_date(wb.Worksheets("座机（时间、分机和坐席记得分类）"),
                      f"A2:A{len(tel_rows) + 1}")
            _fmt_date(wb.Worksheets("微信"), f"C3:C{len(wx_rows) + 2}")
            _fmt_date(ws_core, f"AF2:AF{last}")
            _fmt_date(ws2, f"D1:{_col(3 + len(days))}1")
            for nm in ("每日通时", "每日通次"):
                _fmt_date(wb.Worksheets(nm), "H1:AK1")
        except Exception as e:
            log(f"      ! 日期格式设置失败：{e}")

        app.Calculation = XL_CALC_AUTO
        app.CalculateFullRebuild()
        time.sleep(1)
        wb.Save()
        log("    · 已重算并保存")
    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        ses.close()
    return out_path


# ---------------------------------------------------------------- 辅助
def _workdays(res: Result, base: BaseBook) -> list[dt.date]:
    from core import parse_date_list, workdays_of_month
    return workdays_of_month(
        res.cutoff.year, res.cutoff.month,
        parse_date_list(base.params.get("法定节假日")),
        parse_date_list(base.params.get("调休上班日")))


def _ext_table(res: Result, base: BaseBook) -> dict[tuple[dt.date, str], str]:
    tbl = {}
    for p in base.people:
        for i in range(1, res.cutoff.day + 1):
            d = dt.date(res.cutoff.year, res.cutoff.month, i)
            e = _ext_on(res, base, p.name, d)
            if e:
                tbl.setdefault((d, e), p.name)
    return tbl


def _owner(tbl, d, ext, seat) -> str:
    return tbl.get((d, ext)) or (seat or "")


def _ext_on(res: Result, base: BaseBook, name: str, d: dt.date) -> str | None:
    changes = res.src.ext_changes.get(name)
    applied = None
    if changes:
        for cd, ce in changes:
            if cd <= d:
                applied = ce
    return applied or base.extensions.get(name)
