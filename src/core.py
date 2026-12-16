# -*- coding: utf-8 -*-
"""
通时通次自动化 —— 核心解析与计算

对外主入口：
    from core import load_basebook, load_sources, compute
    base = load_basebook(path)
    src  = load_sources(date_dir)
    res  = compute(base, src)
"""
from __future__ import annotations

import csv
import datetime as dt
import io
import math
import os
import re
import sys
import warnings
from collections import defaultdict
from dataclasses import dataclass, field
from typing import Any

import openpyxl

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

if hasattr(sys.stdout, "reconfigure") and not os.environ.get("PYTHONIOENCODING"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

import config as C


# ====================================================================== 工具
def log(msg: str = "") -> None:
    print(msg, flush=True)


def norm_name(s: Any) -> str:
    if s is None:
        return ""
    return str(s).replace("\u3000", " ").strip().replace(" ", "")


def to_date(v: Any) -> dt.date | None:
    if v is None or v == "":
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    s = str(v).strip()
    m = re.match(r"(\d{4})[-/年](\d{1,2})[-/月](\d{1,2})", s)
    if m:
        return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S"):
        try:
            return dt.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def to_float(v: Any, default: float = 0.0) -> float:
    if v is None or v == "":
        return default
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip()
    s = s.replace("小时", "").replace("天", "")
    try:
        return float(s)
    except ValueError:
        return default


def read_table(path: str) -> list[list[str]]:
    """读取 csv/txt，自动识别编码。"""
    raw = open(path, "rb").read()
    for enc in ("utf-8-sig", "gb18030", "gbk", "utf-16"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        text = raw.decode("utf-8", "ignore")
    return [r for r in csv.reader(io.StringIO(text))]


def parse_clock(s: str) -> int:
    """'00:03:18' -> 198 秒"""
    if not s:
        return 0
    parts = str(s).strip().split(":")
    try:
        nums = [int(float(p)) for p in parts]
    except ValueError:
        return 0
    while len(nums) < 3:
        nums.insert(0, 0)
    return nums[0] * 3600 + nums[1] * 60 + nums[2]


_CN_DUR = re.compile(
    r"(?:(\d+(?:\.\d+)?)\s*(?:小时|时))?"
    r"(?:(\d+(?:\.\d+)?)\s*分钟?)?"
    r"(?:(\d+(?:\.\d+)?)\s*秒)?"
)


def parse_cn_duration(s: str) -> int:
    """'36秒' / '1分5秒' / '1小时2分3秒' / '7.0秒' -> 秒"""
    if not s:
        return 0
    s = str(s).strip()
    if ":" in s and "秒" not in s:
        return parse_clock(s)
    m = _CN_DUR.search(s)
    if not m:
        return 0
    h, mi, se = (float(x) if x else 0.0 for x in m.groups())
    return int(round(h * 3600 + mi * 60 + se))


def roundup(x: float) -> int:
    """Excel ROUNDUP(x,0) —— 向上取整（远离零）。"""
    if x >= 0:
        return math.ceil(x - 1e-9)
    return -math.ceil(-x - 1e-9)


# ====================================================================== 花名册
@dataclass
class Person:
    area: str
    group: str
    name: str
    role: str
    identity: str
    hire_date: dt.date | None
    grade: str
    standard: str

    @property
    def is_admin(self) -> bool:
        g = self.group
        return not any(k in g for k in ("民商", "刑事", "评估"))


def judge_standard(role: str, identity: str, grade: str, group: str,
                   hire_date: dt.date | None, month_first: dt.date) -> str:
    """按「考核标准判定规则」逐条判定，命中即停。规则常量见 config.py。"""
    days = (month_first - hire_date).days if hire_date else 9999
    if days < C.NEW_HIRE_DAYS:
        return "新人不考核"
    if any(k in group for k in C.ONE_BRUSH_GROUP_KEYWORDS):
        return "一刷考核标准"
    if grade in C.ONE_BRUSH_GRADES:
        return "一刷考核标准"
    if (grade in C.NO_ASSESS_GRADES
            or any(k in role for k in C.NO_ASSESS_ROLE_KEYWORDS)
            or group in C.NO_ASSESS_GROUPS):
        return "不考核"
    if (role in C.PRIMARY_ROLES or identity == C.PRIMARY_IDENTITY
            or any(k in role for k in C.PRIMARY_ROLE_KEYWORDS)):
        return "初级考核标准"
    if days > C.GRADE3_DAYS:
        return "三级考核标准"
    return "二级考核标准"


# ====================================================================== 底表
@dataclass
class BaseBook:
    people: list[Person] = field(default_factory=list)
    wechat: list[tuple[dt.date, str, float, float]] = field(default_factory=list)
    stop_deduct: dict[str, float] = field(default_factory=dict)      # 停机封号
    push_duty: set[tuple[dt.date, str]] = field(default_factory=set)  # 本地推值班
    extensions: dict[str, str] = field(default_factory=dict)          # 月初分机号
    qc_time: dict[str, float] = field(default_factory=dict)           # 质检扣通时
    qc_count: dict[str, float] = field(default_factory=dict)          # 质检扣通次
    params: dict[str, Any] = field(default_factory=dict)

    @property
    def names(self) -> set[str]:
        return {p.name for p in self.people}


def _sheet_rows(ws, header_row: int = 1, min_cols: int = 1):
    header = [ws.cell(header_row, c).value for c in range(1, ws.max_column + 1)]
    for r in range(header_row + 1, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        if all(v is None or str(v).strip() == "" for v in vals):
            continue
        yield dict(zip([str(h).strip() if h else "" for h in header], vals))


def load_basebook(path: str) -> BaseBook:
    wb = openpyxl.load_workbook(path, data_only=True)
    b = BaseBook()

    # ---- 参数
    if "参数" in wb.sheetnames:
        for row in _sheet_rows(wb["参数"], 1, 2):
            k = row.get("参数") or row.get("项目")
            v = row.get("值")
            if k:
                b.params[str(k).strip()] = v

    # ---- 人员名单
    ws = wb["人员名单"]
    hdr = {str(ws.cell(1, c).value).strip(): c
           for c in range(1, ws.max_column + 1) if ws.cell(1, c).value}
    for r in range(2, ws.max_row + 1):
        name = norm_name(ws.cell(r, hdr.get("姓名", 3)).value)
        if not name:
            continue
        b.people.append(Person(
            area=str(ws.cell(r, hdr.get("区域", 2)).value or "").strip(),
            group=str(ws.cell(r, hdr.get("小组", 3)).value or "").strip(),
            name=name,
            role=str(ws.cell(r, hdr.get("角色", 4)).value or "").strip(),
            identity=str(ws.cell(r, hdr.get("身份", 5)).value or "").strip(),
            hire_date=to_date(ws.cell(r, hdr.get("入职日期", 6)).value),
            grade=str(ws.cell(r, hdr.get("职级", 7)).value or "").strip(),
            standard=str(ws.cell(r, hdr.get("考核标准", 8)).value or "").strip(),
        ))

    # ---- 微信
    if "微信" in wb.sheetnames:
        for row in _sheet_rows(wb["微信"], 1):
            d = to_date(row.get("日期"))
            n = norm_name(row.get("姓名"))
            if not d or not n:
                continue
            b.wechat.append((d, n, to_float(row.get("微信通时")),
                             to_float(row.get("微信通次"))))

    # ---- 停机封号
    if "扣减-停机封号" in wb.sheetnames:
        for row in _sheet_rows(wb["扣减-停机封号"], 1):
            n = norm_name(row.get("姓名"))
            if n:
                b.stop_deduct[n] = to_float(row.get("扣减天数"))

    # ---- 本地推值班
    if "扣减-本地推" in wb.sheetnames:
        for row in _sheet_rows(wb["扣减-本地推"], 1):
            d = to_date(row.get("日期"))
            n = norm_name(row.get("姓名"))
            if n:
                # 日期留空 → 视为数据截止日当天
                b.push_duty.add((d, n))

    # ---- 座机分机号（月初基准）
    if "座机分机号" in wb.sheetnames:
        for row in _sheet_rows(wb["座机分机号"], 1):
            n = norm_name(row.get("姓名"))
            ext = row.get("月初分机号")
            if n and ext not in (None, ""):
                b.extensions[n] = str(ext).strip()

    # ---- 质检
    if "质检" in wb.sheetnames:
        for row in _sheet_rows(wb["质检"], 1):
            n = norm_name(row.get("姓名"))
            if n:
                b.qc_time[n] = to_float(row.get("扣除通时"))
                b.qc_count[n] = to_float(row.get("扣除通次"))

    wb.close()
    return b


# ====================================================================== 数据源
@dataclass
class Sources:
    folder: str = ""
    cutoff: dt.date | None = None
    ec: dict[tuple[str, dt.date], list[float]] = field(default_factory=dict)   # (name,date)->[秒,次]
    tel: list[tuple[dt.date, str, str, int]] = field(default_factory=list)     # date,ext,seat,秒
    ext_changes: dict[str, list[tuple[dt.date, str]]] = field(default_factory=dict)
    attendance: dict[str, dict] = field(default_factory=dict)                   # name -> {...}
    meetings: dict[str, float] = field(default_factory=dict)                    # 主谈人员->约见数
    resign: dict[str, dt.date | None] = field(default_factory=dict)             # name -> 最终离职日期
    dirty_names: set[tuple[str, bool]] = field(default_factory=set)             # 员工名含空白/特殊字符
    warnings: list[str] = field(default_factory=list)


def _pick(folder: str, keys: list[str]) -> str | None:
    files = [f for f in os.listdir(folder)
             if os.path.isfile(os.path.join(folder, f)) and not f.startswith("~$")]
    hits = [f for f in files
            if any(k in f for k in keys) and f.lower().endswith((".csv", ".xlsx", ".xls"))]
    if not hits:
        return None
    hits.sort(key=lambda f: (-len(f), f))
    return os.path.join(folder, hits[0])


def _parse_ec(path: str, out: Sources) -> None:
    rows = read_table(path)
    if not rows:
        return
    head = [str(h).strip() for h in rows[0]]
    try:
        i_time = head.index("联系时间")
        i_emp = head.index("员工")
        i_dur = head.index("通话时长")
    except ValueError:
        out.warnings.append(f"{os.path.basename(path)}: 表头不符合预期，已跳过")
        return
    n = 0
    for r in rows[1:]:
        if len(r) <= max(i_time, i_emp, i_dur):
            continue
        d = to_date(r[i_time])
        raw_name = str(r[i_emp])
        name = raw_name.strip()
        for pref in C.EC_NAME_STRIP_PREFIXES:
            name = name.replace(pref, "")
        for ch in C.EC_NAME_STRIP_CHARS:
            name = name.replace(ch, "")
        if not d or not name:
            continue
        if raw_name != raw_name.strip():
            out.dirty_names.add((name, raw_name.strip() != raw_name))
        sec = parse_clock(r[i_dur]) or parse_cn_duration(r[i_dur])
        key = (name, d)
        slot = out.ec.setdefault(key, [0.0, 0.0])
        slot[0] += sec
        if sec > 0:
            slot[1] += 1
        n += 1
    log(f"    · {os.path.basename(path)[:40]}…  {n} 条")


def _parse_tel(path: str, out: Sources) -> None:
    rows = read_table(path)
    if not rows:
        return
    head = [str(h).strip().strip('"') for h in rows[0]]
    idx = {h: i for i, h in enumerate(head)}
    i_t = idx.get("时间", 0)
    i_ext = idx.get("分机", 4)
    i_seat = idx.get("坐席", 5)
    i_dur = idx.get("通话时长", 13)
    n = 0
    for r in rows[1:]:
        if len(r) <= max(i_t, i_ext, i_seat, i_dur):
            continue
        d = to_date(r[i_t])
        if not d:
            continue
        ext = str(r[i_ext]).strip()
        seat = str(r[i_seat]).strip()
        sec = parse_cn_duration(r[i_dur])
        out.tel.append((d, ext, seat, sec))
        n += 1
    log(f"    · {os.path.basename(path)[:40]}…  {n} 条")


def _parse_ext_change(path: str, out: Sources) -> None:
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[wb.sheetnames[0]]
    head = {str(ws.cell(1, c).value).strip(): c
            for c in range(1, ws.max_column + 1) if ws.cell(1, c).value}
    c_person = head.get("座机号变更人") or head.get("变更人")
    c_date = head.get("变更日期（安装座机时间或更换时间）") or head.get("变更日期")
    c_new = head.get("变更后分机号（前4位即可）") or head.get("变更后分机号")
    if not (c_person and c_date and c_new):
        out.warnings.append(f"{os.path.basename(path)}: 缺少变更人/日期/分机号列，已跳过")
        wb.close()
        return
    n = 0
    for r in range(2, ws.max_row + 1):
        name = norm_name(ws.cell(r, c_person).value)
        d = to_date(ws.cell(r, c_date).value)
        ext = ws.cell(r, c_new).value
        # 审批未通过的变更不生效
        status = str(ws.cell(r, head.get("审批结果", 6)).value or "")
        if status and "同意" not in status:
            continue
        if name and d and ext not in (None, ""):
            out.ext_changes.setdefault(name, []).append((d, str(ext).strip()))
            n += 1
    for v in out.ext_changes.values():
        v.sort()
    wb.close()
    log(f"    · {os.path.basename(path)[:40]}…  {n} 条变更")


def _parse_attendance(path: str, out: Sources, names: set[str],
                      cutoff_hint: dt.date | None = None) -> None:
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["月度汇总"] if "月度汇总" in wb.sheetnames else wb[wb.sheetnames[0]]
    head = {str(ws.cell(3, c).value).strip(): c
            for c in range(1, ws.max_column + 1) if ws.cell(3, c).value}
    need = ["姓名", "部门", "应出勤天数", "实际出勤天数", "出差时长", "外出时长"]
    miss = [k for k in need if k not in head]
    if miss:
        out.warnings.append(f"{os.path.basename(path)}: 缺少列 {miss}，已跳过考勤")
        wb.close()
        return

    leave_cols = {"事假": "事假(天)", "调休": "调休(天)", "病假": "病假(天)",
                  "年假": "年假(天)", "产假": "产假(天)", "陪产假": "陪产假(天)",
                  "婚假": "婚假(天)", "丧假": "丧假(天)", "哺乳假": "哺乳假(小时)",
                  "流产假": "流产假(天)"}
    # 请假分项在「请假」合并表头的下一行（第4行）
    sub = {str(ws.cell(4, c).value).strip(): c
           for c in range(1, ws.max_column + 1) if ws.cell(4, c).value}
    for k, v in leave_cols.items():
        leave_cols[k] = sub.get(v) or head.get(v)

    # 逐日出勤结果：第4行自「考勤结果」组开始是日期序号
    day_cols: dict[int, int] = {}
    start = head.get("考勤结果")
    if start:
        for c in range(start, ws.max_column + 1):
            v = ws.cell(4, c).value
            try:
                d = int(float(str(v).strip()))
            except (TypeError, ValueError):
                continue
            if 1 <= d <= 31:
                day_cols[d] = c

    n = 0
    for r in range(4, ws.max_row + 1):
        raw = ws.cell(r, head["姓名"]).value
        if not raw:
            continue
        dept = str(ws.cell(r, head["部门"]).value or "")
        name = norm_name(raw)
        if (name in C.ATTEND_NAME_FIX_BY_DEPT
                and dept.startswith(C.ATTEND_NAME_FIX_DEPT_PREFIX)):
            name = C.ATTEND_NAME_FIX_BY_DEPT[name]
        name = C.ATTEND_NAME_FIX.get(name, name)
        # 去掉半角/全角括号备注
        for br in ("（", "("):
            if br in name:
                name = name.split(br)[0]
        if name not in names:
            continue
        rec = {
            "部门": dept,
            "职位": str(ws.cell(r, head.get("职位", head["姓名"])).value or ""),
            "应出勤": to_float(ws.cell(r, head["应出勤天数"]).value),
            "实际出勤": to_float(ws.cell(r, head["实际出勤天数"]).value),
            "出差": to_float(ws.cell(r, head["出差时长"]).value),
            "外出": to_float(ws.cell(r, head["外出时长"]).value),
            "请假明细": {},
            "逐日": {},
        }
        for k, c in leave_cols.items():
            rec["请假明细"][k] = to_float(ws.cell(r, c).value) if c else 0.0
        for d, c in day_cols.items():
            rec["逐日"][d] = str(ws.cell(r, c).value or "")
        out.attendance[name] = rec
        n += 1
    wb.close()
    log(f"    · {os.path.basename(path)[:40]}…  匹配 {n} 人（表内共 {ws.max_row - 3} 行）")


def _parse_meetings(path: str, out: Sources) -> None:
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["订单导出明细"] if "订单导出明细" in wb.sheetnames else wb[wb.sheetnames[0]]
    head = {str(ws.cell(1, c).value).strip(): c
            for c in range(1, ws.max_column + 1) if ws.cell(1, c).value}
    c = head.get("主谈人员")
    if not c:
        out.warnings.append(f"{os.path.basename(path)}: 无「主谈人员」列，主场扣减按 0 计")
        wb.close()
        return
    n = 0
    for r in range(2, ws.max_row + 1):
        v = ws.cell(r, c).value
        if not v:
            continue
        for name in str(v).replace("、", ",").replace("，", ",").split(","):
            name = norm_name(name)
            if name:
                out.meetings[name] = out.meetings.get(name, 0) + 1
                n += 1
    wb.close()
    log(f"    · {os.path.basename(path)[:40]}…  主场约见 {n} 人次")


def _parse_resign(path: str, out: Sources) -> None:
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[wb.sheetnames[0]]
    head = {str(ws.cell(1, c).value).strip(): c
            for c in range(1, ws.max_column + 1) if ws.cell(1, c).value}
    c_id = head.get("身份证姓名")
    c_app = head.get("实际申请人")
    c_last = head.get("最终离职日期") or head.get("最后工作日")
    if not c_id:
        out.warnings.append(f"{os.path.basename(path)}: 无「身份证姓名」列，离职信息未读取")
        wb.close()
        return
    n = 0
    for r in range(2, ws.max_row + 1):
        raw = ws.cell(r, c_id).value or ws.cell(r, c_app).value
        if not raw:
            continue
        name = norm_name(raw)
        cand = [name]
        if c_app:
            cand.append(norm_name(ws.cell(r, c_app).value))
        key = next((x for x in cand if x), name)
        d = to_date(ws.cell(r, c_last).value) if c_last else None
        out.resign[key] = d
        n += 1
    wb.close()
    log(f"    · {os.path.basename(path)[:40]}…  {n} 人")


def load_sources(folder: str, names: set[str]) -> Sources:
    out = Sources(folder=folder)
    log("  读取数据源：")

    p = _pick(folder, C.SOURCE_PATTERNS["工作电话"])
    if p:
        _parse_ec(p, out)
    else:
        out.warnings.append("未找到「工作电话」导出文件，手机通时通次将为 0")

    p = _pick(folder, C.SOURCE_PATTERNS["外部电话"])
    if p:
        _parse_ec(p, out)
    else:
        out.warnings.append("未找到「外部电话」导出文件（若当天无外部电话可忽略）")

    p = _pick(folder, C.SOURCE_PATTERNS["座机"])
    if p:
        _parse_tel(p, out)
    else:
        out.warnings.append("未找到「通话记录（座机）」导出文件，座机通时通次将为 0")

    p = _pick(folder, C.SOURCE_PATTERNS["分机变更"])
    if p:
        _parse_ext_change(p, out)
    else:
        out.warnings.append("未找到「座机分机号变更」导出（当天无变更可忽略）")

    p = _pick(folder, C.SOURCE_PATTERNS["考勤"])
    if p:
        _parse_attendance(p, out, names)
    else:
        out.warnings.append("未找到「月度汇总（考勤）」导出，扣减天数将只含停机封号与主场约见")

    p = _pick(folder, C.SOURCE_PATTERNS["约见"])
    if p:
        _parse_meetings(p, out)
    else:
        out.warnings.append("未找到「约见订单」导出，主场约见扣减为 0")

    p = _pick(folder, C.SOURCE_PATTERNS["离职"])
    if p:
        _parse_resign(p, out)
    else:
        out.warnings.append("未找到「离职审批」导出（变动不频繁，可忽略）")

    dates = {d for (_, d) in out.ec} | {t[0] for t in out.tel}
    if out.attendance:
        pass
    if dates:
        out.cutoff = max(dates)
    return out


# ====================================================================== 日历
def workdays_of_month(year: int, month: int,
                      holidays: set[dt.date], makeups: set[dt.date]) -> list[dt.date]:
    days = []
    d = dt.date(year, month, 1)
    while d.month == month:
        if d in makeups:
            days.append(d)
        elif d.weekday() < 5 and d not in holidays:
            days.append(d)
        d += dt.timedelta(days=1)
    return days


def parse_date_list(v: Any) -> set[dt.date]:
    if not v:
        return set()
    out = set()
    for tok in re.split(r"[,，;；\s]+", str(v)):
        d = to_date(tok)
        if d:
            out.add(d)
    return out


# ====================================================================== 计算
@dataclass
class PersonResult:
    person: Person
    phone_time: float = 0.0
    tel_time: float = 0.0
    wx_time: float = 0.0
    total_time: int = 0
    phone_cnt: float = 0.0
    tel_cnt: float = 0.0
    wx_cnt: float = 0.0
    total_cnt: float = 0.0
    std_time: float = 0.0
    std_cnt: float = 0.0
    left_time: float = 0.0
    left_cnt: float = 0.0
    deduct_days: float = 0.0
    warn_time: str = "否"
    gap_time: Any = "-"
    warn_cnt: str = "否"
    gap_cnt: Any = "-"
    progress_time: Any = "-"
    progress_cnt: Any = "-"
    travel_days: float = 0.0
    resign_date: dt.date | None = None
    attend_ok: str = ""
    day_time: float = 0.0
    day_cnt: float = 0.0
    ok_time: str = ""
    ok_cnt: str = ""
    ok_all: str = ""
    # 明细拆解（用于口径校验）
    d_leave: float = 0.0
    d_travel: float = 0.0
    d_outing: float = 0.0
    d_stop: float = 0.0
    d_meeting: float = 0.0
    excluded: bool = False


@dataclass
class Result:
    cutoff: dt.date = None
    month_first: dt.date = None
    total_workdays: int = 0
    elapsed_workdays: int = 0
    people: list[PersonResult] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    src: Sources = None

    @property
    def counting(self) -> list[PersonResult]:
        return [p for p in self.people if p.resign_date is None]


def compute(base: BaseBook, src: Sources) -> Result:
    if not src.cutoff:
        raise RuntimeError("数据源里没有可用的通话记录，无法确定数据截止日")

    cutoff = src.cutoff
    res = Result(cutoff=cutoff, month_first=dt.date(cutoff.year, cutoff.month, 1), src=src)

    holidays = parse_date_list(base.params.get("法定节假日"))
    makeups = parse_date_list(base.params.get("调休上班日"))
    wds = workdays_of_month(cutoff.year, cutoff.month, holidays, makeups)
    res.total_workdays = len(wds)
    res.elapsed_workdays = len([d for d in wds if d <= cutoff])

    if not res.elapsed_workdays:
        raise RuntimeError(f"数据截止日 {cutoff} 不在本月工作日内，请检查考勤日历/节假日设置")

    # ---- 分机号按日期寻址
    def ext_lookup(name: str, d: dt.date) -> str | None:
        base_ext = base.extensions.get(name)
        changes = src.ext_changes.get(name)
        if changes:
            applied = None
            for cd, ce in changes:
                if cd <= d:
                    applied = ce
            if applied is not None:
                return applied
        return base_ext

    # ---- 座机流水：按「日期+分机」归属到人
    tel_by_ext: dict[tuple[dt.date, str], list[float]] = defaultdict(lambda: [0.0, 0.0])
    for d, ext, seat, sec in src.tel:
        if d > cutoff or d.month != cutoff.month:
            continue
        tel_by_ext[(d, ext)][0] += sec
        if sec > 0:
            tel_by_ext[(d, ext)][1] += 1

    # 每人每天的生效分机号
    ext_owner: dict[tuple[dt.date, str], str] = {}
    ext_of: dict[tuple[str, dt.date], str] = {}
    days_in_month = [dt.date(cutoff.year, cutoff.month, i)
                     for i in range(1, cutoff.day + 1)]
    for p in base.people:
        for d in days_in_month:
            e = ext_lookup(p.name, d)
            if e:
                ext_of[(p.name, d)] = e
                ext_owner.setdefault((d, e), p.name)

    tel_by_name: dict[str, list[float]] = defaultdict(lambda: [0.0, 0.0])
    for (d, ext), v in tel_by_ext.items():
        owner = ext_owner.get((d, ext))
        if owner is None:
            # 分机号 ≥10000 或未登记：直接按坐席名归属
            owner = next((seat for dd, ee, seat, ss in src.tel
                          if dd == d and ee == ext and seat), None)
        if owner:
            tel_by_name[owner][0] += v[0]
            tel_by_name[owner][1] += v[1]

    wechat_by_name: dict[str, list[float]] = defaultdict(lambda: [0.0, 0.0])
    wechat_day: dict[tuple[str, dt.date], list[float]] = defaultdict(lambda: [0.0, 0.0])
    for d, n, t, c in base.wechat:
        if d > cutoff or d.month != cutoff.month:
            continue
        wechat_by_name[n][0] += t
        wechat_by_name[n][1] += c
        wechat_day[(n, d)][0] += t
        wechat_day[(n, d)][1] += c

    ec_by_name: dict[str, list[float]] = defaultdict(lambda: [0.0, 0.0])
    for (n, d), v in src.ec.items():
        if d > cutoff or d.month != cutoff.month:
            continue
        ec_by_name[n][0] += v[0]
        ec_by_name[n][1] += v[1]

    tol_r = C.ATTEND_TOLERANCE

    for p in base.people:
        std = C.DAILY_STANDARD.get(p.standard, {"通时": 0, "通次": 0})
        pr = PersonResult(person=p)

        phone_sec, phone_cnt = ec_by_name.get(p.name, [0.0, 0.0])
        tel_sec, tel_cnt = tel_by_name.get(p.name, [0.0, 0.0])
        wx_time, wx_cnt = wechat_by_name.get(p.name, [0.0, 0.0])

        pr.phone_time = phone_sec / 60
        pr.phone_cnt = phone_cnt
        pr.tel_time = tel_sec / 60
        pr.tel_cnt = tel_cnt
        pr.wx_time = wx_time
        pr.wx_cnt = wx_cnt
        pr.total_time = roundup(pr.phone_time + pr.tel_time + pr.wx_time
                                - base.qc_time.get(p.name, 0))
        pr.total_cnt = pr.phone_cnt + pr.tel_cnt + pr.wx_cnt - base.qc_count.get(p.name, 0)

        # 扣减天数
        att = src.attendance.get(p.name)
        if att:
            lv = att["请假明细"]
            leave = sum(v for k, v in lv.items() if k not in C.LEAVE_EXCLUDE)
            leave += lv.get("哺乳假", 0) / 8 - lv.get("哺乳假", 0)
            travel = att["出差"]
            outing = att["外出"] / C.OUTING_HOURS_PER_DAY
            pr.travel_days = travel
        else:
            leave = travel = outing = 0.0
        stop = base.stop_deduct.get(p.name, 0)
        meeting = src.meetings.get(p.name, 0) / C.MEETING_PER_DAY
        pr.d_leave, pr.d_travel, pr.d_outing = leave, travel, outing
        pr.d_stop, pr.d_meeting = stop, meeting
        pr.deduct_days = leave + travel + outing + stop + meeting

        # 标准
        pr.std_time = max(0.0, std["通时"] * res.total_workdays - pr.deduct_days * std["通时"])
        pr.std_cnt = max(0.0, std["通次"] * res.total_workdays - pr.deduct_days * std["通次"])
        pr.left_time = max(0.0, pr.std_time - pr.total_time)
        pr.left_cnt = max(0.0, pr.std_cnt - pr.total_cnt)

        # 进度与预警
        eff_days = res.elapsed_workdays - pr.deduct_days
        due_time = std["通时"] * eff_days
        due_cnt = std["通次"] * eff_days
        gap_t = pr.total_time - due_time
        gap_c = pr.total_cnt - due_cnt
        pr.gap_time = "-" if gap_t > C.WARN_GAP_THRESHOLD else round(gap_t, 2)
        pr.gap_cnt = "-" if gap_c > C.WARN_GAP_THRESHOLD else round(gap_c, 2)
        pr.warn_time = "否" if (pr.travel_days > C.TRAVEL_EXEMPT_DAYS or pr.gap_time == "-") else "是"
        pr.warn_cnt = "否" if (pr.travel_days > C.TRAVEL_EXEMPT_DAYS or pr.gap_cnt == "-") else "是"
        pr.progress_time = round(pr.total_time / pr.std_time, 4) if pr.std_time else "-"
        pr.progress_cnt = round(pr.total_cnt / pr.std_cnt, 4) if pr.std_cnt else "-"

        # 离职（只做提示，不自动剔除，与手工流程保持一致）
        rd = src.resign.get(p.name)
        pr.resign_date = rd if (rd and rd.year == cutoff.year and rd.month == cutoff.month) else None

        # 昨日（截止日）出勤
        e_today = ext_of.get((p.name, cutoff))
        tel_today = tel_by_ext.get((cutoff, e_today), [0.0, 0.0]) \
            if (e_today and ext_owner.get((cutoff, e_today)) == p.name) else [0.0, 0.0]
        wx_today = wechat_day.get((p.name, cutoff), [0.0, 0.0])
        ec_today = src.ec.get((p.name, cutoff), [0.0, 0.0])
        pr.day_time = ec_today[0] / 60 + tel_today[0] / 60 + wx_today[0]
        pr.day_cnt = ec_today[1] + tel_today[1] + wx_today[1]

        if (cutoff, p.name) in base.push_duty or (None, p.name) in base.push_duty:
            pr.attend_ok = "不考核"
        elif p.standard == "新人不考核":
            pr.attend_ok = "不考核"
        elif att:
            punch = att["逐日"].get(cutoff.day, "")
            if any(k in punch for k in ("假", "旷工", "出差", "缺卡", "外出", "未排班")):
                pr.attend_ok = "不考核"
            else:
                pr.attend_ok = "正常考核"
        else:
            pr.attend_ok = "正常考核"

        if pr.attend_ok == "不考核":
            pr.ok_time = pr.ok_cnt = pr.ok_all = ""
        else:
            pr.ok_time = "达标" if pr.day_time >= std["通时"] - tol_r else "不达标"
            pr.ok_cnt = "达标" if pr.day_cnt >= std["通次"] else "不达标"
            pr.ok_all = "达标" if (pr.ok_time == "达标" and pr.ok_cnt == "达标") else "不达标"

        res.people.append(pr)

    res.warnings = list(src.warnings)
    people_names = base.names

    # 离职处理：仅当「最终离职日期落在本月且不晚于数据截止日」才剔除，
    # 且姓名必须在花名册中精确存在（避免同名/带括号备注的人互相误伤）
    drop_resigned = str(base.params.get("剔除已离职", "是")).strip() != "否"
    for pr in res.people:
        rd = src.resign.get(pr.person.name)
        if not rd:
            continue
        if rd.year == cutoff.year and rd.month == cutoff.month:
            if drop_resigned and rd <= cutoff:
                pr.excluded = True
                res.warnings.append(
                    f"{pr.person.area}-{pr.person.group} {pr.person.name} 最终离职日期 {rd}，已从考核名单剔除")
            else:
                res.warnings.append(
                    f"{pr.person.area}-{pr.person.group} {pr.person.name} 本月拟离职（{rd}），仍在考核名单内，请关注")

    for name, had_blank in sorted(src.dirty_names):
        res.warnings.append(
            f"员工名「{name}」在通话记录中带有多余空格/制表符，已清洗后统计"
            f"（原流程会因此漏算该人手机数据）")

    unmatched = [n for n in src.attendance if n not in people_names]
    if unmatched:
        res.warnings.append(f"考勤表中有 {len(unmatched)} 人不在花名册，已忽略")
    no_roster = sorted(n for n in src.ext_changes if n not in people_names)
    if no_roster:
        res.warnings.append(
            f"座机变更审批涉及 {len(no_roster)} 人不在花名册，可能是新人未登记："
            + "、".join(no_roster))
    return res
