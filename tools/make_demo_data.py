# -*- coding: utf-8 -*-
"""
生成演示用的 7 个「系统导出」，全部为合成数据。

产物： demo/202611/1118/
  · 工作电话-【联系记录-电话】-全部-....csv        （EC 手机，GB18030）
  · 外部电话-【联系记录-电话】-全部-....csv
  · 通话记录 20261118_1426.csv                       （座机）
  · 示例公司_月度汇总_20261101-20261118.xlsx          （钉钉考勤）
  · 座机分机号新增&变更申请-20261118133005.xlsx
  · 我的订单 - 通时通次约见扣减(2约见扣减1) - 2026-11-18 13_25_00.xlsx
  · 离职审批-20261118143421.xlsx

数据形态与真实导出一致（列名、列序、时长写法「3分5秒」「7.0秒」等），
但姓名、区域、数字均为虚构。
"""
from __future__ import annotations

import calendar
import csv
import datetime as dt
import os
import random
import sys
import uuid

from openpyxl import Workbook

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import demo_seed as S  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "src"))
import config as C  # noqa: E402
from core import judge_standard  # noqa: E402

OUT_DIR = os.path.join(ROOT, "demo", S.YM, "1118")

RNG = random.Random(20261118)


# ============================================================ 工具
def workdays(year: int, month: int, last_day: int) -> list[dt.date]:
    out = []
    for d in range(1, last_day + 1):
        x = dt.date(year, month, d)
        if x.weekday() < 5:
            out.append(x)
    return out


def split_seconds(total: int, n: int) -> list[int]:
    """把 total 秒拆成 n 个正整数通话时长（每个至少 1 秒）。"""
    if n <= 0:
        return []
    total = max(total, n)
    weights = [RNG.uniform(0.4, 1.6) for _ in range(n)]
    s = sum(weights)
    parts = [max(1, int(total * w / s)) for w in weights]
    diff = total - sum(parts)
    i = 0
    while diff != 0:
        j = i % n
        if diff > 0:
            parts[j] += 1; diff -= 1
        elif parts[j] > 1:
            parts[j] -= 1; diff += 1
        i += 1
    return parts


def hms(sec: int) -> str:
    return f"{sec // 3600:02d}:{sec % 3600 // 60:02d}:{sec % 60:02d}"


def cn_duration(sec: int) -> str:
    """「3分5秒」「7.0秒」「36秒」三种写法混用，模拟真实导出。"""
    if sec < 60:
        if RNG.random() < 0.35:
            return f"{sec}.0秒"
        return f"{sec}秒"
    m, s = divmod(sec, 60)
    return f"{m}分钟{s}秒"


def month_days(year: int, month: int) -> list[dt.date]:
    n = calendar.monthrange(year, month)[1]
    return [dt.date(year, month, d) for d in range(1, n + 1)]


# ============================================================ EC 手机
def gen_ec_rows():
    """返回 [(dt, name, sec, cnt, channel)] —— 通道：工作手机 / 外部电话"""
    rows = []
    days = workdays(S.CUTOFF.year, S.CUTOFF.month, S.CUTOFF.day)
    for name, area, group, role, ident, grade, hire in S.ROSTER:
        std_name = judge_standard(role, ident, grade, group, hire, S.MONTH_FIRST)
        std = C.DAILY_STANDARD.get(std_name, {"通时": 0, "通次": 0})
        base_t = std["通时"] if std["通时"] else 30      # 不考核人员也给少量数据
        base_c = std["通次"] if std["通次"] else 6
        f = S.FACTOR.get(name, 0.7)

        for d in days:
            if name == "黄清和" and d > dt.date(2026, 11, 12):
                continue                     # 11-12 离职后不再有数据
            if name == "秦朗" and d < dt.date(2026, 11, 16):
                continue                     # 上旬出差
            # 请假/外出当天产量打 0（简化）
            lv = S.LEAVE.get(name, {})
            if name == "朱墨" and d in (dt.date(2026, 11, 9), dt.date(2026, 11, 10)):
                continue
            if name == "周予安" and d == dt.date(2026, 11, 4):
                continue

            jitter = RNG.uniform(0.88, 1.12)
            minutes = base_t * f * jitter
            n = max(1, round(base_c * f * jitter))
            secs = split_seconds(int(minutes * 60), n)
            for sec in secs:
                rows.append((d, name, sec, 1, "工作手机"))

    # 施然周六加一次班（周末的数据也计入月度累计）
    rows.append((dt.date(2026, 11, 7), "施然", 1800, 1, "工作手机"))
    return rows


def write_ec_csvs():
    ec = gen_ec_rows()
    by_channel = {"工作手机": [], "外部电话": []}
    for d, name, sec, cnt, ch in ec:
        by_channel[ch].append((d, name, sec))

    # 外部电话：给几个人补 1-2 通
    for d, name, sec in [(dt.date(2026, 11, 5), "陈嘉禾", 180),
                         (dt.date(2026, 11, 12), "韩叙", 240),
                         (dt.date(2026, 11, 10), "张野", 300)]:
        by_channel["外部电话"].append((d, name, sec))

    area_group = {r[0]: (r[1], r[2]) for r in S.ROSTER}
    head = ["联系时间", "客户", "工作单位/联系人", "电话号码", "通话时长",
            "通话方式", "员工", "部门"]

    def dump(path, items, channel):
        with open(path, "w", encoding="gb18030", newline="") as f:
            w = csv.writer(f)
            w.writerow(head)
            for i, (d, name, sec) in enumerate(items, 1):
                h = RNG.randint(9, 19); m = RNG.randint(0, 59); s = RNG.randint(0, 59)
                t = dt.datetime(d.year, d.month, d.day, h, m, s)
                area, group = area_group[name]
                phone = "13" + "".join(str(RNG.randint(0, 9)) for _ in range(9))
                way = f"({channel}){'呼出' if RNG.random() < 0.85 else '呼入'}"
                w.writerow([t.strftime("%Y-%m-%d %H:%M:%S"), f"演示客户{i:04d}",
                            "示例单位", phone, hms(sec), way, name, group])

    work = by_channel["工作手机"]
    dump(os.path.join(OUT_DIR, "工作电话-【联系记录-电话】-全部-"
                                f"(2026年11月1日到2026年11月17日)"
                                f"1-30秒,31-60秒,61-120秒,121-180秒,180秒以上.csv"),
         work, "工作手机")
    ext = by_channel["外部电话"]
    dump(os.path.join(OUT_DIR, "外部电话-【联系记录-电话】-全部-"
                                f"(2026年11月1日到2026年11月17日)"
                                f"1-30秒,31-60秒,61-120秒,121-180秒,180秒以上.csv"),
         ext, "外部电话")
    print(f"  工作电话 {len(work)} 条 / 外部电话 {len(ext)} 条")


# ============================================================ 座机
def ext_on(name: str, d: dt.date) -> str | None:
    ext = S.EXT_MAP.get(name)
    for who, eff, old, new in S.EXT_CHANGES:
        if who == name and d >= eff:
            ext = new
    return ext


def write_phone_log():
    head = ["时间", "主叫号码", "被叫号码", "队列", "分机", "坐席", "方向", "接通",
            "省份", "城市", "运营商", "呼叫时长", "振铃时长", "通话时长",
            "队列振铃时长", "队列通话时长", "计费时长(分钟)", "外显号码", "挂断原因",
            "挂断原因代码", "满意度", "媒体号码", "标记", "标记人", "标记时间", "ID"]
    days = workdays(S.CUTOFF.year, S.CUTOFF.month, S.CUTOFF.day)
    rows = []
    for name, ext0 in S.EXT_MAP.items():
        for d in days:
            ext = ext_on(name, d)
            n = RNG.randint(2, 5)
            for _ in range(n):
                sec = RNG.choice([0, RNG.randint(15, 600)])
                h = RNG.randint(9, 19)
                t = dt.datetime(d.year, d.month, d.day, h, RNG.randint(0, 59), RNG.randint(0, 59))
                phone = "138" + "".join(str(RNG.randint(0, 9)) for _ in range(8))
                rows.append([
                    t.strftime("%Y-%m-%d %H:%M:%S"), ext, phone, "", ext, name, "呼出", "是",
                    "示例省", "示例市", "示例运营商", f"{max(sec, 20)}秒", "10秒",
                    cn_duration(sec), "0秒", "0秒", max(1, (sec + 59) // 60), "00000000",
                    "主叫挂断", "NORMAL_CLEARING", None, None, None, None, None,
                    str(uuid.UUID(int=RNG.getrandbits(128))),
                ])
    with open(os.path.join(OUT_DIR, "通话记录 20261118_1426.csv"), "w",
              encoding="gb18030", newline="") as f:
        csv.writer(f).writerows([head] + rows)
    print(f"  座机 {len(rows)} 条")


# ============================================================ 考勤
def write_attendance():
    wb = Workbook()
    ws = wb.active
    ws.title = "月度汇总"
    ws["A1"] = "月度汇总 统计日期：2026-11-01 至 2026-11-18"
    ws["A2"] = "报表生成时间：2026-11-18 13:35"

    heads3 = {1: "姓名", 2: "考勤组", 3: "部门", 4: "工号", 5: "职位", 6: "UserId",
              7: "关联的审批单", 8: "应出勤天数", 9: "实际出勤天数", 10: "出差时长",
              11: "外出时长", 12: "请假", 22: "迟到次数", 23: "迟到时长",
              24: "严重迟到次数", 25: "严重迟到时长", 26: "旷工迟到次数",
              27: "旷工迟到天数", 28: "旷工天数", 29: "早退次数", 30: "早退时长",
              31: "补卡次数", 32: "上班缺卡次数", 33: "下班缺卡次数", 34: "工作日加班",
              35: "休息日加班", 36: "节假日加班", 37: "加班总时长", 38: "考勤结果"}
    for c, v in heads3.items():
        ws.cell(3, c, v)

    # 请假明细分项（第4行）
    sub = {12: "事假(天)", 13: "调休(天)", 14: "病假(天)", 15: "年假(天)", 16: "产假(天)",
           17: "陪产假(天)", 18: "婚假(天)", 19: "丧假(天)", 20: "哺乳假(小时)",
           21: "流产假(天)"}
    for c, v in sub.items():
        ws.cell(4, c, v)

    # 逐日考勤结果列：AL(=38) 起
    day_col = {}
    for d in range(1, 19):
        x = dt.date(S.CUTOFF.year, S.CUTOFF.month, d)
        label = "六" if x.weekday() == 5 else ("日" if x.weekday() == 6 else str(d))
        ws.cell(4, 38 + d - 1, label)
        day_col[d] = 38 + d - 1

    area_group = {r[0]: (r[1], r[2], r[3], r[4], r[5], r[6]) for r in S.ROSTER}

    for r, row in enumerate(S.ROSTER, 5):
        name, area, group, role, ident, grade, hire = row
        lv = S.LEAVE.get(name, {})
        ws.cell(r, 1, name)
        ws.cell(r, 2, "示例固定打卡")
        ws.cell(r, 3, f"{area}区域-行政团队-{group}（示例）")
        ws.cell(r, 5, role)
        ws.cell(r, 6, f"U{10000 + r:05d}")
        ws.cell(r, 8, 13)
        leave_days = sum(lv.get(k, 0) for k in ("事假", "病假", "年假", "产假",
                                                  "陪产假", "婚假", "丧假", "流产假"))
        ws.cell(r, 9, 13 - leave_days)
        ws.cell(r, 10, lv.get("出差", 0))
        ws.cell(r, 11, lv.get("外出小时", 0))
        ws.cell(r, 12, lv.get("事假") or None)   # L 事假(天)
        ws.cell(r, 14, lv.get("病假") or None)   # N 病假(天)

        for d in range(1, 19):
            x = dt.date(S.CUTOFF.year, S.CUTOFF.month, d)
            if x.weekday() >= 5:
                punch = "休息\n(-)"
            else:
                punch = "考勤固定班次:正常\n(09:00,18:00)"
                if name == "秦朗" and lv.get("出差"):
                    punch = "考勤固定班次:出差\n(-)"
                if name == "郭一帆" and d in (16, 17, 18):
                    punch = "考勤固定班次:出差\n(-)"
                if name == "朱墨" and d in (9, 10):
                    punch = "病假09:00到18:00 1天\n(-)"
                if name == "周予安" and d == 4:
                    punch = "事假09:00到18:00 1天\n(-)"
                if name == "周予安" and d == 11:
                    punch = "外出09:00到18:00 8小时\n(09:00,18:00)"
            ws.cell(r, day_col[d], punch)

    path = os.path.join(OUT_DIR, "示例公司_月度汇总_20261101-20261118.xlsx")
    wb.save(path)
    print(f"  考勤 {len(S.ROSTER)} 人")


# ============================================================ 分机变更 / 约见 / 离职
def write_ext_change():
    wb = Workbook(); ws = wb.active; ws.title = "202611101430000571"
    heads = ["序号", "数据id", "审批编号", "标题", "审批状态", "审批结果", "发起时间",
             "完成时间", "耗时(时:分:秒)", "发起人工号", "发起人UserID", "发起人姓名",
             "发起人部门", "历史审批人姓名", "审批记录", "当前处理人姓名", "座机号变更人",
             "变更日期（安装座机时间或更换时间）", "变更前分机号（前4位即可）",
             "变更后分机号（前4位即可）", "新增/变更", "备注", "附件上传",
             "评论附件汇总", "所有附件汇总"]
    ws.append(heads)
    for i, (name, eff, old, new) in enumerate(S.EXT_CHANGES, 1):
        ws.append([i, f"demo{i}", f"DEMO2026111800{i}", f"{name}提交的座机分机号变更申请",
                   "完成", "同意", f"{eff} 16:30:00", f"{eff} 18:00:00", "1:30:00",
                   "U00001", "U00001", name, "示例区域-示例组", "示例审批人",
                   "示例审批记录", "", name, dt.datetime(eff.year, eff.month, eff.day),
                   old, new, "变更", "", "0个附件", "", ""])
    ws.column_dimensions["Q"].width = 12
    wb.save(os.path.join(OUT_DIR, "座机分机号新增&变更申请-20261118133005.xlsx"))
    print(f"  分机变更 {len(S.EXT_CHANGES)} 条")


def write_orders():
    wb = Workbook(); ws = wb.active; ws.title = "订单导出明细"
    base = ["案件名称", "案件编号", "合同甲方", "身份证/税号", "签约主体", "款项周期",
            "业务类型", "详细民商业务类型", "详细金融业务类型", "详细医疗业务类型",
            "合同总金额", "支微调令金额", "执行程序金额", "支付金额", "委托方数量",
            "是否集体案件", "成交时间", "分配状态", "是否属于续约合同", "分配备注",
            "是否合作成案", "合作对象1", "合作对象2", "邀约人", "参与案件律师",
            "律师参与程度", "差旅费金额", "支付人", "费用支付时间", "提交差旅费认款时间",
            "约见类型", "约见时间", "约见地点", "是否合作约见", "约见归属人1",
            "约见归属人1个数", "约见归属人2", "约见归属人2个数", "主谈人员"]
    ws.append(base)
    i = 0
    for name, cnt in S.MEETINGS:
        for _ in range(cnt):
            i += 1
            row = [None] * 39
            row[0] = f"演示案件{i:03d}"; row[1] = f"DEMO2611{i:03d}"
            row[6] = "民商"; row[16] = dt.date(2026, 11, min(10 + i, 16))
            row[37] = ""; row[38] = name
            ws.append(row)
    wb.save(os.path.join(OUT_DIR,
                         "我的订单 - 通时通次约见扣减(2约见扣减1) - 2026-11-18 13_25_00.xlsx"))
    print(f"  约见订单 {i} 条")


def write_resign():
    wb = Workbook(); ws = wb.active; ws.title = "20261118143421"
    heads = ["序号", "数据id", "审批编号", "标题", "审批状态", "审批结果", "发起时间",
             "完成时间", "耗时(时:分:秒)", "发起人工号", "发起人UserID", "发起人姓名",
             "发起人部门", "历史审批人姓名", "审批记录", "当前处理人姓名", "入职日期",
             "实际申请人", "身份证姓名", "证件号码", "最后工作日", "离职原因",
             "离职原因备注", "职位", "岗位属性", "工作交接清单", "是否有EC系统权限",
             "是否归还办公设备", "办公设备未归还原因", "电梯卡是否归还",
             "电梯卡未归还原因", "电梯卡是否确认已归还", "未归还门禁卡是否为宝钢",
             "未归还门禁卡颜色", "打印机卡是否发放", "打印机卡是否确认已归还",
             "最终离职日期"]
    ws.append(heads)
    for i, (name, eff) in enumerate(S.RESIGN, 1):
        row = [None] * 37
        row[0] = i; row[1] = f"demo-r{i}"; row[2] = f"DEMO20261118{i:03d}"
        row[3] = f"{name}提交的离职审批"; row[4] = "完成" if eff <= S.CUTOFF else "审批中"
        row[5] = "同意" if eff <= S.CUTOFF else ""
        row[11] = name; row[17] = name; row[18] = name; row[19] = "110101199001010000"
        row[20] = eff; row[21] = "个人原因"; row[23] = "组员"; row[24] = "业务岗"
        row[36] = eff
        ws.append(row)
    wb.save(os.path.join(OUT_DIR, "离职审批-20261118143421.xlsx"))
    print(f"  离职审批 {len(S.RESIGN)} 条")


def main() -> None:
    global OUT_DIR
    argv = sys.argv[1:]
    if "--out" in argv and argv.index("--out") + 1 < len(argv):
        OUT_DIR = os.path.abspath(argv[argv.index("--out") + 1])
    os.makedirs(OUT_DIR, exist_ok=True)
    print("生成演示数据源 ->", OUT_DIR)
    write_ec_csvs()
    write_phone_log()
    write_attendance()
    write_ext_change()
    write_orders()
    write_resign()
    print("完成。")


if __name__ == "__main__":
    main()
