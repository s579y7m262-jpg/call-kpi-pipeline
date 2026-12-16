# -*- coding: utf-8 -*-
"""
生成「演示用公式模板」templates/demo_template.xlsx。

这个模板不是公司真实模板（真实模板含业务数据，不入库），而是按同样的
sheet 结构 + 同样的计算公式搭出来的最小版本，目的有两个：

  1. 让 `src/init_basebook.py` 能据此建出一份演示底表；
  2. 让 `writer_formula.py` 能据此重算，产出「有公式版」。

真实使用时：把你自己的【有公式】工作簿放进 templates/ 即可，列布局
（核对表 A..AH + AI..AV 参数区、每日通时/通次/出勤）与本文件一致。
"""
from __future__ import annotations

import calendar
import datetime as dt
import os
import sys

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as col

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import demo_seed as S  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "templates", "demo_template.xlsx")

HEAD_FILL = PatternFill("solid", fgColor="1F4E79")
HEAD_FONT = Font(color="FFFFFF", bold=True, size=10)
SUB_FILL = PatternFill("solid", fgColor="DDEBF7")
BORDER_COLOR = "BFBFBF"

DZ = "'座机（时间、分机和坐席记得分类）'"
K = "通时通次核对"


def header(ws, row: int, values: list, widths: list | None = None):
    for i, v in enumerate(values, 1):
        c = ws.cell(row, i, v)
        c.fill = HEAD_FILL
        c.font = HEAD_FONT
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    if widths:
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[col(i)].width = w


# ============================================================ 各 sheet 构建
def build_roster(wb):
    ws = wb.create_sheet("人员名单")
    header(ws, 1, ["坐席", "区域", "小组", "姓名", "角色", "身份", "入职日期", "职级"],
           [10, 8, 14, 10, 10, 8, 12, 20])
    for r, (name, area, group, role, ident, grade, hire) in enumerate(S.ROSTER, 2):
        ws.cell(r, 1, name); ws.cell(r, 2, area); ws.cell(r, 3, group)
        ws.cell(r, 4, name); ws.cell(r, 5, role); ws.cell(r, 6, ident)
        ws.cell(r, 7, hire).number_format = "yyyy-mm-dd"
        ws.cell(r, 8, grade)
    ws.freeze_panes = "A2"


def build_wechat(wb):
    ws = wb.create_sheet("微信")
    ws.cell(1, 3, "钉钉在线登记表（演示数据）——只计微信语音通话，直播只计主讲人")
    header(ws, 2, [None, "补", "日期（只写年月日）", "区域", "姓名（不用写组）",
                   "微信通时（分钟）", "微信通次", "备注"], None)
    area_of = {r[0]: r[1] for r in S.ROSTER}
    for r, (d, name, mins, cnt) in enumerate(S.WECHAT, 3):
        ws.cell(r, 3, d).number_format = "yyyy-mm-dd"
        ws.cell(r, 4, area_of.get(name, ""))
        ws.cell(r, 5, name)
        ws.cell(r, 6, mins)
        ws.cell(r, 7, cnt)
    ws.freeze_panes = "A3"


def build_deduct(wb):
    ws = wb.create_sheet("扣减")
    header(ws, 1, ["停机封号", "扣减天数", None, "主谈人员", "扣减天数", None, None,
                   "当日本地推", "标记"], None)
    r = 2
    for name, v in S.STOP_DEDUCT:
        ws.cell(r, 1, name); ws.cell(r, 2, v); r += 1
    # 本地推：只写数据截止日当天的值班名单
    ws.cell(2, 8, S.PUSH_DUTY[0]); ws.cell(2, 9, 1)
    ws.cell(31, 8, "新人不考核")
    r = 32
    for row in S.ROSTER:
        name, area, group, role, ident, grade, hire = row
        # 新人：入职不足 16 天（按 demo 规则：10 月 20 日及以后入职）
        if hire >= dt.date(2026, 10, 20):
            ws.cell(r, 8, name); ws.cell(r, 9, 1); r += 1
    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["D"].width = 12
    ws.column_dimensions["H"].width = 14


def build_ext(wb):
    ws = wb.create_sheet("座机分机号")
    header(ws, 1, ["区域", "小组", "姓名", "2026-11-01"], [8, 14, 10, 14])
    ws.cell(1, 4).number_format = "yyyy-mm-dd"
    area_of = {r[0]: (r[1], r[2]) for r in S.ROSTER}
    r = 2
    for name, ext in S.EXT_MAP.items():
        area, group = area_of[name]
        ws.cell(r, 1, area); ws.cell(r, 2, group); ws.cell(r, 3, name)
        ws.cell(r, 4, ext)
        r += 1


def build_qc(wb):
    ws = wb.create_sheet("质检")
    header(ws, 1, [None, "姓名", None, None, None, "扣除通时", "扣除通次"], None)
    for r, (name, t, c) in enumerate(S.QC, 2):
        ws.cell(r, 2, name); ws.cell(r, 6, t); ws.cell(r, 7, c)


def build_ec(wb):
    ws = wb.create_sheet("EC")
    header(ws, 1, ["日期", "区域", "小时", "坐席", "联系电话", "总通时（秒）", "总通次",
                   "联系时间", "客户", "工作单位/联系人", "电话号码", "通话时长",
                   "通话方式", "员工", "部门"], None)
    ws.freeze_panes = "A2"


def build_phone_log(wb):
    ws = wb.create_sheet("座机（时间、分机和坐席记得分类）")
    header(ws, 1, ["日期", "区域", "小时", "坐席", "联系电话", "总通时（秒）", "总通次",
                   "时间", "主叫号码", "被叫号码", "队列", "分机", "坐席", "方向", "接通"],
           None)
    ws.freeze_panes = "A2"


def build_attendance(wb):
    ws = wb.create_sheet("考勤")
    h = ["姓名", "请假", "出差", "外出", "停机封号", "谈案主场扣减", "扣减总和",
         "前一天是否正常出勤", "姓名", "考勤组", "部门", "工号", "职位", "UserId",
         "关联的审批单", "应出勤天数", "实际出勤天数", "出差时长", "外出时长",
         "事假(天)", "调休(天)", "病假(天)", "年假(天)", "产假(天)", "陪产假(天)",
         "婚假(天)", "丧假(天)", "哺乳假(小时)", "流产假(天)", "考勤结果"]
    header(ws, 1, h, None)


def build_resign(wb):
    ws = wb.create_sheet("离职")
    h = ["姓名", "序号", "数据id", "审批编号", "标题", "审批状态", "审批结果", "发起时间",
         "完成时间", "耗时(时:分:秒)", "发起人工号", "发起人UserID", "发起人姓名",
         "发起人部门", "历史审批人姓名", "审批记录", "当前处理人姓名", "入职日期",
         "实际申请人", "身份证姓名", "证件号码", "最后工作日", "离职原因", "离职原因备注",
         "职位", "岗位属性", "工作交接清单", "是否有EC系统权限", "是否归还办公设备",
         "办公设备未归还原因", "电梯卡是否归还", "电梯卡未归还原因", "电梯卡是否确认已归还",
         "未归还门禁卡是否为宝钢", "未归还门禁卡颜色", "打印机卡是否发放",
         "打印机卡是否确认已归还", "最终离职日期"]
    header(ws, 1, h, None)


def build_core(wb):
    """通时通次核对：A..AH 数据列 + AI..AV 参数区"""
    ws = wb.create_sheet(K)
    heads = ["行政/民商", "区域", "小组", "姓名", "考核标准", "手机通时", "座机通时",
             "微信通时", "总通时", "手机通次", "座机通次", "微信通次", "总通次",
             "通时标准", "通次标准", "通时剩余", "通次剩余", "扣减天数",
             "通时是否预警", "通时差额", "通次是否预警", "通次差额",
             "通时达成进度", "通次达成进度", "质检扣除通时", "质检扣除通次", "离职",
             "出差天数", "时间进度", "通时应完成", "通次应完成", None, "考勤日历", None]
    header(ws, 1, heads, None)

    f = {
        1: '=IFERROR(IF((IFERROR(IFERROR(FIND("民商",C2,1),FIND("刑事",C2,1)),FIND("评估",C2,1)))>0,"非行政","行政"),"行政")',
        6: '=SUMIFS(EC!F:F,EC!D:D,通时通次核对!D2)/60',
        7: f'=SUMIFS({DZ}!F:F,{DZ}!D:D,通时通次核对!D2)/60',
        8: '=SUMIFS(微信!F:F,微信!E:E,通时通次核对!D2)',
        9: '=ROUNDUP((SUM(F2:H2)-Y2),0)',
        10: '=SUMIFS(EC!G:G,EC!D:D,通时通次核对!D2)',
        11: f'=SUMIFS({DZ}!G:G,{DZ}!D:D,通时通次核对!D2)',
        12: '=SUMIFS(微信!G:G,微信!E:E,通时通次核对!D2)',
        13: '=SUM(J2:L2)-Z2',
        14: '=IFERROR(MAX(0,VLOOKUP($E2,$AJ$3:$AV$8,12,0)-$R2*IF($E2="一刷考核标准",$AK$23,VLOOKUP($E2,$AJ$16:$AK$19,2,0))),0)',
        15: '=IFERROR(MAX(0,VLOOKUP($E2,$AJ$9:$AV$13,12,0)-$R2*IF($E2="一刷考核标准",$AK$24,VLOOKUP($E2,$AJ$20:$AK$22,2,0))),0)',
        16: '=IF((N2-I2)<0,0,(N2-I2))',
        17: '=IF((O2-M2)<0,0,O2-M2)',
        18: '=IFERROR(VLOOKUP(D2,考勤!A:G,7,0),0)',
        19: '=IFERROR(IF(AB2>14.5,"否",IF(T2="-","否","是")),"-")',
        20: '=IFERROR(IF((I2-AD2)>-5,"-",(I2-AD2)),"-")',
        21: '=IFERROR(IF(AB2>14.5,"否",IF(V2="-","否","是")),"-")',
        22: '=IFERROR(IF((M2-AE2)>-5,"-",(M2-AE2)),"-")',
        23: '=IFERROR(I2/N2,"-")',
        24: '=IFERROR(M2/O2,"-")',
        25: '=SUMIF(质检!B:B,通时通次核对!D2,质检!F:F)',
        26: '=SUMIF(质检!B:B,通时通次核对!D2,质检!G:G)',
        27: '=IFERROR(VLOOKUP(D2,离职!$A:$AL,38,0),"")',
        28: '=IFERROR(VLOOKUP(D2,考勤!A:C,3,0),0)',
        29: '=(SUMIFS($AG:$AG,$AF:$AF,"<="&$AL$1)-R2)/(SUM($AG:$AG)-R2)',
        30: '=IFERROR(IF($E2="一刷考核标准",$AK$23,VLOOKUP($E2,$AJ$17:$AK$19,2,0))*(SUMIFS($AG:$AG,$AF:$AF,"<="&$AL$1)-R2),0)',
        31: '=IFERROR(IF($E2="一刷考核标准",$AK$24,VLOOKUP($E2,$AJ$20:$AK$22,2,0))*(SUMIFS($AG:$AG,$AF:$AF,"<="&$AL$1)-R2),0)',
        34: '=IF(OR(S2="是",U2="是"),"预警","")',
    }
    for c, formula in f.items():
        ws.cell(2, c, formula)

    # ---- 参数区 AI..AV
    ws.cell(1, 37, "数据截止日")
    ws.cell(1, 38, S.CUTOFF).number_format = "yyyy-mm-dd"
    ws.cell(3, 35, "月标准")
    ws.cell(3, 36, "通时")
    for i in range(12):
        ws.cell(3, 37 + i, f"{i + 1}月")
    ws.cell(4, 36, "工作日")
    year = S.CUTOFF.year
    for i in range(12):
        ndays = calendar.monthrange(year, i + 1)[1]
        wd = sum(1 for d in range(1, ndays + 1)
                 if dt.date(year, i + 1, d).weekday() < 5)
        ws.cell(4, 37 + i, wd)
    for r, name, ref in ((5, "三级考核标准", "$AK$17"), (6, "二级考核标准", "$AK$18"),
                         (7, "初级考核标准", "$AK$19"), (8, "一刷考核标准", "$AK$23")):
        ws.cell(r, 36, name)
        for i in range(12):
            c = col(37 + i)
            ws.cell(r, 37 + i, f"={c}4*{ref}")
    ws.cell(9, 36, "通次")
    for i in range(12):
        ws.cell(9, 37 + i, f"{i + 1}月")
    for r, name, ref in ((10, "三级考核标准", "$AK$20"), (11, "二级考核标准", "$AK$21"),
                         (12, "初级考核标准", "$AK$22"), (13, "一刷考核标准", "$AK$24")):
        ws.cell(r, 36, name)
        for i in range(12):
            c = col(37 + i)
            ws.cell(r, 37 + i, f"={c}4*{ref}")

    ws.cell(15, 35, "日均")
    ws.cell(16, 36, "通时"); ws.cell(16, 37, "每个月"); ws.cell(16, 38, "通时/日")
    for r, name, v in ((17, "三级考核标准", 127), (18, "二级考核标准", 95),
                       (19, "初级考核标准", 61)):
        ws.cell(r, 36, name); ws.cell(r, 37, v); ws.cell(r, 38, "通时/日")
    for r, name, v in ((20, "三级考核标准", 30), (21, "二级考核标准", 20),
                       (22, "初级考核标准", 10)):
        ws.cell(r, 36, name); ws.cell(r, 37, v); ws.cell(r, 38, "通次/日")
    ws.cell(23, 36, "一刷考核标准"); ws.cell(23, 37, 127); ws.cell(23, 38, "通时/日")
    ws.cell(24, 36, "一刷考核标准"); ws.cell(24, 37, 200); ws.cell(24, 38, "通次/日")

    # 列宽
    ws.column_dimensions["A"].width = 9
    ws.column_dimensions["B"].width = 8
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 10
    ws.column_dimensions["E"].width = 14
    ws.freeze_panes = "F2"


def build_daily(wb, name: str, kind: str):
    """每日通时 / 每日通次"""
    ws = wb.create_sheet(name)
    days = [dt.date(S.CUTOFF.year, S.CUTOFF.month, d)
            for d in range(1, calendar.monthrange(S.CUTOFF.year, S.CUTOFF.month)[1] + 1)]
    heads = ["辅助列", "取数日", "区域", "小组", "姓名", "考核标准", "每日通时标准" if kind == "t" else "每日通次标准"] \
            + [d.strftime("%Y-%m-%d") for d in days]
    header(ws, 1, heads, [8, 12, 8, 14, 10, 14, 14] + [11] * len(days))
    ws.cell(1, 2, S.CUTOFF).number_format = "yyyy-mm-dd"
    for i in range(len(days)):
        ws.cell(1, 8 + i).value = days[i]
        ws.cell(1, 8 + i).number_format = "yyyy-mm-dd"

    ws.cell(2, 1, "=ROW()")
    ws.cell(2, 2, "=HLOOKUP($B$1,H:AK,A2,0)")
    if kind == "t":
        ws.cell(2, 7, '=IFERROR(VLOOKUP(F2,通时通次核对!$AJ$16:$AK$19,2,0),0)')
    else:
        ws.cell(2, 7, '=IFERROR(VLOOKUP(F2,通时通次核对!$AJ$20:$AK$22,2,0),0)')

    if kind == "t":
        base = ('=SUMIFS(EC!$F:$F,EC!$D:$D,{sheet}!$E2,EC!$A:$A,{sheet}!{c}$1)/60'
                '+SUMIFS({dz}!$F:$F,{dz}!$D:$D,{sheet}!$E2,{dz}!$A:$A,{sheet}!{c}$1)/60'
                '+SUMIFS(微信!$F:$F,微信!$E:$E,{sheet}!$E2,微信!$C:$C,{sheet}!{c}$1)')
    else:
        base = ('=SUMIFS(EC!$G:$G,EC!$D:$D,{sheet}!$E2,EC!$A:$A,{sheet}!{c}$1)'
                '+SUMIFS({dz}!$G:$G,{dz}!$D:$D,{sheet}!$E2,{dz}!$A:$A,{sheet}!{c}$1)'
                '+SUMIFS(微信!$G:$G,微信!$E:$E,{sheet}!$E2,微信!$C:$C,{sheet}!{c}$1)')
    for i in range(8, 8 + len(days)):
        c = col(i)
        ws.cell(2, i, base.format(sheet=name, dz=DZ, c=c))
    ws.freeze_panes = "F2"


def build_attend(wb):
    ws = wb.create_sheet("每日出勤")
    heads = ["区域", "小组", "姓名", "考核标准", "每日通时标准", "每日通次标准",
             "昨日通时", "昨日通次", "是否正常出勤正常考核", "通时是否达标",
             "通次是否达标", "整体是否达标", "月度是否预警", "删除离职人"]
    header(ws, 1, heads, [10, 16, 10, 15, 12, 12, 10, 10, 20, 12, 12, 12, 12, 12])
    ws.cell(1, 19, S.CUTOFF).number_format = "yyyy-mm-dd"
    f = {
        1: '=IFERROR(INDEX(通时通次核对!$B:$B,MATCH($C2,通时通次核对!$D:$D,0)),"")',
        2: '=IFERROR(INDEX(通时通次核对!$C:$C,MATCH($C2,通时通次核对!$D:$D,0)),"")',
        4: '=IFERROR(INDEX(通时通次核对!$E:$E,MATCH($C2,通时通次核对!$D:$D,0)),"")',
        5: '=IFERROR(VLOOKUP(D2,通时通次核对!$AJ$16:$AK$19,2,0),0)',
        6: '=IFERROR(VLOOKUP(D2,通时通次核对!$AJ$20:$AK$22,2,0),0)',
        7: '=IFERROR(INDEX(每日通时!$B:$B,MATCH($C2,每日通时!$E:$E,0)),0)',
        8: '=IFERROR(INDEX(每日通次!$B:$B,MATCH($C2,每日通次!$E:$E,0)),0)',
        9: '=IFERROR(IF(VLOOKUP($C2,扣减!$H:$I,2,0)=1,"不考核",VLOOKUP($C2,考勤!$A:$H,8,0)),"正常考核")',
        10: '=IF($I2="不考核","",IF(AND($G2<($E2-0.5),$I2="正常考核"),"不达标","达标"))',
        11: '=IF($I2="不考核","",IF(AND($H2<$F2,$I2="正常考核"),"不达标","达标"))',
        12: '=IF($I2="不考核","",IF(AND(OR($G2<($E2-0.5),$H2<$F2),$I2="正常考核"),"不达标","达标"))',
        13: '=IFERROR(INDEX(通时通次核对!$AH:$AH,MATCH($C2,通时通次核对!$D:$D,0)),"")',
    }
    for c, formula in f.items():
        ws.cell(2, c, formula)
    ws.freeze_panes = "D2"


def build_dashboard(wb):
    ws = wb.create_sheet("数据看板")
    ws.cell(1, 1, "通时通次日报（演示模板）").font = Font(bold=True, size=14, color="1F4E79")
    ws.cell(3, 1, "在册人数");        ws.cell(3, 2, "=COUNTA(通时通次核对!D2:D500)")
    ws.cell(4, 1, "通时预警人数");    ws.cell(4, 2, '=COUNTIF(通时通次核对!S:S,"是")')
    ws.cell(5, 1, "通次预警人数");    ws.cell(5, 2, '=COUNTIF(通时通次核对!U:U,"是")')
    ws.cell(6, 1, "人均总通时");      ws.cell(6, 2, '=IFERROR(AVERAGE(通时通次核对!I2:I500),0)')
    ws.cell(7, 1, "人均总通次");      ws.cell(7, 2, '=IFERROR(AVERAGE(通时通次核对!M2:M500),0)')
    ws.cell(5, 15, "数据截止")
    ws.column_dimensions["A"].width = 16


# ============================================================ 入口
def main() -> None:
    wb = Workbook()
    wb.remove(wb.active)
    build_dashboard(wb)
    build_roster(wb)
    build_core(wb)
    build_daily(wb, "每日通时", "t")
    build_daily(wb, "每日通次", "c")
    build_attend(wb)
    build_deduct(wb)
    build_attendance(wb)
    build_resign(wb)
    build_ec(wb)
    build_phone_log(wb)
    build_wechat(wb)
    build_ext(wb)
    build_qc(wb)

    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    wb.save(OUT)
    print("已生成演示模板：", OUT)


if __name__ == "__main__":
    main()
