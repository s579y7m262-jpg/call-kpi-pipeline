# -*- coding: utf-8 -*-
"""
演示数据回归测试（不依赖 Excel、不联网）。

运行：
    python tests/test_pipeline.py
或：
    pytest tests/ -q
"""
from __future__ import annotations

import datetime as dt
import os
import sys
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "src"))

import config as C          # noqa: E402
import core                 # noqa: E402

DEMO_MONTH = os.path.join(ROOT, "demo", "202611")
DEMO_SRC = os.path.join(DEMO_MONTH, "1118")
DEMO_BOOK = os.path.join(DEMO_MONTH, "通时通次底表-202611.xlsx")


class TestHelpers(unittest.TestCase):
    def test_parse_clock(self):
        self.assertEqual(core.parse_clock("00:03:18"), 198)
        self.assertEqual(core.parse_clock("01:00:00"), 3600)

    def test_parse_cn_duration(self):
        # 座机导出的三种真实写法
        self.assertEqual(core.parse_cn_duration("36秒"), 36)
        self.assertEqual(core.parse_cn_duration("7.0秒"), 7)
        self.assertEqual(core.parse_cn_duration("3分钟5秒"), 185)
        self.assertEqual(core.parse_cn_duration("1小时2分3秒"), 3723)

    def test_roundup(self):
        self.assertEqual(core.roundup(0), 0)
        self.assertEqual(core.roundup(0.1), 1)
        self.assertEqual(core.roundup(80.0), 80)

    def test_judge_standard_rules(self):
        m = dt.date(2026, 11, 1)
        f = core.judge_standard
        # 新人：入职不足 16 天
        self.assertEqual(f("组员", "线谈", "2级律师业务助理", "A区一组", dt.date(2026, 10, 20), m),
                         "新人不考核")
        # 一刷团队 / 一刷职级
        self.assertEqual(f("组员", "线谈", "2级律师业务助理", "C区一刷团队", dt.date(2026, 3, 10), m),
                         "一刷考核标准")
        self.assertEqual(f("组员", "线谈", "一级案件服务顾问", "C区一组", dt.date(2026, 4, 1), m),
                         "一刷考核标准")
        # 管理岗 / 指定组 不考核
        self.assertEqual(f("区域总", "线谈", "3级律师业务助理", "D区一组", dt.date(2024, 1, 1), m),
                         "不考核")
        self.assertEqual(f("组员", "线谈", "2级律师业务助理", "A区民商", dt.date(2026, 2, 9), m),
                         "不考核")
        # 组长 / 主管 / 谈案 → 初级
        self.assertEqual(f("组长", "线谈", "3级律师业务助理", "B区二组", dt.date(2025, 5, 5), m),
                         "初级考核标准")
        self.assertEqual(f("主管", "线谈", "3级律师业务助理", "A区一组", dt.date(2025, 9, 1), m),
                         "初级考核标准")
        self.assertEqual(f("组员", "谈案", "2级律师业务助理", "A区谈案部", dt.date(2026, 4, 1), m),
                         "初级考核标准")
        # 满 107 天 → 三级，否则二级
        self.assertEqual(f("组员", "线谈", "2级律师业务助理", "A区一组", dt.date(2026, 3, 2), m),
                         "三级考核标准")
        self.assertEqual(f("组员", "线谈", "2级律师业务助理", "A区一组", dt.date(2026, 8, 3), m),
                         "二级考核标准")


class TestDemoPipeline(unittest.TestCase):
    """用仓库自带的合成 demo 数据，逐项核对计算结果。"""

    @classmethod
    def setUpClass(cls):
        cls.base = core.load_basebook(DEMO_BOOK)
        cls.src = core.load_sources(DEMO_SRC, cls.base.names)
        cls.res = core.compute(cls.base, cls.src)
        cls.by_name = {p.person.name: p for p in cls.res.people}

    # ---- 基础信息
    def test_dates_and_calendar(self):
        self.assertEqual(self.res.cutoff, dt.date(2026, 11, 17))
        self.assertEqual(self.res.total_workdays, 21)
        self.assertEqual(self.res.elapsed_workdays, 12)

    def test_roster_standard_distribution(self):
        stds = {}
        for p in self.res.people:
            stds[p.person.standard] = stds.get(p.person.standard, 0) + 1
        self.assertEqual(stds.get("三级考核标准"), 9)
        self.assertEqual(stds.get("二级考核标准"), 2)
        self.assertEqual(stds.get("初级考核标准"), 3)
        self.assertEqual(stds.get("一刷考核标准"), 2)
        self.assertEqual(stds.get("新人不考核"), 2)
        self.assertEqual(stds.get("不考核"), 2)

    # ---- 各条口径
    def test_three_channels_sum(self):
        p = self.by_name["陈嘉禾"]
        self.assertGreater(p.phone_time, 0)
        self.assertGreater(p.tel_time, 0)     # 座机（含分机号映射）
        self.assertEqual(p.wx_time, 97)       # 微信来自底表
        total = core.roundup(p.phone_time + p.tel_time + p.wx_time)
        self.assertEqual(p.total_time, total)

    def test_extension_change_takes_effect(self):
        """韩叙 11-10 起分机号 8106 → 8120，座机通时应同时含新旧两个分机。"""
        p = self.by_name["韩叙"]
        self.assertGreater(p.tel_time, 0)
        # 11-10 之前归 8106，之后归 8120；两段都要计到韩叙名下
        src = self.res.src
        early = [s for s in src.tel if s[0] < dt.date(2026, 11, 10) and s[1] == "8106"]
        late = [s for s in src.tel if s[0] >= dt.date(2026, 11, 10) and s[1] == "8120"]
        self.assertTrue(early and late)
        expect = (sum(s[3] for s in early) + sum(s[3] for s in late)) / 60
        self.assertAlmostEqual(p.tel_time, expect, places=2)

    def test_wechat_and_qc(self):
        p = self.by_name["朱墨"]
        self.assertEqual(p.wx_cnt, 0)
        # 质检扣 20 分钟已从总通时中扣除
        raw = p.phone_time + p.tel_time + p.wx_time
        self.assertEqual(p.total_time, core.roundup(raw - 20))

    def test_deduction_leave_travel_outing(self):
        # 周予安：事假 1 天 + 外出 8 小时(=1 天)
        self.assertAlmostEqual(self.by_name["周予安"].deduct_days, 2.0, places=3)
        # 郭一帆：出差 3 天 + 主场约见 2 场(=1 天) = 4
        self.assertAlmostEqual(self.by_name["郭一帆"].deduct_days, 4.0, places=3)
        # 秦朗：出差 15 天
        self.assertAlmostEqual(self.by_name["秦朗"].deduct_days, 15.0, places=3)
        # 朱墨：病假 2 天
        self.assertAlmostEqual(self.by_name["朱墨"].deduct_days, 2.0, places=3)

    def test_standards_and_clamp(self):
        # 陈嘉禾：三级，主场 2 场 → 1 天 → 127*(21-1)=2540 / 30*(21-1)=600
        p = self.by_name["陈嘉禾"]
        self.assertEqual(p.person.standard, "三级考核标准")
        self.assertAlmostEqual(p.std_time, 2540, places=2)
        self.assertAlmostEqual(p.std_cnt, 600, places=2)
        # 周予安：初级 61/10，扣 2 天
        p = self.by_name["周予安"]
        self.assertAlmostEqual(p.std_time, 61 * (21 - 2), places=2)
        self.assertAlmostEqual(p.std_cnt, 10 * (21 - 2), places=2)
        # 秦朗：扣 15 天 → 61*(21-15)=366
        self.assertAlmostEqual(self.by_name["秦朗"].std_time, 366, places=2)

    def test_yishua_standard(self):
        # 一刷：127 / 200
        p = self.by_name["张野"]
        self.assertEqual(p.person.standard, "一刷考核标准")
        self.assertAlmostEqual(p.std_time, 127 * 21, places=2)
        self.assertAlmostEqual(p.std_cnt, 200 * 21, places=2)
        # 施然：一刷 + 停机封号扣 1 天
        p = self.by_name["施然"]
        self.assertAlmostEqual(p.std_time, 127 * 20, places=2)
        self.assertAlmostEqual(p.std_cnt, 200 * 20, places=2)

    def test_warning_and_travel_exemption(self):
        # 林知远：大幅落后 → 预警
        p = self.by_name["林知远"]
        self.assertEqual(p.warn_time, "是")
        self.assertEqual(p.warn_cnt, "是")
        self.assertLess(p.gap_time, -5)
        # 秦朗：出差 15 天 > 14.5 → 不预警
        p = self.by_name["秦朗"]
        self.assertGreater(p.travel_days, C.TRAVEL_EXEMPT_DAYS)
        self.assertEqual(p.warn_time, "否")
        # 陈嘉禾：达标 → 不预警，差额为 "-"
        p = self.by_name["陈嘉禾"]
        self.assertEqual(p.warn_time, "否")
        self.assertEqual(p.gap_time, "-")

    def test_resign_exclusion(self):
        # 黄清和 11-12 离职 → 剔除；秦朗 11-30 离职 → 保留
        self.assertTrue(self.by_name["黄清和"].excluded)
        self.assertFalse(self.by_name["秦朗"].excluded)

    def test_detail_row_count(self):
        rows = [p for p in self.res.people
                if p.person.standard != "不考核" and not p.excluded]
        # 20 - 2 不考核 - 1 离职 = 17
        self.assertEqual(len(rows), 17)

    # ---- 输出文件
    def test_detail_workbook(self):
        import openpyxl
        path = os.path.join(DEMO_MONTH, "输出", "通时通次每日明细-261118.xlsx")
        wb = openpyxl.load_workbook(path, data_only=True)
        self.assertEqual(wb.sheetnames,
                         ["通时通次月度数据", "11月17日出勤", "座机分机号明细", "数据取数规则"])
        ws = wb["通时通次月度数据"]
        names = [ws.cell(r, 3).value for r in range(2, ws.max_row + 1)
                 if ws.cell(r, 3).value]
        self.assertEqual(len(names), 17)
        self.assertIn("陈嘉禾", names)
        self.assertNotIn("黄清和", names)      # 已离职
        self.assertNotIn("沈青禾", names)      # 不考核
        # 陈嘉禾那一行的关键值
        row = next(r for r in range(2, ws.max_row + 1) if ws.cell(r, 3).value == "陈嘉禾")
        self.assertEqual(ws.cell(row, 8).value, 1852)
        self.assertEqual(ws.cell(row, 13).value, 2540)
        self.assertEqual(ws.cell(row, 18).value, "否")


class TestFormulaWorkbook(unittest.TestCase):
    """公式版（已提交的 demo 产物）与明细版逐人逐字段对账。无需 Excel。"""

    def test_formula_matches_detail(self):
        import openpyxl
        fpath = os.path.join(DEMO_MONTH, "输出", "【有公式】通时通次-261118.xlsx")
        dpath = os.path.join(DEMO_MONTH, "输出", "通时通次每日明细-261118.xlsx")
        if not (os.path.exists(fpath) and os.path.exists(dpath)):
            self.skipTest("未生成 demo 公式版")

        f = openpyxl.load_workbook(fpath, data_only=True)
        d = openpyxl.load_workbook(dpath, data_only=True)["通时通次月度数据"]
        core_ws = f["通时通次核对"]

        # 明细列（1-based）：C姓名 H总时 L总次 M通时标准 N通次标准 Q扣减 R通时预警 T通次预警
        detail = {}
        for r in range(2, d.max_row + 1):
            n = d.cell(r, 3).value
            if not n or n == "合计":
                continue
            detail[n] = [d.cell(r, c).value for c in (8, 12, 13, 14, 17, 18, 20)]

        # 核对列：D姓名 I总时 M总次 N通时标准 O通次标准 R扣减 S通时预警 U通次预警
        xl = {}
        for r in range(2, core_ws.max_row + 1):
            n = core_ws.cell(r, 4).value
            if n:
                xl[n] = [core_ws.cell(r, c).value for c in (9, 13, 14, 15, 18, 19, 21)]

        self.assertEqual(len(detail), 17)
        for name, dv in detail.items():
            xv = xl.get(name)
            self.assertIsNotNone(xv, f"核对表缺少 {name}")
            for a, b in zip(dv, xv):
                if isinstance(a, (int, float)) and isinstance(b, (int, float)):
                    self.assertAlmostEqual(float(a), float(b), places=2,
                                           msg=f"{name}: 明细 {dv} vs 公式 {xv}")
                else:
                    self.assertEqual(a, b, f"{name}: 明细 {dv} vs 公式 {xv}")

        # 看板应已重算而非空值
        dash = f["数据看板"]
        self.assertEqual(dash["B3"].value, 20)      # 在册人数
        self.assertGreater(dash["B4"].value, 0)     # 通时预警人数


class TestReproducibleBuild(unittest.TestCase):
    """从零重建 demo，确保合成脚本本身可复现。"""

    def test_rebuild_from_scratch(self):
        import shutil
        import tempfile
        import subprocess

        tmp = tempfile.mkdtemp(prefix="callkpi_test_")
        try:
            # 1) 生成数据源到临时目录（不污染仓库里的 demo）
            src_dir = os.path.join(tmp, "src_data")
            r = subprocess.run([sys.executable, os.path.join(ROOT, "tools", "make_demo_data.py"),
                                "--out", src_dir],
                               cwd=ROOT, capture_output=True, text=True)
            self.assertEqual(r.returncode, 0, r.stderr[-500:])
            self.assertTrue(os.path.exists(src_dir))

            # 2) 用模板建底表到临时目录
            r = subprocess.run([sys.executable, os.path.join(ROOT, "src", "init_basebook.py"),
                                "202611", "--template",
                                os.path.join(ROOT, "templates", "demo_template.xlsx"),
                                "--out", tmp],
                               cwd=ROOT, capture_output=True, text=True)
            self.assertEqual(r.returncode, 0, r.stderr[-500:])
            book = os.path.join(tmp, "通时通次底表-202611.xlsx")
            self.assertTrue(os.path.exists(book))
            base = core.load_basebook(book)
            self.assertEqual(len(base.people), 20)
        finally:
            shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    unittest.main(verbosity=2)
