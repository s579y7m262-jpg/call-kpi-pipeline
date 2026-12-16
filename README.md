# 通时通次考核流水线 · call-kpi-pipeline

> 7 个系统导出 → 一张能直接发业务的考核明细 + 一张能点开公式自查的看板表。
> 把「只活在 Excel 公式里的口径」，变成可复算、可测试、可交接的工程。

<p>
<img alt="Python" src="https://img.shields.io/badge/Python-3.11%2B-3776AB?logo=python&logoColor=white">
<img alt="openpyxl" src="https://img.shields.io/badge/openpyxl-3.1-217346?logo=microsoftexcel&logoColor=white">
<img alt="Excel" src="https://img.shields.io/badge/Excel%20COM-可选-D83B01?logo=microsoftexcel&logoColor=white">
<img alt="tests" src="https://img.shields.io/badge/tests-18%20passed-brightgreen">
<img alt="license" src="https://img.shields.io/badge/license-MIT-blue">
</p>

---

## English summary

A tele-sales / case-intake team is measured every month by two call metrics — **talk time (minutes)** and
**call count** — aggregated from three channels (mobile softphone, desk phone, WeChat voice) and adjusted by
attendance deductions. The rules existed only inside a large formula workbook, pasted by hand every day from
seven system exports; nothing was documented, and formula drag-errors were invisible.

This repo turns that into a small, testable pipeline:

- **One definition, written down** — `docs/01-口径说明.md`: how each metric is sourced, derived, capped and flagged.
- **A pure-Python engine** that recomputes everything from the raw exports (`src/core.py`), independent of Excel.
- **Two outputs per day**: a value-only workbook for the sales floor, and a recalculated formula workbook
  (dashboard, pivots, drill-down formulas preserved) written through Excel COM.
- **A synthetic demo + 17 regression tests** so anyone can run it without any real data.
- All names, regions and numbers are **fictional** (`A/B/C/D 区`, made-up given names). No raw data is included.

During extraction the audit surfaced four classes of silent defects in the legacy workbook
(formula drift after row insertion, a desk-phone count column pointing at the wrong sheet, a name carrying
invisible tab characters, and two unparsed duration formats). They are fixed in code and documented in
`docs/04-数据质量审计.md`.

---

## 一句话

**口径不是写出来的，是算出来的——所以两条路都要能算出同一个数。**

| | 数字 |
|---|---|
| 每日数据源 | 7 个系统导出（EC 工作手机 / 外部电话 / 座机 / 钉钉考勤 / 分机变更 / 约见订单 / 离职审批）+ 3 类手工底表 |
| 明细表字段 | 21 列 × 逐人，含 4 列判定结论 |
| 双引擎对账 | 明细版 17 人 vs 公式版 20 行，逐字段 **0 差异** |
| 自动修复的历史缺陷 | **4 类**（公式错位 26 人 / 座机通次 4 人 / 姓名脏数据 1 人 / 时长写法 2 种） |
| 人工操作 | 放好文件 → 双击 `.bat` → 2–3 分钟出两个文件 |

---

## 它解决什么问题

**原来的流程**：每月一张 `【有公式】` 大表。每天把 7 类导出依次贴进 7 个 sheet，8 个计算 sheet 自动联动，看板、排行榜、核对表都在同一本里。
听起来自动化了，实际有三个隐患：

1. **口径只存在于公式里**——哪一列是粘贴的、哪一列是算的、哪一列不能动，只有原作者知道。换个人接手，只能靠“别动这里有公式”的口口相传。
2. **公式会随插行慢慢漂**——每月加新人、删离职，整列填充的相对引用会错位。表面上仍算得出数，实际取错了列（审计时发现 26 人的考核标准被算成了别的月份/别的口径）。
3. **脏数据没有防线**——导出里员工名多两个 Tab，匹配不上，那个人的手机数据就静静变成 0，没人会喊。

**这个项目的做法**：口径写成文档 → 用 Python 独立实现一遍 → 再用同一份结果去驱动公式版 → 两边对账。任何一边出错，另一边的数字会对不上。

---

## 流水线

```mermaid
flowchart LR
    S1[工作电话 CSV] --> L[core.load_sources<br/>解析 · 清洗 · 归属]
    S2[外部电话 CSV] --> L
    S3[座机流水 CSV] --> L
    S4[钉钉考勤 xlsx] --> L
    S5[分机变更 xlsx] --> L
    S6[约见订单 xlsx] --> L
    S7[离职审批 xlsx] --> L
    B[月度底表 xlsx<br/>微信 · 停机/本地推 · 分机号 · 质检] --> C
    L --> C[core.compute<br/>三路汇总 → 标准 → 扣减 → 预警]
    C --> W1[writer.write_detail<br/>明细版：纯数值 + 合计 + 筛选]
    C --> W2[writer_formula<br/>写入模板 → Excel 重算]
    W1 --> O1[通时通次每日明细-yymmdd.xlsx<br/>发业务]
    W2 --> O2[【有公式】通时通次-mdd.xlsx<br/>看板 / 排行榜 / 公式自查]
```

---

## 目录结构

```
call-kpi-pipeline/
├── README.md
├── LICENSE
├── requirements.txt
├── docs/
│   ├── 01-口径说明.md          指标定义、取数、标准判定、扣减、预警（核心文档）
│   ├── 02-架构与实现.md        模块职责、关键实现、踩过的坑
│   ├── 03-使用说明.md          每月初 / 每天的操作 SOP
│   ├── 04-数据质量审计.md      在原流程里查出的 4 类缺陷及修复
│   └── 05-脱敏说明.md          哪些被替换了、怎么换回你自己的环境
├── src/
│   ├── config.py               全部口径常量与组织规则（唯一需要改的地方）
│   ├── core.py                 解析数据源 / 计算引擎（纯 Python，不依赖 Excel）
│   ├── writer.py               明细版 xlsx 输出
│   ├── writer_formula.py       公式版 xlsx 输出（COM 调用 Excel 重算）
│   ├── init_basebook.py        每月初从模板建「月度底表」
│   └── run.py                  每日入口：一条命令出两个文件
├── tools/
│   ├── demo_seed.py            合成的演示种子（20 人 / 4 个区域 / 6 种标准）
│   ├── make_demo_template.py   生成演示用的公式模板
│   ├── make_demo_data.py       生成 7 个合成导出
│   └── build_demo.py           一键重建 demo
├── tests/
│   └── test_pipeline.py        18 个回归用例
├── scripts/
│   └── update_data.bat         双击入口（Windows / GBK 编码）
├── templates/
│   └── demo_template.xlsx      演示模板（真实使用时换成你自己的【有公式】工作簿）
└── demo/
    └── 202611/
        ├── 通时通次底表-202611.xlsx
        ├── 1118/               7 个合成导出
        └── 输出/               跑出来的明细版 + 公式版
```

---

## 快速开始（不需要任何真实数据）

```bash
pip install -r requirements.txt

# 一条命令重建全部 demo：模板 → 合成导出 → 底表 → 明细版 → 公式版
python tools/build_demo.py

# 只跑到明细版（不需要 Excel）
python tools/build_demo.py --no-formula

# 回归测试（纯 Python，~2 秒）
python tests/test_pipeline.py
```

产物在 `demo/202611/输出/`：

| 文件 | 说明 |
|---|---|
| `通时通次每日明细-261118.xlsx` | 4 个 sheet：月度数据（17 人）/ 当日出勤 / 分机号明细 / 取数规则 |
| `【有公式】通时通次-261118.xlsx` | 14 个 sheet，核对表带公式，看板自动重算 |

> 公式版需要 Windows + 已安装的 Excel（通过 COM 自动化重算）。其他平台加 `--no-formula` 只出明细版即可。

### 看一眼 demo 结果

20 人花名册覆盖 6 种考核标准；剔除「不考核」2 人、本月离职 1 人后，**17 人**进入明细表；通时预警 8 人、通次预警 8 人。

| 姓名 | 标准 | 总通时 | 通时标准 | 扣减 | 通时预警 | 通时差额 | 一句话 |
|---|---|---|---|---|---|---|---|
| 陈嘉禾 | 三级 | 1,852 | 2,540 | 1.0 | 否 | - | 主场约见 2 场 → 扣 1 天 |
| 周予安 | 初级 | 869 | 1,159 | 2.0 | 否 | - | 事假 1 天 + 外出 8h |
| 郭一帆 | 三级 | 1,054 | 2,159 | 4.0 | 否 | - | 出差 3 天 + 主场 2 场 |
| 朱墨 | 二级 | 1,099 | 1,805 | 2.0 | 否 | - | 病假 2 天，另扣质检 20 分钟 |
| 施然 | 一刷 | 495 | 2,540 | 1.0 | 是 | -902 | 一刷团队；停机封号扣 1 天 |
| 林知远 | 三级 | 935 | 2,667 | 0.0 | 是 | -589 | 产出不足 60% |
| 秦朗 | 初级 | 182 | 366 | 15.0 | 否 | - | 出差 15 天 > 14.5，不预警 |

（以上为合成数据；完整清单见 `demo/202611/输出/`）

---

## 每天怎么用（真实环境）

```
<你的工作目录>/
├── 202611/                   ← 当月目录
│   ├── 通时通次底表-202611.xlsx    ← 月初生成一次
│   ├── 1118/                 ← 日期文件夹（按发布日命名）
│   │   └── 7 个系统导出
│   └── 输出/                 ← 脚本产出
├── src/  tools/  templates/ ...
```

1. 新建日期文件夹 `202611\1119`，把 7 个导出丢进去（文件名保持系统默认即可，脚本按关键字识别）。
2. 更新底表里的两处手工数据：微信登记表、前一日本地推值班。
3. 双击 `scripts/update_data.bat`，或 `python src/run.py 202611/1119`。
4. 到 `202611\输出\` 取两个文件。

每月初做一次 `python src/init_basebook.py 202612 --template templates/<你的模板>.xlsx`，详见 `docs/03-使用说明.md`。

---

## 口径速览

完整定义见 **[docs/01-口径说明.md](docs/01-口径说明.md)**，这里只放最常用的几条。

| 项目 | 口径 |
|---|---|
| 手机通时/通次 | EC「工作电话」+「外部电话」导出，按员工汇总。时长求和 ÷60；通次 = 时长>0 的条数 |
| 座机通时/通次 | 座机流水按 **分机号 → 人** 归属（分机号随变更审批按日期滚动），≥10000 的号段直接按坐席归属 |
| 微信通时/通次 | 钉钉登记表人工填报；只计语音，直播只计主讲人 1 次 |
| 总通时 | `ROUNDUP(手机 + 座机 + 微信 − 质检扣减, 0)` |
| 总通次 | `手机 + 座机 + 微信 − 质检扣减` |
| 考核标准 | 7 条规则顺序判定：新人保护 → 一刷（团队/职级）→ 不考核 → 初级 → 三级（满 107 天）→ 二级 |
| 日均标准 | 三级 127/30 · 二级 95/20 · 初级 61/10 · 一刷 127/200（分钟/日、次/日） |
| 月度标准 | `日均 × 当月工作日 − 扣减天数 × 日均`，不低于 0 |
| 扣减天数 | `请假(不含调休) + 出差 + 外出÷8 + 停机封号 + 主场约见÷2` |
| 预警 | 应完成 = 日均 ×（已过工作日 − 扣减）；`实际 − 应完成 ≤ −5` 且当月出差 ≤ 14.5 天 |

---

## 三个设计决定

**① 为什么要「双引擎」，而不是只留公式或只写 Python**

只留公式 → 就是原来的问题（口径难查、公式会漂、无法测试）。只写 Python → 业务方的「看板 / 排行榜 / 透视表 / 自己改个公式」全部消失，还得重做一遍可视化。
所以：Python 负责**定义正确答案**，Excel 负责**保留交互和展示**。两者用同一批数字对账，任何一方算错都会被发现。

**② 为什么模板与代码分离**

模板（`【有公式】`工作簿）是业务同事维护的资产：表头、列顺序、看板样式都在里面。
代码不生成它、不假设它的行数，只做两件事：**读第 2 行的规范公式整列重刷**、**覆盖数据源 sheet**。
代价是必须按约定布局（核对表 A..AH + AI..AV 参数区、每日通时/通次/出勤）——`templates/demo_template.xlsx` 就是一份可参照的最小实现。

**③ 为什么「应完成」用「数据截止日」而不是 `TODAY()`**

原模板的应完成进度公式写的是 `TODAY()`。当天跑没问题，但隔几天再打开旧文件，已过工作日会跟着变多，预警结论就漂了。
本项目改为引用核对表里的 `数据截止日` 单元格（`AL1`），公式版与明细版在**任何时候**打开都一致。demo 就是靠这一点可复现的。

---

## 顺手修掉的 4 个坑

| # | 现象 | 根因 | 修复 |
|---|---|---|---|
| 1 | 26 人的通时/通次标准偏大或偏小 | 逐月插入/删除行，整列填充使引用整体右移，取到了「单休日历」列或上月列 | 每次运行用模板第 2 行公式整列重写（R1C1 转换后填充），并补齐一刷标准取数范围 |
| 2 | 4 人的座机通次恒为 0 | 该列公式被拖成了 `SUMIFS(EC!H:H,…)` | 同上，重刷后恢复指向座机表 |
| 3 | 某员工手机通时通次恒为 0 | EC 导出「员工」字段带 6 个制表符，`SUBSTITUTE` 清不掉 | 统一 `strip()` 并作为数据质量提示输出 |
| 4 | 座机通时普遍少算 | 通话时长有「3分钟5秒」「7.0秒」两种写法，只支持了「X秒」 | 重写为同时支持小时/分钟/秒、整数/小数 |

每一条的发现过程与验证方法在 **[docs/04-数据质量审计.md](docs/04-数据质量审计.md)**。

---

## 已知限制

- **三处人工数据**：微信登记、停机封号、本地推值班不在系统导出里，需要维护在底表。
- **公式版依赖 Excel**：非 Windows 或无 Excel 时只有明细版。
- **单月口径**：跨月靠「上月明细」单独存档；自动跨月结转未做。
- **模板布局有耦合**：`writer_formula.py` 假设核对表列位与参数区固定（见 docs/02），换表结构需同步改代码。
- **名单同步**：花名册与考勤/变更审批之间会有时间差，脚本只提示「不在花名册的人」，不会自动补人。

---

## 许可

MIT © 2026 游舒婷
