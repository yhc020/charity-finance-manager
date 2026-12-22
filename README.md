# 公益财务经理（charity-finance-manager）

面向中国民间非营利组织的财务经理/会计主管技能：把杂乱的凭证、流水、票据、台账，整理成
**合规、可追溯、经得起审计**的财务记录，并能向理事会、捐赠人和监管部门讲清楚钱的故事。

> 依据《民间非营利组织会计制度》（财会〔2024〕25号，2026-01-01 施行）、《慈善法》、
> 《慈善组织信息公开办法》（民政部令第61号）、民发〔2026〕12号、民政部令第62号、
> 财会〔2011〕23号、财综〔2024〕1号等。法规口径核验至 2026-12-12。

## 能做什么

| 模块 | 产出 |
|---|---|
| ① 核算 | 记账凭证、明细账、科目余额表、试算平衡、账务体检 |
| ② 报表 | 会民非 01/02/03 表 + 附注骨架 + 勾稽校验 |
| ③ 预算 | 预算表、执行率、差异分析、超支预警 |
| ④ 审计 | 22 项资料清单、缺失项、整改建议 |
| ⑤ 公开 | 机构类型差异化的财务公开摘要、公开报表、披露检查 |
| ⑥ 知识库 | 22 篇制度文档，可检索、可更新、可校验 |
| ⑦ 票据 | 录入、分类（带置信度）、核验、归档 |
| ⑧ 合规引擎 | R1–R17 风险分级、100 分制体检单 HTML |
| ⑨ 资金规划 | 项目/限定性流向、现金流预测、跑道预警、看板 |
| ⑩ 2026 前沿 | 闭环与资助、关联交易 30 日、三类费用与慈会差异、税务与保值增值 |
| ⑪ 报销与核查 | PDF/PNG/JPG 发票识别、个人报销单与批量导出、跨多层文件夹批量核对报表 |

## 安装

### SkillHub / Loomy

```bash
skillhub install charity-finance-manager --dir ~/.loomy/skills
```

或在技能商店搜索「公益财务经理」。

### Claude Code / 通用 Agent Skills

```bash
git clone https://github.com/你的GitHub用户名/charity-finance-manager.git \
  ~/.claude/skills/charity-finance-manager
```

目录结构符合 Agent Skills 规范：根目录 `SKILL.md` + `references/` + `templates/` +
`scripts/` + `examples/`。

## 快速开始

先跑一遍端到端演示（全部为虚构数据）：

```bash
cd charity-finance-manager
python scripts/demo.py
```

输出在 `demo-out/`：财务报表.xlsx、合规体检单.html、资金规划看板.html、财务公开摘要.md 等。

用自己的数据：

```bash
# 1. 凭证 → 账 → 表
python scripts/ledger.py --vouchers 凭证.csv --opening 上年余额.csv --out-dir out
python scripts/make_statements.py --balances out/科目余额表.csv \
  --bank-flow 银行流水.csv --org-name "某某基金会" --year 2026 --out out/财务报表.xlsx

# 2. 票据核验
python scripts/invoice.py --invoices 票据.csv --vouchers 凭证.csv --out-dir out

# 3. 合规体检
python scripts/compliance.py --vouchers 凭证.csv --invoices out/票据台账.csv \
  --balances out/科目余额表.csv --org-type foundation_private --out-dir out
python scripts/compliance_report.py --vouchers 凭证.csv --org-type foundation_private \
  --out out/合规体检单.html

# 4. 资金跑道
python scripts/fundplan.py --bank-flow 银行流水.csv --balances out/科目余额表.csv \
  --months 6 --out out/资金规划报告.xlsx --html out/资金规划看板.html

# 5. 查制度依据
python scripts/knowledge.py query "限定性净资产 重分类" --top 5

# 6. 报销整理（自动识别 PDF/图片/文本）
python scripts/reimburse.py --scan 2026年发票 --org-name "某某基金会"   --batch B2026-12 --out-dir out/报销 --export-dir out/报销/export --zip

# 7. 跨文件夹发票核查
python scripts/invoice_check.py --root 2026年发票 --ledger 票据台账.csv   --org-name "某某基金会" --out-dir out/核查
```

> 图片（PNG/JPG）识别需要 OCR 引擎或 AI 识图。先 `python scripts/invoice_extract.py --probe`
> 看本机能力；没有 OCR 时，用 `--vision 图片识别.csv` 合并 AI 识图/人工录入结果。

## 数据契约

所有脚本读 CSV（UTF-8 带 BOM 也支持），字段固定：

| 文件 | 字段 |
|---|---|
| 凭证 | 日期,凭证号,摘要,科目编码,科目名称,借方金额,贷方金额,项目,限定性,往来单位,制单人,复核人,附件张数 |
| 科目余额表 | 科目编码,科目名称,限定性,年初余额,本期借方,本期贷方,期末余额 |
| 银行流水 | 日期,流水号,账户,摘要,对方户名,收入金额,支出金额,余额,手工指定项目编码,复核人 |
| 票据台账 | 票据类型,票据号,开票日期,销售方,纳税人识别号,金额,税额,价税合计,经济内容,关联凭证号,影像路径,备注 |
| 限定资金台账 | 基金名称,捐赠人/来源,限制类型,限制内容,起始日,到期日,原始金额,已使用金额,余额,用途完成日期,状态,解除依据文件,经办人,复核人 |
| 预算 | 项目,费用类别,科目编码,资金来源,预算金额 |
| 图片识别结果 | 文件路径,发票类型,发票号码,开票日期,销售方,纳税人识别号,金额,税额,价税合计,项目名称,备注 |

模板在 `templates/`，完整示例在 `examples/`。

## 目录结构

```
charity-finance-manager/
├── SKILL.md                 # 技能主文件（Agent Skills 规范）
├── README.md
├── PUBLISHING.md            # SkillHub / GitHub 发布指南
├── CHANGELOG.md
├── LICENSE
├── references/              # 22 篇知识文档 + 索引 + 更新日志 + knowledge.json
├── templates/               # CSV 台账模板、附注、年报、公开摘要、自查问卷
├── scripts/                 # 18 个 Python 脚本（纯标准库）
├── examples/                # 虚构机构完整样例
└── tools/build_release.py   # 构建 SkillHub / GitHub 发布包
```

## 设计原则

1. **有依据**：每个判断都能指到文号与条款；知识库可检索、可校验。
2. **可追溯**：票据 → 凭证 → 科目余额 → 报表项目，一条链走到底。
3. **人机分工**：脚本算，人复核。金额、日期、凭证号三项必须人工确认。
4. **不虚构**：没有数据就标"待核实"，不编文号、不编比例、不编案例。
5. **零依赖**：纯标准库生成 XLSX/HTML，离线可用，不传数据到外部。

## 边界与免责

- 本技能是内控与核算辅助工具，**不替代注册会计师审计**，不构成法律或税务意见。
- 比例标准以现行有效法规为准；地方细则更严的，以登记地民政部门口径为准。
- 涉及重大税务、审计定性、法律责任时，请咨询注册会计师或律师。
- 示例数据均为虚构，仅用于演示字段与流程。

## 许可

MIT。可自由使用、修改、再分发，请保留版权声明。

---

内容由 AI 生成。