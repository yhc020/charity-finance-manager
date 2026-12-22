#!/usr/bin/env python3
"""audit.py —— 审计/年检资料完整性检查 + 整改清单

用法：
    python audit.py --scan ./2026年度资料 --org-type foundation_public --year 2026
    python audit.py --scan ./资料 --vouchers 凭证.csv --check-balance

检查项覆盖：年报材料、三表与附注、银行对账、凭证装订、捐赠票据、限定性说明、
受托代理台账、固定资产、薪酬、合同与决议、制度、审计报告、关联交易披露、保值增值档案。
"""

from __future__ import annotations

import argparse
import sys
from datetime import date
from decimal import Decimal
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import coa
from coa import f2, fm, money, read_csv, write_csv, write_text

# (类别, 检查项, 文件名关键词, 是否必需, 说明/依据)
ITEMS = [
    ("年报材料", "年度工作报告（含财务会计报告）", ["年度工作报告", "年报", "年检报告"], True,
     "慈善法第十三条；次年 3 月 31 日前经慈善中国上传"),
    ("年报材料", "审计报告", ["审计报告"], True,
     "财会〔2011〕23号；按中注协《基金会财务报表审计指引》格式"),
    ("年报材料", "专项信息审核报告", ["专项信息", "审核报告"], False,
     "拟申请公益性捐赠税前扣除资格时必需"),
    ("报表", "资产负债表", ["资产负债表"], True, "会民非01表"),
    ("报表", "业务活动表", ["业务活动表"], True, "会民非02表"),
    ("报表", "现金流量表", ["现金流量表"], True, "会民非03表（年度）"),
    ("报表", "会计报表附注", ["附注", "财务报表附注"], True,
     "含编制基础、重要项目说明、受托代理、限定性净资产变动、日后事项"),
    ("资金", "银行对账单（全部账户全年）", ["对账单", "流水"], True,
     "所有账户 1-12 月；缺月须说明"),
    ("资金", "银行存款余额调节表", ["余额调节", "调节表"], True, "每月编制，出纳不得兼管档案"),
    ("凭证", "记账凭证（按月装订）", ["凭证"], True, "原始凭证与记账凭证齐全，附件张数相符"),
    ("票据", "捐赠票据使用汇总/核销记录", ["捐赠票据", "票据汇总", "票据核销"], True,
     "财综〔2024〕1号；存根保存一般 5 年"),
    ("票据", "受赠资产入账依据（公允价值/凭据）", ["受赠", "公允价值", "资产评估"], False,
     "非货币捐赠按公允价值入账，无凭据可按名义金额 1 元"),
    ("净资产", "限定性资产使用说明", ["限定性", "限定资金", "专项资金"], True,
     "限定性余额与项目支出须能逐项对应"),
    ("净资产", "受托代理业务台账", ["受托代理"], False, "受托代理资产/负债单独列报"),
    ("资产", "固定资产清单与折旧表", ["固定资产", "折旧"], True, "含资产卡片、盘点记录"),
    ("薪酬", "工资表与社保缴纳凭证", ["工资", "薪酬", "社保", "公积金"], True,
     "劳务费须代扣代缴个税"),
    ("治理", "重大合同/协议", ["合同", "协议"], True, "资助、采购、投资、房屋租赁等"),
    ("治理", "理事会/常务理事会决议（涉财务事项）", ["理事会", "决议", "会议纪要"], True,
     "重大投资、关联交易、预算调整须有决议"),
    ("制度", "内部财务管理制度与内控留痕", ["财务管理制度", "内控制度", "报销制度"], True,
     "含投资负面清单、重大投资标准、支出审批权限"),
    ("披露", "关联方名单及关联交易披露记录", ["关联方", "关联交易"], True,
     "30 日内公开；每年 5 月 31 日前报民政部门名单"),
    ("投资", "保值增值投资专项档案", ["投资", "理财", "保值增值"], False,
     "民政部令第62号；决策/执行/管理资料保存不少于 20 年"),
    ("项目", "重大公益项目专项审计报告", ["专项审计"], False,
     "收入或支出占 1/5 且超 50 万元，或持续超 3 年"),
    ("税务", "纳税申报表与完税凭证", ["纳税", "申报表", "完税"], True,
     "免税资格5年有效，应税收入单独核算"),
]


def scan_files(root: Path) -> list[Path]:
    if not root.exists():
        return []
    return [p for p in root.rglob("*") if p.is_file() and not p.name.startswith("~$")]


def match(files: list[Path], keywords: list[str]) -> list[Path]:
    hits = []
    for p in files:
        name = p.stem + p.suffix
        if any(k in name for k in keywords):
            hits.append(p)
    return hits


def main() -> int:
    parser = argparse.ArgumentParser(description="审计/年检资料完整性检查")
    parser.add_argument("--scan", required=True, help="资料目录")
    parser.add_argument("--org-type", default="foundation_private", choices=list(coa.ORG_TYPES))
    parser.add_argument("--year", default=str(date.today().year - 1))
    parser.add_argument("--vouchers", help="凭证 CSV（可选，做借贷平衡检查）")
    parser.add_argument("--check-balance", action="store_true")
    parser.add_argument("--out", default="审计资料清单.xlsx")
    parser.add_argument("--out-dir", default="out")
    parser.add_argument("--org-name", default="")
    args = parser.parse_args()

    root = Path(args.scan)
    files = scan_files(root)
    results = []
    for category, name, keywords, required, basis in ITEMS:
        hits = match(files, keywords)
        present = bool(hits)
        if not required and not present:
            status = "不适用/待确认"
        elif present:
            status = "齐全"
        else:
            status = "缺失"
        results.append({
            "类别": category, "检查项": name, "状态": status,
            "命中文件数": len(hits),
            "示例文件": hits[0].name if hits else "",
            "依据/说明": basis,
            "必需": "是" if required else "否",
        })

    issues: list[str] = []
    for r in results:
        if r["状态"] == "缺失":
            issues.append(f"{r['类别']} · {r['检查项']}：未找到（依据：{r['依据/说明']}）")

    balance_ok = None
    if args.vouchers and args.check_balance:
        groups: dict[str, list[Decimal]] = {}
        for row in read_csv(args.vouchers):
            vno = row.get("凭证号") or "(无)"
            rec = groups.setdefault(vno, [money(0), money(0)])
            rec[0] += money(row.get("借方金额") or 0)
            rec[1] += money(row.get("贷方金额") or 0)
        bad = {k: v for k, v in groups.items() if abs(v[0] - v[1]) > Decimal("0.01")}
        balance_ok = not bad
        for vno, (d, c) in list(bad.items())[:10]:
            issues.append(f"凭证 {vno} 借贷不平：借 {fm(d)} / 贷 {fm(c)}")

    try:
        from xlsx_writer import Workbook
        wb = Workbook()
        wb.add_sheet("审计资料清单", [
            [f"{args.org_name} {args.year} 年度审计/年检资料清单" if args.org_name else f"{args.year} 年度审计/年检资料清单"],
            ["类别", "检查项", "状态", "命中文件数", "示例文件", "必需", "依据/说明"],
        ] + [[r["类别"], r["检查项"], r["状态"], r["命中文件数"], r["示例文件"], r["必需"], r["依据/说明"]]
             for r in results],
            title_rows=1, header_rows=1, widths=[10, 34, 12, 10, 30, 8, 52])
        wb.save(args.out)
    except Exception as exc:  # pragma: no cover
        issues.append(f"xlsx 生成失败：{exc}")

    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    missing = [r for r in results if r["状态"] == "缺失"]
    lines = [
        f"# {args.year} 年度审计/年检资料体检{' · ' + args.org_name if args.org_name else ''}",
        "",
        f"- 机构类型：{coa.ORG_TYPES.get(args.org_type, args.org_type)}",
        f"- 扫描目录：{root}",
        f"- 文件数：{len(files)}",
        f"- 检查项：{len(results)}，缺失 {len(missing)}",
        f"- 凭证借贷平衡：{'✅ 平衡' if balance_ok else ('❌ 存在不平' if balance_ok is False else '未检查')}",
        "",
        "## 缺失清单（按优先级）",
        "",
    ]
    if missing:
        for r in missing:
            lines.append(f"- ❌ **{r['检查项']}**（{r['类别']}）：{r['依据/说明']}")
    else:
        lines.append("- 无缺失项")
    optional = [r for r in results if r["状态"] == "不适用/待确认"]
    if optional:
        lines += ["", "## 条件触发项（如涉及请补齐）", ""]
        for r in optional:
            lines.append(f"- {r['检查项']}：{r['依据/说明']}")
    lines += ["", "## 整改建议", ""]
    lines.append("1. 先补「年报材料 + 三表 + 附注」，这是 3 月 31 日前的硬截止。")
    lines.append("2. 再补资金类（对账单、余额调节表）与凭证装订，审计最容易卡在这里。")
    lines.append("3. 关联交易、保值增值、专项审计属于定性风险，按项目清单逐项核对。")
    write_text(str(out_dir / "审计资料体检.md"), "\n".join(lines))

    print(f"✅ 检查 {len(results)} 项，缺失 {len(missing)} 项；结果：{args.out}")
    for r in missing[:10]:
        print(f"   ❌ {r['检查项']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())