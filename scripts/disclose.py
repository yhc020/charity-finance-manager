#!/usr/bin/env python3
"""disclose.py —— 三表 → 对外财务摘要（脱敏 + 机构类型差异化）

用法：
    python disclose.py --balances 科目余额表.csv --org-type foundation_public --org-name "某某基金会" --year 2026
    python disclose.py --balances 余额表.csv --org-type society --metrics 指标.json

输出：
    财务公开摘要.md     可直接给捐赠人/公众看的版本（已脱敏、用大白话）
    公开报表.xlsx       收入来源、支出结构、净资产变动、关键比例
    披露检查.md         比例红线、脱敏项、仍缺的信息

指标 JSON（可选）：{"prev_total_income":…, "prev_net_assets":…,
                   "avg_donation_3y":…, "charity_expense_reached":…,
                   "admin_expense":…, "fundraising_cost":…}
"""

from __future__ import annotations

import argparse
import json
import sys
from decimal import Decimal
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import coa
from coa import (BalanceBook, build_balance_sheet, build_income_statement,
                 f2, fm, money, org_profile, pct, write_text)
from xlsx_writer import Workbook


CN_NUM = "零一二三四五六七八九十"


def cn_num(n: int) -> str:
    if 0 <= n <= 10:
        return CN_NUM[n]
    if n < 20:
        return "十" + CN_NUM[n - 10]
    return str(n)


def bar(value: Decimal, maximum: Decimal, width: int = 18) -> str:
    if maximum <= 0:
        return ""
    filled = int(round(float(value / maximum) * width))
    return "█" * max(filled, 0) + "·" * max(width - filled, 0)


def main() -> int:
    parser = argparse.ArgumentParser(description="生成对外财务公开摘要")
    parser.add_argument("--balances", required=True)
    parser.add_argument("--org-type", default="foundation_private", choices=list(coa.ORG_TYPES))
    parser.add_argument("--metrics", help="指标 JSON")
    parser.add_argument("--org-name", default="本机构")
    parser.add_argument("--year", default="")
    parser.add_argument("--out-dir", default="out")
    args = parser.parse_args()

    book = BalanceBook.from_csv(args.balances)
    bs, _ = build_balance_sheet(book, "closing")
    bs_open, _ = build_balance_sheet(book, "opening")
    is_data = build_income_statement(book)
    metrics = {}
    if args.metrics:
        with open(args.metrics, "r", encoding="utf-8-sig") as fh:
            metrics = json.load(fh)

    income_rows = is_data["income"]
    expense_rows = is_data["expense"]
    income_total = is_data["income_total"]["total"]
    expense_total = is_data["expense_total"]["total"]
    biz = next((r for r in expense_rows if r["code"] == "5101"), {"total": Decimal("0")})
    admin = next((r for r in expense_rows if r["code"] == "5301"), {"total": Decimal("0")})
    fund = next((r for r in expense_rows if r["code"] == "5401"), {"total": Decimal("0")})
    net_assets = bs.get("净资产合计", Decimal("0.00"))

    profile = org_profile(args.org_type, float(metrics.get("prev_net_assets") or 0))
    charity_reached = money(metrics.get("charity_expense_reached") or 0)
    charity_base = money(metrics.get("prev_total_income") or 0) if profile["charity_base"] == "total_income" \
        else money(metrics.get("prev_net_assets") or 0)
    admin_declared = money(metrics.get("admin_expense") or admin["total"])
    fundraising = money(metrics.get("fundraising_cost") or 0) or is_data.get("fundraising_cost", Decimal("0"))
    avg_donation = money(metrics.get("avg_donation_3y") or 0)

    ratio_rows = []
    if charity_base > 0 and profile["charity_ratio"]:
        ratio = charity_reached / charity_base if charity_reached else biz["total"] / charity_base
        ratio_rows.append({
            "指标": "慈善活动支出率",
            "数值": float(ratio),
            "口径": f"口径：{'上年总收入' if profile['charity_base']=='total_income' else '上年末净资产'} {fm(charity_base)} 元；法定下限 {pct(profile['charity_ratio'], 0)}",
            "结论": "达标" if ratio >= Decimal(str(profile["charity_ratio"])) else "未达标",
        })
    if expense_total > 0 and profile["admin_max"]:
        ratio = admin_declared / expense_total
        exempt = admin_declared < Decimal("200000")
        ratio_rows.append({
            "指标": "管理费用率",
            "数值": float(ratio),
            "口径": f"口径：当年总支出 {fm(expense_total)} 元；法定上限 {pct(profile['admin_max'], 0)}" + ("（<20万元豁免）" if exempt else ""),
            "结论": "达标" if ratio <= Decimal(str(profile["admin_max"])) or exempt else "超限",
        })
    if avg_donation > 0:
        ratio = fundraising / avg_donation
        ratio_rows.append({
            "指标": "募捐成本率",
            "数值": float(ratio),
            "口径": f"口径：前三年捐赠收入平均数 {fm(avg_donation)} 元；上限 3%",
            "结论": "达标" if ratio <= Decimal("0.03") else "超限",
        })

    counter = {"n": 4}

    def sec(title: str) -> str:
        counter["n"] += 1
        return f"## {cn_num(counter['n'])}、{title}"

    # 社会团体差异化指标
    extra = []
    if args.org_type in ("society", "society_private", "service_center"):
        fee = next((r for r in income_rows if r["code"] == "4201"), {"total": Decimal("0")})
        service = next((r for r in income_rows if r["code"] == "4301"), {"total": Decimal("0")})
        if income_total > 0:
            extra.append(f"- 会费收入占比 {pct(fee['total']/income_total)}（{fm(fee['total'])} 元），须与会员数、收费标准匹配")
            extra.append(f"- 提供服务收入占比 {pct(service['total']/income_total)}（{fm(service['total'])} 元），属经营性收入需关注企业所得税")
        extra.append("- 会员活动收支：会费应用于为会员提供服务，不得用于分配或变相分配")

    # 支出结构
    max_item = max([r["total"] for r in expense_rows] + [Decimal("1")])
    lines = [
        f"# {args.org_name} {args.year} 年度财务公开摘要".replace("  ", " "),
        "",
        "> 本摘要依据《民间非营利组织会计制度》（财会〔2024〕25号）三张法定报表编制，已做脱敏处理。",
        "> 对外发布前须经机构负责人签批；如与审计报告不一致，以审计报告为准。",
        "",
        "## 一、一句话看懂今年",
        "",
        f"这一年，{args.org_name}共收到 {fm(income_total)} 元，支出 {fm(expense_total)} 元，"
        f"期末净资产 {fm(net_assets)} 元。其中限定用途资金 {fm(bs.get('限定性净资产', 0))} 元，"
        f"只能按捐赠人约定使用。",
        "",
        "## 二、钱从哪来",
        "",
        "| 收入来源 | 金额（元） | 占比 | 图示 |",
        "|---|---:|---:|---|",
    ]
    for r in income_rows:
        if r["total"] == 0:
            continue
        lines.append(f"| {r['name']} | {fm(r['total'])} | {pct(r['total']/income_total if income_total else 0)} | {bar(r['total'], income_total)} |")
    lines += [
        f"| **合计** | **{fm(income_total)}** | 100.00% | |",
        "",
        "## 三、钱花到哪去",
        "",
        "| 支出类别 | 金额（元） | 占总支出 | 图示 |",
        "|---|---:|---:|---|",
    ]
    for r in expense_rows:
        if r["total"] == 0:
            continue
        lines.append(f"| {r['name']} | {fm(r['total'])} | {pct(r['total']/expense_total if expense_total else 0)} | {bar(r['total'], expense_total)} |")
    lines += [
        f"| **合计** | **{fm(expense_total)}** | 100.00% | |",
        "",
        "## 四、家底与专款",
        "",
        "| 项目 | 年初 | 期末 |",
        "|---|---:|---:|",
        f"| 资产总计 | {fm(bs_open.get('资产总计', 0))} | {fm(bs.get('资产总计', 0))} |",
        f"| 负债合计 | {fm(bs_open.get('负债合计', 0))} | {fm(bs.get('负债合计', 0))} |",
        f"| 非限定性净资产 | {fm(bs_open.get('非限定性净资产', 0))} | {fm(bs.get('非限定性净资产', 0))} |",
        f"| 限定性净资产 | {fm(bs_open.get('限定性净资产', 0))} | {fm(bs.get('限定性净资产', 0))} |",
        "",
        sec("法定比例自查"),
        "",
        "| 指标 | 数值 | 口径 | 结论 |",
        "|---|---:|---|---|",
    ]
    for r in ratio_rows:
        lines.append(f"| {r['指标']} | {pct(r['数值'])} | {r['口径']} | {r['结论']} |")
    if not ratio_rows:
        lines.append("| — | — | 缺少上年总收入/净资产等指标，无法计算比例 | 待补 |")

    if extra:
        lines += ["", sec("社会团体补充说明"), ""] + extra

    if args.org_type.startswith("foundation"):
        lines += ["", sec("基金会补充说明"), "",
                  "- 慈善活动支出按「到达最终受益人」口径计算（民发〔2026〕12号第十二条）：拨付给执行方但未到达受益人的款物，不计入比例。",
                  "- 关联交易发生后 30 日内在慈善中国公开（民政部令第61号第十三条）。",
                  "- 年度审计报告与年报于次年 3 月 31 日前上传慈善中国。"]

    lines += [
        "",
        sec("说明"),
        "",
        "- 脱敏规则：隐去个人捐赠人姓名、身份证号、电话与完整银行账号；保留汇总与项目层面信息。",
        "- 本摘要不含受托代理资产/负债（该部分不属于本机构自有财产）。",
        "- 口径：人民币元，保留两位小数；金额未注明含税/不含税的，均为票面金额。",
    ]

    out = Path(args.out_dir)
    out.mkdir(parents=True, exist_ok=True)
    write_text(str(out / "财务公开摘要.md"), "\n".join(lines))

    wb = Workbook()
    wb.add_sheet("收入结构", [["收入来源", "金额", "占比"]]
                 + [[r["name"], float(r["total"]), float(r["total"] / income_total) if income_total else 0]
                    for r in income_rows if r["total"]],
                 widths=[20, 16, 12], money_cols={1}, percent_cols={2})
    wb.add_sheet("支出结构", [["支出类别", "金额", "占总支出"]]
                 + [[r["name"], float(r["total"]), float(r["total"] / expense_total) if expense_total else 0]
                    for r in expense_rows if r["total"]],
                 widths=[20, 16, 12], money_cols={1}, percent_cols={2})
    wb.add_sheet("资产负债简表", [["项目", "年初", "期末"]]
                 + [["资产总计", float(bs_open.get("资产总计", 0)), float(bs.get("资产总计", 0))],
                    ["负债合计", float(bs_open.get("负债合计", 0)), float(bs.get("负债合计", 0))],
                    ["非限定性净资产", float(bs_open.get("非限定性净资产", 0)), float(bs.get("非限定性净资产", 0))],
                    ["限定性净资产", float(bs_open.get("限定性净资产", 0)), float(bs.get("限定性净资产", 0))]],
                 widths=[22, 16, 16], money_cols={1, 2})
    wb.add_sheet("比例自查", [["指标", "数值", "口径", "结论"]]
                 + [[r["指标"], r["数值"], r["口径"], r["结论"]] for r in ratio_rows],
                 widths=[18, 12, 60, 10], percent_cols={1})
    wb.save(str(out / "公开报表.xlsx"))

    check = [
        "# 披露前检查",
        "",
        "## 比例红线",
        "",
    ]
    for r in ratio_rows:
        check.append(f"- {r['指标']} {pct(r['数值'])} → {r['结论']}（{r['口径']}）")
    if not ratio_rows:
        check.append("- 未提供上年总收入/净资产/前三年捐赠收入，比例无法计算")
    check += [
        "",
        "## 必须核对",
        "",
        "- [ ] 三表与审计报告数字一致",
        "- [ ] 收入/支出合计与科目余额表一致",
        "- [ ] 限定性净资产变动有台账支撑",
        "- [ ] 个人捐赠人信息已脱敏",
        "- [ ] 关联交易是否已 30 日内公开",
        "- [ ] 负责人签批、盖章",
        "",
        "## 时限",
        "",
        "- 年度报告与财务会计报告：次年 3 月 31 日前上传慈善中国。",
        "- 关联交易、重大资产变动/投资/交易：发生后 30 日内。",
        "- 财务报告对外提供：年度终了后 4 个月内。",
    ]
    write_text(str(out / "披露检查.md"), "\n".join(check))

    print(f"✅ 已生成：{out/'财务公开摘要.md'}、{out/'公开报表.xlsx'}、{out/'披露检查.md'}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())