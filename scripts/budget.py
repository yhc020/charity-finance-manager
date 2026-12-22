#!/usr/bin/env python3
"""budget.py —— 预算编制与执行监控（差异分析 + 超支预警）

用法：
    python budget.py --budget 预算.csv --actual 实际.csv --out 预算执行分析.xlsx
    python budget.py --budget 预算.csv --vouchers 凭证.csv --out 预算执行分析.xlsx
    python budget.py --budget 预算.csv --actual 实际.csv --admin-cap 0.10

预算字段：项目,费用类别,科目编码,资金来源,预算金额
实际字段：项目,费用类别,实际金额（或直接用 --vouchers 从凭证归集）

预警规则：
* 单项超支 ≥10% → 红色，须说明原因并走调整审批
* 执行率 >90% 且未超支 → 黄色关注
* 时间进度过半而执行率 <50% → 执行不足
* 管理费用率超机构类型上限 → 红线
"""

from __future__ import annotations

import argparse
import sys
from datetime import date
from decimal import Decimal
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import coa
from coa import (CATEGORY, f2, fm, money, org_profile, pct, read_csv,
                 write_csv, write_text)
from xlsx_writer import Workbook


def load_budget(path: str) -> list[dict]:
    rows = []
    for row in read_csv(path):
        rows.append({
            "项目": (row.get("项目") or row.get("项目/部门") or "").strip(),
            "费用类别": (row.get("费用类别") or row.get("科目名称") or "").strip(),
            "科目编码": coa.guess_code(row.get("科目编码") or row.get("费用类别") or ""),
            "资金来源": (row.get("资金来源") or row.get("限定性") or "").strip(),
            "预算金额": money(row.get("预算金额") or row.get("预算") or 0),
        })
    return [r for r in rows if r["预算金额"] > 0]


def load_actual(path: str) -> dict[tuple[str, str], Decimal]:
    result: dict[tuple[str, str], Decimal] = {}
    for row in read_csv(path):
        key = ((row.get("项目") or "").strip(), (row.get("费用类别") or "").strip())
        result[key] = result.get(key, Decimal("0.00")) + money(row.get("实际金额") or row.get("实际") or 0)
    return result


def actual_from_vouchers(path: str) -> dict[tuple[str, str], Decimal]:
    result: dict[tuple[str, str], Decimal] = {}
    for row in read_csv(path):
        code = coa.guess_code(row.get("科目编码") or "")
        if CATEGORY.get(code) != "费用":
            continue
        if any(k in (row.get("摘要") or "") for k in ("结转", "结账")):
            continue
        key = ((row.get("项目") or "").strip(), coa.CODE2NAME.get(code, ""))
        amount = money(row.get("借方金额") or 0) - money(row.get("贷方金额") or 0)
        result[key] = result.get(key, Decimal("0.00")) + amount
    return result


def main() -> int:
    parser = argparse.ArgumentParser(description="预算执行差异分析")
    parser.add_argument("--budget", required=True)
    parser.add_argument("--actual")
    parser.add_argument("--vouchers")
    parser.add_argument("--org-type", default="foundation_private", choices=list(coa.ORG_TYPES))
    parser.add_argument("--prev-net-assets", default=0, help="上年末净资产（用于取管理费上限分档）")
    parser.add_argument("--admin-cap", type=float, help="管理费用率上限（不填则按机构类型取）")
    parser.add_argument("--progress", type=float, default=1.0, help="时间进度 0-1，默认 1（全年）")
    parser.add_argument("--out", default="预算执行分析.xlsx")
    parser.add_argument("--out-dir", default="out")
    parser.add_argument("--org-name", default="")
    args = parser.parse_args()

    budget = load_budget(args.budget)
    if not budget:
        print("❌ 预算表为空")
        return 1
    if args.vouchers:
        actual = actual_from_vouchers(args.vouchers)
    elif args.actual:
        actual = load_actual(args.actual)
    else:
        print("❌ 需要 --actual 或 --vouchers")
        return 1

    rows: list[dict] = []
    alerts: list[dict] = []
    total_budget = total_actual = Decimal("0.00")
    for item in budget:
        key = (item["项目"], item["费用类别"])
        spent = actual.get(key, Decimal("0.00"))
        if spent == 0:
            code = item["科目编码"]
            spent = sum((v for (p, c), v in actual.items() if c == item["费用类别"]), Decimal("0.00"))
        diff = spent - item["预算金额"]
        rate = (spent / item["预算金额"]) if item["预算金额"] else Decimal("0.00")
        if diff > Decimal("0.01") and rate >= Decimal("1.10"):
            status = "超支预警"
        elif diff > Decimal("0.01"):
            status = "已超支"
        elif rate >= Decimal("0.90"):
            status = "接近上限"
        elif args.progress >= 0.5 and rate < Decimal("0.50"):
            status = "执行不足"
        else:
            status = "正常"
        total_budget += item["预算金额"]
        total_actual += spent
        rows.append({
            "项目": item["项目"], "费用类别": item["费用类别"], "资金来源": item["资金来源"],
            "预算金额": item["预算金额"], "实际金额": spent, "差异额": diff,
            "执行率": float(rate), "状态": status,
        })
        if status in ("超支预警", "已超支", "执行不足"):
            alerts.append(rows[-1])

    overall_rate = float(total_actual / total_budget) if total_budget else 0.0
    admin_budget = sum((r["预算金额"] for r in rows if r["费用类别"] in ("管理费用",) or r["项目"] == "管理费用"), Decimal("0.00"))
    admin_actual = sum((r["实际金额"] for r in rows if r["费用类别"] in ("管理费用",) or r["项目"] == "管理费用"), Decimal("0.00"))
    profile = org_profile(args.org_type, float(args.prev_net_assets or 0))
    cap = args.admin_cap if args.admin_cap is not None else profile["admin_max"]
    admin_ratio = float(admin_actual / total_actual) if total_actual else 0.0
    admin_flag = cap is not None and admin_ratio > cap and total_actual > Decimal("200000")

    wb = Workbook()
    wb.add_sheet("预算执行", [
        [f"{args.org_name} 预算执行分析" if args.org_name else "预算执行分析"],
        ["项目", "费用类别", "资金来源", "预算金额", "实际金额", "差异额", "执行率", "状态"],
    ] + [[r["项目"], r["费用类别"], r["资金来源"], float(r["预算金额"]), float(r["实际金额"]),
          float(r["差异额"]), r["执行率"], r["状态"]] for r in rows],
        title_rows=1, header_rows=1, widths=[22, 18, 12, 16, 16, 16, 10, 12],
        money_cols={3, 4, 5}, percent_cols={6})

    summary = [
        ["指标", "数值", "说明"],
        ["预算总额", float(total_budget), ""],
        ["实际支出", float(total_actual), ""],
        ["总体执行率", overall_rate, "实际/预算"],
        ["时间进度", args.progress, "用于判断执行不足"],
        ["管理费用实际", float(admin_actual), ""],
        ["管理费用率", admin_ratio, f"上限 {pct(cap) if cap else '—'}"],
        ["超支/异常项", len(alerts), "见预警清单"],
    ]
    wb.add_sheet("汇总", summary, widths=[22, 18, 30], money_cols={1}, percent_cols={1})
    wb.add_sheet("预警清单", [["项目", "费用类别", "预算", "实际", "差异", "执行率", "状态"]]
                 + [[a["项目"], a["费用类别"], float(a["预算金额"]), float(a["实际金额"]),
                     float(a["差异额"]), float(a["执行率"]), a["状态"]] for a in alerts],
                 widths=[22, 18, 16, 16, 16, 10, 12], money_cols={2, 3, 4}, percent_cols={5})
    wb.save(args.out)

    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    write_csv(str(out_dir / "预算预警清单.csv"),
              [{"项目": a["项目"], "费用类别": a["费用类别"], "预算金额": f2(a["预算金额"]),
                "实际金额": f2(a["实际金额"]), "差异额": f2(a["差异额"]),
                "执行率": pct(a["执行率"]), "状态": a["状态"]} for a in alerts])

    lines = [
        f"# 预算执行分析{' · ' + args.org_name if args.org_name else ''}",
        "",
        f"- 预算总额：{fm(total_budget)} 元",
        f"- 实际支出：{fm(total_actual)} 元",
        f"- 总体执行率：{pct(overall_rate)}（时间进度 {pct(args.progress, 0)}）",
        f"- 管理费用率：{pct(admin_ratio)}（上限 {pct(cap) if cap else '—'}）",
        f"- 预警项：{len(alerts)}",
        "",
        "## 预警与处置",
        "",
    ]
    if alerts:
        for a in alerts:
            lines.append(f"- **{a['项目']} / {a['费用类别']}**：{a['状态']}，预算 {fm(a['预算金额'])}，实际 {fm(a['实际金额'])}，执行率 {pct(a['执行率'])}")
        lines += ["", "处置建议：超支项须书面说明原因，经理事会/秘书长审批后调整预算；执行不足项须评估是否延期或调剂。"]
    else:
        lines.append("- 无预警项")
    if admin_flag:
        lines.append("")
        lines.append(f"- ❌ 管理费用率 {pct(admin_ratio)} 超过 {pct(cap)} 上限（民发〔2026〕12号）：须压减或按第十四条报告并公开说明。")
    lines += [
        "",
        "## 口径说明",
        "",
        "- 预算按「项目 × 费用类别」编制，科目映射至业务活动成本/管理费用/筹资费用。",
        "- 限定性与非限定性资金分别设预算，不得互相调剂用途。",
        "- 管理费用率的分母是「当年总支出」，不是预算总额。",
    ]
    write_text(str(out_dir / "预算执行说明.md"), "\n".join(lines))

    print(f"✅ 预算执行分析：{args.out}（执行率 {pct(overall_rate)}，预警 {len(alerts)} 项）")
    for a in alerts[:8]:
        print(f"   ⚠️ {a['项目']}/{a['费用类别']}：{a['状态']} {pct(a['执行率'])}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())