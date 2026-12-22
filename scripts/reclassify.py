#!/usr/bin/env python3
"""reclassify.py —— 限定性净资产 → 非限定性净资产 重分类自动化（含审计轨迹）

用法：
    python reclassify.py --funds 限定性资金台账.csv --as-of 2026-12-31
    python reclassify.py --funds 台账.csv --as-of 2026-12-31 --vouchers 凭证.csv --out-dir out

规则（依据制度「限定性净资产限制解除方可重分类」）：
* 时间限制到期 / 捐赠人书面撤销 → 释放全部余额
* 用途限制完成 → 释放 min(已发生限定性费用, 余额)；台账标记「已完成」则释放余额
* 未解除 → 不重分类

输出：
    重分类分录.csv       借 3102 / 贷 3101，可直接并入主凭证
    重分类审计轨迹.csv   依据文件、原余额、释放额、经办复核、生成时间
    重分类说明.md        超额、证据缺失等提示
"""

from __future__ import annotations

import argparse
import sys
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import coa
from coa import CATEGORY, f2, fm, money, read_csv, write_csv, write_text

REQUIRED_FIELDS = ["基金名称", "限制类型", "余额"]


def parse_date(text: str) -> date | None:
    text = (text or "").strip().replace("/", "-").replace(".", "-")
    if not text:
        return None
    if len(text) == 8 and text.isdigit():
        text = f"{text[:4]}-{text[4:6]}-{text[6:]}"
    try:
        return datetime.strptime(text[:10], "%Y-%m-%d").date()
    except ValueError:
        return None


def normalize_type(text: str) -> str:
    t = (text or "").strip()
    if any(k in t for k in ("时间", "期限")):
        return "时间限制"
    if any(k in t for k in ("用途", "目的", "项目")):
        return "用途限制"
    if any(k in t for k in ("撤销", "撤回", "解除")):
        return "撤销限制"
    return t or "用途限制"


def used_amount_by_fund(vouchers_path: str | None) -> dict[str, Decimal]:
    """从凭证中统计各基金/项目的限定性费用发生额。"""
    result: dict[str, Decimal] = {}
    if not vouchers_path:
        return result
    for row in read_csv(vouchers_path):
        code = coa.guess_code(row.get("科目编码") or "")
        if CATEGORY.get(code) != "费用":
            continue
        fund = row.get("限定性") or ""
        if fund and fund not in ("限定", "限定性"):
            continue
        project = (row.get("项目") or "").strip()
        if not project:
            continue
        amount = money(row.get("借方金额") or 0) - money(row.get("贷方金额") or 0)
        result[project] = result.get(project, Decimal("0.00")) + amount
    return result


def main() -> int:
    parser = argparse.ArgumentParser(description="限定性净资产重分类")
    parser.add_argument("--funds", required=True, help="限定性资金台账 CSV")
    parser.add_argument("--as-of", required=True, help="截止日 YYYY-MM-DD")
    parser.add_argument("--vouchers", help="凭证 CSV（用于按项目统计已发生限定性费用）")
    parser.add_argument("--out-dir", default="out")
    parser.add_argument("--org-name", default="")
    args = parser.parse_args()

    as_of = parse_date(args.as_of)
    if not as_of:
        print("❌ --as-of 日期格式应为 YYYY-MM-DD")
        return 1
    rows = read_csv(args.funds)
    if not rows:
        print("❌ 台账为空")
        return 1
    missing = [f for f in REQUIRED_FIELDS if f not in rows[0]]
    if missing:
        print(f"❌ 台账缺少字段：{', '.join(missing)}")
        return 1

    used = used_amount_by_fund(args.vouchers)
    entries: list[dict] = []
    audit: list[dict] = []
    issues: list[str] = []
    total_release = Decimal("0.00")

    for i, row in enumerate(rows, start=1):
        name = (row.get("基金名称") or row.get("项目") or f"第{i}项").strip()
        ftype = normalize_type(row.get("限制类型") or "")
        balance = money(row.get("余额") or 0)
        if balance <= 0:
            continue
        start = parse_date(row.get("起始日") or "")
        due = parse_date(row.get("到期日") or "")
        done = parse_date(row.get("用途完成日期") or "")
        status = (row.get("状态") or "").strip()
        evidence = (row.get("解除依据文件") or "").strip()
        operator = (row.get("经办人") or "").strip()
        reviewer = (row.get("复核人") or "").strip()
        used_declared = money(row.get("已使用金额") or 0)
        used_actual = used.get(name)

        release = Decimal("0.00")
        reason = ""
        if ftype == "时间限制":
            if not due:
                issues.append(f"{name}：时间限制但未填到期日，未能判断是否解除")
                continue
            if as_of >= due:
                release, reason = balance, f"时间限制到期（{due.isoformat()}）"
        elif ftype == "撤销限制":
            if not evidence:
                issues.append(f"{name}：标记撤销但缺少「解除依据文件」，暂不重分类")
                continue
            release, reason = balance, f"限制撤销（依据：{evidence}）"
        else:  # 用途限制
            if status in ("已完成", "完成", "已结项") or (done and as_of >= done):
                release, reason = balance, f"用途完成（{done.isoformat() if done else '台账标记完成'}）"
            else:
                # 未完成时不得释放：已发生的限定性费用已在期末结转中冲减限定性净资产，
                # 再次按支出额释放会造成重复。
                if used_actual is not None and used_declared and abs(used_actual - used_declared) > Decimal("0.01"):
                    issues.append(f"{name}：台账已使用 {fm(used_declared)} 与凭证统计 {fm(used_actual)} 不一致，请核对")
                continue

        if release > balance:
            issues.append(f"{name}：释放额 {fm(release)} 超过余额 {fm(balance)}，已按余额封顶")
            release = balance
        if release <= 0:
            continue
        if not reviewer:
            issues.append(f"{name}：缺少复核人，分录已生成但不得直接入账")
        if release == balance and ftype == "用途限制" and not evidence:
            issues.append(f"{name}：用途完成释放全部余额但未附结项/验收依据")

        total_release += release
        vno = f"记-重分类-{i:03d}"
        entries.append({"日期": as_of.isoformat(), "凭证号": vno,
                        "摘要": f"限定性净资产转非限定性-{name}（{reason}）",
                        "科目编码": "3102", "科目名称": "限定性净资产",
                        "借方金额": f2(release), "贷方金额": "0.00", "项目": name, "限定性": ""})
        entries.append({"日期": as_of.isoformat(), "凭证号": vno,
                        "摘要": f"限定性净资产转非限定性-{name}（{reason}）",
                        "科目编码": "3101", "科目名称": "非限定性净资产",
                        "借方金额": "0.00", "贷方金额": f2(release), "项目": name, "限定性": ""})
        audit.append({
            "基金名称": name,
            "限制类型": ftype,
            "原余额": f2(balance),
            "释放额": f2(release),
            "释放后余额": f2(balance - release),
            "解除依据": reason,
            "依据文件": evidence,
            "起始日": start.isoformat() if start else "",
            "到期日": due.isoformat() if due else "",
            "经办人": operator,
            "复核人": reviewer,
            "生成时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "凭证号": vno,
        })

    out = Path(args.out_dir)
    out.mkdir(parents=True, exist_ok=True)
    write_csv(str(out / "重分类分录.csv"), entries,
              ["日期", "凭证号", "摘要", "科目编码", "科目名称", "借方金额", "贷方金额", "项目", "限定性"])
    write_csv(str(out / "重分类审计轨迹.csv"), audit,
              ["基金名称", "限制类型", "原余额", "释放额", "释放后余额", "解除依据", "依据文件",
               "起始日", "到期日", "经办人", "复核人", "生成时间", "凭证号"])

    lines = [
        f"# 限定性净资产重分类说明{' · ' + args.org_name if args.org_name else ''}",
        "",
        f"- 截止日：{as_of.isoformat()}",
        f"- 台账项数：{len(rows)}",
        f"- 触发重分类：{len(audit)} 项",
        f"- 释放总额：{fm(total_release)} 元",
        "",
        "## 重分类明细",
        "",
        "| 基金/项目 | 类型 | 原余额 | 释放额 | 依据 |",
        "|---|---|---|---|---|",
    ]
    for item in audit:
        lines.append(f"| {item['基金名称']} | {item['限制类型']} | {item['原余额']} | {item['释放额']} | {item['解除依据']} |")
    if not audit:
        lines.append("| — | — | — | — | 本期无解除限制事项 |")
    lines += ["", "## 待处理事项", ""]
    lines += [f"- ⚠️ {i}" for i in issues] if issues else ["- 无"]
    lines += [
        "",
        "## 使用要求",
        "",
        "1. 分录并入主凭证前，须附捐赠协议/结项报告/捐赠人书面意见等解除依据。",
        "2. 理事会内部限定不构成本制度意义上的限定性净资产，不得据此重分类。",
        "3. 释放额超过已发生限定性费用的部分，应保留在限定性净资产，待实际支出后释放。",
        "",
        "> 本表为审计轨迹底稿，随凭证一并归档。",
    ]
    write_text(str(out / "重分类说明.md"), "\n".join(lines))

    print(f"✅ 重分类 {len(audit)} 项，释放 {fm(total_release)} 元，待处理 {len(issues)} 项")
    for item in issues:
        print(f"   ⚠️ {item}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())