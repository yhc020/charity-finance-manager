#!/usr/bin/env python3
"""ledger.py —— 记账引擎：凭证 → 明细账 → 科目余额表 → 试算平衡

用法：
    python ledger.py --vouchers 凭证.csv --out-dir ./out
    python ledger.py --vouchers 凭证.csv --opening 上年余额表.csv --out ./out

输出：
    明细账.csv        逐笔分录（按日期、凭证号排序）
    科目余额表.csv     供 make_statements.py 直接使用
    试算平衡表.csv     期初/本期/期末 借贷两栏
    账务体检.md        借贷不平、科目非法、缺凭证号等问题的清单

凭证字段：日期,凭证号,摘要,科目编码,科目名称,借方金额,贷方金额,项目,限定性,往来单位,制单人,复核人,附件张数
"""

from __future__ import annotations

import argparse
import sys
from datetime import date
from decimal import Decimal
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import coa
from coa import (BalanceBook, CATEGORY, CODE2NAME, DIRECTION, f2, fm, money,
                 norm_fund, read_csv, write_csv, write_text)

STANDARD_HEADERS = ["日期", "凭证号", "摘要", "科目编码", "科目名称", "借方金额", "贷方金额",
                    "项目", "限定性", "往来单位", "制单人", "复核人", "附件张数"]


def parse_date(text: str) -> date | None:
    text = (text or "").strip().replace("/", "-").replace(".", "-")
    for fmt in ("%Y-%m-%d", "%Y-%m-%d %H:%M:%S"):
        try:
            from datetime import datetime
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    if len(text) == 8 and text.isdigit():
        try:
            return date(int(text[:4]), int(text[4:6]), int(text[6:]))
        except ValueError:
            return None
    return None


def load_vouchers(path: str) -> tuple[list[dict], list[str]]:
    issues: list[str] = []
    rows = read_csv(path)
    vouchers: list[dict] = []
    for idx, row in enumerate(rows, start=2):
        code = coa.guess_code(row.get("科目编码") or row.get("科目") or "")
        if not code:
            issues.append(f"第 {idx} 行：科目无法识别（{row.get('科目编码') or row.get('科目')}），已跳过")
            continue
        d = parse_date(row.get("日期") or "")
        if d is None:
            issues.append(f"第 {idx} 行：日期无法识别（{row.get('日期')}），按空处理")
        debit = money(row.get("借方金额") or row.get("借方") or 0)
        credit = money(row.get("贷方金额") or row.get("贷方") or 0)
        if debit == 0 and credit == 0:
            issues.append(f"第 {idx} 行：借贷金额均为 0，已跳过")
            continue
        vouchers.append({
            "日期": d.isoformat() if d else (row.get("日期") or ""),
            "凭证号": (row.get("凭证号") or "").strip(),
            "摘要": (row.get("摘要") or "").strip(),
            "科目编码": code,
            "科目名称": row.get("科目名称") or CODE2NAME.get(code, code),
            "借方金额": debit,
            "贷方金额": credit,
            "项目": (row.get("项目") or "").strip(),
            "限定性": norm_fund(row.get("限定性") or ""),
            "往来单位": (row.get("往来单位") or "").strip(),
            "制单人": (row.get("制单人") or "").strip(),
            "复核人": (row.get("复核人") or "").strip(),
            "附件张数": (row.get("附件张数") or "").strip(),
        })
    return vouchers, issues


def group_balance(rows: list[dict]) -> dict[str, dict]:
    """按「凭证号」汇总借贷，检查每张凭证是否平衡。"""
    result: dict[str, dict] = {}
    for row in rows:
        key = row["凭证号"] or "(无凭证号)"
        rec = result.setdefault(key, {"debit": Decimal("0.00"), "credit": Decimal("0.00"), "rows": 0})
        rec["debit"] += row["借方金额"]
        rec["credit"] += row["贷方金额"]
        rec["rows"] += 1
    return result


def build_balance(vouchers: list[dict], opening_path: str | None) -> BalanceBook:
    book = BalanceBook()
    if opening_path:
        book = BalanceBook.from_csv(opening_path)
        for rec in book.items.values():
            # 开账时的发生额清零，只保留年初余额
            rec["debit"] = Decimal("0.00")
            rec["credit"] = Decimal("0.00")
            rec["closing"] = rec["opening"]
    closed: set[tuple[str, str]] = set()
    skipped_debit = Decimal("0.00")
    skipped_credit = Decimal("0.00")
    for row in vouchers:
        code = row["科目编码"]
        fund = row["限定性"]
        if CATEGORY.get(code) in ("资产", "负债") and fund:
            # 资产负债类不按限定性拆分（限定性只用于净资产、收入、费用）
            fund = ""
        summary = row["摘要"] or ""
        is_closing = any(mark in summary for mark in ("结转", "结账"))
        if is_closing and CATEGORY.get(code) in ("收入", "费用"):
            # 结转分录只影响净资产，不计入收入/费用的发生额，期末余额归零
            closed.add((code, fund))
            skipped_debit += row["借方金额"]
            skipped_credit += row["贷方金额"]
            continue
        book.add(code, fund, 0, row["借方金额"], row["贷方金额"], None,
                 name=row["科目名称"], closing_leg=is_closing)
    for key in closed:
        if key in book.items:
            book.items[key]["closing"] = Decimal("0.00")
        elif (key[0], "") in book.items and key[0] in CATEGORY:
            book.items[(key[0], "")]["closing"] = Decimal("0.00")
    book.skipped = {"debit": skipped_debit, "credit": skipped_credit}
    return book


def trial_balance(book: BalanceBook) -> tuple[list[dict], list[str]]:
    rows: list[dict] = []
    issues: list[str] = []
    total_open_d = total_open_c = total_deb = total_cre = total_close_d = total_close_c = Decimal("0.00")

    for rec in sorted(book.items.values(), key=lambda r: (r["code"], r["fund"])):
        code = rec["code"]
        direction = DIRECTION.get(code, "借")
        opening = rec["opening"]
        closing = rec["closing"]
        open_d = opening if direction == "借" else Decimal("0.00")
        open_c = opening if direction == "贷" else Decimal("0.00")
        close_d = closing if direction == "借" else Decimal("0.00")
        close_c = closing if direction == "贷" else Decimal("0.00")
        # 余额出现反方向（红字）时如实反映
        if direction == "借" and closing < 0:
            close_d, close_c = Decimal("0.00"), -closing
            issues.append(f"{code} {rec['name']} 出现贷方余额 {fm(-closing)}，请核实是否为红字或科目用错")
        if direction == "贷" and closing < 0:
            close_d, close_c = -closing, Decimal("0.00")
            issues.append(f"{code} {rec['name']} 出现借方余额 {fm(-closing)}，请核实是否为红字或科目用错")

        total_open_d += open_d
        total_open_c += open_c
        total_deb += rec["debit"]
        total_cre += rec["credit"]
        total_close_d += close_d
        total_close_c += close_c
        rows.append({
            "科目编码": code,
            "科目名称": rec["name"],
            "限定性": rec["fund"],
            "期初借方": f2(open_d),
            "期初贷方": f2(open_c),
            "本期借方": f2(rec["debit"]),
            "本期贷方": f2(rec["credit"]),
            "期末借方": f2(close_d),
            "期末贷方": f2(close_c),
        })

    skipped = getattr(book, "skipped", {"debit": Decimal("0.00"), "credit": Decimal("0.00")})
    rows.append({
        "科目编码": "合计", "科目名称": "", "限定性": "",
        "期初借方": f2(total_open_d), "期初贷方": f2(total_open_c),
        "本期借方": f2(total_deb), "本期贷方": f2(total_cre),
        "期末借方": f2(total_close_d), "期末贷方": f2(total_close_c),
    })
    check_deb = total_deb + skipped["debit"]
    check_cre = total_cre + skipped["credit"]
    if abs(check_deb - check_cre) > Decimal("0.01"):
        issues.append(f"本期借贷发生额不平：借方 {fm(check_deb)} / 贷方 {fm(check_cre)}（已含结转分录）")
    if skipped["debit"] or skipped["credit"]:
        issues_note = None
    if abs(total_close_d - total_close_c) > Decimal("0.01"):
        issues.append(f"期末余额不平：借方 {fm(total_close_d)} / 贷方 {fm(total_close_c)}")
    return rows, issues


def main() -> int:
    parser = argparse.ArgumentParser(description="凭证 → 明细账 / 科目余额表 / 试算平衡")
    parser.add_argument("--vouchers", required=True, help="凭证 CSV")
    parser.add_argument("--opening", help="上年结转的科目余额表 CSV（可选）")
    parser.add_argument("--out-dir", default="out", help="输出目录")
    parser.add_argument("--org-name", default="", help="机构名称")
    parser.add_argument("--period", default="", help="会计期间，如 2026-01 至 2026-12")
    args = parser.parse_args()

    vouchers, issues = load_vouchers(args.vouchers)
    if not vouchers:
        print("❌ 没有可处理的有效分录，请检查凭证文件字段")
        return 1

    out = Path(args.out_dir)
    out.mkdir(parents=True, exist_ok=True)

    vouchers.sort(key=lambda r: (r["日期"], r["凭证号"]))
    detail_rows = []
    for row in vouchers:
        detail_rows.append({
            "日期": row["日期"], "凭证号": row["凭证号"], "摘要": row["摘要"],
            "科目编码": row["科目编码"], "科目名称": row["科目名称"],
            "借方金额": f2(row["借方金额"]), "贷方金额": f2(row["贷方金额"]),
            "项目": row["项目"], "限定性": row["限定性"], "往来单位": row["往来单位"],
        })
    write_csv(str(out / "明细账.csv"), detail_rows)

    groups = group_balance(vouchers)
    for vno, rec in groups.items():
        if abs(rec["debit"] - rec["credit"]) > Decimal("0.01"):
            issues.append(f"凭证 {vno} 借贷不平：借 {fm(rec['debit'])} / 贷 {fm(rec['credit'])}，差 {fm(rec['debit'] - rec['credit'])}")
    dup = {}
    for row in vouchers:
        if row["凭证号"]:
            dup.setdefault(row["凭证号"], set()).add(row["日期"])
    for vno, dates in dup.items():
        if len(dates) > 1:
            issues.append(f"凭证号 {vno} 出现在多个日期 {sorted(dates)}，请确认是否重号")

    book = build_balance(vouchers, args.opening)
    book.save(str(out / "科目余额表.csv"))

    tb_rows, tb_issues = trial_balance(book)
    write_csv(str(out / "试算平衡表.csv"), tb_rows)
    issues.extend(tb_issues)

    income_total = sum((book.net(c) for c in coa.INCOME_CODES), Decimal("0.00"))
    expense_total = sum((book.net(c) for c in coa.EXPENSE_CODES), Decimal("0.00"))

    lines = [
        f"# 账务体检报告{' · ' + args.org_name if args.org_name else ''}",
        "",
        f"- 会计期间：{args.period or '未注明'}",
        f"- 凭证行数：{len(vouchers)}",
        f"- 凭证张数：{len(groups)}",
        f"- 收入合计：{fm(income_total)} 元",
        f"- 费用合计：{fm(expense_total)} 元",
        f"- 本期结余：{fm(income_total - expense_total)} 元",
        f"- 问题数：{len(issues)}",
        "",
        "## 检查结果",
        "",
    ]
    if issues:
        for item in issues:
            lines.append(f"- ⚠️ {item}")
    else:
        lines.append("- ✅ 借贷平衡、科目合法、凭证号无重号")
    lines += [
        "",
        "## 下一步",
        "",
        "1. 用 `make_statements.py --balances 科目余额表.csv` 生成三张法定报表。",
        "2. 用 `compliance.py --vouchers 凭证.csv` 做合规校验（R1–R17）。",
        "3. 月末计提折旧摊销、结转收入费用后，重新跑一次本脚本确认余额表。",
        "",
        "> 金额、日期、凭证号三项核心字段入账前须人工复核。",
    ]
    write_text(str(out / "账务体检.md"), "\n".join(lines))

    print(f"✅ 已生成：{out/'明细账.csv'}、{out/'科目余额表.csv'}、{out/'试算平衡表.csv'}、{out/'账务体检.md'}")
    print(f"   凭证 {len(groups)} 张 / 分录 {len(vouchers)} 行，问题 {len(issues)} 项")
    if issues:
        for item in issues[:10]:
            print(f"   ⚠️ {item}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())