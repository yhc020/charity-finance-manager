#!/usr/bin/env python3
"""make_statements.py —— 科目余额表 → 三张法定报表（会民非01/02/03表）+ 勾稽校验

用法：
    python make_statements.py --balances 科目余额表.csv --org-name "某某基金会" --year 2026
    python make_statements.py --balances 科目余额表.csv --bank-flow 银行流水.csv --out 报表.xlsx
    python make_statements.py --balances 本月余额.csv --ytd-balances 本年累计余额.csv

输出：
    财务报表.xlsx      资产负债表 / 业务活动表 / 现金流量表 / 勾稽校验
    报表编制说明.md     勾稽结果、口径提示、三类费用速览
"""

from __future__ import annotations

import argparse
import sys
from decimal import Decimal
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import coa
from coa import (BalanceBook, BS_ASSET_LINES, BS_LIABILITY_LINES, build_balance_sheet,
                 build_income_statement, check_statements, f2, fm, money, pct,
                 read_csv, write_text)
from xlsx_writer import Workbook


def money_cells(rows: list[list]) -> list[list]:
    """把 Decimal 转 float，空字符串保持空。"""
    out = []
    for row in rows:
        out.append([float(v) if isinstance(v, Decimal) else v for v in row])
    return out


def balance_sheet_rows(book: BalanceBook) -> tuple[list[list], dict, dict, list[str]]:
    closing, notes = build_balance_sheet(book, "closing")
    opening, _ = build_balance_sheet(book, "opening")

    asset_names = [n for n, s, f, sub in BS_ASSET_LINES if f is not None]
    liab_names = [n for n, s, f, sub in BS_LIABILITY_LINES if f is not None]

    rows: list[list] = [["资 产", "年初余额", "期末余额", "负债和净资产", "年初余额", "期末余额"]]
    for i in range(max(len(asset_names), len(liab_names))):
        a = asset_names[i] if i < len(asset_names) else ""
        l = liab_names[i] if i < len(liab_names) else ""
        a_open = opening.get(a, "") if a else ""
        a_close = closing.get(a, "") if a else ""
        l_open = opening.get(l, "") if l else ""
        l_close = closing.get(l, "") if l else ""
        rows.append([a, a_open, a_close, l, l_open, l_close])
    return money_cells(rows), closing, opening, notes


def income_rows(is_data: dict, is_ytd: dict | None) -> list[list]:
    rows: list[list] = []
    rows.append(["项 目", "非限定性", "限定性", "合计", "非限定性(累计)", "限定性(累计)", "合计(累计)"])

    rows.append(["一、收 入", "", "", "", "", "", ""])
    for i, item in enumerate(is_data["income"]):
        y = is_ytd["income"][i] if is_ytd else item
        rows.append([f"　{item['name']}", item["non"], item["lim"], item["total"],
                     y["non"], y["lim"], y["total"]])
    it = is_data["income_total"]
    yt = is_ytd["income_total"] if is_ytd else it
    rows.append(["　收入合计", it["non"], it["lim"], it["total"], yt["non"], yt["lim"], yt["total"]])

    rows.append(["二、费 用", "", "", "", "", "", ""])
    for i, item in enumerate(is_data["expense"]):
        y = is_ytd["expense"][i] if is_ytd else item
        rows.append([f"　{item['name']}", item["non"], item["lim"], item["total"],
                     y["non"], y["lim"], y["total"]])
    et = is_data["expense_total"]
    yet = is_ytd["expense_total"] if is_ytd else et
    rows.append(["　费用合计", et["non"], et["lim"], et["total"], yet["non"], yet["lim"], yet["total"]])

    rc = is_data["reclass"]
    yrc = is_ytd["reclass"] if is_ytd else rc
    rows.append(["三、限定性净资产转为非限定性净资产", rc["limit_to_free"], "", rc["limit_to_free"],
                 yrc["limit_to_free"], "", yrc["limit_to_free"]])
    rows.append(["四、非限定性净资产转为限定性净资产", "", rc["free_to_limit"], rc["free_to_limit"],
                 "", yrc["free_to_limit"], yrc["free_to_limit"]])
    rows.append(["五、以前年度净资产调整", rc["prior_adjust"], "", rc["prior_adjust"],
                 yrc["prior_adjust"], "", yrc["prior_adjust"]])
    ch = is_data["change"]
    ych = is_ytd["change"] if is_ytd else ch
    rows.append(["六、净资产变动额", ch, "", ch, ych, "", ych])
    return money_cells(rows)


def build_notes(book: BalanceBook, bs: dict, is_data: dict, checks, cf_net=None) -> list[str]:
    lines = [
        "# 会计报表编制说明",
        "",
        "> 依据《民间非营利组织会计制度》（财会〔2024〕25号，2026-01-01 施行）会民非 01/02/03 表格式生成。",
        "> 金额、日期、凭证号三项核心字段入账前须人工复核；对外披露以负责人签批件为准。",
        "",
        "## 一、勾稽校验",
        "",
        "| 校验项 | 结果 | 说明 |",
        "|---|---|---|",
    ]
    for name, ok, detail in checks:
        lines.append(f"| {name} | {'✅ 通过' if ok else '❌ 未通过'} | {detail} |")

    lines += ["", "## 二、关键指标", ""]
    income_total = is_data["income_total"]["total"]
    expense_total = is_data["expense_total"]["total"]
    lines.append(f"- 收入合计：{fm(income_total)} 元（非限定 {fm(is_data['income_total']['non'])} / 限定 {fm(is_data['income_total']['lim'])}）")
    lines.append(f"- 费用合计：{fm(expense_total)} 元（非限定 {fm(is_data['expense_total']['non'])} / 限定 {fm(is_data['expense_total']['lim'])}）")
    lines.append(f"- 本期净资产变动：{fm(is_data['change'])} 元")
    net_assets = bs.get("净资产合计", Decimal("0.00"))
    lines.append(f"- 期末净资产：{fm(net_assets)} 元（非限定 {fm(bs.get('非限定性净资产'))} / 限定 {fm(bs.get('限定性净资产'))}）")
    biz_cost = next((r["total"] for r in is_data["expense"] if r["code"] == "5101"), Decimal("0.00"))
    admin = next((r["total"] for r in is_data["expense"] if r["code"] == "5301"), Decimal("0.00"))
    fundraising = next((r["total"] for r in is_data["expense"] if r["code"] == "5401"), Decimal("0.00"))
    lines.append(f"- 三类费用：业务活动成本 {fm(biz_cost)} / 管理费用 {fm(admin)} / 筹资费用 {fm(fundraising)}")
    if expense_total:
        lines.append(f"- 管理费用率：{pct(admin / expense_total)}（民发〔2026〕12号上限见 compliance.py）")
    if bs.get("资产总计"):
        lines.append(f"- 资产负债率：{pct(bs.get('负债合计', Decimal('0.00')) / bs.get('资产总计'))}")

    lines += ["", "## 三、口径提示", ""]
    lines.append("- 业务活动表「本月数」取本期发生额；若本表按年度编制，则「本年累计数」与「本月数」一致。")
    lines.append("- 限定性收入与限定性费用分别列示；期末限定性余额即尚未使用的限定资金。")
    lines.append("- 「以前年度净资产调整」仅限制度允许的差错更正与政策变更追溯调整，不得用于调节当年收支。")
    if cf_net is not None:
        lines.append(f"- 现金流量表净增加额 {fm(cf_net)} 元，应与货币资金期末减年初（剔除受托代理）核对。")
    else:
        lines.append("- 未传入银行流水：现金流量表需用 `cashflow.py` 单独编制，不得以收入费用估算代替。")
    return lines


def main() -> int:
    parser = argparse.ArgumentParser(description="科目余额表 → 三张法定报表")
    parser.add_argument("--balances", required=True, help="科目余额表 CSV")
    parser.add_argument("--ytd-balances", help="本年累计余额表 CSV（用于业务活动表累计列）")
    parser.add_argument("--bank-flow", help="银行流水 CSV（可选，生成现金流量表）")
    parser.add_argument("--org-name", default="", help="机构名称")
    parser.add_argument("--year", default="", help="会计年度")
    parser.add_argument("--out", default="财务报表.xlsx", help="输出 xlsx")
    parser.add_argument("--out-dir", default="out", help="说明文件输出目录")
    args = parser.parse_args()

    book = BalanceBook.from_csv(args.balances)
    if not book.items:
        print("❌ 科目余额表为空")
        return 1

    bs_rows, bs_close, bs_open, notes = balance_sheet_rows(book)
    is_data = build_income_statement(book)
    is_ytd = None
    if args.ytd_balances:
        ytd_book = BalanceBook.from_csv(args.ytd_balances)
        is_ytd = build_income_statement(ytd_book)

    cf_net = None
    cf_sheet = None
    if args.bank_flow:
        import cashflow  # 同目录模块
        bank_rows = cashflow.load_bank(args.bank_flow)
        totals, details = cashflow.run(bank_rows)
        cf_net = sum((totals[c] if coa.CF_MAP[c]["direction"] == "流入" else -totals[c]
                      for c in coa.CF_MAP), Decimal("0.00"))
        cf_sheet = cashflow.build_statement_rows(totals)

    checks = check_statements(book, bs_close, is_data)
    if cf_net is not None:
        cash_open = bs_open.get("货币资金", Decimal("0.00"))
        cash_close = bs_close.get("货币资金", Decimal("0.00"))
        diff = (cash_close - cash_open) - cf_net
        checks.append(("现金流量净额与货币资金变动", abs(diff) <= Decimal("0.01"),
                       f"货币资金变动 {fm(cash_close - cash_open)} / 现金流净额 {fm(cf_net)}，差异 {fm(diff)}"))

    wb = Workbook()
    head = [
        [f"{args.org_name} 资产负债表" if args.org_name else "资产负债表"],
        [f"会民非01表　　编制单位：{args.org_name or '　'}　　年度：{args.year or '　'}　　单位：元"],
    ]
    wb.add_sheet("资产负债表", head + [r for r in bs_rows], title_rows=2, header_rows=1,
                 widths=[26, 16, 16, 26, 16, 16], money_cols={1, 2, 4, 5})

    is_head = [
        [f"{args.org_name} 业务活动表" if args.org_name else "业务活动表"],
        [f"会民非02表　　编制单位：{args.org_name or '　'}　　期间：{args.year or '　'}　　单位：元"],
        ["项 目", "非限定性", "限定性", "合计", "非限定性(累计)", "限定性(累计)", "合计(累计)"],
    ]
    is_body = income_rows(is_data, is_ytd)[1:]
    wb.add_sheet("业务活动表", is_head + is_body, title_rows=2, header_rows=1,
                 widths=[34, 15, 15, 15, 16, 16, 16], money_cols={1, 2, 3, 4, 5, 6})

    if cf_sheet:
        cf_head = [
            [f"{args.org_name} 现金流量表" if args.org_name else "现金流量表"],
            [f"会民非03表　　编制单位：{args.org_name or '　'}　　年度：{args.year or '　'}　　单位：元"],
        ]
        wb.add_sheet("现金流量表", cf_head + cf_sheet, title_rows=2, header_rows=1,
                     widths=[52, 18, 12], money_cols={1})

    check_rows = [["校验项", "结果", "说明"]]
    for name, ok, detail in checks:
        check_rows.append([name, "通过" if ok else "未通过", detail])
    wb.add_sheet("勾稽校验", check_rows, widths=[30, 10, 70])
    wb.save(args.out)

    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    write_text(str(out_dir / "报表编制说明.md"), "\n".join(build_notes(book, bs_close, is_data, checks, cf_net)))
    _, is_rows = None, None

    print(f"✅ 三张报表已生成：{args.out}")
    for name, ok, detail in checks:
        print(f"   {'✅' if ok else '❌'} {name}：{detail}")
    return 0 if all(ok for _, ok, _ in checks) else 2


if __name__ == "__main__":
    raise SystemExit(main())