#!/usr/bin/env python3
"""cashflow.py —— 现金流量表：银行流水逐笔分类（直接法）

用法：
    python cashflow.py --bank 银行流水.csv --out 现金流量表.xlsx
    python cashflow.py --bank 银行流水.csv --manual 未匹配复核.csv --out 现金流量表.xlsx

流程：自动匹配 → 导出「未匹配复核」→ 人工填 CF 编码与复核人 → --manual 重跑合并。
每笔报表项目都能在「明细对照」中反查到原始流水号。

银行流水字段：日期,流水号,账户,摘要,对方户名,收入金额,支出金额,余额,手工指定项目编码
"""

from __future__ import annotations

import argparse
import sys
from decimal import Decimal
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import coa
from coa import (CF_CODE_NAME, CF_ITEMS, CF_KEYWORDS, CF_MAP, CF_SECTIONS,
                 CF_TRANSFER, f2, fm, money, read_csv, write_csv, write_text)
from xlsx_writer import Workbook

INFLOW_CODES = [c for c, v in CF_MAP.items() if v["direction"] == "流入"]
OUTFLOW_CODES = [c for c, v in CF_MAP.items() if v["direction"] == "流出"]
TRANSFER_WORDS = ["内部划转", "账户互转", "转存", "调拨", "归集", "同城转账", "跨行转账", "网银转账"]


def classify(desc: str, counterpart: str, direction: str) -> tuple[str, float, str]:
    """返回 (CF编码, 置信度, 命中依据)。direction 为 流入/流出。"""
    text = f"{desc} {counterpart}"
    if any(w in text for w in TRANSFER_WORDS) and direction in ("流入", "流出"):
        # 仅当摘要明确是账户间划转时按内部划转处理
        if any(w in text for w in ("内部划转", "账户互转", "转存", "调拨", "归集")):
            return CF_TRANSFER, 0.9, "内部划转关键词"

    candidates = INFLOW_CODES if direction == "流入" else OUTFLOW_CODES
    best = ("", 0.0, "")
    for code, words in CF_KEYWORDS:
        if code not in candidates:
            continue
        for word in words:
            if word and word in text:
                confidence = 0.85 if len(word) >= 3 else 0.7
                if best[1] < confidence:
                    best = (code, confidence, f"关键词「{word}」")
                break
    if best[0]:
        return best
    fallback = "CF106" if direction == "流入" else "CF205"
    return fallback, 0.3, "未命中关键词，暂列其他"


def load_bank(path: str) -> list[dict]:
    rows = read_csv(path)
    result = []
    for idx, row in enumerate(rows, start=2):
        inflow = money(row.get("收入金额") or row.get("收入") or row.get("贷方") or 0)
        outflow = money(row.get("支出金额") or row.get("支出") or row.get("借方") or 0)
        if inflow == 0 and outflow == 0:
            continue
        direction = "流入" if inflow > 0 else "流出"
        amount = inflow if inflow > 0 else outflow
        manual = (row.get("手工指定项目编码") or row.get("项目编码") or "").strip().upper()
        result.append({
            "row": idx,
            "日期": (row.get("日期") or "").strip(),
            "流水号": (row.get("流水号") or row.get("交易流水号") or "").strip(),
            "账户": (row.get("账户") or row.get("银行账户") or "").strip(),
            "摘要": (row.get("摘要") or row.get("用途") or "").strip(),
            "对方户名": (row.get("对方户名") or row.get("对方单位") or "").strip(),
            "方向": direction,
            "金额": amount,
            "余额": money(row.get("余额") or 0),
            "手工指定": manual,
            "复核人": (row.get("复核人") or "").strip(),
        })
    return result


def run(bank_rows: list[dict]) -> tuple[dict, list[dict]]:
    """返回 (按编码汇总, 明细)。"""
    totals = {code: Decimal("0.00") for code in CF_MAP}
    totals[CF_TRANSFER] = Decimal("0.00")
    details = []
    for row in bank_rows:
        if row["手工指定"] and row["手工指定"] in CF_MAP:
            code, conf, reason = row["手工指定"], 1.0, "人工指定"
        else:
            code, conf, reason = classify(row["摘要"], row["对方户名"], row["方向"])
        if code != CF_TRANSFER and CF_MAP[code]["direction"] != row["方向"]:
            # 方向不符（如把支出归到流入项）→ 退化为其他项
            code = "CF106" if row["方向"] == "流入" else "CF205"
            conf, reason = 0.2, f"方向不符（原判 {code}）"
        totals[code] = totals.get(code, Decimal("0.00")) + row["金额"]
        details.append({
            "日期": row["日期"],
            "流水号": row["流水号"],
            "账户": row["账户"],
            "摘要": row["摘要"],
            "对方户名": row["对方户名"],
            "方向": row["方向"],
            "金额": f2(row["金额"]),
            "项目编码": code,
            "报表项目": CF_CODE_NAME.get(code, "内部划转（不计入）"),
            "置信度": f"{conf:.2f}",
            "匹配依据": reason,
            "复核人": row["复核人"],
            "待复核": "是" if conf < 0.6 or not row["复核人"] else "否",
        })
    return totals, details


def build_statement_rows(totals: dict) -> list[list]:
    rows: list[list] = [["项 目", "本年金额", "备注"]]
    grand = Decimal("0.00")
    for section, title in CF_SECTIONS.items():
        rows.append([title, None, None])
        inflow = outflow = Decimal("0.00")
        for code, meta in CF_MAP.items():
            if meta["section"] != section:
                continue
            value = totals.get(code, Decimal("0.00"))
            if meta["direction"] == "流入":
                inflow += value
            else:
                outflow += value
            if value != 0:
                rows.append([f"　{meta['name']}", float(value), code])
        rows.append(["　现金流入小计", float(inflow), ""])
        rows.append(["　现金流出小计", float(outflow), ""])
        rows.append([f"　{section}产生的现金流量净额", float(inflow - outflow), ""])
        grand += inflow - outflow
        rows.append(["", None, None])
    rows.append(["四、汇率变动对现金的影响额", 0.0, ""])
    rows.append(["五、现金及现金等价物净增加额", float(grand), ""])
    if totals.get(CF_TRANSFER):
        rows.append(["（其中：内部划转，不计入现金流量表）", float(totals[CF_TRANSFER]), CF_TRANSFER])
    return rows


def main() -> int:
    parser = argparse.ArgumentParser(description="银行流水 → 现金流量表")
    parser.add_argument("--bank", required=True, help="银行流水 CSV")
    parser.add_argument("--manual", help="人工复核后的流水 CSV（含手工指定项目编码）")
    parser.add_argument("--out", default="现金流量表.xlsx", help="输出 xlsx")
    parser.add_argument("--out-dir", default="out", help="配套 CSV/MD 输出目录")
    parser.add_argument("--org-name", default="", help="机构名称")
    parser.add_argument("--year", default="", help="会计年度")
    args = parser.parse_args()

    bank = load_bank(args.bank)
    if args.manual:
        manual_rows = {r.get("流水号"): r for r in read_csv(args.manual)}
        for row in bank:
            fixed = manual_rows.get(row["流水号"])
            if fixed:
                code = (fixed.get("手工指定项目编码") or "").strip().upper()
                if code in CF_MAP:
                    row["手工指定"] = code
                    row["复核人"] = fixed.get("复核人") or row["复核人"]
    if not bank:
        print("❌ 银行流水为空或字段不符")
        return 1

    totals, details = run(bank)
    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    write_csv(str(out_dir / "现金流明细对照.csv"), details)
    unmatched = [d for d in details if d["待复核"] == "是"]
    write_csv(str(out_dir / "未匹配复核.csv"),
              [{"流水号": d["流水号"], "日期": d["日期"], "摘要": d["摘要"], "对方户名": d["对方户名"],
                "方向": d["方向"], "金额": d["金额"], "项目编码": d["项目编码"],
                "报表项目": d["报表项目"], "手工指定项目编码": "", "复核人": ""} for d in unmatched])

    wb = Workbook()
    title = [[f"{args.org_name} 现金流量表（会民非03表）" if args.org_name else "现金流量表（会民非03表）"],
             [f"编制单位：{args.org_name or '　'}　　年度：{args.year or '　'}　　单位：元"]]
    wb.add_sheet("现金流量表", title + build_statement_rows(totals), header_rows=1, title_rows=2,
                 widths=[52, 18, 12], money_cols={1})
    wb.add_sheet("明细对照", [["日期", "流水号", "账户", "摘要", "对方户名", "方向", "金额",
                              "项目编码", "报表项目", "置信度", "匹配依据", "复核人", "待复核"]]
                 + [[d[k] for k in ("日期", "流水号", "账户", "摘要", "对方户名", "方向", "金额",
                                    "项目编码", "报表项目", "置信度", "匹配依据", "复核人", "待复核")] for d in details],
                 widths=[12, 18, 16, 30, 22, 8, 14, 10, 30, 8, 22, 10, 8], money_cols={6})
    wb.add_sheet("未匹配复核", [["流水号", "日期", "摘要", "对方户名", "方向", "金额", "项目编码",
                                "报表项目", "手工指定项目编码", "复核人"]]
                 + [[d["流水号"], d["日期"], d["摘要"], d["对方户名"], d["方向"], float(d["金额"]),
                     d["项目编码"], d["报表项目"], "", ""] for d in unmatched],
                 widths=[18, 12, 30, 22, 8, 14, 10, 30, 18, 10], money_cols={5})
    wb.save(args.out)

    net = sum((totals[c] if CF_MAP[c]["direction"] == "流入" else -totals[c] for c in CF_MAP),
              Decimal("0.00"))
    match_rate = 1 - (len(unmatched) / len(details)) if details else 0
    reporter = [
        "# 现金流量表编制说明（银行流水逐笔分类）",
        "",
        f"- 流水笔数：{len(details)}",
        f"- 已匹配（置信度≥0.6 且有复核人）：{len(details) - len(unmatched)}",
        f"- 待复核：{len(unmatched)}",
        f"- 自动匹配率：{match_rate:.1%}",
        f"- 现金及现金等价物净增加额：{fm(net)} 元",
        f"- 内部划转（不计入）：{fm(totals.get(CF_TRANSFER, 0))} 元",
        "",
        "## 使用说明",
        "",
        "1. 「未匹配复核.csv」中逐笔填写 `手工指定项目编码`（CF 编码见 references/11），并签复核人。",
        "2. 用 `--manual 未匹配复核.csv` 重跑，即可合并人工结果。",
        "3. 净增加额应与资产负债表「货币资金」期末减年初（剔除受托代理）一致，不一致须查明。",
        "",
        "## 待复核清单（前 20 笔）",
    ]
    for d in unmatched[:20]:
        reporter.append(f"- {d['日期']} {d['摘要'][:24]} {d['方向']} {d['金额']} → {d['报表项目']}（{d['匹配依据']}）")
    if not unmatched:
        reporter.append("- 无")
    write_text(str(out_dir / "现金流量表编制说明.md"), "\n".join(reporter))

    print(f"✅ 现金流量表：{args.out}（流水 {len(details)} 笔，待复核 {len(unmatched)} 笔，净增加 {fm(net)} 元）")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())