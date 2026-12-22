#!/usr/bin/env python3
"""fundplan.py —— 资金规划：流向分析 + 现金流滚动预测 + 跑道预警 + 可视化

用法：
    python fundplan.py --vouchers 凭证.csv --bank-flow 银行流水.csv --months 6 \
        --out 资金规划报告.xlsx --html 资金规划看板.html
    python fundplan.py --bank-flow 银行流水.csv --opening-cash 1200000 --months 12

输出：
    资金规划报告.xlsx  项目流向 / 限定性流向 / 月度收支 / 滚动预测 / 指标
    资金规划看板.html  单文件、无外部依赖，理事会可直接看
"""

from __future__ import annotations

import argparse
import sys
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import coa
from coa import (BalanceBook, CATEGORY, f2, fm, money, norm_fund, pct,
                 read_csv, write_csv, write_text)
from xlsx_writer import Workbook


def month_key(text: str) -> str:
    return (text or "")[:7]


def prev_month(key: str, step: int = 1) -> str:
    year, month = int(key[:4]), int(key[5:7])
    month -= step
    while month <= 0:
        month += 12
        year -= 1
    return f"{year:04d}-{month:02d}"


def add_month(key: str, step: int = 1) -> str:
    year, month = int(key[:4]), int(key[5:7])
    month += step
    while month > 12:
        month -= 12
        year += 1
    return f"{year:04d}-{month:02d}"


def project_flows(vouchers: list[dict]) -> tuple[list[dict], list[dict]]:
    by_project: dict[str, dict] = defaultdict(lambda: {"income": Decimal("0"), "expense": Decimal("0"),
                                                        "limited": Decimal("0"), "unlimited": Decimal("0")})
    by_fund = {"限定": {"income": Decimal("0"), "expense": Decimal("0")},
               "非限定": {"income": Decimal("0"), "expense": Decimal("0")}}
    for row in vouchers:
        if any(k in (row.get("摘要") or "") for k in ("结转", "结账")):
            continue
        code = coa.guess_code(row.get("科目编码") or "")
        cat = CATEGORY.get(code)
        project = (row.get("项目") or "未分配项目").strip()
        fund = norm_fund(row.get("限定性") or "")
        if cat == "收入":
            amount = money(row.get("贷方金额") or 0) - money(row.get("借方金额") or 0)
            by_project[project]["income"] += amount
            by_fund[fund or "非限定"]["income"] += amount
            if fund == "限定":
                by_project[project]["limited"] += amount
            else:
                by_project[project]["unlimited"] += amount
        elif cat == "费用":
            amount = money(row.get("借方金额") or 0) - money(row.get("贷方金额") or 0)
            by_project[project]["expense"] += amount
            by_fund[fund or "非限定"]["expense"] += amount
    project_rows = []
    for name, rec in sorted(by_project.items(), key=lambda x: -(x[1]["expense"])):
        project_rows.append({
            "项目": name,
            "收入": rec["income"], "其中限定性收入": rec["limited"], "其中非限定性收入": rec["unlimited"],
            "支出": rec["expense"], "净额": rec["income"] - rec["expense"],
            "支出占比": None,
        })
    total_expense = sum((r["支出"] for r in project_rows), Decimal("0.00")) or Decimal("1")
    for r in project_rows:
        r["支出占比"] = float(r["支出"] / total_expense)
    fund_rows = [{"资金性质": k, "收入": v["income"], "支出": v["expense"],
                  "净额": v["income"] - v["expense"]} for k, v in by_fund.items()]
    return project_rows, fund_rows


def monthly_from_bank(bank: list[dict]) -> list[dict]:
    months: dict[str, dict] = defaultdict(lambda: {"in": Decimal("0"), "out": Decimal("0"), "last": Decimal("0"), "count": 0})
    for row in bank:
        key = month_key(str(row.get("日期") or ""))
        if len(key) != 7:
            continue
        inflow = money(row.get("收入金额") or 0)
        outflow = money(row.get("支出金额") or 0)
        months[key]["in"] += inflow
        months[key]["out"] += outflow
        months[key]["count"] += 1
        balance = money(row.get("余额") or 0)
        if balance > 0:
            months[key]["last"] = balance
    ordered = sorted(months)
    rows = []
    for key in ordered:
        rec = months[key]
        rows.append({"月份": key, "流入": rec["in"], "流出": rec["out"],
                     "净额": rec["in"] - rec["out"], "期末余额": rec["last"], "笔数": rec["count"]})
    return rows


def forecast(history: list[dict], opening_cash: Decimal, months: int = 6,
             inflow_factor: float = 1.0, outflow_factor: float = 1.0) -> list[dict]:
    recent = history[-3:] if len(history) >= 3 else history
    if recent:
        avg_in = sum((r["流入"] for r in recent), Decimal("0")) / len(recent)
        avg_out = sum((r["流出"] for r in recent), Decimal("0")) / len(recent)
    else:
        avg_in = avg_out = Decimal("0")
    avg_in *= Decimal(str(inflow_factor))
    avg_out *= Decimal(str(outflow_factor))
    cash = opening_cash
    start = history[-1]["月份"] if history else date.today().strftime("%Y-%m")
    rows = []
    for i in range(1, months + 1):
        cash = cash + avg_in - avg_out
        rows.append({"月份": add_month(start, i), "预计流入": avg_in, "预计流出": avg_out,
                     "预计净额": avg_in - avg_out, "预计期末现金": cash})
    return rows


def svg_line(points: list[tuple[str, float]], width: int = 720, height: int = 220) -> str:
    if not points:
        return ""
    values = [p[1] for p in points]
    vmax = max(values + [0])
    vmin = min(values + [0])
    span = (vmax - vmin) or 1
    pad = 40
    step = (width - pad * 2) / max(len(points) - 1, 1)
    coords = []
    for i, (label, value) in enumerate(points):
        x = pad + step * i
        y = height - pad - (value - vmin) / span * (height - pad * 1.6)
        coords.append((x, y, label, value))
    path = " ".join(f"{'M' if i == 0 else 'L'}{x:.1f},{y:.1f}" for i, (x, y, _, _) in enumerate(coords))
    area = path + f" L{coords[-1][0]:.1f},{height - pad} L{coords[0][0]:.1f},{height - pad} Z"
    zero_y = height - pad - (0 - vmin) / span * (height - pad * 1.6)
    labels = "".join(
        f'<text x="{x:.0f}" y="{height - 14}" text-anchor="middle" font-size="10" fill="#8a8f98">{label[2:]}</text>'
        for x, _, label, _ in coords
    )
    dots = "".join(f'<circle cx="{x:.1f}" cy="{y:.1f}" r="3.2" fill="#2f6f4e"/>' for x, y, _, _ in coords)
    y_top = height - pad - (vmax - vmin) / span * (height - pad * 1.6)
    y_labels = (
        f'<text x="{pad - 6}" y="{y_top + 4:.0f}" text-anchor="end" font-size="10" fill="#8a8f98">{vmax/10000:.0f}万</text>'
        f'<text x="{pad - 6}" y="{height - pad}" text-anchor="end" font-size="10" fill="#8a8f98">{vmin/10000:.0f}万</text>'
    )
    return (
        f'<svg viewBox="0 0 {width} {height}" role="img" aria-label="现金余额预测" style="width:100%;height:auto">'
        f"{y_labels}"
        f'<line x1="{pad}" y1="{zero_y:.1f}" x2="{width - pad}" y2="{zero_y:.1f}" stroke="#d7ded9" stroke-dasharray="4 4"/>'
        f'<path d="{area}" fill="#e8f0ea"/>'
        f'<path d="{path}" fill="none" stroke="#2f6f4e" stroke-width="2.4"/>'
        f"{dots}{labels}"
        "</svg>"
    )


def svg_bars(rows: list[dict], width: int = 720) -> str:
    if not rows:
        return ""
    height = 60 + len(rows) * 34
    max_value = max((float(r["支出"]) for r in rows), default=1) or 1
    parts = []
    for i, r in enumerate(rows):
        y = 24 + i * 34
        bar_w = float(r["支出"]) / max_value * (width - 300)
        parts.append(
            f'<text x="0" y="{y + 13}" font-size="12" fill="#4b5563">{r["项目"][:14]}</text>'
            f'<rect x="150" y="{y}" width="{bar_w:.1f}" height="18" rx="4" fill="#3d6f8e" opacity="0.85"/>'
            f'<text x="{150 + bar_w + 8:.0f}" y="{y + 13}" font-size="11" fill="#6b7280">{fm(r["支出"])}</text>'
        )
    return f'<svg viewBox="0 0 {width} {height}" role="img" aria-label="项目支出分布" style="width:100%;height:auto">{"".join(parts)}</svg>'


def build_html(org_name: str, project_rows: list[dict], fund_rows: list[dict],
               history: list[dict], base_fc: list[dict], pess_fc: list[dict],
               metrics: dict) -> str:
    points = [(r["月份"], float(r["预计期末现金"])) for r in base_fc]
    project_table = "".join(
        f"<tr><td>{r['项目']}</td><td>{fm(r['收入'])}</td><td>{fm(r['支出'])}</td>"
        f"<td>{fm(r['净额'])}</td><td>{pct(r['支出占比'])}</td></tr>" for r in project_rows[:10]
    )
    fund_table = "".join(
        f"<tr><td>{r['资金性质']}</td><td>{fm(r['收入'])}</td><td>{fm(r['支出'])}</td><td>{fm(r['净额'])}</td></tr>"
        for r in fund_rows
    )
    forecast_table = "".join(
        f"<tr><td>{r['月份']}</td><td>{fm(r['预计流入'])}</td><td>{fm(r['预计流出'])}</td>"
        f"<td>{fm(r['预计净额'])}</td><td>{fm(r['预计期末现金'])}</td></tr>" for r in base_fc
    )
    runway = metrics.get("runway")
    alert = metrics.get("alert") or ""
    alert_color = "#a3342b" if runway is not None and runway < 3 else ("#c47a2c" if runway is not None and runway < 6 else "#2f6f4e")
    warning_block = (f'<div class="banner" style="border-color:{alert_color};color:{alert_color}">{alert}</div>'
                     if alert else "")
    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{org_name or '机构'} 资金规划看板</title>
<style>
:root {{ --ink:#243028; --muted:#6b7280; --line:#e3e9e4; --bg:#f6f8f6; }}
* {{ box-sizing:border-box; }}
body {{ margin:0; background:var(--bg); color:var(--ink);
  font-family:"PingFang SC","Microsoft YaHei","Noto Sans SC",system-ui,sans-serif; line-height:1.65; }}
.wrap {{ max-width:1060px; margin:0 auto; padding:28px 20px 48px; }}
h1 {{ font-size:23px; margin:0 0 4px; }}
.sub {{ color:var(--muted); font-size:13px; }}
.cards {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(180px,1fr)); gap:14px; margin:22px 0; }}
.card {{ background:#fff; border:1px solid var(--line); border-radius:14px; padding:16px 18px; }}
.card .label {{ color:var(--muted); font-size:12px; letter-spacing:.5px; }}
.card .value {{ font-size:24px; font-weight:800; margin-top:6px; }}
.card .hint {{ color:var(--muted); font-size:12px; margin-top:4px; }}
.panel {{ background:#fff; border:1px solid var(--line); border-radius:14px; padding:18px 20px; margin-bottom:18px; }}
.panel h2 {{ font-size:14px; color:var(--muted); letter-spacing:1px; margin:0 0 14px; font-weight:600; }}
table {{ width:100%; border-collapse:collapse; font-size:13px; }}
th,td {{ padding:8px 6px; border-bottom:1px solid var(--line); text-align:right; }}
th:first-child, td:first-child {{ text-align:left; }}
th {{ color:var(--muted); font-weight:600; font-size:12px; }}
.banner {{ background:#fff; border:1px solid; border-radius:10px; padding:12px 16px; font-size:13px; margin-bottom:16px; }}
.note {{ color:var(--muted); font-size:12px; margin-top:10px; }}
</style>
</head>
<body>
<div class="wrap">
  <h1>资金规划看板</h1>
  <div class="sub">{org_name or '机构名称待填'} · 生成于 {datetime.now().strftime('%Y-%m-%d %H:%M')}</div>

  {warning_block}

  <div class="cards">
    <div class="card"><div class="label">当前可用现金</div><div class="value">{fm(metrics.get('cash', 0))}</div><div class="hint">货币资金合计（元）</div></div>
    <div class="card"><div class="label">月均净额</div><div class="value" style="color:{'#a3342b' if metrics.get('avg_net',0) < 0 else '#2f6f4e'}">{fm(metrics.get('avg_net', 0))}</div><div class="hint">近 3 个月平均（元/月）</div></div>
    <div class="card"><div class="label">资金跑道</div><div class="value" style="color:{alert_color}">{'—' if runway is None else f'{runway:.1f} 个月'}</div><div class="hint">现金 ÷ 月均净流出</div></div>
    <div class="card"><div class="label">燃烧率</div><div class="value">{fm(metrics.get('burn', 0))}</div><div class="hint">月均净流出（元/月）</div></div>
  </div>

  <section class="panel">
    <h2>现金余额预测（基准情景 · 虚线为零线）</h2>
    {svg_line(points)}
    <div class="note">预测方法：取近 3 个月银行流水月均流入/流出，滚动推演未来 {len(base_fc)} 个月；不含未签约的预期捐赠。</div>
  </section>

  <section class="panel">
    <h2>滚动预测明细（基准情景）</h2>
    <table><thead><tr><th>月份</th><th>预计流入</th><th>预计流出</th><th>预计净额</th><th>预计期末现金</th></tr></thead>
    <tbody>{forecast_table}</tbody></table>
  </section>

  <section class="panel">
    <h2>资金流向 · 按项目</h2>
    {svg_bars(project_rows)}
    <table style="margin-top:14px"><thead><tr><th>项目</th><th>收入</th><th>支出</th><th>净额</th><th>支出占比</th></tr></thead>
    <tbody>{project_table}</tbody></table>
  </section>

  <section class="panel">
    <h2>资金流向 · 按限定性</h2>
    <table><thead><tr><th>资金性质</th><th>收入</th><th>支出</th><th>净额</th></tr></thead>
    <tbody>{fund_table}</tbody></table>
    <div class="note">限定性资金结余只能按捐赠协议使用；非限定性紧张时不得挪用限定资金填补。</div>
  </section>

  <section class="panel">
    <h2>情景对比</h2>
    <table><thead><tr><th>月份</th><th>基准情景期末现金</th><th>压力情景期末现金（流入 -20%，流出 +10%）</th></tr></thead>
    <tbody>{''.join(f"<tr><td>{b['月份']}</td><td>{fm(b['预计期末现金'])}</td><td>{fm(p['预计期末现金'])}</td></tr>" for b, p in zip(base_fc, pess_fc))}</tbody></table>
    <div class="note">压力情景用于回答「如果募款放缓两成，还能撑多久」。</div>
  </section>

  <div class="note">本看板基于历史流水推演，不构成收益承诺；重大资金决策须经理事会审议。金额单位：人民币元。</div>
</div>
</body>
</html>"""


def main() -> int:
    parser = argparse.ArgumentParser(description="资金规划与现金流预测")
    parser.add_argument("--vouchers")
    parser.add_argument("--bank-flow")
    parser.add_argument("--balances")
    parser.add_argument("--opening-cash", default=0, help="起始现金（无余额表时必填）")
    parser.add_argument("--months", type=int, default=6)
    parser.add_argument("--out", default="资金规划报告.xlsx")
    parser.add_argument("--html", default="资金规划看板.html")
    parser.add_argument("--org-name", default="")
    parser.add_argument("--out-dir", default="out")
    args = parser.parse_args()

    vouchers = read_csv(args.vouchers) if args.vouchers else []
    bank = read_csv(args.bank_flow) if args.bank_flow else []
    if not vouchers and not bank:
        print("❌ 至少提供 --vouchers 或 --bank-flow")
        return 1

    project_rows, fund_rows = project_flows(vouchers)
    history = monthly_from_bank(bank)
    cash = money(args.opening_cash or 0)
    if args.balances:
        book = BalanceBook.from_csv(args.balances)
        cash = book.closing("1001") + book.closing("1002") + book.closing("1009")
    elif history and not args.opening_cash:
        cash = history[-1]["期末余额"] or Decimal("0.00")

    base_fc = forecast(history, cash, args.months, 1.0, 1.0)
    pess_fc = forecast(history, cash, args.months, 0.8, 1.1)
    recent = history[-3:] if len(history) >= 3 else history
    avg_in = sum((r["流入"] for r in recent), Decimal("0")) / len(recent) if recent else Decimal("0")
    avg_out = sum((r["流出"] for r in recent), Decimal("0")) / len(recent) if recent else Decimal("0")
    avg_net = avg_in - avg_out
    burn = -avg_net if avg_net < 0 else Decimal("0")
    runway = (cash / burn) if burn > 0 else None
    alert = ""
    if not bank:
        alert = "未提供银行流水：本报告仅含项目流向，现金流预测与跑道无法计算，请补充流水后重跑。"
    if runway is not None and runway < 3:
        alert = f"⚠️ 资金跑道约 {runway:.1f} 个月（<3）：建议立即启动应急募款、压缩非必要支出，并与资助方沟通拨付节奏。"
    elif runway is not None and runway < 6:
        alert = f"资金跑道约 {runway:.1f} 个月（<6）：建议按月监控现金流，提前锁定下一笔大额收入。"

    metrics = {"cash": cash, "avg_in": avg_in, "avg_out": avg_out, "avg_net": avg_net,
               "burn": burn, "runway": runway, "alert": alert}

    wb = Workbook()
    wb.add_sheet("资金指标", [["指标", "数值", "说明"],
                            ["当前可用现金", float(cash), "货币资金合计"],
                            ["月均流入", float(avg_in), "近3个月"],
                            ["月均流出", float(avg_out), "近3个月"],
                            ["月均净额", float(avg_net), ""],
                            ["燃烧率", float(burn), "净额为负时的月均净流出"],
                            ["资金跑道（月）", float(runway) if runway is not None else "—", "现金÷燃烧率"]],
                 widths=[20, 18, 34], money_cols={1})
    wb.add_sheet("项目流向", [["项目", "收入", "其中限定性收入", "其中非限定性收入", "支出", "净额", "支出占比"]]
                 + [[r["项目"], float(r["收入"]), float(r["其中限定性收入"]), float(r["其中非限定性收入"]),
                     float(r["支出"]), float(r["净额"]), r["支出占比"]] for r in project_rows],
                 widths=[24, 16, 18, 18, 16, 16, 12], money_cols={1, 2, 3, 4, 5}, percent_cols={6})
    wb.add_sheet("限定性流向", [["资金性质", "收入", "支出", "净额"]]
                 + [[r["资金性质"], float(r["收入"]), float(r["支出"]), float(r["净额"])] for r in fund_rows],
                 widths=[16, 16, 16, 16], money_cols={1, 2, 3})
    wb.add_sheet("月度历史", [["月份", "流入", "流出", "净额", "期末余额", "笔数"]]
                 + [[r["月份"], float(r["流入"]), float(r["流出"]), float(r["净额"]), float(r["期末余额"]), r["笔数"]]
                    for r in history], widths=[12, 16, 16, 16, 16, 8], money_cols={1, 2, 3, 4})
    wb.add_sheet("滚动预测", [["月份", "基准流入", "基准流出", "基准净额", "基准期末现金",
                            "压力流入", "压力流出", "压力净额", "压力期末现金"]]
                 + [[b["月份"], float(b["预计流入"]), float(b["预计流出"]), float(b["预计净额"]),
                     float(b["预计期末现金"]), float(p["预计流入"]), float(p["预计流出"]),
                     float(p["预计净额"]), float(p["预计期末现金"])] for b, p in zip(base_fc, pess_fc)],
                 widths=[12] + [15] * 8, money_cols=set(range(1, 9)))
    wb.save(args.out)

    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    label = {"cash": "当前可用现金", "avg_in": "月均流入", "avg_out": "月均流出",
             "avg_net": "月均净额", "burn": "燃烧率", "runway": "资金跑道（月）"}
    write_csv(str(out_dir / "资金指标.csv"),
              [{"指标": label.get(k, k),
                "数值": f2(v) if isinstance(v, Decimal) else ("—" if v is None else f"{v:.1f}")}
               for k, v in metrics.items() if k != "alert"])
    lines = [
        f"# 资金规划与现金流预测{' · ' + args.org_name if args.org_name else ''}",
        "",
        f"- 当前可用现金：{fm(cash)} 元",
        f"- 月均流入/流出：{fm(avg_in)} / {fm(avg_out)} 元",
        f"- 月均净额：{fm(avg_net)} 元；燃烧率：{fm(burn)} 元/月",
        f"- 资金跑道：{'无法计算（净流入）' if runway is None else f'{runway:.1f} 个月'}",
        "",
        f"{alert}" if alert else "未触发跑道预警。",
        "",
        "## 决策建议",
        "",
        "- 跑道 <3 个月：启动应急募款、压缩非必要支出、与资助方沟通拨付节奏；不得挪用限定资金。",
        "- 限定性有盈余而非限定性紧张：可依法统筹但不得改变限定用途，建议向主要捐赠人说明并争取非限定支持。",
        "- 单一项目支出占比 >70%：提示项目集中风险，需评估续约与替代方案。",
        "",
        "## 预测口径",
        "",
        "- 以银行流水为数据源，取近 3 个月月均流入/流出滚动推演。",
        "- 未提供流水时，仅输出项目/限定性流向，不生成预测。",
        "- 若近 3 个月含大额一次性拨付/采购，跑道会被高估或低估，请人工剔除一次性项后复核。",
        "- 未包含未签约预期捐赠、未发生的拨款计划。",
        "- 压力情景：流入 -20%、流出 +10%。",
        "",
        "> 预测不是承诺；重大资金决策须经理事会审议并留痕。",
    ]
    if project_rows:
        top = project_rows[0]
        if top["支出占比"] and top["支出占比"] > 0.7:
            lines.append("")
            lines.append(f"- ⚠️ 项目「{top['项目']}」支出占比 {pct(top['支出占比'])}，集中度偏高。")
    write_text(str(out_dir / "资金规划说明.md"), "\n".join(lines))
    Path(args.html).write_text(build_html(args.org_name, project_rows, fund_rows, history,
                                          base_fc, pess_fc, metrics), encoding="utf-8")

    print(f"✅ 资金规划：{args.out}、{args.html}")
    print(f"   现金 {fm(cash)} 元，月均净额 {fm(avg_net)} 元，跑道 "
          f"{'—' if runway is None else f'{runway:.1f} 个月'}")
    if alert:
        print(f"   {alert}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())