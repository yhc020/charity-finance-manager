#!/usr/bin/env python3
"""compliance_report.py —— 合规体检单生成器（R1–R17 → 100 分制 HTML 健康卡）

用法：
    python compliance_report.py --vouchers 凭证.csv --invoices 票据台账.csv --balances 科目余额表.csv \
        --org-type foundation_private --org-name "某某基金会" --out 合规体检单.html

输出：
    合规体检单.html    单文件、无外部依赖、正文默认可见（禁用 JS 也可读）
    合规体检单.json    总分 + 四维子分 + 风险清单，便于回归对比
"""

from __future__ import annotations

import argparse
import json
import sys
from datetime import datetime
from decimal import Decimal
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import coa
import compliance as engine
from coa import BalanceBook, money, read_csv

DIM_COLORS = {
    "核算质量": "#2f6f4e",
    "票据与内控": "#3d6f8e",
    "合规披露": "#9a6b2f",
    "资金与税务": "#7a4e7a",
}


def grade(score: float) -> tuple[str, str, str]:
    if score >= 90:
        return "优秀", "#2f6f4e", "内控与披露基本到位，保持并做季度自查"
    if score >= 80:
        return "良好", "#4a7c59", "有少量待改项，按 P1 清单逐项闭环"
    if score >= 70:
        return "合格", "#8a7221", "存在中风险项，需在 1 个月内完成整改"
    if score >= 60:
        return "预警", "#a8611f", "存在高风险项，须立即处置并报告负责人"
    return "高危", "#a3342b", "高风险集中，建议暂停相关入账/披露并外部咨询"


def svg_donut(counts: dict) -> str:
    total = sum(counts.values()) or 1
    radius = 54
    circumference = 2 * 3.1415926 * radius
    colors = {"高": "#a3342b", "中": "#c47a2c", "低": "#7d8a55", "提示": "#8a8f98"}
    offset = 0.0
    parts = []
    for level in ("高", "中", "低", "提示"):
        value = counts.get(level, 0)
        length = circumference * value / total
        parts.append(
            f'<circle r="{radius}" cx="70" cy="70" fill="none" stroke="{colors[level]}" '
            f'stroke-width="22" stroke-dasharray="{length:.2f} {circumference - length:.2f}" '
            f'stroke-dashoffset="{-offset:.2f}" transform="rotate(-90 70 70)"/>'
        )
        offset += length
    return (
        f'<svg viewBox="0 0 140 140" role="img" aria-label="风险分布">'
        f'{"".join(parts)}'
        f'<text x="70" y="66" text-anchor="middle" font-size="26" font-weight="700" fill="#243028">{sum(counts.values())}</text>'
        f'<text x="70" y="86" text-anchor="middle" font-size="11" fill="#6b7280">风险项</text>'
        "</svg>"
    )


def risk_map(findings: list[dict]) -> str:
    cells = []
    for f in findings:
        level = {"风险": f["level"], "通过": "通过", "提示": "提示"}.get(f["status"], "不适用")
        color = {"高": "#a3342b", "中": "#c47a2c", "低": "#7d8a55", "提示": "#8a8f98",
                 "通过": "#dfe7e1", "不适用": "#eef1ef"}[level]
        text_color = "#fff" if level in ("高", "中", "低", "提示") else "#6b7280"
        cells.append(
            f'<div class="cell" style="background:{color};color:{text_color}" title="{f["rule"]}：{f["evidence"][:60]}">'
            f'<span>{f["id"]}</span><small>{level}</small></div>'
        )
    return "".join(cells)


def remediation(findings: list[dict]) -> str:
    buckets = {"P0": [], "P1": [], "P2": []}
    for f in findings:
        if f["status"] != "风险":
            continue
        if f["level"] == "高":
            buckets["P0"].append(f)
        elif f["level"] == "中":
            buckets["P1"].append(f)
        else:
            buckets["P2"].append(f)
    labels = {"P0": ("P0 · 立即整改（高风险，阻断入账/披露）", "#a3342b"),
              "P1": ("P1 · 30 日内整改（中风险，须说明+审批）", "#c47a2c"),
              "P2": ("P2 · 季度内优化（低风险/提示）", "#7d8a55")}
    blocks = []
    for key in ("P0", "P1", "P2"):
        title, color = labels[key]
        items = buckets[key]
        body = "".join(
            f'<li><b>{f["id"]} {f["rule"]}</b><br><span class="ev">{f["evidence"]}</span>'
            f'<br><span class="act">→ {f["action"]}</span>'
            f'<br><span class="basis">依据：{f["basis"]}</span></li>'
            for f in items
        ) or '<li class="none">无</li>'
        blocks.append(
            f'<section class="card"><h3 style="color:{color}">{title}</h3><ul>{body}</ul></section>'
        )
    return "".join(blocks)


def build_html(org_name: str, org_type_label: str, score_value: float, dims: dict,
               counts: dict, findings: list[dict]) -> str:
    grade_name, grade_color, grade_tip = grade(score_value)
    dim_bars = "".join(
        f'<div class="dim"><div class="dim-head"><span>{name}</span><b>{value:.0f}</b></div>'
        f'<div class="track"><div class="fill" style="width:{value:.1f}%;background:{DIM_COLORS[name]}"></div></div></div>'
        for name, value in dims.items()
    )
    passed = sum(1 for f in findings if f["status"] == "通过")
    na = sum(1 for f in findings if f["status"] == "不适用")
    tips = sum(1 for f in findings if f["status"] == "提示")
    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{org_name or '机构'} 财务合规体检单</title>
<style>
:root {{ --ink:#243028; --muted:#6b7280; --line:#e3e9e4; --bg:#f6f8f6; --card:#fff; }}
* {{ box-sizing:border-box; }}
body {{ margin:0; background:var(--bg); color:var(--ink);
  font-family:"PingFang SC","Microsoft YaHei","Noto Sans SC",system-ui,sans-serif; line-height:1.7; }}
.wrap {{ max-width:1040px; margin:0 auto; padding:28px 20px 48px; }}
header.top {{ display:flex; flex-wrap:wrap; gap:20px; align-items:flex-end; justify-content:space-between;
  border-bottom:2px solid var(--line); padding-bottom:16px; margin-bottom:22px; }}
h1 {{ font-size:24px; margin:0 0 6px; letter-spacing:.5px; }}
.sub {{ color:var(--muted); font-size:13px; }}
.score {{ text-align:right; }}
.score .num {{ font-size:56px; font-weight:800; line-height:1; color:{grade_color}; }}
.score .grade {{ display:inline-block; margin-top:6px; padding:3px 12px; border-radius:999px;
  background:{grade_color}; color:#fff; font-size:13px; }}
.grid {{ display:grid; grid-template-columns:1fr 1fr; gap:18px; }}
@media (max-width:760px) {{ .grid {{ grid-template-columns:1fr; }} }}
.card {{ background:var(--card); border:1px solid var(--line); border-radius:14px; padding:18px 20px; }}
.card h2 {{ font-size:15px; margin:0 0 14px; color:var(--muted); font-weight:600; letter-spacing:1px; }}
.card h3 {{ font-size:14px; margin:0 0 12px; }}
.dim {{ margin-bottom:14px; }}
.dim-head {{ display:flex; justify-content:space-between; font-size:13px; margin-bottom:6px; }}
.track {{ height:10px; background:#edf1ee; border-radius:999px; overflow:hidden; }}
.fill {{ height:100%; border-radius:999px; }}
.donut {{ display:flex; align-items:center; gap:24px; }}
.donut svg {{ width:140px; height:140px; flex:0 0 auto; }}
.legend div {{ font-size:13px; margin:3px 0; color:var(--muted); }}
.dot {{ display:inline-block; width:10px; height:10px; border-radius:50%; margin-right:8px; }}
.map {{ display:grid; grid-template-columns:repeat(auto-fill,minmax(76px,1fr)); gap:8px; }}
.cell {{ border-radius:10px; padding:8px 10px; font-size:12px; display:flex; flex-direction:column; }}
.cell span {{ font-weight:700; font-size:13px; }}
.cell small {{ opacity:.9; }}
ul {{ margin:0; padding-left:0; list-style:none; }}
ul li {{ border-top:1px dashed var(--line); padding:11px 0; font-size:13px; }}
ul li:first-child {{ border-top:0; }}
.ev {{ color:#4b5563; }}
.act {{ color:#2f5d45; }}
.basis {{ color:var(--muted); font-size:12px; }}
.none {{ color:var(--muted); }}
footer {{ margin-top:26px; color:var(--muted); font-size:12px; border-top:1px solid var(--line); padding-top:14px; }}
.banner {{ background:#fff7ed; border:1px solid #f3d9b7; color:#8a5a1f; padding:12px 16px; border-radius:10px;
  font-size:13px; margin-bottom:20px; }}
@media print {{ body {{ background:#fff; }} .card {{ break-inside:avoid; }} }}
</style>
</head>
<body>
<div class="wrap">
  <header class="top">
    <div>
      <h1>财务合规体检单</h1>
      <div class="sub">{org_name or '机构名称待填'} · {org_type_label} · {datetime.now().strftime('%Y-%m-%d')}</div>
      <div class="sub">依据：财会〔2024〕25号 · 民发〔2026〕12号 · 民政部令第61/62号 · 财会〔2011〕23号</div>
    </div>
    <div class="score">
      <div class="num">{score_value:.0f}</div>
      <div class="grade">{grade_name}</div>
    </div>
  </header>

  <div class="banner">体检结论：{grade_tip}。本单为内控自查工具，不替代注册会计师审计，也不构成法律意见。</div>

  <div class="grid">
    <section class="card">
      <h2>四维能力得分</h2>
      {dim_bars}
      <p class="sub">满分 100；扣分规则：高 -10 / 中 -5 / 低 -2 / 提示 -0.5。</p>
    </section>
    <section class="card">
      <h2>风险分布</h2>
      <div class="donut">
        {svg_donut(counts)}
        <div class="legend">
          <div><span class="dot" style="background:#a3342b"></span>高 {counts.get('高',0)}</div>
          <div><span class="dot" style="background:#c47a2c"></span>中 {counts.get('中',0)}</div>
          <div><span class="dot" style="background:#7d8a55"></span>低 {counts.get('低',0)}</div>
          <div><span class="dot" style="background:#8a8f98"></span>提示 {counts.get('提示',0)}</div>
          <div style="margin-top:8px">通过 {passed} 项 / 提示 {tips} 项 / 不适用 {na} 项</div>
        </div>
      </div>
    </section>
  </div>

  <section class="card" style="margin-top:18px">
    <h2>R1–R17 风险地图</h2>
    <div class="map">{risk_map(findings)}</div>
  </section>

  <div class="grid" style="margin-top:18px">
    {remediation(findings)}
  </div>

  <section class="card" style="margin-top:18px">
    <h2>下一步</h2>
    <ul>
      <li>P0 项由财务负责人签字确认，整改完成前相关凭证/披露暂缓。</li>
      <li>P1 项附书面说明，纳入整改台账，30 日内闭环。</li>
      <li>本单 JSON 摘要可与上季度对比，观察分数与高风险项变化。</li>
      <li>涉及税务定性、审计意见、法律责任的，咨询注册会计师或律师。</li>
    </ul>
  </section>

  <footer>
    生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}　·　公益财务经理 Skill（charity-finance-manager）<br>
    所有金额、日期、凭证号入账前须人工复核；对外披露以机构负责人签批件为准。
  </footer>
</div>
</body>
</html>"""


def main() -> int:
    parser = argparse.ArgumentParser(description="生成合规体检单 HTML + JSON")
    parser.add_argument("--vouchers")
    parser.add_argument("--invoices")
    parser.add_argument("--balances")
    parser.add_argument("--related-party")
    parser.add_argument("--investments")
    parser.add_argument("--bank-flow")
    parser.add_argument("--metrics")
    parser.add_argument("--org-type", default="foundation_private", choices=list(coa.ORG_TYPES))
    parser.add_argument("--prev-net-assets", default=0)
    parser.add_argument("--prev-total-income", default=0)
    parser.add_argument("--avg-donation-3y", default=0)
    parser.add_argument("--org-name", default="")
    parser.add_argument("--out", default="合规体检单.html")
    parser.add_argument("--json", default="合规体检单.json")
    args = parser.parse_args()

    metrics = {}
    if args.metrics:
        with open(args.metrics, "r", encoding="utf-8-sig") as fh:
            metrics = json.load(fh)

    ctx = engine.Context(
        vouchers=read_csv(args.vouchers) if args.vouchers else [],
        invoices=read_csv(args.invoices) if args.invoices else [],
        balances=BalanceBook.from_csv(args.balances) if args.balances else None,
        related=read_csv(args.related_party) if args.related_party else [],
        investments=read_csv(args.investments) if args.investments else [],
        bank=read_csv(args.bank_flow) if args.bank_flow else [],
        metrics=metrics,
        org_type=args.org_type,
        prev_net_assets=money(args.prev_net_assets or metrics.get("prev_net_assets") or 0),
        prev_total_income=money(args.prev_total_income or metrics.get("prev_total_income") or 0),
        avg_donation_3y=money(args.avg_donation_3y or metrics.get("avg_donation_3y") or 0),
    )
    findings = engine.build_findings(ctx)
    total, dims = engine.score(findings)
    counts = {k: sum(1 for f in findings if f["status"] == "风险" and f["level"] == k)
              for k in ("高", "中", "低", "提示")}

    html = build_html(args.org_name, coa.ORG_TYPES.get(args.org_type, args.org_type),
                      total, dims, counts, findings)
    Path(args.out).write_text(html, encoding="utf-8")
    Path(args.json).write_text(json.dumps({
        "org_name": args.org_name, "org_type": args.org_type,
        "generated": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "score": round(total, 1), "grade": grade(total)[0],
        "dimensions": {k: round(v, 1) for k, v in dims.items()},
        "counts": counts,
        "findings": [{"id": f["id"], "rule": f["rule"], "level": f["level"],
                      "status": f["status"], "evidence": f["evidence"]} for f in findings],
    }, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"✅ 合规体检单：{args.out}（{total:.0f} 分 · {grade(total)[0]}）")
    print(f"   JSON 摘要：{args.json}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())