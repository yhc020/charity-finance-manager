#!/usr/bin/env python3
"""make_voucher.py —— 业务事项 → 记账凭证（规则引擎 + 人工复核位）

用法：
    python make_voucher.py --input 业务.json --out 凭证.csv
    python make_voucher.py --input 业务.json --opening 上年余额表.csv --out 凭证.csv

业务 JSON 支持两种写法：
1) 结构化：{"type":"收到捐赠","date":"2026-01-08","amount":100000,"fund":"非限定",
             "summary":"某某公司捐赠","project":"","counterparty":"某某公司"}
2) 一句话：{"text":"2026-01-08 收到某某公司捐赠 100000 元，非限定"}

生成的分录一律带「待复核」标记，必须由制单/复核人签字后方可入账。
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from datetime import date
from decimal import Decimal
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import coa
from coa import CODE2NAME, f2, money, norm_fund, write_csv, write_text

# 规则：名称 → (借方(编码, 取限定性?), 贷方(编码, 取限定性?), 说明)
RULES: list[dict] = [
    {"keys": ["收到捐赠", "接受捐赠", "捐赠收入"], "debit": "1002", "credit": "4101",
     "carry_fund": "credit", "tip": "捐赠收入区分限定/非限定；非货币捐赠按公允价值入账，贷记捐赠收入。"},
    {"keys": ["政府补助", "财政拨款", "补助收入"], "debit": "1002", "credit": "4401",
     "carry_fund": "credit", "tip": "政府购买服务不属于政府补助收入，应计提供服务收入。"},
    {"keys": ["会费"], "debit": "1002", "credit": "4201", "carry_fund": "credit",
     "tip": "会费须按章程规定标准收取。"},
    {"keys": ["提供服务", "服务收入", "培训收入", "咨询收入"], "debit": "1002", "credit": "4301",
     "carry_fund": "credit", "tip": "经营性服务收入一般不属于免税收入，需关注企业所得税。"},
    {"keys": ["商品销售", "义卖"], "debit": "1002", "credit": "4501", "carry_fund": "credit",
     "tip": "义卖按商品销售收入核算，成本计入业务活动成本。"},
    {"keys": ["投资收益", "理财收益", "利息收入"], "debit": "1002", "credit": "4601",
     "carry_fund": "credit", "tip": "保值增值收益须全部用于慈善目的，且一般应缴企业所得税。"},
    {"keys": ["总部拨款"], "debit": "1002", "credit": "4701", "carry_fund": "credit",
     "tip": "仅境外非政府组织代表机构使用总部拨款收入。"},
    {"keys": ["项目支出", "项目费用", "资助支出", "救助支出", "活动支出"], "debit": "5101",
     "credit": "1002", "carry_fund": "debit", "tip": "项目支出计入业务活动成本；受资助方须取得收据/签收单。"},
    {"keys": ["工资", "薪酬", "人员报酬"], "debit": "5301", "credit": "2204", "carry_fund": "debit",
     "tip": "项目人员工资可计入业务活动成本；须代扣代缴个税与社保。"},
    {"keys": ["社保", "公积金"], "debit": "2204", "credit": "1002", "carry_fund": "",
     "tip": "支付社保公积金冲减应付职工薪酬。"},
    {"keys": ["办公费", "差旅费", "会议费", "房租", "物业", "水电", "报销"], "debit": "5301",
     "credit": "1002", "carry_fund": "debit", "tip": "管理费用凭合规发票入账，无票不得报销。"},
    {"keys": ["募捐", "筹资", "募捐成本", "劝募"], "debit": "5401", "credit": "1002",
     "carry_fund": "debit", "tip": "募捐成本在筹资费用下单独设明细，年度不得超过前三年捐赠收入平均数 3%。"},
    {"keys": ["购固定资产", "购买设备", "购置设备"], "debit": "1501", "credit": "1002",
     "carry_fund": "", "tip": "固定资产次月起计提折旧；需建立资产卡片。"},
    {"keys": ["折旧"], "debit": "5301", "credit": "1502", "carry_fund": "debit",
     "tip": "折旧按用途分摊至业务活动成本/管理费用，分摊方法须一贯。"},
    {"keys": ["摊销"], "debit": "5301", "credit": "1602", "carry_fund": "debit",
     "tip": "无形资产摊销按受益期直线法。"},
    {"keys": ["受托代理收到", "代收"], "debit": "1002", "credit": "2601", "carry_fund": "",
     "tip": "受托代理资产/负债单独列报，不改变用途与受益人。"},
    {"keys": ["受托代理支付", "代付", "转付受益人"], "debit": "2601", "credit": "1002",
     "carry_fund": "", "tip": "受托代理支付冲减受托代理负债，不进入业务活动表。"},
    {"keys": ["借款"], "debit": "1002", "credit": "2101", "carry_fund": "",
     "tip": "借款利息计入筹资费用。"},
    {"keys": ["还款", "偿还借款"], "debit": "2101", "credit": "1002", "carry_fund": "",
     "tip": "还款需与借款合同、银行回单勾稽。"},
    {"keys": ["税费", "缴税", "增值税", "附加税", "印花税"], "debit": "5201", "credit": "1002",
     "carry_fund": "", "tip": "税金及附加与所得税费用分开核算。"},
    {"keys": ["所得税"], "debit": "5601", "credit": "1002", "carry_fund": "",
     "tip": "应税收入（保值增值收益、经营性收入）按规定缴纳企业所得税。"},
    {"keys": ["购买理财", "申购"], "debit": "1101", "credit": "1002", "carry_fund": "",
     "tip": "投资财产限于非限定性资产与暂不需拨付的限定性资产。"},
    {"keys": ["赎回", "到期收回"], "debit": "1002", "credit": "1101", "carry_fund": "",
     "tip": "赎回本金与收益分开确认，收益计入投资收益。"},
    {"keys": ["预付"], "debit": "1141", "credit": "1002", "carry_fund": "",
     "tip": "预付账款需在合同约定期间内取得发票核销。"},
    {"keys": ["限定转非限定", "解除限制", "重分类"], "debit": "3102", "credit": "3101",
     "carry_fund": "", "tip": "限制解除须有依据（时间到期/用途完成/捐赠人撤销），并留审计轨迹。"},
]


def match_rule(text: str) -> dict | None:
    best = None
    for rule in RULES:
        for key in rule["keys"]:
            if key in text:
                if best is None or len(key) > best[1]:
                    best = (rule, len(key))
    return best[0] if best else None


def parse_text(text: str) -> dict:
    """从一句话里抽取日期、金额、限定性。"""
    item: dict = {"text": text, "summary": text, "fund": "", "amount": 0, "date": ""}
    m = re.search(r"(20\d{2})[-年/.](\d{1,2})[-月/.](\d{1,2})", text)
    if m:
        item["date"] = f"{int(m.group(1)):04d}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    m = re.search(r"([\d,]+(?:\.\d+)?)\s*(万)?\s*元", text)
    if m:
        value = money(m.group(1) + ("万" if m.group(2) else ""))
        item["amount"] = value
    if "非限定" in text:
        item["fund"] = "非限定"
    elif "限定" in text:
        item["fund"] = "限定"
    return item


def clean_summary(text: str) -> str:
    """去掉一句话里的日期与金额，留下业务描述。"""
    text = re.sub(r"20\d{2}[-年/.]\d{1,2}[-月/.]\d{1,2}日?", "", text)
    text = re.sub(r"[\d,]+(?:\.\d+)?\s*(?:万)?\s*元", "", text)
    text = re.sub(r"^(收到|支付|发生)?\s*", "", text.strip())
    text = re.sub(r"\s{2,}", " ", text).strip(" ，,。")
    return text or "（待补充摘要）"


def build(items: list[dict], org_name: str = "") -> tuple[list[dict], list[str]]:
    issues: list[str] = []
    rows: list[dict] = []
    seq: dict[str, int] = {}
    for idx, raw in enumerate(items, start=1):
        item = dict(raw)
        if item.get("text") and not item.get("amount"):
            parsed = parse_text(item["text"])
            for key in ("date", "amount", "fund"):
                if not item.get(key):
                    item[key] = parsed[key]
            item.setdefault("summary", parsed["summary"])
        text = " ".join(str(item.get(k, "")) for k in ("type", "summary", "text"))
        rule = match_rule(text)
        if not rule:
            issues.append(f"第 {idx} 项无法匹配业务类型：{item.get('summary') or item.get('text')}，请手工判断")
            continue
        amount = money(item.get("amount") or 0)
        if amount <= 0:
            issues.append(f"第 {idx} 项金额为 0 或缺失，已跳过：{item.get('summary')}")
            continue
        d = (item.get("date") or "").strip() or "待填"
        d_key = d[:7].replace("-", "") if len(d) >= 7 else "000000"
        seq[d_key] = seq.get(d_key, 0) + 1
        vno = item.get("voucher_no") or f"记-{d_key}-{seq[d_key]:03d}"
        fund = norm_fund(item.get("fund") or "")
        project = item.get("project") or ""
        counterparty = item.get("counterparty") or ""
        summary = item.get("summary") or ""
        if not summary or summary == item.get("text"):
            summary = clean_summary(item.get("text") or "")

        debit_code, credit_code = rule["debit"], rule["credit"]
        debit_fund = fund if rule.get("carry_fund") == "debit" else ""
        credit_fund = fund if rule.get("carry_fund") == "credit" else ""
        if rule.get("carry_fund") and not fund:
            issues.append(f"第 {idx} 项（{summary}）未标注限定性，已按非限定处理，请确认")
            if rule["carry_fund"] == "debit":
                debit_fund = "非限定"
            else:
                credit_fund = "非限定"

        note = "待复核"
        for code, dfund, d_amt, c_amt in (
            (debit_code, debit_fund, amount, 0),
            (credit_code, credit_fund, 0, amount),
        ):
            rows.append({
                "日期": d,
                "凭证号": vno,
                "摘要": summary,
                "科目编码": code,
                "科目名称": CODE2NAME.get(code, code),
                "借方金额": f2(d_amt),
                "贷方金额": f2(c_amt),
                "项目": project,
                "限定性": dfund,
                "往来单位": counterparty,
                "制单人": "",
                "复核人": "",
                "附件张数": item.get("attachments") or "",
                "复核状态": note,
                "规则提示": rule["tip"],
            })
    return rows, issues


def main() -> int:
    parser = argparse.ArgumentParser(description="业务事项 → 记账凭证")
    parser.add_argument("--input", required=True, help="业务 JSON")
    parser.add_argument("--out", default="凭证.csv", help="输出凭证 CSV")
    parser.add_argument("--out-dir", default="out", help="说明文件目录")
    parser.add_argument("--org-name", default="")
    args = parser.parse_args()

    with open(args.input, "r", encoding="utf-8-sig") as fh:
        data = json.load(fh)
    items = data if isinstance(data, list) else data.get("items", [])
    rows, issues = build(items, args.org_name)
    if not rows:
        print("❌ 未生成分录，请检查业务 JSON")
        return 1

    write_csv(args.out, rows, [
        "日期", "凭证号", "摘要", "科目编码", "科目名称", "借方金额", "贷方金额", "项目",
        "限定性", "往来单位", "制单人", "复核人", "附件张数", "复核状态", "规则提示",
    ])

    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    lines = [
        "# 凭证生成说明",
        "",
        f"- 业务事项：{len(items)} 项",
        f"- 生成分录：{len(rows)} 行",
        f"- 待人工判断：{len(issues)} 项",
        "",
        "## 复核要求",
        "",
        "1. 核对**金额、日期、凭证号**三项核心字段（AI 生成不等于已审）。",
        "2. 限定性收入/费用必须与捐赠协议、项目台账一致。",
        "3. 附件（发票、收据、银行回单、审批单）齐全后，由制单人、复核人签字。",
        "",
        "## 待处理事项",
        "",
    ]
    if issues:
        lines += [f"- ⚠️ {i}" for i in issues]
    else:
        lines.append("- 无")
    lines += ["", "## 规则提示（按凭证去重）", ""]
    seen = set()
    for row in rows:
        if row["规则提示"] in seen:
            continue
        seen.add(row["规则提示"])
        lines.append(f"- {row['凭证号']}：{row['规则提示']}")
    write_text(str(out_dir / "凭证生成说明.md"), "\n".join(lines))

    print(f"✅ 已生成 {args.out}（{len(rows)} 行分录，待处理 {len(issues)} 项）")
    for item in issues:
        print(f"   ⚠️ {item}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())