#!/usr/bin/env python3
"""invoice.py —— 票据全生命周期：录入 / 分类 / 核验 / 归档

用法：
    python invoice.py --template 票据模板.csv
    python invoice.py --invoices 票据.csv --vouchers 凭证.csv --out-dir ./out

字段：票据类型,票据号,开票日期,销售方,纳税人识别号,金额,税额,价税合计,经济内容,关联凭证号,影像路径,备注

核验规则：
* 纳税人识别号须为 15/18/20 位（发票、收据）；个人销售方可留空并注明
* 金额为正、可解析；日期须为 YYYY-MM-DD
* 同票据号 + 同金额重复出现 → 疑似重复报销（高级风险）
* 费用类票据未关联凭证号 → 白条/无票入账风险
* 关联凭证号不在凭证集合 → 勾稽断裂
* 票据类型与业务不匹配（资助开捐赠票据、采购无发票）→ 提示
"""

from __future__ import annotations

import argparse
import re
import sys
from datetime import datetime
from decimal import Decimal
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import coa
from coa import CATEGORY, CODE2NAME, f2, fm, money, read_csv, write_csv, write_text

FIELDS = ["票据类型", "票据号", "开票日期", "销售方", "纳税人识别号", "金额", "税额", "价税合计",
          "经济内容", "关联凭证号", "影像路径", "备注"]

# 经济内容关键词 → (科目编码, 置信度, 说明)
CATEGORY_RULES = [
    (["办公", "文具", "耗材", "打印", "快递", "邮电", "水电", "物业", "房租"], "5301", 0.85, "管理费用"),
    (["差旅", "住宿", "机票", "火车", "交通", "会务", "会议", "出租", "打车", "网约车"], "5301", 0.8, "管理费用-差旅/会议"),
    (["项目", "活动", "受益", "救助", "助学", "帮扶", "慰问", "物资", "服务对象"], "5101", 0.85, "业务活动成本"),
    (["募捐", "劝募", "宣传", "广告", "推广", "义卖", "晚会", "路演"], "5401", 0.8, "筹资费用/募捐成本"),
    (["设备", "电脑", "服务器", "家具", "车辆", "装修", "工程"], "1501", 0.8, "固定资产"),
    (["软件", "系统", "平台", "著作权", "商标"], "1601", 0.75, "无形资产"),
    (["培训", "咨询", "审计", "评估", "法律", "代理"], "5301", 0.65, "管理费用-中介机构费"),
    (["工资", "劳务", "报酬", "社保", "公积金"], "5301", 0.7, "管理费用-人工"),
    (["税", "附加", "印花"], "5201", 0.7, "税金及附加"),
    (["捐赠", "赞助"], "4101", 0.6, "捐赠收入（如为受赠）"),
]

TYPE_DEFAULTS = {
    "增值税专用发票": "5301", "增值税普通发票": "5301", "电子发票": "5301",
    "公益事业捐赠票据": "4101", "捐赠票据": "4101", "收据": "5301",
    "银行回单": "1002", "合同": "", "其他": "5301",
}

DONATION_TYPES = {"公益事业捐赠票据", "捐赠票据", "捐赠收据"}
NO_ACCOUNT_TYPES = {"合同", "协议", "审批单"}
PURCHASE_WORDS = ["采购", "购买", "设备", "服务", "咨询", "印刷", "会议", "住宿"]


def classify(desc: str, invoice_type: str) -> tuple[str, float, str]:
    text = desc or ""
    best = ("", 0.0, "")
    for words, code, conf, note in CATEGORY_RULES:
        for word in words:
            if word in text:
                if conf > best[1]:
                    best = (code, conf, f"{note}（命中「{word}」）")
                break
    if best[0]:
        return best
    default = TYPE_DEFAULTS.get(invoice_type, "")
    if default:
        return default, 0.45, f"按票据类型默认映射（{invoice_type}）"
    return "", 0.0, "未识别，需人工指定"


def valid_date(text: str) -> bool:
    try:
        datetime.strptime(text.strip()[:10], "%Y-%m-%d")
        return True
    except Exception:
        return False


def main() -> int:
    parser = argparse.ArgumentParser(description="票据录入/分类/核验/归档")
    parser.add_argument("--template", help="生成空白模板后退出")
    parser.add_argument("--invoices", help="票据 CSV")
    parser.add_argument("--vouchers", help="凭证 CSV（交叉核验）")
    parser.add_argument("--out-dir", default="out")
    parser.add_argument("--org-name", default="")
    args = parser.parse_args()

    if args.template:
        write_csv(args.template, [], FIELDS)
        print(f"✅ 空白模板：{args.template}（字段：{', '.join(FIELDS)}）")
        return 0
    if not args.invoices:
        print("❌ 需要 --invoices 或 --template")
        return 1

    rows = read_csv(args.invoices)
    if not rows:
        print("❌ 票据文件为空")
        return 1

    voucher_index: dict[str, dict] = {}
    if args.vouchers:
        for v in read_csv(args.vouchers):
            code = coa.guess_code(v.get("科目编码") or "")
            voucher_index.setdefault((v.get("凭证号") or "").strip(), {
                "date": v.get("日期") or "", "codes": set(), "amount": Decimal("0.00")})
            voucher_index[(v.get("凭证号") or "").strip()]["codes"].add(code)
            voucher_index[(v.get("凭证号") or "").strip()]["amount"] += money(v.get("借方金额") or 0)

    ledger = []
    issues = []
    seen: dict[tuple[str, str], int] = {}
    archive = []

    for i, row in enumerate(rows, start=1):
        invoice_type = (row.get("票据类型") or row.get("类型") or "").strip()
        number = (row.get("票据号") or row.get("发票号") or "").strip()
        date_text = (row.get("开票日期") or row.get("日期") or "").strip()
        seller = (row.get("销售方") or row.get("开票方") or "").strip()
        tax_id = re.sub(r"\s", "", row.get("纳税人识别号") or row.get("税号") or "")
        amount = money(row.get("金额") or 0)
        tax = money(row.get("税额") or 0)
        total = money(row.get("价税合计") or 0) or (amount + tax)
        content = (row.get("经济内容") or row.get("摘要") or "").strip()
        voucher_no = (row.get("关联凭证号") or row.get("凭证号") or "").strip()
        image = (row.get("影像路径") or "").strip()
        note = (row.get("备注") or "").strip()
        risk = []

        # 1) 基础字段
        if not number:
            issues.append(f"第 {i} 行：缺票据号")
            risk.append("缺票据号")
        if not valid_date(date_text):
            issues.append(f"第 {i} 行：开票日期不是 YYYY-MM-DD（{date_text}）")
            risk.append("日期格式错误")
        if amount <= 0 and total <= 0:
            issues.append(f"第 {i} 行：金额必须为正")
            risk.append("金额异常")
        if row.get("价税合计") and abs(amount + tax - money(row.get("价税合计"))) > Decimal("0.01"):
            issues.append(f"第 {i} 行：金额 {fm(amount)} + 税额 {fm(tax)} ≠ 价税合计 {fm(row.get('价税合计'))}")
            risk.append("价税不符")

        # 2) 税号
        if tax_id and not re.fullmatch(r"[0-9A-Za-z]{15}|[0-9A-Za-z]{18}|[0-9A-Za-z]{20}", tax_id):
            issues.append(f"第 {i} 行：纳税人识别号 {tax_id} 长度应为 15/18/20 位")
            risk.append("税号格式错误")
        if invoice_type in ("增值税专用发票", "增值税普通发票", "电子发票") and not tax_id:
            issues.append(f"第 {i} 行：发票缺纳税人识别号，无法验真")
            risk.append("缺税号")

        # 3) 重复票据
        key = (number, f2(amount or total))
        if number:
            if key in seen:
                issues.append(f"第 {i} 行：票据 {number} 金额 {fm(amount or total)} 与第 {seen[key]} 行重复，疑似重复报销")
                risk.append("重复票据")
            else:
                seen[key] = i

        # 4) 分类
        code, conf, basis = classify(content, invoice_type)
        if invoice_type in NO_ACCOUNT_TYPES:
            code, conf, basis = "", 0.0, "备查类票据，不入账"
        if code and CATEGORY.get(code) == "费用" and not voucher_no:
            issues.append(f"第 {i} 行：费用票据未关联凭证号，存在白条/无票入账风险")
            risk.append("未关联凭证")

        # 5) 交叉核验
        if voucher_no and voucher_index:
            if voucher_no not in voucher_index:
                issues.append(f"第 {i} 行：关联凭证 {voucher_no} 不在凭证集合")
                risk.append("凭证不存在")
            else:
                v = voucher_index[voucher_no]
                if code and v["codes"] and code not in v["codes"]:
                    issues.append(f"第 {i} 行：票据分类 {CODE2NAME.get(code)} 与凭证 {voucher_no} 科目不一致")
                    risk.append("科目不一致")
                if v["amount"] and abs(v["amount"] - total) > Decimal("0.01"):
                    issues.append(f"第 {i} 行：票据价税合计 {fm(total)} 与凭证 {voucher_no} 借方合计 {fm(v['amount'])} 不一致")
                    risk.append("金额不一致")

        # 6) 票据类型与业务不匹配
        if invoice_type in DONATION_TYPES and any(w in content for w in ("资助", "采购", "购买", "服务费")):
            issues.append(f"第 {i} 行：资助/采购不应使用公益事业捐赠票据，应开具收据或取得供应商发票")
            risk.append("票据类型错用")
        if invoice_type not in DONATION_TYPES and any(w in content for w in PURCHASE_WORDS) and not number:
            risk.append("采购无票")

        year = date_text[:4] if valid_date(date_text) else "未知年度"
        type_dir = invoice_type or "未分类"
        archive_path = f"{year}/{type_dir}/{number or f'NO{i:03d}'}"
        archive.append({
            "票据类型": type_dir, "票据号": number or f"NO{i:03d}", "年度": year,
            "归档路径": archive_path,
            "影像路径": image or "（未上传）",
            "归档状态": "已归档" if image else "待补影像",
        })

        ledger.append({
            "票据类型": invoice_type, "票据号": number, "开票日期": date_text, "销售方": seller,
            "纳税人识别号": tax_id, "金额": f2(amount), "税额": f2(tax), "价税合计": f2(total),
            "经济内容": content, "建议科目": code, "科目名称": CODE2NAME.get(code, ""),
            "分类置信度": f"{conf:.2f}", "分类依据": basis,
            "关联凭证号": voucher_no,
            "勾稽状态": "一致" if voucher_no and voucher_no in voucher_index else ("未关联" if not voucher_no else "断裂"),
            "影像路径": image, "归档路径": archive_path,
            "风险标记": "、".join(sorted(set(risk))) if risk else "",
            "备注": note,
        })

    out = Path(args.out_dir)
    out.mkdir(parents=True, exist_ok=True)
    write_csv(str(out / "票据台账.csv"), ledger, [
        "票据类型", "票据号", "开票日期", "销售方", "纳税人识别号", "金额", "税额", "价税合计",
        "经济内容", "建议科目", "科目名称", "分类置信度", "分类依据", "关联凭证号",
        "勾稽状态", "影像路径", "归档路径", "风险标记", "备注"])
    write_csv(str(out / "票据归档清单.csv"), archive,
              ["年度", "票据类型", "票据号", "归档路径", "影像路径", "归档状态"])

    risk_counter: dict[str, int] = {}
    for item in ledger:
        for tag in filter(None, item["风险标记"].split("、")):
            risk_counter[tag] = risk_counter.get(tag, 0) + 1

    lines = [
        f"# 票据核验与归档报告{' · ' + args.org_name if args.org_name else ''}",
        "",
        f"- 票据张数：{len(ledger)}",
        f"- 问题条数：{len(issues)}",
        f"- 涉及金额：{fm(sum((money(x['价税合计']) for x in ledger), Decimal('0.00')))} 元",
        f"- 勾稽一致：{sum(1 for x in ledger if x['勾稽状态']=='一致')} 张",
        "",
        "## 风险分布",
        "",
    ]
    if risk_counter:
        lines += [f"- {k}：{v} 张" for k, v in sorted(risk_counter.items(), key=lambda x: -x[1])]
    else:
        lines.append("- 未发现风险标记")
    lines += ["", "## 问题清单", ""]
    lines += [f"- ⚠️ {i}" for i in issues] if issues else ["- 无"]
    lines += [
        "",
        "## 归档规则",
        "",
        "```",
        "年度 / 票据类型 / 票据号",
        "└─ 2026 / 增值税普通发票 / 12345678.pdf",
        "```",
        "",
        "可追溯链：票据 → 关联凭证号 → 记账凭证 → 科目余额 → 报表项目。",
        "",
        "## 核验口径",
        "",
        "- 税号：发票/收据 15/18/20 位；个人销售方可留空但须在备注注明「个人」。",
        "- 捐赠票据：受赠开具公益事业捐赠票据（财综〔2024〕1号）；资助项目开普通收据；采购取供应商发票。",
        "- 白条：无合法票据或未关联凭证的费用支出，不得税前扣除，也不得作为慈善活动支出凭证。",
        "- 电子票据可在全国财政电子票据查验平台验真，验真截图随影像归档。",
    ]
    write_text(str(out / "票据核验与归档报告.md"), "\n".join(lines))

    print(f"✅ 票据 {len(ledger)} 张，问题 {len(issues)} 条；输出：{out/'票据台账.csv'} 等")
    for item in issues[:8]:
        print(f"   ⚠️ {item}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())