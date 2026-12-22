#!/usr/bin/env python3
"""compliance.py —— 嵌入式财务合规引擎（R1–R17 风险识别与分级）

用法：
    python compliance.py --vouchers 凭证.csv --org-type foundation_private
    python compliance.py --vouchers 凭证.csv --invoices 票据台账.csv --balances 科目余额表.csv \
        --org-type foundation_public --prev-net-assets 8000000 --prev-total-income 5000000 \
        --avg-donation-3y 4000000 --related-party 关联方.csv --investments 投资.csv --bank-flow 银行流水.csv

分级：高（阻断入账/披露，须更正）／中（须说明+审批）／低（关注）／提示（制度提醒）
依据：财会〔2024〕25号、民发〔2026〕12号、民政部令第61号/62号、财会〔2011〕23号、财税〔2009〕122号
"""

from __future__ import annotations

import argparse
import json
import sys
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import coa
from coa import (BalanceBook, CATEGORY, CODE2NAME, DIRECTION, EXPENSE_CODES,
                 INCOME_CODES, f2, fm, money, org_profile, pct, read_csv,
                 write_csv, write_text)

LEVEL_ORDER = {"高": 0, "中": 1, "低": 2, "提示": 3}
DEDUCT = {"高": 10.0, "中": 5.0, "低": 2.0, "提示": 0.5}


class Context:
    def __init__(self, **kwargs):
        self.vouchers: list[dict] = kwargs.get("vouchers") or []
        self.balances: BalanceBook | None = kwargs.get("balances")
        self.invoices: list[dict] = kwargs.get("invoices") or []
        self.related: list[dict] = kwargs.get("related") or []
        self.investments: list[dict] = kwargs.get("investments") or []
        self.bank: list[dict] = kwargs.get("bank") or []
        self.metrics: dict = kwargs.get("metrics") or {}
        self.org_type: str = kwargs.get("org_type") or "foundation_private"
        self.prev_net_assets = money(kwargs.get("prev_net_assets") or 0)
        self.prev_total_income = money(kwargs.get("prev_total_income") or 0)
        self.avg_donation_3y = money(kwargs.get("avg_donation_3y") or 0)

    # 便捷取值
    def expense_nets(self) -> dict[str, Decimal]:
        result = {}
        if self.balances:
            for code in EXPENSE_CODES:
                result[code] = self.balances.net(code)
        else:
            result = {code: Decimal("0.00") for code in EXPENSE_CODES}
            for row in self.vouchers:
                code = coa.guess_code(row.get("科目编码") or "")
                if CATEGORY.get(code) == "费用":
                    result[code] = result.get(code, Decimal("0.00")) + money(row.get("借方金额") or 0) - money(row.get("贷方金额") or 0)
        return result

    def income_nets(self) -> dict[str, Decimal]:
        result = {code: Decimal("0.00") for code in INCOME_CODES}
        if self.balances:
            for code in INCOME_CODES:
                result[code] = self.balances.net(code)
        else:
            for row in self.vouchers:
                code = coa.guess_code(row.get("科目编码") or "")
                if CATEGORY.get(code) == "收入":
                    result[code] = result.get(code, Decimal("0.00")) + money(row.get("贷方金额") or 0) - money(row.get("借方金额") or 0)
        return result


def finding(rule_id, rule, level, status, evidence, action, basis) -> dict:
    return {"id": rule_id, "rule": rule, "level": level, "status": status,
            "evidence": evidence, "action": action, "basis": basis}


def ok(rule_id, rule, evidence, basis, level="低") -> dict:
    return finding(rule_id, rule, level, "通过", evidence, "无需处理", basis)


def na(rule_id, rule, evidence, basis) -> dict:
    return finding(rule_id, rule, "提示", "不适用", evidence, "—", basis)


def risk(rule_id, rule, level, evidence, action, basis) -> dict:
    return finding(rule_id, rule, level, "风险", evidence, action, basis)


# --------------------------------------------------------------------------
# 规则
# --------------------------------------------------------------------------


def r1_balance(ctx: Context) -> dict:
    basis = "借贷记账法；凭证借贷必须相等"
    if not ctx.vouchers:
        return na("R1", "借贷平衡", "未提供凭证", basis)
    groups: dict[str, list[Decimal]] = {}
    for row in ctx.vouchers:
        vno = (row.get("凭证号") or "(无)").strip()
        rec = groups.setdefault(vno, [Decimal("0.00"), Decimal("0.00")])
        rec[0] += money(row.get("借方金额") or 0)
        rec[1] += money(row.get("贷方金额") or 0)
    bad = {k: v for k, v in groups.items() if abs(v[0] - v[1]) > Decimal("0.01")}
    if bad:
        detail = "；".join(f"{k} 差 {fm(v[0]-v[1])}" for k, v in list(bad.items())[:5])
        return risk("R1", "借贷平衡", "高", f"{len(bad)} 张凭证借贷不平：{detail}",
                    "更正凭证后方可入账；不得以调整分录掩盖", basis)
    return ok("R1", "借贷平衡", f"{len(groups)} 张凭证借贷平衡", basis)


def r2_account(ctx: Context) -> dict:
    basis = "财会〔2024〕25号 附录 会计科目表（56 个一级科目）"
    if not ctx.vouchers:
        return na("R2", "科目合法性", "未提供凭证", basis)
    bad = []
    for row in ctx.vouchers:
        code = coa.guess_code(row.get("科目编码") or "")
        if not code or code not in coa.CODE2NAME:
            bad.append(f"{row.get('凭证号')} 使用非法科目「{row.get('科目编码') or row.get('科目名称')}」")
    if bad:
        return risk("R2", "科目合法性", "中", f"{len(bad)} 处：{bad[0]}",
                    "改用制度规定的一级科目；自定义明细科目须挂在一级科目下", basis)
    return ok("R2", "科目合法性", "全部科目在制度科目表内", basis)


def r3_restricted_misuse(ctx: Context) -> dict:
    basis = "限定性净资产只能因限制解除重分类，不得被费用直接冲减"
    if not ctx.vouchers:
        return na("R3", "限定性净资产挪用", "未提供凭证", basis)
    suspects = []
    for row in ctx.vouchers:
        code = coa.guess_code(row.get("科目编码") or "")
        if code != "3102":
            continue
        debit = money(row.get("借方金额") or 0)
        if debit <= 0:
            continue
        summary = row.get("摘要") or ""
        if any(k in summary for k in ("重分类", "转非限定", "解除限制", "限制解除", "结转", "结账")):
            continue
        suspects.append(f"{row.get('凭证号')} 借 3102 {fm(debit)}：{summary}")
    if suspects:
        return risk("R3", "限定性净资产挪用", "高",
                    f"{len(suspects)} 笔直接冲减限定性净资产：{suspects[0]}",
                    "限定性支出先在业务活动成本归集，期末按解除依据重分类；无依据不得冲减",
                    basis)
    return ok("R3", "限定性净资产挪用", "未发现直接冲减限定性净资产", basis)


def r4_white_slip(ctx: Context) -> dict:
    basis = "每笔支出须有合法票据；白条/无票不得入账"
    if not ctx.vouchers:
        return na("R4", "白条/无票入账", "未提供凭证", basis)
    expense_rows = [r for r in ctx.vouchers
                    if CATEGORY.get(coa.guess_code(r.get("科目编码") or "")) == "费用"]
    if not expense_rows:
        return na("R4", "白条/无票入账", "无费用分录", basis)
    invoice_vouchers = {(r.get("关联凭证号") or "").strip() for r in ctx.invoices if r.get("关联凭证号")}
    # 工资、折旧、税费、结转等按制度无需外部发票，不作为白条判断对象
    no_invoice_nature = ("结转", "结账", "工资", "薪酬", "社保", "公积金", "折旧", "摊销",
                         "税金", "税费", "所得税", "计提", "手续费", "利息")
    checked = []
    missing = []
    for row in expense_rows:
        summary = row.get("摘要") or ""
        if any(k in summary for k in no_invoice_nature):
            continue
        vno = (row.get("凭证号") or "").strip()
        attachments = str(row.get("附件张数") or "").strip()
        has_attachment = attachments not in ("", "0", "0.0", "无")
        checked.append(vno)
        if ctx.invoices:
            if vno not in invoice_vouchers and not has_attachment:
                missing.append(vno)
        elif not has_attachment:
            missing.append(vno)
    missing = sorted(set(missing))
    if missing:
        ratio = len(missing) / max(len(set(checked)), 1)
        level = "高" if ratio > 0.3 else "中"
        return risk("R4", "白条/无票入账", level,
                    f"{len(missing)} 张费用凭证无对应票据（示例：{', '.join(missing[:5])}）",
                    "补齐发票/收据/签收单；确实无法取得的，说明原因并由负责人审批，不得长期挂账",
                    basis)
    return ok("R4", "白条/无票入账", "费用凭证均有票据关联", basis)


def r5_invoice_risk(ctx: Context) -> dict:
    basis = "票据须与凭证双向勾稽；同号同额重复即疑似重复报销"
    if not ctx.invoices:
        return na("R5", "重复/异常票据", "未提供票据台账", basis)
    flagged = [r for r in ctx.invoices if (r.get("风险标记") or "").strip()]
    dup = [r for r in flagged if "重复" in (r.get("风险标记") or "")]
    if dup:
        return risk("R5", "重复/异常票据", "高", f"{len(dup)} 张疑似重复票据，示例 {dup[0].get('票据号')}",
                    "逐张核对原始影像与付款记录，确认重复的冲回并追责", basis)
    if flagged:
        return risk("R5", "重复/异常票据", "中", f"{len(flagged)} 张票据存在风险标记（{flagged[0].get('风险标记')}）",
                    "按票据核验报告逐项整改", basis)
    return ok("R5", "重复/异常票据", f"{len(ctx.invoices)} 张票据未发现重复或异常", basis)


def r6_admin_ratio(ctx: Context) -> dict:
    basis = "民发〔2026〕12号 第八至十条（管理费用占当年总支出上限）"
    ex = ctx.expense_nets()
    total = sum(ex.values(), Decimal("0.00"))
    admin = ex.get("5301", Decimal("0.00"))
    if total <= 0:
        return na("R6", "管理费用率红线", "无费用数据", basis)
    profile = org_profile(ctx.org_type, float(ctx.prev_net_assets))
    cap = profile["admin_max"]
    if cap is None:
        return na("R6", "管理费用率红线", f"{profile['org_type_label']} 无强制比例", basis)
    ratio = admin / total
    if admin < Decimal("200000"):
        return finding("R6", "管理费用率红线", "低", "通过",
                       f"管理费用 {fm(admin)} 元，低于 20 万元，不适用比例限制（当前 {pct(ratio)}）",
                       "无需处理；仍应遵循最必要原则", basis)
    if ratio > Decimal(str(cap)):
        return risk("R6", "管理费用率红线", "高",
                    f"管理费用率 {pct(ratio)} 超过上限 {pct(cap)}（{profile['org_type_label']}）",
                    "压减管理费用或调整费用归集口径（须有分摊依据）；确实难以达标的按第十四条报告并公开说明",
                    basis)
    if ratio > Decimal(str(cap)) * Decimal("0.9"):
        return finding("R6", "管理费用率红线", "中", "风险",
                       f"管理费用率 {pct(ratio)}，接近上限 {pct(cap)}",
                       "提前压减，避免年末超标", basis)
    return ok("R6", "管理费用率红线", f"管理费用率 {pct(ratio)}，上限 {pct(cap)}", basis)


def r7_charity_ratio(ctx: Context) -> dict:
    basis = "民发〔2026〕12号 第八至十二条（慈善活动支出比例 + 到达最终受益人）"
    ex = ctx.expense_nets()
    profile = org_profile(ctx.org_type, float(ctx.prev_net_assets))
    if profile["charity_ratio"] is None:
        return na("R7", "慈善活动支出率", f"{profile['org_type_label']} 无强制比例", basis)
    base = ctx.prev_total_income if profile["charity_base"] == "total_income" else ctx.prev_net_assets
    if base <= 0:
        return na("R7", "慈善活动支出率", "缺少上年总收入/上年末净资产，无法计算", basis)
    charity = money(ctx.metrics.get("charity_expense_reached") or 0)
    note = ""
    if charity <= 0:
        charity = ex.get("5101", Decimal("0.00"))
        note = "未提供「到达最终受益人」金额，暂按业务活动成本估算"
    ratio = charity / base
    required = Decimal(str(profile["charity_ratio"]))
    extra = ""
    if profile["charity_base"] == "net_assets" and ctx.prev_net_assets < Decimal("1000000") \
            and ctx.org_type in ("society", "service_center") and ctx.prev_total_income > 0:
        ratio_income = charity / ctx.prev_total_income
        extra = f"；另需不低于上年总收入 50%（当前 {pct(ratio_income)}）"
    if ratio < required:
        return risk("R7", "慈善活动支出率", "高",
                    f"{pct(ratio)} < 法定下限 {pct(required)}（分母：{'上年总收入' if profile['charity_base']=='total_income' else '上年末净资产'} {fm(base)}）{extra}。{note}",
                    "加快项目支出、核销已拨未达受益人的款物；不得以拨付给执行方即计入比例", basis)
    return finding("R7", "慈善活动支出率", "低", "通过",
                   f"{pct(ratio)} ≥ 下限 {pct(required)}{extra}。{note}", "保持", basis)


def r8_related(ctx: Context) -> dict:
    basis = "慈善法第十四条；民政部令第61号第十三条（30 日内公开）"
    if not ctx.related:
        hits = [r for r in ctx.vouchers if any(k in (r.get("摘要") or "") for k in ("关联方", "理事", "发起人", "主要捐赠人"))]
        if hits:
            return risk("R8", "关联方交易披露", "提示",
                        f"凭证摘要出现关联方字样 {len(hits)} 处，但未提供关联方台账",
                        "建立关联方名单与交易台账，逐笔判断是否属于应披露的六类行为", basis)
        return na("R8", "关联方交易披露", "未提供关联方台账", basis)
    overdue = []
    undisclosed = []
    for row in ctx.related:
        if (row.get("是否关联交易") or "").strip() not in ("是", "Y", "1"):
            continue
        d = (row.get("交易发生日") or "").strip()
        pub = (row.get("公开日期") or "").strip()
        try:
            occurred = datetime.strptime(d[:10], "%Y-%m-%d").date()
        except Exception:
            continue
        if not pub:
            undisclosed.append(row)
        else:
            try:
                published = datetime.strptime(pub[:10], "%Y-%m-%d").date()
                if (published - occurred).days > 30:
                    overdue.append(row)
            except Exception:
                undisclosed.append(row)
    if undisclosed or overdue:
        return risk("R8", "关联方交易披露", "高",
                    f"未公开 {len(undisclosed)} 笔、超 30 日 {len(overdue)} 笔（示例：{(undisclosed or overdue)[0].get('关联方')}）",
                    "立即在慈善中国补充公开具体内容和金额；超期的说明原因并留痕", basis)
    return ok("R8", "关联方交易披露", f"{len(ctx.related)} 笔关联交易均在 30 日内公开", basis)


def r9_archive(ctx: Context) -> dict:
    basis = "财政部、国家档案局令第79号（凭证/账簿 30 年，年度报告永久）"
    return finding("R9", "会计档案保管", "提示", "提示",
                   "凭证、账簿 30 年；月度/季度报告 10 年；年度财务会计报告永久；投资专项档案 ≥20 年",
                   "建立会计档案保管清册，年度终了后 1 年内移交档案机构；出纳不得兼管档案", basis)


def r10_three_costs(ctx: Context) -> dict:
    basis = "民发〔2026〕12号 第四至七条（三类费用互斥核算、共同费用合理分配）"
    ex = ctx.expense_nets()
    total = sum(ex.values(), Decimal("0.00"))
    if total <= 0:
        return na("R10", "三类费用互斥", "无费用数据", basis)
    issues = []
    biz = ex.get("5101", Decimal("0.00"))
    admin = ex.get("5301", Decimal("0.00"))
    fund = ex.get("5401", Decimal("0.00"))
    if admin + fund + biz > total:
        issues.append("业务活动成本+管理费用+筹资费用 超过费用合计，存在重复归集")
    # 同一摘要跨两类费用（典型：同一笔活动费既记业务活动成本又记管理费用）
    summaries: dict[str, set[str]] = {}
    for row in ctx.vouchers:
        code = coa.guess_code(row.get("科目编码") or "")
        if CATEGORY.get(code) != "费用":
            continue
        s = (row.get("摘要") or "").strip()
        if not s:
            continue
        summaries.setdefault(s, set()).add(code)
    cross = {s: codes for s, codes in summaries.items()
             if len({c for c in codes if c in ("5101", "5301", "5401")}) > 1}
    if cross:
        sample = next(iter(cross.items()))
        issues.append(f"同一摘要跨类归集：{sample[0]} → {sorted(sample[1])}")
    # 募捐成本明细混入本组织人员/场地
    for row in ctx.vouchers:
        if coa.guess_code(row.get("科目编码") or "") != "5401":
            continue
        s = row.get("摘要") or ""
        if any(k in s for k in ("本机构房租", "本组织场地", "行政人员工资", "办公室租金")):
            issues.append(f"募捐成本混入本组织场地/人员费用：{s}")
            break
    if issues:
        return risk("R10", "三类费用互斥", "中", "；".join(issues[:3]),
                    "按费用性质重新归集；共同费用按工时/面积等可验证方法分配，方法须一贯并留痕", basis)
    detail = f"业务活动成本 {fm(biz)} / 管理费用 {fm(admin)} / 筹资费用 {fm(fund)}，无跨类重复"
    return ok("R10", "三类费用互斥", detail, basis)


def r11_fundraising(ctx: Context) -> dict:
    basis = "民发〔2026〕12号 第十五条（募捐成本 ≤ 前三年捐赠收入平均数 3%）"
    ex = ctx.expense_nets()
    fund = money(ctx.metrics.get("fundraising_cost") or 0)
    if fund <= 0:
        fund = Decimal("0.00")
        if ctx.balances:
            for rec in ctx.balances.items.values():
                if rec["code"] == "5401" and "募捐成本" in (rec["name"] or ""):
                    fund += rec["debit"] - rec["credit"]
        if fund <= 0:
            fund = ex.get("5401", Decimal("0.00"))
            if fund > 0:
                return finding("R11", "募捐成本率", "低", "通过",
                               f"未单独设募捐成本明细，筹资费用合计 {fm(fund)}（须拆分后重算）",
                               "在筹资费用下设置「募捐成本」明细，据实列支", basis)
    if ctx.avg_donation_3y <= 0:
        return na("R11", "募捐成本率", f"募捐成本 {fm(fund)}，缺少前三年捐赠收入平均数", basis)
    ratio = fund / ctx.avg_donation_3y
    if ratio > Decimal("0.03"):
        return risk("R11", "募捐成本率", "高",
                    f"募捐成本 {fm(fund)} 占前三年捐赠收入平均 {fm(ctx.avg_donation_3y)} 的 {pct(ratio)}，超过 3%",
                    "压减募捐成本；本组织场地与人员费用不得计入募捐成本；超标须在年报说明", basis)
    return ok("R11", "募捐成本率", f"{pct(ratio)} ≤ 3%（{fm(fund)}/{fm(ctx.avg_donation_3y)}）", basis)


def r12_investment(ctx: Context) -> dict:
    basis = "民政部令第62号（投资范围、八类禁止、2/3 决议、档案 20 年）"
    if not ctx.investments:
        return na("R12", "保值增值投资合规", "未提供投资台账", basis)
    banned_words = ["股票", "期货", "衍生", "人身保险", "借款", "放贷", "无限责任", "集资"]
    issues = []
    for row in ctx.investments:
        name = f"{row.get('产品名称') or row.get('项目') or '投资'}"
        kind = f"{row.get('投资类型') or ''}{name}"
        if any(w in kind for w in banned_words):
            issues.append(f"{name}：疑似禁止类投资（{kind}）")
        source = (row.get("资金来源") or "").strip()
        if any(k in source for k in ("政府资助", "财政", "协议禁止")):
            issues.append(f"{name}：使用不得投资的财产（{source}）")
        decision = (row.get("决议") or row.get("决策程序") or "").strip()
        if decision not in ("2/3", "三分之二", "已决议", "是"):
            issues.append(f"{name}：缺少决策机构 2/3 以上同意的记录")
        archive_years = row.get("档案保存年限") or ""
        try:
            if archive_years and int(float(archive_years)) < 20:
                issues.append(f"{name}：投资专项档案保存年限不足 20 年")
        except ValueError:
            pass
    if issues:
        return risk("R12", "保值增值投资合规", "高", "；".join(issues[:4]),
                    "停止违规投资并退出；补做理事会决议；投资档案按规定保存 20 年", basis)
    return ok("R12", "保值增值投资合规", f"{len(ctx.investments)} 项投资未发现禁止情形", basis)


def r13_tax(ctx: Context) -> dict:
    basis = "财税〔2009〕122号（免税范围）；应税收入须缴企业所得税；劳务费代扣个税"
    inc = ctx.income_nets()
    ex = ctx.expense_nets()
    taxable = inc.get("4601", Decimal("0.00")) + inc.get("4501", Decimal("0.00")) + inc.get("4301", Decimal("0.00"))
    income_tax = ex.get("5601", Decimal("0.00"))
    issues = []
    if taxable > Decimal("1000") and income_tax <= 0:
        issues.append(f"应税收入（投资收益+商品销售+服务）{fm(taxable)} 元，但未计提所得税费用")
    labor = [r for r in ctx.vouchers if any(k in (r.get("摘要") or "") for k in ("劳务费", "讲课费", "专家费"))]
    if labor and not any("个税" in (r.get("摘要") or "") or "代扣" in (r.get("摘要") or "") for r in ctx.vouchers):
        issues.append(f"{len(labor)} 笔劳务费未见代扣代缴个税记录")
    if issues:
        return risk("R13", "税务合规", "中", "；".join(issues),
                    "应税收入单独核算并申报；劳务费按劳务报酬所得代扣个税；免税资格 5 年到期前 6 个月复审", basis)
    return ok("R13", "税务合规", "未发现应税收入漏计或劳务费未代扣", basis)


def r14_invoice_type(ctx: Context) -> dict:
    basis = "财综〔2024〕1号（捐赠票据）；资助≠采购≠捐赠"
    if not ctx.invoices:
        return na("R14", "票据类型错用", "未提供票据台账", basis)
    wrong = [r for r in ctx.invoices if "票据类型错用" in (r.get("风险标记") or "")]
    no_invoice = [r for r in ctx.invoices if "采购无票" in (r.get("风险标记") or "")]
    if wrong or no_invoice:
        return risk("R14", "票据类型错用", "中",
                    f"{len(wrong)} 张资助/采购使用捐赠票据，{len(no_invoice)} 笔采购无票",
                    "捐赠开公益事业捐赠票据；资助开普通收据并留签收；采购必须取得供应商发票", basis)
    return ok("R14", "票据类型错用", "票据类型与业务匹配", basis)


def r15_related_list(ctx: Context) -> dict:
    basis = "民政部令第61号第四条（30日公开基本信息）；关联方名单每年 5 月 31 日前报送"
    if not ctx.related:
        return na("R15", "关联方名单与公示", "未提供关联方台账", basis)
    missing = [r for r in ctx.related if (r.get("是否关联方") or "").strip() in ("是", "Y", "1")
               and not (r.get("已报送") or "").strip()]
    if missing:
        return risk("R15", "关联方名单与公示", "中",
                    f"{len(missing)} 个关联方未见 5 月 31 日前报送记录",
                    "每年 5 月 31 日前向民政部门报送关联方名单；名单变化 30 日内在慈善中国更新", basis)
    return ok("R15", "关联方名单与公示", "关联方名单已报送", basis)


def r16_annual_report(ctx: Context) -> dict:
    basis = "慈善法第十三条；民办函〔2026〕10号（3 月 31 日前上传慈善中国）"
    flags = ctx.metrics.get("annual_report_flags") or {}
    problems = []
    if flags.get("四重一致性") is False:
        problems.append("年报与登记信息/审计报告/内部板块/慈善中国不一致")
    if flags.get("已上传") is False:
        problems.append("年报未在 3 月 31 日前上传慈善中国")
    if problems:
        return risk("R16", "年报与四重一致性", "高", "；".join(problems),
                    "逐项核对四重一致性后重新上传；法定代表人、监事签名并盖章", basis)
    if not flags:
        return na("R16", "年报与四重一致性", "未提供年报自查项（见 templates/合规自查问卷.json）", basis)
    return ok("R16", "年报与四重一致性", "年报已上传且四重一致", basis)


def r17_runway(ctx: Context) -> dict:
    basis = "资金跑道 = 可用现金 ÷ 月均净流出；<3 个月为流动性预警"
    if not ctx.bank:
        return na("R17", "资金跑道预警", "未提供银行流水", basis)
    inflow = sum((money(r.get("收入金额") or 0) for r in ctx.bank), Decimal("0.00"))
    outflow = sum((money(r.get("支出金额") or 0) for r in ctx.bank), Decimal("0.00"))
    months = max(len({str(r.get("日期") or "")[:7] for r in ctx.bank if r.get("日期")}), 1)
    net = (inflow - outflow) / months
    cash = Decimal("0.00")
    if ctx.balances:
        cash = ctx.balances.closing("1001") + ctx.balances.closing("1002") + ctx.balances.closing("1009")
    else:
        balances = [money(r.get("余额") or 0) for r in ctx.bank if money(r.get("余额") or 0) > 0]
        cash = balances[-1] if balances else Decimal("0.00")
    if net >= 0:
        return ok("R17", "资金跑道预警", f"月均净流入 {fm(net)}，现金 {fm(cash)}，无跑道风险", basis)
    runway = cash / abs(net) if net else Decimal("999")
    if runway < 3:
        return risk("R17", "资金跑道预警", "高",
                    f"现金 {fm(cash)}，月均净流出 {fm(abs(net))}，跑道约 {runway:.1f} 个月",
                    "立即启动应急募款、压缩非必要支出、与资助方沟通拨付节奏；不得挪用限定资金", basis)
    if runway < 6:
        return finding("R17", "资金跑道预警", "中", "风险",
                       f"现金 {fm(cash)}，月均净流出 {fm(abs(net))}，跑道约 {runway:.1f} 个月",
                       "制定 6 个月现金流计划，按月监控", basis)
    return ok("R17", "资金跑道预警", f"跑道约 {runway:.1f} 个月", basis)


RULES = [r1_balance, r2_account, r3_restricted_misuse, r4_white_slip, r5_invoice_risk,
         r6_admin_ratio, r7_charity_ratio, r8_related, r9_archive, r10_three_costs,
         r11_fundraising, r12_investment, r13_tax, r14_invoice_type, r15_related_list,
         r16_annual_report, r17_runway]

DIMENSIONS = {
    "核算质量": ["R1", "R2", "R3", "R9", "R10"],
    "票据与内控": ["R4", "R5", "R14"],
    "合规披露": ["R6", "R7", "R8", "R11", "R15", "R16"],
    "资金与税务": ["R12", "R13", "R17"],
}


def build_findings(ctx: Context) -> list[dict]:
    results = []
    for rule in RULES:
        try:
            results.append(rule(ctx))
        except Exception as exc:
            results.append(risk("R?", rule.__name__, "中", f"规则执行异常：{exc}", "人工复核", "—"))
    results.sort(key=lambda r: (LEVEL_ORDER.get(r["level"], 9), r["id"]))
    return results


def score(findings: list[dict]) -> tuple[float, dict]:
    total = 100.0
    dim_scores = {}
    for dim, ids in DIMENSIONS.items():
        dim_total = 100.0
        for f in findings:
            if f["id"] in ids and f["status"] == "风险":
                dim_total -= DEDUCT.get(f["level"], 0)
        dim_scores[dim] = max(0.0, dim_total)
    for f in findings:
        if f["status"] == "风险":
            total -= DEDUCT.get(f["level"], 0)
    return max(0.0, total), dim_scores


def main() -> int:
    parser = argparse.ArgumentParser(description="财务合规引擎（R1–R17）")
    parser.add_argument("--vouchers")
    parser.add_argument("--invoices")
    parser.add_argument("--balances")
    parser.add_argument("--related-party")
    parser.add_argument("--investments")
    parser.add_argument("--bank-flow")
    parser.add_argument("--metrics", help="指标 JSON（上年总收入、净资产、前三年捐赠收入、年报自查）")
    parser.add_argument("--org-type", default="foundation_private", choices=list(coa.ORG_TYPES))
    parser.add_argument("--prev-net-assets", default=0)
    parser.add_argument("--prev-total-income", default=0)
    parser.add_argument("--avg-donation-3y", default=0)
    parser.add_argument("--out-dir", default="out")
    parser.add_argument("--org-name", default="")
    parser.add_argument("--json", help="同时输出 JSON 摘要")
    args = parser.parse_args()

    metrics = {}
    if args.metrics:
        with open(args.metrics, "r", encoding="utf-8-sig") as fh:
            metrics = json.load(fh)

    ctx = Context(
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

    findings = build_findings(ctx)
    if not any(f["status"] == "风险" for f in findings) and not any(f["status"] == "提示" for f in findings):
        print("⚠️ 所有规则均为「不适用」：请至少提供 --vouchers 或 --balances")
    total, dim_scores = score(findings)

    out = Path(args.out_dir)
    out.mkdir(parents=True, exist_ok=True)
    write_csv(str(out / "合规风险清单.csv"),
              [{"编号": f["id"], "规则": f["rule"], "级别": f["level"], "状态": f["status"],
                "证据": f["evidence"], "处置建议": f["action"], "依据": f["basis"]} for f in findings],
              ["编号", "规则", "级别", "状态", "证据", "处置建议", "依据"])

    counts = {k: sum(1 for f in findings if f["status"] == "风险" and f["level"] == k) for k in DEDUCT}
    lines = [
        f"# 财务合规风险报告{' · ' + args.org_name if args.org_name else ''}",
        "",
        f"- 机构类型：{coa.ORG_TYPES.get(args.org_type, args.org_type)}",
        f"- 生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M')}",
        f"- 合规得分：**{total:.1f} / 100**",
        f"- 风险分布：高 {counts['高']} / 中 {counts['中']} / 低 {counts['低']} / 提示 {counts['提示']}",
        "",
        "## 四维得分",
        "",
        "| 维度 | 得分 |",
        "|---|---:|",
    ]
    for dim, value in dim_scores.items():
        lines.append(f"| {dim} | {value:.1f} |")
    lines += ["", "## 风险清单（按级别排序）", ""]
    for f in findings:
        icon = {"风险": "❌" if f["level"] in ("高", "中") else "⚠️",
                "通过": "✅", "不适用": "—", "提示": "·"}.get(f["status"], "·")
        lines.append(f"### {icon} {f['id']} {f['rule']}（{f['level']}）")
        lines.append(f"- **证据**：{f['evidence']}")
        lines.append(f"- **处置**：{f['action']}")
        lines.append(f"- **依据**：{f['basis']}")
        lines.append("")
    lines += [
        "## 处置原则",
        "",
        "- **高级**：阻断入账/披露，更正后方可继续；涉及违法违规的，提示机构咨询注册会计师或律师。",
        "- **中级**：附书面说明并经内部审批，纳入整改台账。",
        "- **低级/提示**：纳入季度自查，防止演变为高风险。",
        "",
        "> 本报告是内控自查工具，不替代注册会计师审计，也不构成法律意见。",
    ]
    write_text(str(out / "合规风险报告.md"), "\n".join(lines))

    if args.json:
        Path(args.json).write_text(json.dumps({
            "org_type": args.org_type, "score": round(total, 1),
            "dimensions": {k: round(v, 1) for k, v in dim_scores.items()},
            "counts": counts,
            "findings": [{"id": f["id"], "level": f["level"], "status": f["status"]} for f in findings],
        }, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"合规得分 {total:.1f}/100（高 {counts['高']} / 中 {counts['中']} / 低 {counts['低']}）")
    for f in findings:
        if f["status"] == "风险":
            print(f"  {f['level']}｜{f['id']} {f['rule']}：{f['evidence'][:60]}")
    print(f"✅ 报告：{out/'合规风险报告.md'}，清单：{out/'合规风险清单.csv'}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())