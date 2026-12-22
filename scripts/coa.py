#!/usr/bin/env python3
"""coa.py —— 民间非营利组织会计科目表与报表映射（公共底座）

依据《民间非营利组织会计制度》（财会〔2024〕25号，2026-01-01 施行）附录：
56 个一级科目、会民非 01/02/03 表格式。所有脚本共用本模块，避免口径分裂。

设计约定
--------
* 金额：人民币元，Decimal 计算，输出保留两位小数。
* 科目余额：一律填「正常方向余额」正数；资产、费用为借方余额；负债、净资产、收入为贷方余额。
  备抵科目（跌价准备、坏账准备、累计折旧、累计摊销、减值准备）也填正数，报表内做减项。
* 限定性：用 fund 字段区分「限定」「非限定」；资产负债类科目一般留空。
* 收入/费用类：年初/期末余额应为 0（期末结转），报表取「本期发生额」。
"""

from __future__ import annotations

import csv
import io
import os
from decimal import Decimal, ROUND_HALF_UP

# --------------------------------------------------------------------------
# 一、会计科目（财会〔2024〕25号 附录 第二部分）
# --------------------------------------------------------------------------

# (编码, 名称, 类别, 方向, 是否备抵)
_RAW_ACCOUNTS = [
    ("1001", "现金", "资产", "借", False),
    ("1002", "银行存款", "资产", "借", False),
    ("1009", "其他货币资金", "资产", "借", False),
    ("1101", "短期投资", "资产", "借", False),
    ("1102", "短期投资跌价准备", "资产", "贷", True),
    ("1111", "应收票据", "资产", "借", False),
    ("1121", "应收账款", "资产", "借", False),
    ("1122", "其他应收款", "资产", "借", False),
    ("1131", "坏账准备", "资产", "贷", True),
    ("1141", "预付账款", "资产", "借", False),
    ("1201", "存货", "资产", "借", False),
    ("1202", "存货跌价准备", "资产", "贷", True),
    ("1301", "待摊费用", "资产", "借", False),
    ("1401", "长期股权投资", "资产", "借", False),
    ("1402", "长期债权投资", "资产", "借", False),
    ("1403", "其他长期投资", "资产", "借", False),
    ("1421", "长期投资减值准备", "资产", "贷", True),
    ("1501", "固定资产", "资产", "借", False),
    ("1502", "累计折旧", "资产", "贷", True),
    ("1505", "在建工程", "资产", "借", False),
    ("1506", "文物资源", "资产", "借", False),
    ("1509", "固定资产清理", "资产", "借", False),
    ("1601", "无形资产", "资产", "借", False),
    ("1602", "累计摊销", "资产", "贷", True),
    ("1701", "长期待摊费用", "资产", "借", False),
    ("1801", "受托代理资产", "资产", "借", False),
    ("2101", "短期借款", "负债", "贷", False),
    ("2201", "应付票据", "负债", "贷", False),
    ("2202", "应付账款", "负债", "贷", False),
    ("2203", "预收账款", "负债", "贷", False),
    ("2204", "应付职工薪酬", "负债", "贷", False),
    ("2206", "应交税费", "负债", "贷", False),
    ("2209", "其他应付款", "负债", "贷", False),
    ("2301", "预提费用", "负债", "贷", False),
    ("2501", "长期借款", "负债", "贷", False),
    ("2502", "长期应付款", "负债", "贷", False),
    ("2503", "预计负债", "负债", "贷", False),
    ("2601", "受托代理负债", "负债", "贷", False),
    ("3101", "非限定性净资产", "净资产", "贷", False),
    ("3102", "限定性净资产", "净资产", "贷", False),
    ("3201", "以前年度净资产调整", "净资产", "贷", False),
    ("4101", "捐赠收入", "收入", "贷", False),
    ("4201", "会费收入", "收入", "贷", False),
    ("4301", "提供服务收入", "收入", "贷", False),
    ("4401", "政府补助收入", "收入", "贷", False),
    ("4501", "商品销售收入", "收入", "贷", False),
    ("4601", "投资收益", "收入", "贷", False),
    ("4701", "总部拨款收入", "收入", "贷", False),
    ("4901", "其他收入", "收入", "贷", False),
    ("5101", "业务活动成本", "费用", "借", False),
    ("5201", "税金及附加", "费用", "借", False),
    ("5301", "管理费用", "费用", "借", False),
    ("5401", "筹资费用", "费用", "借", False),
    ("5501", "资产减值损失", "费用", "借", False),
    ("5601", "所得税费用", "费用", "借", False),
    ("5901", "其他费用", "费用", "借", False),
]

ACCOUNTS = [
    {"code": c, "name": n, "category": cat, "direction": d, "contra": contra}
    for c, n, cat, d, contra in _RAW_ACCOUNTS
]
CODE2NAME = {a["code"]: a["name"] for a in ACCOUNTS}
NAME2CODE = {a["name"]: a["code"] for a in ACCOUNTS}
CATEGORY = {a["code"]: a["category"] for a in ACCOUNTS}
DIRECTION = {a["code"]: a["direction"] for a in ACCOUNTS}
CONTRA = {a["code"] for a in ACCOUNTS if a["contra"]}

INCOME_CODES = [a["code"] for a in ACCOUNTS if a["category"] == "收入"]
EXPENSE_CODES = [a["code"] for a in ACCOUNTS if a["category"] == "费用"]

# 常见明细科目建议（不强制，仅用于分类提示）
SUGGESTED_SUBJECTS = {
    "5101": ["项目支出-直接资助", "项目支出-人员报酬", "项目支出-活动费", "项目支出-差旅物流", "设立慈善信托支出"],
    "5201": ["城建税", "教育费附加", "印花税", "房产税"],
    "5301": ["工资薪金", "社会保险", "住房公积金", "办公费", "水电费", "差旅费", "折旧费", "审计咨询费", "监事工作经费", "党建工作经费"],
    "5401": ["募捐活动费", "募捐专业技术服务", "汇兑损失", "捐赠物资运输"],
    "4101": ["货币捐赠", "物资捐赠", "股权捐赠"],
}

# --------------------------------------------------------------------------
# 二、现金流量表项目（会民非 03 表，直接法）
# --------------------------------------------------------------------------

CF_SECTIONS = {
    "业务活动": "一、业务活动产生的现金流量",
    "投资活动": "二、投资活动产生的现金流量",
    "筹资活动": "三、筹资活动产生的现金流量",
}

CF_ITEMS = [
    # (编码, 名称, 方向, 分节)
    ("CF101", "接受捐赠收到的现金", "流入", "业务活动"),
    ("CF102", "收取会费收到的现金", "流入", "业务活动"),
    ("CF103", "提供服务收到的现金", "流入", "业务活动"),
    ("CF104", "销售商品收到的现金", "流入", "业务活动"),
    ("CF105", "政府补助收到的现金", "流入", "业务活动"),
    ("CF106", "收到的其他与业务活动有关的现金", "流入", "业务活动"),
    ("CF201", "提供捐赠或者资助支付的现金", "流出", "业务活动"),
    ("CF202", "支付给员工以及为员工支付的现金", "流出", "业务活动"),
    ("CF203", "购买商品、接受服务支付的现金", "流出", "业务活动"),
    ("CF204", "各项税费支付的现金", "流出", "业务活动"),
    ("CF205", "支付的其他与业务活动有关的现金", "流出", "业务活动"),
    ("CF301", "收回投资所收到的现金", "流入", "投资活动"),
    ("CF302", "取得投资收益所收到的现金", "流入", "投资活动"),
    ("CF303", "处置固定资产、无形资产和其他非流动资产所收回的现金", "流入", "投资活动"),
    ("CF304", "收到的其他与投资活动有关的现金", "流入", "投资活动"),
    ("CF401", "购建固定资产、无形资产和其他非流动资产所支付的现金", "流出", "投资活动"),
    ("CF402", "对外投资所支付的现金", "流出", "投资活动"),
    ("CF403", "支付的其他与投资活动有关的现金", "流出", "投资活动"),
    ("CF501", "借款所收到的现金", "流入", "筹资活动"),
    ("CF502", "收到的其他与筹资活动有关的现金", "流入", "筹资活动"),
    ("CF601", "偿还借款所支付的现金", "流出", "筹资活动"),
    ("CF602", "偿付利息所支付的现金", "流出", "筹资活动"),
    ("CF603", "支付的其他与筹资活动有关的现金", "流出", "筹资活动"),
]
CF_MAP = {code: {"name": name, "direction": d, "section": s} for code, name, d, s in CF_ITEMS}
CF_CODE_NAME = {code: name for code, name, _, _ in CF_ITEMS}

# 关键词 → CF 编码（按顺序优先匹配，命中即止）
CF_KEYWORDS = [
    ("CF101", ["捐赠", "捐助", "善款", "公益宝", "腾讯公益", "支付宝公益", "水滴", "轻松筹"]),
    ("CF102", ["会费"]),
    ("CF103", ["购买服务", "服务费", "培训费", "咨询费", "评估费", "课题费"]),
    ("CF105", ["财政拨款", "政府补助", "补助", "专项经费", "民政局拨", "财政零余额"]),
    ("CF302", ["理财收益", "利息收入", "投资收益", "分红", "赎回收益"]),
    ("CF301", ["赎回", "到期收回", "收回投资", "投资本金"]),
    ("CF303", ["处置固定资产", "报废残值", "资产处置"]),
    ("CF401", ["购设备", "购建", "设备采购", "采购设备", "设备款", "固定资产采购", "装修", "工程款"]),
    ("CF402", ["购买理财", "对外投资", "股权投资", "申购"]),
    ("CF501", ["借款", "贷款"]),
    ("CF601", ["还款", "偿还"]),
    ("CF602", ["利息支出", "付息"]),
    ("CF201", ["资助", "拨付", "拨款给", "捐赠支出", "援助", "救助", "助学", "帮扶", "慰问", "志愿者"]),
    ("CF202", ["工资", "薪酬", "社保", "公积金", "劳务费", "报酬", "补贴"]),
    ("CF204", ["税", "个税"]),
    ("CF203", ["采购", "办公费", "房租", "物业", "水电", "差旅", "会议", "印刷", "审计费", "服务费", "物流", "快递", "住宿"]),
    ("CF205", ["募捐", "宣传", "广告", "手续费", "其他支出"]),
]
# 内部划转：不计入现金流量表
CF_TRANSFER = "CF000"

# --------------------------------------------------------------------------
# 三、资产负债表行次映射（会民非 01 表）
# --------------------------------------------------------------------------

# (行名称, 侧, [(科目, 系数)], 是否小计)
# 系数 1 表示加，-1 表示减；小计行由计算得出。
BS_ASSET_LINES = [
    ("流动资产：", None, None, None),
    ("货币资金", "资产", [("1001", 1), ("1002", 1), ("1009", 1)], False),
    ("短期投资", "资产", [("1101", 1), ("1102", -1)], False),
    ("应收款项", "资产", [("1111", 1), ("1121", 1), ("1122", 1), ("1131", -1)], False),
    ("预付账款", "资产", [("1141", 1)], False),
    ("存货", "资产", [("1201", 1), ("1202", -1)], False),
    ("待摊费用", "资产", [("1301", 1)], False),
    ("一年内到期的长期投资", "资产", [], False),
    ("其他流动资产", "资产", [], False),
    ("流动资产合计", "资产", "SUBTOTAL:流动资产", True),
    ("非流动资产：", None, None, None),
    ("长期投资：", None, None, None),
    ("长期股权投资", "资产", [("1401", 1), ("1421", -1)], False),
    ("长期债权投资", "资产", [("1402", 1)], False),
    ("其他长期投资", "资产", [("1403", 1)], False),
    ("长期投资合计", "资产", "SUBTOTAL:长期投资", True),
    ("固定资产：", None, None, None),
    ("固定资产原价", "资产", [("1501", 1)], False),
    ("减：累计折旧", "资产", [("1502", 1)], False),
    ("固定资产净值", "资产", [("1501", 1), ("1502", -1)], False),
    ("在建工程", "资产", [("1505", 1)], False),
    ("固定资产清理", "资产", [("1509", 1)], False),
    ("固定资产合计", "资产", "SUBTOTAL:固定资产", True),
    ("文物资源", "资产", [("1506", 1)], False),
    ("无形资产：", None, None, None),
    ("无形资产原价", "资产", [("1601", 1)], False),
    ("减：累计摊销", "资产", [("1602", 1)], False),
    ("无形资产净值", "资产", [("1601", 1), ("1602", -1)], False),
    ("长期待摊费用", "资产", [("1701", 1)], False),
    ("非流动资产合计", "资产", "SUBTOTAL:非流动资产", True),
    ("受托代理资产：", None, None, None),
    ("受托代理资产", "资产", [("1801", 1)], False),
    ("资产总计", "资产", "TOTAL:资产", True),
]

BS_LIABILITY_LINES = [
    ("流动负债：", None, None, None),
    ("短期借款", "负债", [("2101", 1)], False),
    ("应付款项", "负债", [("2201", 1), ("2202", 1), ("2209", 1)], False),
    ("应付职工薪酬", "负债", [("2204", 1)], False),
    ("应交税费", "负债", [("2206", 1)], False),
    ("预收账款", "负债", [("2203", 1)], False),
    ("预提费用", "负债", [("2301", 1)], False),
    ("一年内到期的长期负债", "负债", [], False),
    ("其他流动负债", "负债", [], False),
    ("流动负债合计", "负债", "SUBTOTAL:流动负债", True),
    ("长期负债：", None, None, None),
    ("长期借款", "负债", [("2501", 1)], False),
    ("长期应付款", "负债", [("2502", 1)], False),
    ("预计负债", "负债", [("2503", 1)], False),
    ("其他长期负债", "负债", [], False),
    ("长期负债合计", "负债", "SUBTOTAL:长期负债", True),
    ("受托代理负债：", None, None, None),
    ("受托代理负债", "负债", [("2601", 1)], False),
    ("负债合计", "负债", "TOTAL:负债", True),
    ("净资产：", None, None, None),
    ("非限定性净资产", "净资产", [("3101", 1)], False),
    ("限定性净资产", "净资产", [("3102", 1)], False),
    ("净资产合计", "净资产", "TOTAL:净资产", True),
    ("负债和净资产总计", "合计", "TOTAL:负债和净资产", True),
]

BS_SUBTOTALS = {
    "流动资产": ["货币资金", "短期投资", "应收款项", "预付账款", "存货", "待摊费用", "一年内到期的长期投资", "其他流动资产"],
    "长期投资": ["长期股权投资", "长期债权投资", "其他长期投资"],
    "固定资产": ["固定资产净值", "在建工程", "固定资产清理"],
    "非流动资产": ["长期投资合计", "固定资产合计", "文物资源", "无形资产净值", "长期待摊费用"],
    "流动负债": ["短期借款", "应付款项", "应付职工薪酬", "应交税费", "预收账款", "预提费用",
                 "一年内到期的长期负债", "其他流动负债"],
    "长期负债": ["长期借款", "长期应付款", "预计负债", "其他长期负债"],
}

# 业务活动表收入/费用行
IS_INCOME_LINES = [
    ("捐赠收入", "4101"),
    ("会费收入", "4201"),
    ("提供服务收入", "4301"),
    ("政府补助收入", "4401"),
    ("商品销售收入", "4501"),
    ("总部拨款收入", "4701"),
    ("投资收益", "4601"),
    ("其他收入", "4901"),
]
IS_EXPENSE_LINES = [
    ("业务活动成本", "5101"),
    ("税金及附加", "5201"),
    ("管理费用", "5301"),
    ("筹资费用", "5401"),
    ("资产减值损失", "5501"),
    ("所得税费用", "5601"),
    ("其他费用", "5901"),
]

# --------------------------------------------------------------------------
# 四、机构类型与比例红线（民发〔2026〕12号）
# --------------------------------------------------------------------------

ORG_TYPES = {
    "foundation_public": "具有公开募捐资格的基金会",
    "foundation_private": "不具有公开募捐资格的基金会",
    "society_public": "具有公开募捐资格的社会团体/社会服务机构",
    "society_private": "不具有公开募捐资格的社会团体/社会服务机构",
    "foundation": "基金会（未区分公募资格，按非公募从严）",
    "society": "社会团体",
    "service_center": "社会服务机构（民办非企业单位）",
    "other": "其他民间非营利组织",
}

# 非公募基金会：按上年末净资产分档
_PRIVATE_FOUNDATION_TIERS = [
    (60_000_000, 0.06, 0.12),
    (8_000_000, 0.06, 0.13),
    (4_000_000, 0.07, 0.15),
    (0, 0.08, 0.20),
]
# 非公募社会团体/社会服务机构：按上年末净资产分档
_PRIVATE_SOCIETY_TIERS = [
    (10_000_000, 0.06, 0.13),
    (5_000_000, 0.07, 0.14),
    (1_000_000, 0.08, 0.15),
    (0, 0.08, 0.20),
]


def org_profile(org_type: str, prev_net_assets: float = 0.0) -> dict:
    """返回该机构类型的支出与费用阈值。

    charity_ratio: 慈善活动支出下限比例
    charity_base:  'total_income'（上年总收入）或 'net_assets'（上年末净资产）
    admin_max:     管理费用占当年总支出上限
    fundraising_max: 募捐成本上限（占前三年捐赠收入平均数）
    """
    org_type = (org_type or "other").strip()
    profile = {
        "org_type": org_type,
        "org_type_label": ORG_TYPES.get(org_type, org_type),
        "charity_ratio": None,
        "charity_base": "total_income",
        "admin_max": None,
        "fundraising_max": 0.03,
        "admin_floor_exempt": 200_000.0,
        "note": "",
    }
    if org_type in ("foundation_public", "society_public"):
        profile.update(charity_ratio=0.70, charity_base="total_income",
                       admin_max=0.10 if org_type == "foundation_public" else 0.13)
    elif org_type in ("foundation_private", "foundation"):
        for floor, ratio, admin in _PRIVATE_FOUNDATION_TIERS:
            if prev_net_assets >= floor:
                profile.update(charity_ratio=ratio, charity_base="net_assets", admin_max=admin)
                break
    elif org_type in ("society_private", "society", "service_center"):
        for floor, ratio, admin in _PRIVATE_SOCIETY_TIERS:
            if prev_net_assets >= floor:
                profile.update(charity_ratio=ratio, charity_base="net_assets", admin_max=admin)
                break
        if org_type in ("society", "service_center") and prev_net_assets < 1_000_000:
            profile["note"] = "净资产低于100万元：慈善活动支出还须不低于上年总收入的50%"
    else:
        profile.update(charity_ratio=None, admin_max=None,
                       note="非慈善组织不适用民发〔2026〕12号比例，仅作参考")
    return profile


# --------------------------------------------------------------------------
# 五、金额与 CSV 工具
# --------------------------------------------------------------------------

CENT = Decimal("0.01")


def money(value) -> Decimal:
    """转 Decimal 并四舍五入到分；空值/异常转 0。"""
    if value is None or value == "":
        return Decimal("0.00")
    if isinstance(value, Decimal):
        d = value
    else:
        text = str(value).strip().replace(",", "").replace("￥", "").replace("¥", "")
        if text in ("", "-", "—", "无"):
            return Decimal("0.00")
        negative = text.startswith("(") and text.endswith(")")
        if negative:
            text = text[1:-1]
        # 兼容「1,234.56」「1234.56元」「12.3万」
        if text.endswith("元"):
            text = text[:-1]
        mult = Decimal("1")
        if text.endswith("万"):
            text = text[:-1]
            mult = Decimal("10000")
        try:
            d = Decimal(text) * mult
        except Exception:
            return Decimal("0.00")
        if negative:
            d = -d
    return d.quantize(CENT, rounding=ROUND_HALF_UP)


def f2(value) -> str:
    """格式化为两位小数字符串（不带千分位，便于 CSV 二次计算）。"""
    return f"{money(value):.2f}"


def fm(value) -> str:
    """格式化为带千分位的展示字符串。"""
    return f"{money(value):,.2f}"


def pct(value, digits: int = 2) -> str:
    if value is None:
        return "—"
    return f"{value * 100:.{digits}f}%"


def read_csv(path: str) -> list[dict]:
    """读取 CSV，自动识别 UTF-8/GBK，去掉 BOM 与首尾空白。"""
    if not os.path.exists(path):
        raise FileNotFoundError(path)
    last_error = None
    for encoding in ("utf-8-sig", "utf-8", "gb18030"):
        try:
            with open(path, "r", encoding=encoding, newline="") as fh:
                sample = fh.read(4096)
                fh.seek(0)
                delimiter = ","
                if sample.count("\t") > sample.count(","):
                    delimiter = "\t"
                reader = csv.DictReader(fh, delimiter=delimiter)
                rows = []
                for row in reader:
                    cleaned = {}
                    for k, v in row.items():
                        if k is None:
                            continue
                        cleaned[k.strip().replace("\ufeff", "")] = (v or "").strip()
                    if any(cleaned.values()):
                        rows.append(cleaned)
                return rows
        except UnicodeDecodeError as exc:
            last_error = exc
            continue
    raise ValueError(f"无法解码 CSV：{path}（{last_error}）")


def write_csv(path: str, rows: list[dict], headers: list[str] | None = None) -> None:
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    if headers is None:
        headers = []
        for row in rows:
            for key in row:
                if key not in headers:
                    headers.append(key)
    with open(path, "w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.DictWriter(fh, fieldnames=headers, extrasaction="ignore")
        writer.writeheader()
        for row in rows:
            writer.writerow(row)


def write_text(path: str, text: str) -> None:
    os.makedirs(os.path.dirname(os.path.abspath(path)) or ".", exist_ok=True)
    with open(path, "w", encoding="utf-8") as fh:
        fh.write(text)


def norm_fund(value: str) -> str:
    """归一化限定性标记。"""
    text = (value or "").strip()
    if text in ("限定", "限定性", "限定性收入", "Y", "是", "1"):
        return "限定"
    if text in ("非限定", "非限定性", "N", "否", "0"):
        return "非限定"
    return ""


def guess_code(name_or_code: str) -> str:
    """由科目编码或名称得到编码。"""
    text = (name_or_code or "").strip()
    if text in CODE2NAME:
        return text
    if text in NAME2CODE:
        return NAME2CODE[text]
    # 「4101 捐赠收入」「捐赠收入-限定」形式
    head = text.split()[0].split("-")[0].strip()
    if head in CODE2NAME:
        return head
    for name, code in NAME2CODE.items():
        if name and name in text:
            return code
    return ""


# --------------------------------------------------------------------------
# 六、科目余额台账
# --------------------------------------------------------------------------


class BalanceBook:
    """科目余额台账：按 (科目, 限定性) 汇总年初、本期借贷、期末。"""

    FIELDS = ["科目编码", "科目名称", "限定性", "年初余额", "本期借方", "本期贷方", "期末余额",
              "结转借方", "结转贷方"]

    def __init__(self):
        self.items: dict[tuple[str, str], dict] = {}

    def add(self, code: str, fund: str = "", opening=0, debit=0, credit=0, closing=None,
            name: str | None = None, closing_leg: bool = False, cd=0, cc=0) -> None:
        code = guess_code(code) or code
        fund = norm_fund(fund)
        key = (code, fund)
        rec = self.items.setdefault(
            key,
            {
                "code": code,
                "name": name or CODE2NAME.get(code, code),
                "fund": fund,
                "opening": Decimal("0.00"),
                "debit": Decimal("0.00"),
                "credit": Decimal("0.00"),
                "closing": Decimal("0.00"),
                "cd": Decimal("0.00"),
                "cc": Decimal("0.00"),
            },
        )
        rec["opening"] += money(opening)
        rec["debit"] += money(debit)
        rec["credit"] += money(credit)
        rec["cd"] += money(cd)
        rec["cc"] += money(cc)
        if closing_leg:
            rec["cd"] += money(debit)
            rec["cc"] += money(credit)
        if closing is not None:
            rec["closing"] = money(closing)
        else:
            rec["closing"] = balance_of(rec)

    @classmethod
    def from_csv(cls, path: str) -> "BalanceBook":
        book = cls()
        for row in read_csv(path):
            code = row.get("科目编码") or row.get("代码") or row.get("code") or ""
            name = row.get("科目名称") or row.get("名称") or row.get("name") or ""
            book.add(
                code,
                row.get("限定性") or row.get("fund") or "",
                row.get("年初余额") or row.get("期初余额") or 0,
                row.get("本期借方") or row.get("借方发生额") or 0,
                row.get("本期贷方") or row.get("贷方发生额") or 0,
                (row.get("期末余额") if row.get("期末余额") not in (None, "") else None),
                name=name or None,
                cd=row.get("结转借方") or 0,
                cc=row.get("结转贷方") or 0,
            )
        return book

    def to_rows(self) -> list[dict]:
        rows = []
        for rec in sorted(self.items.values(), key=lambda r: (r["code"], r["fund"])):
            rows.append(
                {
                    "科目编码": rec["code"],
                    "科目名称": rec["name"],
                    "限定性": rec["fund"],
                    "年初余额": f2(rec["opening"]),
                    "本期借方": f2(rec["debit"]),
                    "本期贷方": f2(rec["credit"]),
                    "期末余额": f2(rec["closing"]),
                    "结转借方": f2(rec["cd"]),
                    "结转贷方": f2(rec["cc"]),
                }
            )
        return rows

    def save(self, path: str) -> None:
        write_csv(path, self.to_rows(), self.FIELDS)

    # 取值 ------------------------------------------------------------
    def closing(self, code: str, fund: str | None = None) -> Decimal:
        return self._sum("closing", code, fund)

    def opening(self, code: str, fund: str | None = None) -> Decimal:
        return self._sum("opening", code, fund)

    def debit(self, code: str, fund: str | None = None) -> Decimal:
        return self._sum("debit", code, fund)

    def credit(self, code: str, fund: str | None = None) -> Decimal:
        return self._sum("credit", code, fund)

    def net(self, code: str, fund: str | None = None) -> Decimal:
        """本期净发生额（收入为贷方净额，费用为借方净额）。"""
        cat = CATEGORY.get(code)
        if cat in ("收入", "负债", "净资产"):
            return self.credit(code, fund) - self.debit(code, fund)
        return self.debit(code, fund) - self.credit(code, fund)

    def closing_debit(self, code: str) -> Decimal:
        """结转分录形成的借方发生额（用于从重分类中剔除）。"""
        return sum((r["cd"] for (c, _), r in self.items.items() if c == code), Decimal("0.00"))

    def closing_credit(self, code: str) -> Decimal:
        return sum((r["cc"] for (c, _), r in self.items.items() if c == code), Decimal("0.00"))

    def has(self, code: str) -> bool:
        return any(k[0] == code for k in self.items)

    def _sum(self, field: str, code: str, fund: str | None) -> Decimal:
        total = Decimal("0.00")
        for (c, f), rec in self.items.items():
            if c != code:
                continue
            if fund is not None and f != fund:
                continue
            total += rec[field]
        return total

    def total_assets(self) -> Decimal:
        total = Decimal("0.00")
        for code, cat in CATEGORY.items():
            if cat != "资产":
                continue
            value = self.closing(code)
            total += -value if code in CONTRA else value
        return total

    def total_liabilities(self) -> Decimal:
        return sum((self.closing(c) for c in CODE2NAME if CATEGORY[c] == "负债"), Decimal("0.00"))

    def total_net_assets(self) -> Decimal:
        return sum((self.closing(c) for c in ("3101", "3102", "3201")), Decimal("0.00"))


def balance_of(rec: dict) -> Decimal:
    code = rec["code"]
    if DIRECTION.get(code, "借") == "借":
        return rec["opening"] + rec["debit"] - rec["credit"]
    return rec["opening"] + rec["credit"] - rec["debit"]


# --------------------------------------------------------------------------
# 七、报表计算
# --------------------------------------------------------------------------


def _vals(book: BalanceBook, pairs, phase: str = "closing") -> Decimal:
    total = Decimal("0.00")
    for code, sign in pairs:
        value = book.closing(code) if phase == "closing" else book.opening(code)
        total += value * sign
    return total


def build_balance_sheet(book: BalanceBook, phase: str = "closing") -> tuple[dict, list[str]]:
    """返回 ({行名称: 金额}, [结构提示])。"""
    notes: list[str] = []
    lines: dict[str, Decimal] = {}
    for name, side, formula, is_sub in BS_ASSET_LINES + BS_LIABILITY_LINES:
        if formula is None:
            continue
        if isinstance(formula, str):
            if formula.startswith("SUBTOTAL:"):
                key = formula.split(":", 1)[1]
                lines[name] = sum((lines.get(x, Decimal("0.00")) for x in BS_SUBTOTALS.get(key, [])),
                                  Decimal("0.00"))
            elif formula.startswith("TOTAL:"):
                key = formula.split(":", 1)[1]
                if key == "资产":
                    lines[name] = lines.get("流动资产合计", Decimal("0.00")) + lines.get(
                        "非流动资产合计", Decimal("0.00")) + lines.get("受托代理资产", Decimal("0.00"))
                elif key == "负债":
                    lines[name] = lines.get("流动负债合计", Decimal("0.00")) + lines.get(
                        "长期负债合计", Decimal("0.00")) + lines.get("受托代理负债", Decimal("0.00"))
                elif key == "净资产":
                    lines[name] = lines.get("非限定性净资产", Decimal("0.00")) + lines.get(
                        "限定性净资产", Decimal("0.00"))
                else:
                    lines[name] = lines.get("负债合计", Decimal("0.00")) + lines.get(
                        "净资产合计", Decimal("0.00"))
            continue
        lines[name] = _vals(book, formula, phase)

    # 结构性提示
    if book.has("1402") or book.has("1403"):
        notes.append("存在长期债权/其他长期投资：请人工确认「一年内到期的长期投资」并填列，脚本默认 0。")
    if book.has("2501"):
        notes.append("存在长期借款：请人工确认「一年内到期的长期负债」并填列，脚本默认 0。")
    if book.has("1801") and book.has("1002"):
        notes.append("货币资金如含受托代理的银行存款，应扣减后填列（本脚本未自动扣减，需人工核对）。")
    return lines, notes


def build_income_statement(book: BalanceBook) -> dict:
    """业务活动表：返回 {'income': {名称: {'非限定','限定','合计'}}, 'expense': {...}, ...}"""
    result = {"income": [], "expense": [], "reclass": {}, "total": {}}
    for label, code in IS_INCOME_LINES:
        non = book.net(code, "非限定")
        lim = book.net(code, "限定")
        # 未标限定性的收入按非限定处理
        if not book._fund_exists(code, "限定") and not book._fund_exists(code, "非限定"):
            non = book.net(code)
            lim = Decimal("0.00")
        result["income"].append({"name": label, "code": code, "non": non, "lim": lim,
                                 "total": non + lim})

    for label, code in IS_EXPENSE_LINES:
        if label.strip().startswith("其中"):
            continue
        non = book.net(code, "非限定")
        lim = book.net(code, "限定")
        if not book._fund_exists(code, "限定") and not book._fund_exists(code, "非限定"):
            non = book.net(code)
            lim = Decimal("0.00")
        result["expense"].append({"name": label, "code": code, "non": non, "lim": lim,
                                  "total": non + lim})

    # 募捐成本：筹资费用（5401）下「募捐成本」明细，按科目名称识别
    fundraising = Decimal("0.00")
    for rec in book.items.values():
        if rec["code"] == "5401" and "募捐成本" in (rec["name"] or ""):
            fundraising += rec["debit"] - rec["credit"]
    result["fundraising_cost"] = fundraising

    income_total = {
        "non": sum((r["non"] for r in result["income"]), Decimal("0.00")),
        "lim": sum((r["lim"] for r in result["income"]), Decimal("0.00")),
    }
    expense_total = {
        "non": sum((r["non"] for r in result["expense"]), Decimal("0.00")),
        "lim": sum((r["lim"] for r in result["expense"]), Decimal("0.00")),
    }
    income_total["total"] = income_total["non"] + income_total["lim"]
    expense_total["total"] = expense_total["non"] + expense_total["lim"]
    result["income_total"] = income_total
    result["expense_total"] = expense_total

    # 限定性转非限定：3102 的**非结转**发生额（结转分录不算重分类）
    transfer_out = book.debit("3102") - book.closing_debit("3102")
    transfer_in = book.credit("3102") - book.closing_credit("3102")
    prior_adj = book.net("3201")
    result["reclass"] = {"limit_to_free": transfer_out, "free_to_limit": transfer_in,
                         "prior_adjust": prior_adj}
    change = income_total["total"] - expense_total["total"] + transfer_out - transfer_in + prior_adj
    result["change"] = change
    return result


def _fund_exists(self, code: str, fund: str) -> bool:
    return (code, fund) in self.items


BalanceBook._fund_exists = _fund_exists


def check_statements(book: BalanceBook, bs: dict, is_: dict) -> list[tuple[str, bool, str]]:
    """勾稽校验，返回 [(项目, 是否通过, 说明)]。"""
    checks = []
    diff = abs(bs.get("资产总计", Decimal("0")) - bs.get("负债和净资产总计", Decimal("0")))
    checks.append(("资产负债表平衡", diff <= Decimal("0.01"),
                   f"资产总计 {fm(bs.get('资产总计'))} / 负债和净资产总计 {fm(bs.get('负债和净资产总计'))}，差异 {fm(diff)}"))

    calculated = is_["change"]
    actual = book.closing("3101") + book.closing("3102") + book.closing("3201") - (
        book.opening("3101") + book.opening("3102") + book.opening("3201"))
    diff2 = abs(calculated - actual)
    checks.append(("净资产变动勾稽", diff2 <= Decimal("0.01"),
                   f"表算 {fm(calculated)} / 账算 {fm(actual)}，差异 {fm(diff2)}"))

    if book.has("1502") or book.has("1602"):
        pass
    return checks