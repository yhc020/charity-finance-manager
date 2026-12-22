#!/usr/bin/env python3
"""invoice_check.py —— 发票核查：跨文件夹、多层级批量核对并生成结果报表

用法：
    python invoice_check.py --root 2026年发票 --out-dir out
    python invoice_check.py --root ./报销资料 --ledger 票据台账.csv --org-name "某某基金会"
    python invoice_check.py --root ./资料 --since 2026-01-01 --until 2026-12-31

核查维度：
    A 可读性：无文本、低置信度、缺关键字段
    B 勾稽：金额+税额=价税合计
    C 格式：税号 15/18/20 位、日期合法
    D 重复：同发票号多文件、同文件多份、同号金额不一致
    E 时限：超出 --since/--until、未来日期
    F 抬头：购买方与 --org-name 不一致
    G 台账：台账有文件无、文件有台账无
    H 连号：同一销售方短时间连号集中（提示，非错误）

输出：
    发票核查报告.md
    发票核查结果.xlsx   汇总 / 明细 / 异常 / 重复 / 目录清单
    异常清单.csv
"""

from __future__ import annotations

import argparse
import re
import sys
from collections import defaultdict
from datetime import date
from decimal import Decimal
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from coa import f2, fm, money, read_csv, write_csv, write_text  # noqa: E402
from invoice_extract import (extract_text, file_hash, load_vision, merge_vision,  # noqa: E402
                             parse_date, parse_invoice, scan_files)
from xlsx_writer import Workbook  # noqa: E402

LEVEL_ORDER = {"高": 0, "中": 1, "低": 2, "提示": 3}


def issue(code: str, level: str, text: str) -> dict:
    return {"code": code, "level": level, "text": text}


def folder_stats(files: list[Path], root: Path) -> list[dict]:
    stats: dict[str, dict] = defaultdict(lambda: {"files": 0, "amount": Decimal("0.00")})
    for path in files:
        try:
            rel = path.resolve().relative_to(root)
        except ValueError:
            rel = Path(path.name)
        folder = str(rel.parent) if str(rel.parent) != "." else "（根目录）"
        stats[folder]["files"] += 1
    return [{"目录": k, "文件数": v["files"]} for k, v in sorted(stats.items())]


def check(args) -> tuple[list[dict], list[dict], dict]:
    root = Path(args.root).resolve()
    files = scan_files([args.root])
    if not files:
        return [], [], {"files": 0}

    vision = load_vision(args.vision)
    since = parse_date(args.since) if args.since else None
    until = parse_date(args.until) if args.until else None
    today = date.today()

    records: list[dict] = []
    by_number: dict[str, list[int]] = defaultdict(list)
    by_hash: dict[str, list[int]] = defaultdict(list)
    seen_hash_names: dict[str, list[str]] = defaultdict(list)

    for idx, path in enumerate(files, start=1):
        text, method, note = extract_text(path)
        rec = parse_invoice(text, path.name)
        digest = file_hash(path)
        try:
            rel = str(path.resolve().relative_to(root))
        except ValueError:
            rel = path.name
        vrow = vision.get(rel.replace("\\", "/")) or vision.get(path.name)
        merged = False
        if vrow and (not text.strip() or rec["置信度"] < args.min_confidence):
            rec = merge_vision(rec, vrow)
            method = rec.get("识别方式", method)
            merged = True
        issues: list[dict] = []

        if not text.strip() and not merged:
            issues.append(issue("E01", "高", "无可提取文本（扫描件需 OCR 或人工录入）"))
        elif rec["置信度"] < args.min_confidence:
            issues.append(issue("E02", "中", f"识别置信度偏低（{rec['置信度']}）"))
        for field, code in (("发票号码", "E03"), ("开票日期", "E04")):
            if not rec[field]:
                issues.append(issue(code, "中", f"缺{field}"))
        if rec["价税合计"] <= 0:
            issues.append(issue("E05", "中", "缺价税合计/金额"))
        if rec["金额"] and rec["税额"] and abs(rec["金额"] + rec["税额"] - rec["价税合计"]) > Decimal("0.02"):
            issues.append(issue("E06", "中",
                                f"价税勾稽不符：{fm(rec['金额'])}+{fm(rec['税额'])}≠{fm(rec['价税合计'])}"))
        if rec["销售方税号"] and not re.fullmatch(r"[0-9A-Z]{15}|[0-9A-Z]{18}|[0-9A-Z]{20}",
                                                  rec["销售方税号"]):
            issues.append(issue("E07", "中", f"销售方税号格式异常（{rec['销售方税号']}）"))
        d = parse_date(rec["开票日期"])
        if d:
            if d > today:
                issues.append(issue("E11", "中", f"开票日期晚于今天（{rec['开票日期']}）"))
            elif (since and d < since) or (until and d > until):
                issues.append(issue("E11", "中",
                                    f"开票日期不在 {args.since or '不限'} ~ {args.until or '不限'} 范围内"))
        for note_text in rec["问题"]:
            if note_text.startswith("价税合计为推测值"):
                issues.append(issue("E15", "低", note_text))
        if args.org_name and rec["购买方"]:
            buyer = rec["购买方"].replace("（", "(").replace("）", ")")
            org = args.org_name.replace("（", "(").replace("）", ")")
            if org not in buyer and buyer not in org:
                issues.append(issue("E12", "中", f"购买方「{rec['购买方']}」与机构名称不一致"))

        records.append({
            "序号": idx,
            "相对路径": rel,
            "文件名": path.name,
            "所在目录": str(Path(rel).parent) if str(Path(rel).parent) != "." else "（根目录）",
            "层级": len(Path(rel).parts) - 1,
            "识别方式": method,
            "发票类型": rec["发票类型"],
            "发票号码": rec["发票号码"],
            "开票日期": rec["开票日期"],
            "购买方": rec["购买方"],
            "销售方": rec["销售方"],
            "销售方税号": rec["销售方税号"],
            "金额": rec["金额"],
            "税额": rec["税额"],
            "价税合计": rec["价税合计"],
            "项目名称": rec["项目名称"],
            "置信度": rec["置信度"],
            "哈希": digest[:12],
            "异常数": 0,
            "最高级别": "",
            "异常": issues,
            "备注": note,
        })
        if rec["发票号码"]:
            by_number[rec["发票号码"]].append(len(records) - 1)
        by_hash[digest].append(len(records) - 1)
        seen_hash_names[digest].append(rel)

    # 重复：同号 / 同文件 / 同号不同额
    for number, indexes in by_number.items():
        if len(indexes) < 2:
            continue
        amounts = {records[i]["价税合计"] for i in indexes}
        level = "高" if len(amounts) > 1 else "高"
        for i in indexes:
            others = [records[j]["相对路径"] for j in indexes if j != i]
            records[i]["异常"].append(issue("E08", level,
                                           f"发票号 {number} 出现在 {len(indexes)} 个文件：{'；'.join(others[:3])}"))
            if len(amounts) > 1:
                records[i]["异常"].append(issue("E10", "高", "同一发票号金额不一致，疑似改票或串号"))
    for digest, indexes in by_hash.items():
        if len(indexes) < 2:
            continue
        for i in indexes:
            others = [records[j]["文件名"] for j in indexes if j != i]
            records[i]["异常"].append(issue("E09", "高", f"文件内容完全重复（{'、'.join(others[:2])}）"))

    # 连号集中（提示）
    serial = defaultdict(list)
    for rec in records:
        number = rec["发票号码"]
        if number and rec["销售方"]:
            serial[(rec["销售方"], number[:-4])].append(number)
    for (seller, prefix), numbers in serial.items():
        if len(set(numbers)) >= args.serial_threshold:
            for rec in records:
                if rec["销售方"] == seller and rec["发票号码"] in numbers:
                    rec["异常"].append(issue("E14", "提示",
                                             f"同一销售方 {seller} 连号/同前缀发票 {len(set(numbers))} 张，注意是否拆分开具"))

    # 台账比对
    ledger_missing: list[str] = []
    file_not_in_ledger: list[str] = []
    if args.ledger:
        ledger_numbers = set()
        for row in read_csv(args.ledger):
            value = (row.get("发票号码") or row.get("票据号") or "").strip()
            if value:
                ledger_numbers.add(value)
        file_numbers = {r["发票号码"] for r in records if r["发票号码"]}
        ledger_missing = sorted(ledger_numbers - file_numbers)
        file_not_in_ledger = sorted(file_numbers - ledger_numbers)
        for rec in records:
            if rec["发票号码"] and rec["发票号码"] in file_not_in_ledger:
                rec["异常"].append(issue("E13", "中", "文件有票、台账未登记"))

    # 汇总级别
    counts = {"高": 0, "中": 0, "低": 0, "提示": 0}
    for rec in records:
        rec["异常"].sort(key=lambda x: LEVEL_ORDER.get(x["level"], 9))
        rec["异常数"] = len(rec["异常"])
        if rec["异常"]:
            rec["最高级别"] = rec["异常"][0]["level"]
            counts[rec["最高级别"]] += 1

    total = sum((r["价税合计"] for r in records), Decimal("0.00"))
    unique_numbers = {r["发票号码"] for r in records if r["发票号码"]}
    seen: set[str] = set()
    dedup_total = Decimal("0.00")
    for r in records:
        number = r["发票号码"]
        if number:
            if number in seen:
                continue
            seen.add(number)
        dedup_total += r["价税合计"]
    summary = {
        "files": len(records),
        "unique": len(unique_numbers),
        "total": total,
        "dedup_total": dedup_total,
        "counts": counts,
        "readable": sum(1 for r in records if r["识别方式"] != "none"),
        "ledger_missing": ledger_missing,
        "file_not_in_ledger": file_not_in_ledger,
        "folders": folder_stats(files, root),
        "duplicates": {k: v for k, v in by_number.items() if len(v) > 1},
    }
    return records, files, summary


def main() -> int:
    parser = argparse.ArgumentParser(description="发票核查（跨文件夹、多层级）")
    parser.add_argument("--root", required=True, help="发票根目录（自动递归）")
    parser.add_argument("--ledger", help="票据台账 CSV（用于比对已登记/未登记）")
    parser.add_argument("--org-name", default="", help="机构全称，用于核对购买方抬头")
    parser.add_argument("--since", default="", help="开票日期下限 YYYY-MM-DD")
    parser.add_argument("--until", default="", help="开票日期上限 YYYY-MM-DD")
    parser.add_argument("--vision", help="AI 识图/人工录入结果 CSV")
    parser.add_argument("--min-confidence", type=float, default=0.6)
    parser.add_argument("--serial-threshold", type=int, default=5, help="同销售方连号提示阈值")
    parser.add_argument("--out-dir", default="out")
    parser.add_argument("--org-label", default="", help="报告抬头机构名")
    args = parser.parse_args()

    out = Path(args.out_dir)
    out.mkdir(parents=True, exist_ok=True)
    records, files, summary = check(args)
    if not records:
        print("❌ 未找到可核查的文件（支持 pdf/png/jpg/txt）")
        return 1

    counts = summary["counts"]
    issue_rows = [
        {"序号": r["序号"], "文件": r["相对路径"], "发票号码": r["发票号码"], "开票日期": r["开票日期"],
         "销售方": r["销售方"], "价税合计": f2(r["价税合计"]), "级别": it["level"],
         "编号": it["code"], "异常": it["text"]}
        for r in records for it in r["异常"]
    ]
    write_csv(str(out / "异常清单.csv"), issue_rows)

    dup_rows = []
    for number, indexes in summary["duplicates"].items():
        dup_rows.append({
            "发票号码": number,
            "出现次数": len(indexes),
            "金额": f2(records[indexes[0]]["价税合计"]),
            "文件": "；".join(records[i]["相对路径"] for i in indexes),
        })
    if dup_rows:
        write_csv(str(out / "重复发票清单.csv"), dup_rows)

    wb = Workbook()
    wb.add_sheet("汇总", [
        [f"{args.org_label or args.org_name} 发票核查汇总".strip()],
        ["指标", "数值", "说明"],
        ["扫描文件数", len(records), "含 pdf/png/jpg/txt"],
        ["可读文件数", summary["readable"], "成功提取文本"],
        ["唯一发票号", summary["unique"], "去重后"],
        ["票面合计（全部文件）", float(summary["total"]), "含重复文件"],
        ["票面合计（去重后）", float(summary["dedup_total"]), "同号只计一次"],
        ["高风险文件", counts["高"], "重复号/重复文件/串号"],
        ["中风险文件", counts["中"], "缺字段/勾稽/抬头/台账"],
        ["提示文件", counts["提示"], "连号集中等"],
        ["台账有票无", len(summary["ledger_missing"]), "台账已登记但目录中找不到"],
        ["文件有台账无", len(summary["file_not_in_ledger"]), "目录中有但台账未登记"],
    ], title_rows=1, header_rows=1, widths=[22, 18, 46])

    detail = [["序号", "相对路径", "目录", "层级", "识别方式", "发票类型", "发票号码", "开票日期",
               "购买方", "销售方", "金额", "税额", "价税合计", "置信度", "最高级别", "异常数"]]
    for r in records:
        detail.append([r["序号"], r["相对路径"], r["所在目录"], r["层级"], r["识别方式"],
                       r["发票类型"], r["发票号码"], r["开票日期"], r["购买方"], r["销售方"],
                       float(r["金额"]), float(r["税额"]), float(r["价税合计"]),
                       r["置信度"], r["最高级别"], r["异常数"]])
    wb.add_sheet("明细", detail, widths=[6, 42, 26, 6, 12, 16, 22, 12, 24, 24, 12, 12, 14, 8, 8, 6],
                 money_cols={10, 11, 12})

    abnormal = [["序号", "文件", "发票号码", "级别", "编号", "异常", "处置"]]
    for r in records:
        for it in r["异常"]:
            action = {
                "E01": "补 OCR/人工录入后重跑",
                "E02": "人工核对原件关键字段",
                "E03": "补录发票号码",
                "E04": "补录开票日期",
                "E05": "补录金额",
                "E06": "核对税额与票面，必要时退回重开",
                "E07": "核对税号，疑似录入错误",
                "E08": "确认是否重复报销，保留一张并附说明",
                "E09": "删除重复副本，保留原件",
                "E10": "核验原件，警惕改票",
                "E11": "确认开票日期或调整报销期间",
                "E12": "抬头不符需重开或作废",
                "E13": "补登台账或说明未入账原因",
                "E14": "核查是否拆分开票，保留说明",
            }.get(it["code"], "人工复核")
            abnormal.append([r["序号"], r["相对路径"], r["发票号码"], it["level"], it["code"], it["text"], action])
    wb.add_sheet("异常", abnormal, widths=[6, 42, 22, 8, 8, 50, 30])

    dup_sheet = [["发票号码", "出现次数", "金额", "文件"]]
    for row in dup_rows:
        dup_sheet.append([row["发票号码"], row["出现次数"], float0(row["金额"]), row["文件"]])
    wb.add_sheet("重复", dup_sheet, widths=[22, 10, 14, 80])

    wb.add_sheet("目录清单", [["目录", "文件数"]] + [[d["目录"], d["文件数"]] for d in summary["folders"]],
                 widths=[60, 10])
    wb.save(str(out / "发票核查结果.xlsx"))

    lines = [
        f"# 发票核查报告{' · ' + (args.org_label or args.org_name) if (args.org_label or args.org_name) else ''}",
        "",
        f"- 扫描根目录：{args.root}",
        f"- 文件数：{len(records)}（可读 {summary['readable']}）　目录数：{len(summary['folders'])}",
        f"- 唯一发票号：{summary['unique']}　票面合计：{fm(summary['total'])} 元（去重后 {fm(summary['dedup_total'])} 元）",
        f"- 风险分布：高 {counts['高']} / 中 {counts['中']} / 提示 {counts['提示']}",
        "",
        "## 一、高风险项",
        "",
    ]
    high = [r for r in records if r["最高级别"] == "高"]
    if high:
        for r in high[:20]:
            lines.append(f"- `{r['相对路径']}`：{'；'.join(i['text'] for i in r['异常'] if i['level'] == '高')}")
    else:
        lines.append("- 无")

    lines += ["", "## 二、重复发票", ""]
    if dup_rows:
        lines.append("| 发票号码 | 次数 | 金额 | 文件 |")
        lines.append("|---|---:|---:|---|")
        for row in dup_rows:
            lines.append(f"| {row['发票号码']} | {row['出现次数']} | {row['金额']} | {row['文件']} |")
        lines += ["", "> 重复不必然等于违规：可能是同一张票被分到两个文件夹。需确认只报销一次，并保留一张原件。"]
    else:
        lines.append("- 未发现重复发票号")

    lines += ["", "## 三、台账比对", ""]
    if args.ledger:
        lines.append(f"- 台账有、目录无：{len(summary['ledger_missing'])} 张"
                     + (f"（{', '.join(summary['ledger_missing'][:6])}）" if summary["ledger_missing"] else ""))
        lines.append(f"- 目录有、台账无：{len(summary['file_not_in_ledger'])} 张"
                     + (f"（{', '.join(summary['file_not_in_ledger'][:6])}）" if summary["file_not_in_ledger"] else ""))
    else:
        lines.append("- 未提供台账，跳过比对（可加 `--ledger 票据台账.csv`）")

    lines += ["", "## 四、目录分布", "", "| 目录 | 文件数 |", "|---|---:|"]
    for d in summary["folders"][:30]:
        lines.append(f"| {d['目录']} | {d['文件数']} |")

    lines += [
        "",
        "## 五、核查口径",
        "",
        "- 金额勾稽：金额 + 税额 = 价税合计，允许 0.02 元尾差；",
        "- 重复：同发票号多文件、文件哈希一致、同号金额不一致分别判定；",
        "- 税号：15/18/20 位字母数字；",
        "- 抬头：购买方须为本机构全称（可用 `--org-name` 指定）；",
        "- 连号集中只作提示，不判违规；",
        "- 本报告基于文件文本识别，真伪须通过全国财政电子票据查验平台或税务系统核验。",
        "",
        "## 六、建议处置顺序",
        "",
        "1. 先处理高风险的重复与串号，确认只报销一次；",
        "2. 再补中风险的缺失字段、抬头不符与台账差异；",
        "3. 连号与低置信度项人工抽查；",
        "4. 核查结果回写票据台账，形成「文件—台账—凭证」三方一致。",
    ]
    write_text(str(out / "发票核查报告.md"), "\n".join(lines))

    print(f"✅ 发票核查完成：{len(records)} 个文件，唯一发票 {summary['unique']} 张，"
          f"票面 {fm(summary['total'])} 元")
    print(f"   风险：高 {counts['高']} / 中 {counts['中']} / 提示 {counts['提示']}")
    print(f"   报告：{out/'发票核查报告.md'}；结果表：{out/'发票核查结果.xlsx'}")
    return 0


def float0(text: str) -> float:
    try:
        return float(str(text).replace(",", ""))
    except Exception:
        return 0.0


if __name__ == "__main__":
    raise SystemExit(main())