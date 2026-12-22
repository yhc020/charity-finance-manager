#!/usr/bin/env python3
"""reimburse.py —— 报销发票整理：批量识别 → 分类 → 生成个人报销单 → 批量导出

用法：
    python reimburse.py --scan 发票文件夹 --out-dir out --export-dir out/报销单
    python reimburse.py --scan 2026年发票 --reimburser 张三 --batch B2026-12 --title "12月差旅报销"
    python reimburse.py --scan ./扫描件 --vision 图片识别.csv --org-name "某某基金会"

支持格式：.pdf（文本层）、.png/.jpg/.jpeg（OCR 或 --vision 合并 AI 识图）、.txt（已提取文本）

输出：
    报销明细.csv            全部票据的结构化明细（含识别状态、科目建议）
    待处理清单.csv          缺字段/低置信度/重复/无文本，需人工确认
    个人报销单_姓名.md      每人一份，可直接打印签字
    报销汇总.xlsx           汇总 + 明细 + 待处理
    export/报销单_姓名_批次.xlsx   批量导出（每人一个工作簿）

AI 识图结果 CSV 字段：文件路径,发票类型,发票号码,开票日期,销售方,纳税人识别号,金额,税额,价税合计,项目名称,备注
"""

from __future__ import annotations

import argparse
import re
import sys
import zipfile
from collections import defaultdict
from datetime import date
from decimal import Decimal
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import invoice as invoice_lib  # 复用票据分类规则
from coa import f2, fm, money, read_csv, write_csv, write_text
from invoice_extract import (SUPPORTED_EXTS, cn_upper, extract_text, file_hash,
                             load_vision, merge_vision, parse_date, parse_invoice,
                             scan_files)
from xlsx_writer import Workbook

# 不计入报销金额的状态
EXCLUDED = {"待识别", "疑似重复", "非报销票据"}
# 目录名中出现这些词时，不当作报销人
GENERIC_FOLDERS = {"发票", "扫描件", "报销", "票据", "财务", "财务部", "会计",
                   "差旅", "设备", "其他", "图片", "扫描", "原件", "复制", "备份", "工作底稿"}

def infer_reimburser(path: Path, root: Path, explicit: str) -> str:
    """报销人推断顺序：显式参数 > 文件名前缀「张三-」 > 路径中第一个像人名的文件夹。"""
    if explicit:
        return explicit
    m = re.match(r"^([一-鿿]{2,4})[-_ ]", path.stem)
    if m:
        return m.group(1)
    try:
        parts = path.resolve().relative_to(root).parts
    except ValueError:
        parts = path.parts
    for part in parts[:-1]:
        if (re.fullmatch(r"[一-鿿]{2,4}", part)
                and part not in GENERIC_FOLDERS
                and not any(k in part for k in ("年度", "月份", "票据", "发票"))):
            return part
    return "未署名"


def load_vision(path: str | None) -> dict[str, dict]:
    if not path:
        return {}
    result = {}
    for row in read_csv(path):
        key = (row.get("文件路径") or "").strip().replace("\\", "/")
        if key:
            result[key] = row
            result[Path(key).name] = row
    return result


def merge_vision(rec: dict, row: dict) -> dict:
    mapping = {
        "发票类型": "发票类型", "发票号码": "发票号码", "开票日期": "开票日期",
        "销售方": "销售方", "项目名称": "项目名称",
    }
    for key, src in mapping.items():
        value = (row.get(src) or "").strip()
        if value:
            rec[key] = value
    for key in ("金额", "税额", "价税合计"):
        value = (row.get(key) or "").strip()
        if value:
            rec[key] = money(value)
    tax_id = (row.get("纳税人识别号") or "").strip()
    if tax_id:
        rec["销售方税号"] = tax_id
    if rec["价税合计"] and not rec["金额"] and not rec["税额"]:
        rec["金额"] = rec["价税合计"]
    rec["识别方式"] = "AI识图/人工录入"
    rec["问题"] = [p for p in rec["问题"] if not p.startswith("无文本")]
    rec["置信度"] = max(rec["置信度"], 0.9 if rec["发票号码"] and rec["价税合计"] else 0.6)
    return rec


def build_rows(files: list[Path], root: Path, vision: dict[str, dict], min_conf: float,
               explicit: str = "") -> list[dict]:
    rows: list[dict] = []
    seen_number: dict[str, int] = {}
    seen_hash: dict[str, int] = {}
    for idx, path in enumerate(files, start=1):
        text, method, note = extract_text(path)
        rec = parse_invoice(text, path.name)
        try:
            rel = str(path.resolve().relative_to(root))
        except ValueError:
            rel = path.name
        vrow = vision.get(rel.replace("\\", "/")) or vision.get(path.name)
        if vrow and (not text or rec["置信度"] < 0.6):
            rec = merge_vision(rec, vrow)
            method = rec.get("识别方式", method)
        digest = file_hash(path)
        number = rec["发票号码"]
        dup_of = None
        if number and number in seen_number:
            dup_of = seen_number[number]
        elif digest in seen_hash:
            dup_of = seen_hash[digest]
        if number:
            seen_number.setdefault(number, idx)
        seen_hash.setdefault(digest, idx)

        desc = " ".join(x for x in (rec["项目名称"], rec["销售方"], path.stem) if x)
        code, cat_conf, basis = invoice_lib.classify(desc, rec["发票类型"])
        has_data = bool(rec["发票号码"]) or rec["价税合计"] > 0
        status = "正常"
        if rec["发票类型"] == "公益事业捐赠票据":
            status = "非报销票据"
            rec["问题"].append("捐赠票据属于受赠凭证，不应作为费用报销")
        elif not has_data:
            status = "待识别"
        elif rec["置信度"] < min_conf or rec["问题"]:
            status = "待确认"
        if dup_of:
            status = "疑似重复"
            rec["问题"].append(f"与第 {dup_of} 个文件疑似重复")

        rows.append({
            "序号": idx,
            "报销人": infer_reimburser(path, root, explicit),
            "文件": rel,
            "文件名": path.name,
            "识别方式": method,
            "识别状态": status,
            "重复于": dup_of or "",
            "发票类型": rec["发票类型"],
            "发票号码": number,
            "开票日期": rec["开票日期"],
            "销售方": rec["销售方"],
            "销售方税号": rec["销售方税号"],
            "项目名称": rec["项目名称"],
            "金额": rec["金额"],
            "税额": rec["税额"],
            "价税合计": rec["价税合计"],
            "可报金额": rec["价税合计"] if status not in EXCLUDED else Decimal("0.00"),
            "建议科目": code,
            "科目名称": invoice_lib.CODE2NAME.get(code, "") if code else "",
            "分类依据": basis,
            "置信度": rec["置信度"],
            "问题": "；".join(rec["问题"]),
            "备注": note,
        })
    return rows


def markdown_sheet(org: str, person: str, batch: str, title: str, rows: list[dict]) -> str:
    valid = [r for r in rows if r["识别状态"] not in EXCLUDED]
    pending = [r for r in rows if r["识别状态"] != "正常"]
    total = sum((r["可报金额"] for r in valid), Decimal("0.00"))
    lines = [
        f"# {org or '　'}　个人报销单",
        "",
        f"- 报销人：**{person}**　部门/项目：__________　批次：{batch or '—'}",
        f"- 报销事由：{title or '__________'}",
        f"- 填报日期：{date.today().strftime('%Y-%m-%d')}　附件张数：{len(rows)}",
        "",
        "| 序号 | 开票日期 | 票据类型 | 发票号码 | 销售方 | 费用事由 | 金额（元） | 建议科目 |",
        "|---:|---|---|---|---|---|---:|---|",
    ]
    for r in rows:
        amount = fm(r["可报金额"]) if r["可报金额"] else "（不计入）"
        flag = "" if r["识别状态"] == "正常" else f"⚠️{r['识别状态']}"
        lines.append(
            f"| {r['序号']} | {r['开票日期'] or '待补'} | {r['发票类型'] or '待补'} | "
            f"{r['发票号码'] or '待补'} | {r['销售方'] or '待补'} | "
            f"{(r['项目名称'] or r['文件名'])[:24]} | {amount} | {r['科目名称'] or '待定'} {flag} |"
        )
    lines += [
        f"| | | | | | **合计** | **{fm(total)}** | |",
        "",
        f"**合计（大写）：{cn_upper(total)}**",
        "",
        "## 待处理",
        "",
    ]
    if pending:
        for r in pending:
            reason = r["问题"] or r["识别状态"]
            lines.append(f"- 第 {r['序号']} 项 `{r['文件名']}`：{reason}")
    else:
        lines.append("- 无")
    lines += [
        "",
        "## 签批",
        "",
        "| 报销人 | 部门负责人 | 财务审核 | 出纳付款 |",
        "|---|---|---|---|",
        "| 签字/日期： | | | |",
        "",
        "> 本单由脚本依据票据文件自动生成；金额、发票号码、开票日期须与原件核对后签字。",
        "> 白条、无票、抬头不符、重复报销的票据不得计入。",
    ]
    return "\n".join(lines)


def export_person_xlsx(path: Path, org: str, person: str, batch: str, title: str, rows: list[dict]) -> None:
    valid = [r for r in rows if r["识别状态"] not in EXCLUDED]
    total = sum((r["可报金额"] for r in valid), Decimal("0.00"))
    head = [
        [f"{org or ''} 个人报销单".strip()],
        [f"报销人：{person}", f"批次：{batch or '—'}", f"事由：{title or '—'}",
         f"附件：{len(rows)} 张", f"合计：{fm(total)} 元"],
        ["序号", "开票日期", "票据类型", "发票号码", "销售方", "费用事由", "金额（元）", "建议科目", "备注"],
    ]
    body = []
    for r in valid:
        body.append([r["序号"], r["开票日期"], r["发票类型"], r["发票号码"], r["销售方"],
                     (r["项目名称"] or r["文件名"])[:30], float(r["可报金额"]),
                     r["科目名称"] or "待定", r["识别状态"] if r["识别状态"] != "正常" else ""])
    body.append(["", "", "", "", "合计", "", float(total), "", cn_upper(total)])
    wb = Workbook()
    wb.add_sheet("报销单", head + body, title_rows=1, header_rows=1, freeze=False,
                 widths=[6, 12, 16, 22, 24, 30, 14, 16, 14], money_cols={6})
    wb.add_sheet("全部票据", [["序号", "识别状态", "发票类型", "发票号码", "开票日期", "销售方",
                            "金额", "税额", "价税合计", "可报金额", "建议科目", "问题"]]
                 + [[r["序号"], r["识别状态"], r["发票类型"], r["发票号码"], r["开票日期"], r["销售方"],
                     float(r["金额"]), float(r["税额"]), float(r["价税合计"]), float(r["可报金额"]),
                     r["科目名称"], r["问题"]] for r in rows],
                 widths=[6, 10, 16, 22, 12, 24, 12, 12, 12, 12, 16, 30],
                 money_cols={6, 7, 8, 9})
    wb.save(str(path))


def main() -> int:
    parser = argparse.ArgumentParser(description="报销发票整理与个人报销单生成")
    parser.add_argument("--scan", required=True, nargs="+", help="发票文件夹或文件（可多个）")
    parser.add_argument("--reimburser", default="", help="报销人（缺省按子文件夹/文件名推断）")
    parser.add_argument("--batch", default="", help="批次号，如 B2026-12")
    parser.add_argument("--title", default="", help="报销事由")
    parser.add_argument("--org-name", default="", help="机构名称（报销单抬头）")
    parser.add_argument("--vision", help="AI 识图/人工录入结果 CSV")
    parser.add_argument("--min-confidence", type=float, default=0.6)
    parser.add_argument("--out-dir", default="out")
    parser.add_argument("--export-dir", default="", help="批量导出目录（每人一个 xlsx）")
    parser.add_argument("--zip", action="store_true", help="把导出目录打成 zip")
    args = parser.parse_args()

    files = scan_files(args.scan)
    if not files:
        print("❌ 未找到可识别的文件（支持 pdf/png/jpg/txt）")
        return 1
    root = Path(args.scan[0]).resolve()
    if root.is_file():
        root = root.parent

    vision = load_vision(args.vision)
    rows = build_rows(files, root, vision, args.min_confidence, args.reimburser)

    out = Path(args.out_dir)
    out.mkdir(parents=True, exist_ok=True)
    export_dir = Path(args.export_dir) if args.export_dir else out / "export"
    export_dir.mkdir(parents=True, exist_ok=True)

    grouped: dict[str, list[dict]] = defaultdict(list)
    for r in rows:
        grouped[r["报销人"]].append(r)

    write_csv(str(out / "报销明细.csv"), [{"报销人": r["报销人"], **{k: (f2(v) if isinstance(v, Decimal) else v)
                                                              for k, v in r.items() if k != "报销人"}} for r in rows])

    pending = [r for r in rows if r["识别状态"] != "正常"]
    write_csv(str(out / "待处理清单.csv"),
              [{"报销人": r["报销人"], "序号": r["序号"], "文件": r["文件"], "识别状态": r["识别状态"],
                "问题": r["问题"], "发票号码": r["发票号码"], "价税合计": f2(r["价税合计"])} for r in pending])

    total_all = Decimal("0.00")
    md_files = []
    for person, items in grouped.items():
        total = sum((r["可报金额"] for r in items if r["识别状态"] not in EXCLUDED), Decimal("0.00"))
        total_all += total
        md_path = out / f"个人报销单_{person}.md"
        write_text(str(md_path), markdown_sheet(args.org_name, person, args.batch, args.title, items))
        md_files.append(md_path)
        xlsx_path = export_dir / f"报销单_{person}_{args.batch or '未分批'}.xlsx"
        export_person_xlsx(xlsx_path, args.org_name, person, args.batch, args.title, items)

    # 汇总工作簿
    wb = Workbook()
    summary = [["报销人", "票据张数", "可报张数", "待处理", "可报金额", "合计（大写）"]]
    for person, items in grouped.items():
        valid = [r for r in items if r["识别状态"] not in EXCLUDED]
        total = sum((r["可报金额"] for r in valid), Decimal("0.00"))
        summary.append([person, len(items), len(valid), len(items) - len(valid), float(total), cn_upper(total)])
    summary.append(["合计", len(rows), sum(1 for r in rows if r["识别状态"] not in EXCLUDED),
                    len(pending), float(total_all), cn_upper(total_all)])
    wb.add_sheet("按人汇总", summary, widths=[14, 10, 10, 10, 16, 28], money_cols={4})
    wb.add_sheet("明细", [["报销人", "序号", "识别状态", "发票类型", "发票号码", "开票日期", "销售方",
                        "项目名称", "价税合计", "可报金额", "建议科目", "问题"]]
                 + [[r["报销人"], r["序号"], r["识别状态"], r["发票类型"], r["发票号码"], r["开票日期"],
                     r["销售方"], r["项目名称"], float(r["价税合计"]), float(r["可报金额"]),
                     r["科目名称"], r["问题"]] for r in rows],
                 widths=[12, 6, 10, 16, 22, 12, 24, 28, 14, 14, 16, 30],
                 money_cols={8, 9})
    wb.add_sheet("待处理", [["报销人", "序号", "文件", "识别状态", "问题", "发票号码", "价税合计"]]
                 + [[r["报销人"], r["序号"], r["文件"], r["识别状态"], r["问题"], r["发票号码"],
                     float(r["价税合计"])] for r in pending],
                 widths=[12, 6, 40, 10, 40, 22, 14], money_cols={6})
    wb.save(str(out / "报销汇总.xlsx"))

    zip_path = ""
    if args.zip:
        zip_path = str(out / f"报销单_{args.batch or '全部'}.zip")
        with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
            for item in sorted(export_dir.glob("*.xlsx")):
                zf.write(item, item.name)

    lines = [
        f"# 报销整理说明{' · ' + args.org_name if args.org_name else ''}",
        "",
        f"- 扫描目录：{', '.join(str(Path(s).name) for s in args.scan)}",
        f"- 文件总数：{len(rows)}（识别正常 {len(rows) - len(pending)}，待处理 {len(pending)}）",
        f"- 报销人：{len(grouped)} 位（{', '.join(grouped)}）",
        f"- 可报金额合计：{fm(total_all)} 元（{cn_upper(total_all)}）",
        f"- 批次：{args.batch or '未分批'}",
        "",
        "## 输出",
        "",
        "- `报销明细.csv`：全部票据结构化明细；",
        "- `待处理清单.csv`：缺字段、低置信度、疑似重复、无文本；",
        "- `个人报销单_姓名.md`：可直接打印签字；",
        f"- `{export_dir}`：批量导出，每人一个 xlsx（报销单 + 全部票据）；",
        "- `报销汇总.xlsx`：按人汇总 + 明细 + 待处理。",
    ]
    if zip_path:
        lines.append(f"- `{Path(zip_path).name}`：导出包。")
    lines += [
        "",
        "## 识别方式统计",
        "",
    ]
    methods: dict[str, int] = defaultdict(int)
    for r in rows:
        methods[r["识别方式"]] += 1
    for key, value in sorted(methods.items(), key=lambda x: -x[1]):
        lines.append(f"- {key}：{value} 张")
    lines += [
        "",
        "## 必做人工复核",
        "",
        "1. 核对金额、发票号码、开票日期三项与原件一致；",
        "2. 抬头必须是本机构全称与纳税人识别号；",
        "3. 白条、无票、重复报销、超标准票据不得计入；",
        "4. 差旅、会议、培训等需附审批单与行程/签到；",
        "5. 报销单签字齐全后方可付款。",
        "",
        "> 识别结果由脚本与（可选）AI 识图产生，不构成报销审批结论。",
    ]
    write_text(str(out / "报销整理说明.md"), "\n".join(lines))

    print(f"✅ 报销整理完成：{len(rows)} 个文件，{len(grouped)} 位报销人，可报 {fm(total_all)} 元")
    print(f"   待处理 {len(pending)} 项；明细：{out/'报销明细.csv'}；导出：{export_dir}")
    if pending:
        for r in pending[:6]:
            print(f"   ⚠️ {r['文件']}：{r['问题'] or r['识别状态']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())