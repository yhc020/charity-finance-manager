#!/usr/bin/env python3
"""demo.py —— 端到端演示：从凭证到报表、票据、合规、预算、披露、重分类、资金规划

用法：
    python scripts/demo.py                 # 输出到 demo-out/
    python scripts/demo.py --out demo-out

演示数据全部为虚构示例（examples/），金额内部勾稽，可直接对照理解字段口径。
"""

from __future__ import annotations

import argparse
import subprocess
import sys
from pathlib import Path

SCRIPTS = Path(__file__).resolve().parent
ROOT = SCRIPTS.parent


def _invoice_lines(text_file: Path) -> list[str]:
    return text_file.read_text(encoding="utf-8").splitlines()


def _make_pdf(lines: list[str], target: Path) -> bool:
    """用 reportlab 生成中文发票 PDF；未安装则返回 False。"""
    try:
        from reportlab.lib.pagesizes import A4
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.ttfonts import TTFont
        from reportlab.pdfgen import canvas
    except Exception:
        return False
    for font_path in ("C:/Windows/Fonts/simsun.ttc", "C:/Windows/Fonts/msyh.ttc",
                      "/System/Library/Fonts/STHeiti Light.ttc",
                      "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"):
        if not Path(font_path).exists():
            continue
        try:
            pdfmetrics.registerFont(TTFont("CN", font_path, subfontIndex=1 if font_path.endswith(".ttc") else 0))
        except Exception:
            try:
                pdfmetrics.registerFont(TTFont("CN", font_path))
            except Exception:
                continue
        target.parent.mkdir(parents=True, exist_ok=True)
        canvas_obj = canvas.Canvas(str(target), pagesize=A4)
        canvas_obj.setFont("CN", 9)
        y = 800
        for line in lines:
            canvas_obj.drawString(40, y, line)
            y -= 14
        canvas_obj.save()
        return target.exists()
    return False


def _make_png(lines: list[str], target: Path) -> bool:
    """用 Pillow 把发票文字画成图片，模拟扫描件；未安装则返回 False。"""
    try:
        from PIL import Image, ImageDraw, ImageFont
    except Exception:
        return False
    font_path = None
    for candidate in ("C:/Windows/Fonts/simhei.ttf", "C:/Windows/Fonts/simsun.ttc",
                      "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"):
        if Path(candidate).exists():
            font_path = candidate
            break
    if not font_path:
        return False
    try:
        font = ImageFont.truetype(font_path, 18)
    except Exception:
        return False
    image = Image.new("RGB", (980, 40 * len(lines) + 60), "white")
    draw = ImageDraw.Draw(image)
    y = 24
    for line in lines:
        draw.text((30, y), line, fill="black", font=font)
        y += 36
    target.parent.mkdir(parents=True, exist_ok=True)
    image.save(target)
    return True


def build_invoice_tree(dest: Path) -> dict:
    """构造多层文件夹的发票样例：txt 始终可用，PDF/PNG 在依赖可用时生成。"""
    src = ROOT / "examples"
    plan = [
        ("2026年度/01月/张三", "invoice_01_活动物料_电子普票.txt", "txt"),
        ("2026年度/06月/李四", "invoice_02_审计费_电子普票.txt", "txt"),
        ("2026年度/07月/王五/设备", "invoice_04_设备_增值税专用发票.txt", "txt"),
        ("2026年度/08月/李四/培训", "invoice_07_培训费_电子普票.txt", "pdf"),
        ("2026年度/09月/王五/差旅", "invoice_03_住宿费_电子普票.txt", "txt"),
        ("2026年度/09月/王五/差旅", "invoice_06_出租车票.txt", "txt"),
        ("2026年度/11月/孙七", "invoice_08_宣传册印刷_扫描件.txt", "png"),
        ("2026年度/12月", "invoice_01_活动物料_电子普票.txt", "dup"),
        ("2026年度/捐赠票据/财务部", "invoice_05_捐赠票据.txt", "txt"),
    ]
    import shutil
    made = {"pdf": 0, "png": 0, "txt": 0}
    for folder, source, mode in plan:
        src_path = src / source
        folder_path = dest / folder
        folder_path.mkdir(parents=True, exist_ok=True)
        stem = src_path.stem
        if mode == "dup":
            target = folder_path / f"07_重复报销_{source}"
            shutil.copy2(src_path, target)
            made["txt"] += 1
            continue
        if mode == "pdf":
            target = folder_path / f"{stem}.pdf"
            if _make_pdf(_invoice_lines(src_path), target):
                made["pdf"] += 1
                continue
        if mode == "png":
            target = folder_path / f"{stem}.png"
            if _make_png(_invoice_lines(src_path), target):
                made["png"] += 1
                continue
        shutil.copy2(src_path, folder_path / source)
        made["txt"] += 1
    return made
PY = sys.executable
ORG = "示例公益基金会（虚构）"


def run(args: list[str]) -> bool:
    print("\n$ python " + " ".join(args))
    proc = subprocess.run([PY] + args, cwd=ROOT, text=True, encoding="utf-8", errors="replace")
    if proc.returncode != 0:
        print(f"⚠️ 退出码 {proc.returncode}")
    return proc.returncode == 0


def main() -> int:
    parser = argparse.ArgumentParser(description="公益财务经理端到端演示")
    parser.add_argument("--out", default="demo-out")
    args = parser.parse_args()
    out = Path(args.out)

    ex = "examples/"
    inv_dir = out / "发票扫描件"
    made = build_invoice_tree(inv_dir)
    print(f"\n发票样例目录：{inv_dir}（txt {made['txt']} / pdf {made['pdf']} / png {made['png']}）")

    steps = [
        ["scripts/ledger.py", "--vouchers", ex + "sample_vouchers.csv",
         "--opening", ex + "sample_opening_balances.csv", "--out-dir", str(out), "--org-name", ORG],
        ["scripts/make_statements.py", "--balances", str(out / "科目余额表.csv"),
         "--bank-flow", ex + "sample_bank_flow.csv", "--org-name", ORG, "--year", "2026",
         "--out", str(out / "财务报表.xlsx"), "--out-dir", str(out)],
        ["scripts/invoice.py", "--invoices", ex + "sample_invoices.csv",
         "--vouchers", ex + "sample_vouchers.csv", "--out-dir", str(out), "--org-name", ORG],
        ["scripts/compliance.py", "--vouchers", ex + "sample_vouchers.csv",
         "--invoices", str(out / "票据台账.csv"), "--balances", str(out / "科目余额表.csv"),
         "--related-party", ex + "sample_related_party.csv", "--investments", ex + "sample_investments.csv",
         "--bank-flow", ex + "sample_bank_flow.csv", "--metrics", ex + "sample_metrics.json",
         "--org-type", "foundation_private", "--prev-net-assets", "8000000",
         "--prev-total-income", "2500000", "--avg-donation-3y", "2000000",
         "--out-dir", str(out), "--org-name", ORG],
        ["scripts/compliance_report.py", "--vouchers", ex + "sample_vouchers.csv",
         "--invoices", str(out / "票据台账.csv"), "--balances", str(out / "科目余额表.csv"),
         "--related-party", ex + "sample_related_party.csv", "--investments", ex + "sample_investments.csv",
         "--bank-flow", ex + "sample_bank_flow.csv", "--metrics", ex + "sample_metrics.json",
         "--org-type", "foundation_private", "--prev-net-assets", "8000000",
         "--prev-total-income", "2500000", "--avg-donation-3y", "2000000",
         "--org-name", ORG, "--out", str(out / "合规体检单.html"), "--json", str(out / "合规体检单.json")],
        ["scripts/budget.py", "--budget", ex + "sample_budget.csv",
         "--vouchers", ex + "sample_vouchers.csv", "--org-type", "foundation_private",
         "--prev-net-assets", "8000000",
         "--out", str(out / "预算执行分析.xlsx"), "--out-dir", str(out), "--org-name", ORG],
        ["scripts/disclose.py", "--balances", str(out / "科目余额表.csv"),
         "--org-type", "foundation_private", "--metrics", ex + "sample_metrics.json",
         "--org-name", ORG, "--year", "2026", "--out-dir", str(out)],
        ["scripts/reclassify.py", "--funds", ex + "sample_funds.csv", "--as-of", "2026-12-31",
         "--vouchers", ex + "sample_vouchers.csv", "--out-dir", str(out), "--org-name", ORG],
        ["scripts/fundplan.py", "--vouchers", ex + "sample_vouchers.csv",
         "--bank-flow", ex + "sample_bank_flow.csv", "--balances", str(out / "科目余额表.csv"),
         "--months", "6", "--out", str(out / "资金规划报告.xlsx"),
         "--html", str(out / "资金规划看板.html"), "--org-name", ORG, "--out-dir", str(out)],
        ["scripts/make_voucher.py", "--input", ex + "sample_business.json",
         "--out", str(out / "示例凭证_自动生成.csv"), "--out-dir", str(out), "--org-name", ORG],
        ["scripts/audit.py", "--scan", str(out), "--vouchers", ex + "sample_vouchers.csv",
         "--check-balance", "--out", str(out / "审计资料清单.xlsx"), "--out-dir", str(out), "--org-name", ORG],
        ["scripts/reimburse.py", "--scan", str(inv_dir), "--vision", ex + "invoice_vision_sample.csv",
         "--org-name", ORG, "--batch", "B2026-12", "--title", "2026年度费用报销",
         "--out-dir", str(out / "报销"), "--export-dir", str(out / "报销" / "export"), "--zip"],
        ["scripts/invoice_check.py", "--root", str(inv_dir), "--vision", ex + "invoice_vision_sample.csv",
         "--ledger", ex + "invoice_ledger.csv", "--org-name", ORG,
         "--since", "2026-01-01", "--until", "2026-12-31",
         "--out-dir", str(out / "发票核查"), "--org-label", ORG],
    ]

    ok_count = 0
    for step in steps:
        if run(step):
            ok_count += 1

    print("\n" + "=" * 62)
    print(f"演示完成：{ok_count}/{len(steps)} 个环节正常返回")
    print(f"输出目录：{out.resolve()}")
    for path in sorted(out.iterdir()):
        if path.is_file():
            print(f"  · {path.name}  ({path.stat().st_size / 1024:.0f} KB)")
    print("\n建议按顺序查看：财务报表.xlsx → 合规体检单.html → 资金规划看板.html → 财务公开摘要.md")
    print("提醒：示例为虚构数据，金额、日期、凭证号正式使用前须人工复核。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
