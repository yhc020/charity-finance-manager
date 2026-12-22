#!/usr/bin/env python3
"""invoice_extract.py —— 发票/票据文件识别与字段抽取（公共模块）

支持：.pdf（文本层）、.png/.jpg/.jpeg（OCR 或 AI 识图结果）、.txt（已提取文本）

三层降级：
1. PDF 文本层：pdfplumber → pypdf，自动取「命中字段更多」的版式；
2. 图片：检测 rapidocr / paddleocr / pytesseract，能装则用；都没有时返回空文本，
   由 `reimburse.py --vision` 合并 AI 识图或人工录入结果；
3. .txt：直接读取，适合扫描件先行转文字、或演示。

字段抽取只做「定位 + 归一化 + 置信度」，不做真伪判断（交由 invoice_check.py）。
"""

from __future__ import annotations

import hashlib
import re
import sys
import unicodedata
from datetime import datetime
from decimal import Decimal
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from coa import CENT, fm, money  # noqa: E402

SUPPORTED_EXTS = {".pdf", ".png", ".jpg", ".jpeg", ".txt"}

# --------------------------------------------------------------------------
# 一、文本提取
# --------------------------------------------------------------------------


def _read_pdf(path: Path) -> tuple[str, str, str]:
    """返回 (text, method, note)。优先取字段命中更多的版式。"""
    candidates: list[tuple[str, str]] = []
    try:
        import pdfplumber  # type: ignore
        with pdfplumber.open(str(path)) as pdf:
            for page in pdf.pages[:3]:
                plain = page.extract_text() or ""
                layout = ""
                try:
                    layout = page.extract_text(layout=True) or ""
                except Exception:
                    layout = ""
                for text, tag in ((plain, "pdfplumber"), (layout, "pdfplumber-layout")):
                    if text.strip():
                        candidates.append((text, tag))
    except Exception as exc:
        note = f"pdfplumber 失败：{exc}"
    else:
        note = ""

    if not candidates:
        try:
            from pypdf import PdfReader  # type: ignore
            reader = PdfReader(str(path))
            text = "\n".join((p.extract_text() or "") for p in reader.pages[:3])
            if text.strip():
                candidates.append((text, "pypdf"))
        except Exception as exc:
            note = (note + f"；pypdf 失败：{exc}").strip("；")

    if not candidates:
        return "", "none", note or "PDF 无可提取文本（可能为扫描件）"

    best = max(candidates, key=lambda item: _hit_score(parse_invoice(item[0])))
    return best[0], best[1], note


def _ocr_image(path: Path) -> tuple[str, str, str]:
    """按可用后端尝试 OCR；都不可用时返回空。"""
    attempts: list[str] = []
    try:
        from rapidocr_onnxruntime import RapidOCR  # type: ignore
        engine = RapidOCR()
        result, _ = engine(str(path))
        text = "\n".join(line[1] for line in (result or []))
        if text.strip():
            return text, "rapidocr", ""
        attempts.append("rapidocr 无结果")
    except Exception as exc:
        attempts.append(f"rapidocr 不可用（{type(exc).__name__}）")

    try:
        from paddleocr import PaddleOCR  # type: ignore
        engine = PaddleOCR(use_angle_cls=True, lang="ch", show_log=False)
        result = engine.ocr(str(path), cls=True)
        lines = []
        for block in result or []:
            for item in block or []:
                try:
                    lines.append(item[1][0])
                except Exception:
                    continue
        text = "\n".join(lines)
        if text.strip():
            return text, "paddleocr", ""
        attempts.append("paddleocr 无结果")
    except Exception as exc:
        attempts.append(f"paddleocr 不可用（{type(exc).__name__}）")

    try:
        import pytesseract  # type: ignore
        from PIL import Image  # type: ignore
        text = pytesseract.image_to_string(Image.open(str(path)), lang="chi_sim")
        if text.strip():
            return text, "tesseract", ""
        attempts.append("tesseract 无结果")
    except Exception as exc:
        attempts.append(f"tesseract 不可用（{type(exc).__name__}）")

    return "", "none", "未安装 OCR 引擎；可用 AI 识图结果经 --vision 合并（" + "；".join(attempts[:2]) + "）"


def extract_text(path: str | Path) -> tuple[str, str, str]:
    path = Path(path)
    suffix = path.suffix.lower()
    if suffix == ".txt":
        for encoding in ("utf-8-sig", "utf-8", "gb18030"):
            try:
                return path.read_text(encoding=encoding), "text", ""
            except UnicodeDecodeError:
                continue
        return "", "none", "文本编码无法识别"
    if suffix == ".pdf":
        return _read_pdf(path)
    if suffix in (".png", ".jpg", ".jpeg"):
        return _ocr_image(path)
    return "", "none", f"不支持的文件类型：{suffix}"


VISION_FIELDS = ["文件路径", "发票类型", "发票号码", "开票日期", "销售方", "纳税人识别号",
                 "金额", "税额", "价税合计", "项目名称", "备注"]


def load_vision(path: str | None) -> dict[str, dict]:
    """读取 AI 识图/人工录入结果，按相对路径与文件名双键索引。"""
    if not path:
        return {}
    from coa import read_csv

    result: dict[str, dict] = {}
    for row in read_csv(path):
        key = (row.get("文件路径") or "").strip().replace("\\", "/")
        if not key:
            continue
        result[key] = row
        result[Path(key).name] = row
    return result


def merge_vision(rec: dict, row: dict) -> dict:
    """用识图结果覆盖关键字段，并抬高置信度。"""
    for key in ("发票类型", "发票号码", "开票日期", "销售方", "项目名称"):
        value = (row.get(key) or "").strip()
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
    rec["置信度"] = max(rec.get("置信度", 0.0), 0.9 if rec["发票号码"] and rec["价税合计"] else 0.6)
    return rec


def probe() -> dict:
    result = {"pdf": [], "ocr": [], "notes": []}
    try:
        import pdfplumber  # type: ignore
        result["pdf"].append("pdfplumber")
    except Exception:
        pass
    try:
        from pypdf import PdfReader  # type: ignore  # noqa: F401
        result["pdf"].append("pypdf")
    except Exception:
        pass
    for name in ("rapidocr_onnxruntime", "paddleocr", "pytesseract"):
        try:
            __import__(name)
            result["ocr"].append(name)
        except Exception:
            continue
    if not result["pdf"]:
        result["notes"].append("未安装 pdfplumber/pypdf：PDF 只能人工录入")
    if not result["ocr"]:
        result["notes"].append("未安装 OCR：PNG/JPG 需用 AI 识图或人工录入（--vision）")
    return result


# --------------------------------------------------------------------------
# 二、文本归一化与字段抽取
# --------------------------------------------------------------------------

CJK = r"\u4e00-\u9fff"

RE_INV_NO = re.compile(r"发票号码\s*[:：]?\s*([0-9A-Za-z]{8,24})")
RE_INV_NO_ALT = re.compile(r"(?:发票代码|票据号码|票据号)\s*[:：]?\s*([0-9A-Za-z]{6,24})")
RE_DATE = re.compile(r"(?:开票日期|填开日期|日期)\s*[:：]?\s*(\d{4})\s*[年\-/\.]\s*(\d{1,2})\s*[月\-/\.]\s*(\d{1,2})")
RE_DATE_ANY = re.compile(r"(20\d{2})\s*[年\-/\.]\s*(\d{1,2})\s*[月\-/\.]\s*(\d{1,2})")
RE_TOTAL = re.compile(
    r"(?:价税合计|合计金额|金额合计)[^\n]{0,48}?(?:小写)?\s*[:：]?\s*[（(]?\s*[¥￥]?\s*([0-9][0-9,]*\.\d{2})")
RE_TOTAL2 = re.compile(r"[（(]\s*小写\s*[）)]\s*[¥￥]?\s*([0-9][0-9,]*\.\d{2})")
RE_TOTAL3 = re.compile(r"价税合计[^\n]{0,30}?[¥￥]\s*([0-9][0-9,]*\.\d{2})")
RE_SUM = re.compile(r"合\s*计\s*[¥￥]?\s*([0-9][0-9,]*\.\d{2})\s*[¥￥]?\s*([0-9][0-9,]*\.\d{2})")
RE_TAXID = re.compile(r"(?:纳税人识别号|统一社会信用代码)\s*[:：]?\s*([0-9A-Z]{15,20})")
RE_TAXID_ANY = re.compile(r"\b([0-9A-Z]{18})\b")
RE_RATE = re.compile(r"(\d{1,2}(?:\.\d{1,2})?)\s*%")
RE_ITEM = re.compile(r"^\s*\*([^*\n]{1,16})\*([^\n]{0,40})$", re.M)
RE_ITEM_ALT = re.compile(r"货物或应税劳务、服务名称[^\n]*\n([^\n]{2,60})")
RE_NAME_LINE = re.compile(r"名\s*称\s*[:：]\s*([^\s:：]{2,40})")


def normalize(text: str) -> str:
    text = unicodedata.normalize("NFKC", text or "")
    text = text.replace("\u3000", " ").replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"[ \t]+", " ", text)
    return text


def _to_decimal(text: str) -> Decimal:
    return money(text.replace(",", ""))


def _pick_block(text: str, start_kw: str, stops: tuple[str, ...]) -> str:
    idx = text.find(start_kw)
    if idx < 0:
        return ""
    segment = text[idx: idx + 400]
    for stop in stops:
        pos = segment.find(stop, len(start_kw))
        if pos > 0:
            segment = segment[:pos]
    return segment


def parse_invoice(text: str, filename: str = "") -> dict:
    """从发票文本抽取字段。返回字典，含置信度与问题清单。"""
    raw = normalize(text)
    rec: dict = {
        "发票类型": "",
        "发票号码": "",
        "开票日期": "",
        "购买方": "",
        "购买方税号": "",
        "销售方": "",
        "销售方税号": "",
        "金额": Decimal("0.00"),
        "税额": Decimal("0.00"),
        "价税合计": Decimal("0.00"),
        "税率": "",
        "项目名称": "",
        "开票人": "",
        "文本字数": len(raw),
        "命中字段": 0,
        "置信度": 0.0,
        "问题": [],
    }
    if not raw.strip():
        rec["问题"].append("无文本（扫描件或 OCR 未启用）")
        return rec

    # 类型（NFKC 会把全角括号转成半角，这里同时兼容）
    flat = raw.replace("（", "(").replace("）", ")")
    if "电子发票" in flat and "专用发票" in flat:
        rec["发票类型"] = "电子专用发票"
    elif "电子发票" in flat and "普通发票" in flat:
        rec["发票类型"] = "电子普通发票"
    else:
        for keyword, label in (
            ("增值税专用发票", "增值税专用发票"),
            ("增值税普通发票", "增值税普通发票"),
            ("通行费", "通行费发票"),
            ("公益事业捐赠票据", "公益事业捐赠票据"),
            ("捐赠票据", "公益事业捐赠票据"),
            ("航空运输电子客票行程单", "航空行程单"),
            ("铁路电子客票", "铁路电子客票"),
            ("出租车", "出租车票"),
            ("收据", "收据"),
        ):
            if keyword in flat:
                rec["发票类型"] = label
                break

    # 发票号码
    m = RE_INV_NO.search(raw) or RE_INV_NO_ALT.search(raw)
    if m:
        rec["发票号码"] = m.group(1).strip()
    else:
        m = re.search(r"\b(\d{20})\b", raw)
        if m:
            rec["发票号码"] = m.group(1)

    # 日期
    m = RE_DATE.search(raw) or RE_DATE_ANY.search(raw)
    if m:
        try:
            rec["开票日期"] = f"{int(m.group(1)):04d}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
        except Exception:
            rec["开票日期"] = ""

    # 购买方 / 销售方
    buyer_block = _pick_block(raw, "购买方", ("销售方", "项目名称", "货物或应税"))
    seller_block = _pick_block(raw, "销售方", ("项目名称", "货物或应税", "合计", "价税合计"))
    if buyer_block:
        names = RE_NAME_LINE.findall(buyer_block)
        if names:
            rec["购买方"] = names[0]
        ids = RE_TAXID.findall(buyer_block)
        if ids:
            rec["购买方税号"] = ids[0]
    if seller_block:
        names = RE_NAME_LINE.findall(seller_block)
        if names:
            rec["销售方"] = names[0]
        ids = RE_TAXID.findall(seller_block)
        if ids:
            rec["销售方税号"] = ids[0]
    if not rec["购买方"] or not rec["销售方"]:
        # 双栏版式：同一行出现两个「名称」
        for line in raw.splitlines():
            parts = re.split(r"\s{2,}", line.strip())
            if len(parts) >= 2 and all("名称" in p for p in parts[:2]):
                first = RE_NAME_LINE.search(parts[0])
                second = RE_NAME_LINE.search(parts[1])
                if first and not rec["购买方"]:
                    rec["购买方"] = first.group(1)
                if second and not rec["销售方"]:
                    rec["销售方"] = second.group(1)
                break
    if not rec["销售方税号"]:
        ids = [i for i in RE_TAXID_ANY.findall(raw) if i != rec["购买方税号"]]
        if ids:
            rec["销售方税号"] = ids[0]

    # 金额 / 税额 / 价税合计
    total = None
    for pattern in (RE_TOTAL, RE_TOTAL2, RE_TOTAL3):
        m = pattern.search(raw)
        if m:
            total = _to_decimal(m.group(1))
            break
    m = RE_SUM.search(raw)
    if m:
        rec["金额"] = _to_decimal(m.group(1))
        rec["税额"] = _to_decimal(m.group(2))
    else:
        # 单行「金额 税额」：用项目行最后一个税率前的两个数字
        m = re.search(r"([0-9][0-9,]*\.\d{2})\s+(\d{1,2}(?:\.\d{1,2})?)\s*%\s*([0-9][0-9,]*\.\d{2})", raw)
        if m:
            rec["金额"] = _to_decimal(m.group(1))
            rec["税额"] = _to_decimal(m.group(3))
            rec["税率"] = m.group(2) + "%"
    if total is None:
        if rec["金额"] or rec["税额"]:
            total = rec["金额"] + rec["税额"]
    if total is not None:
        rec["价税合计"] = total
    if not rec["价税合计"]:
        # 兜底：全文只有一个「¥金额」时按票面金额计（出租车票、行程单等），并标注为推测
        amounts = {_to_decimal(x) for x in re.findall(r"[¥￥]\s*([0-9][0-9,]*\.\d{2})", raw)}
        amounts = {a for a in amounts if a > 0}
        if len(amounts) == 1:
            rec["价税合计"] = amounts.pop()
            rec["问题"].append("价税合计为推测值（票面仅一个金额）")
    if not rec["税率"]:
        m = RE_RATE.search(raw)
        if m:
            rec["税率"] = m.group(1) + "%"

    # 项目名称
    m = RE_ITEM.search(raw)
    if m:
        prefix, rest = m.group(1).strip(), m.group(2).strip()
        name = re.split(r"\s{2,}", rest)[0]
        name = re.sub(r"\s+\d[\d.,]*%?.*$", "", name).strip()
        if name.startswith(prefix):
            name = name[len(prefix):].strip()
        rec["项目名称"] = name or prefix
    else:
        m = RE_ITEM_ALT.search(raw)
        if m:
            rec["项目名称"] = m.group(1).strip()

    m = re.search(r"开票人\s*[:：]?\s*([^\s]{2,12})", raw)
    if m:
        rec["开票人"] = m.group(1)

    # 文件名的补充线索（很多扫描件把抬头写在文件名）
    stem = Path(filename).stem if filename else ""
    if stem and not rec["销售方"]:
        m = re.search(r"[-_ ]([^-_ ]{2,30}(?:公司|中心|书店|酒店|事务所|医院|学校))", stem)
        if m:
            rec["销售方"] = m.group(1)

    # 置信度
    required = {"发票号码": 1, "开票日期": 1, "价税合计": 2}
    optional = {"销售方": 1, "购买方": 1, "税额": 1, "项目名称": 1, "发票类型": 1}
    hit = sum(w for k, w in required.items() if rec[k])
    hit += sum(w for k, w in optional.items() if rec[k])
    rec["命中字段"] = hit
    rec["置信度"] = round(min(hit / 8, 1.0), 2)

    if not rec["发票号码"]:
        rec["问题"].append("缺发票号码")
    if not rec["开票日期"]:
        rec["问题"].append("缺开票日期")
    if rec["价税合计"] <= 0:
        rec["问题"].append("缺价税合计")
    if rec["金额"] and rec["税额"] and abs(rec["金额"] + rec["税额"] - rec["价税合计"]) > Decimal("0.02"):
        rec["问题"].append(
            f"价税勾稽不符（{fm(rec['金额'])}+{fm(rec['税额'])}≠{fm(rec['价税合计'])}）")
    if rec["销售方税号"] and not re.fullmatch(r"[0-9A-Z]{15}|[0-9A-Z]{18}|[0-9A-Z]{20}", rec["销售方税号"]):
        rec["问题"].append("销售方税号长度异常")
    return rec


def _hit_score(rec: dict) -> int:
    return int(rec.get("置信度", 0) * 100) + int(rec.get("命中字段", 0))


# --------------------------------------------------------------------------
# 三、文件扫描与工具
# --------------------------------------------------------------------------


def scan_files(roots: list[str], exts: set[str] | None = None) -> list[Path]:
    exts = exts or SUPPORTED_EXTS
    result: list[Path] = []
    for root in roots:
        path = Path(root)
        if path.is_file():
            if path.suffix.lower() in exts:
                result.append(path)
            continue
        if not path.exists():
            continue
        for item in sorted(path.rglob("*")):
            if item.is_file() and item.suffix.lower() in exts and not item.name.startswith("~$"):
                result.append(item)
    return sorted(set(result))


def file_hash(path: str | Path, chunk: int = 1 << 20) -> str:
    digest = hashlib.sha256()
    with open(path, "rb") as fh:
        for block in iter(lambda: fh.read(chunk), b""):
            digest.update(block)
    return digest.hexdigest()


CN_DIGITS = "零壹贰叁肆伍陆柒捌玖"
CN_UNITS = ["", "拾", "佰", "仟"]
CN_BIG = ["", "万", "亿", "兆"]


def _cn_group(num: int) -> str:
    text = ""
    zero = False
    for i in range(3, -1, -1):
        digit = num // (10 ** i) % 10
        if digit == 0:
            zero = True
        else:
            if zero and text:
                text += CN_DIGITS[0]
            text += CN_DIGITS[digit] + CN_UNITS[i]
            zero = False
    return text


def cn_upper(amount) -> str:
    """人民币大写（元角分整）。"""
    value = money(amount)
    if value < 0:
        return "负" + cn_upper(-value)
    integer = int(value)
    cents = int((value - integer) * 100 + Decimal("0.5"))
    if integer == 0 and cents == 0:
        return "零元整"

    groups = []
    n = integer
    while n > 0:
        groups.append(n % 10000)
        n //= 10000

    text = ""
    for idx in range(len(groups) - 1, -1, -1):
        group = groups[idx]
        if group == 0:
            if text and not text.endswith(CN_DIGITS[0]):
                text += CN_DIGITS[0]
            continue
        if text and group < 1000 and not text.endswith(CN_DIGITS[0]):
            text += CN_DIGITS[0]
        text += _cn_group(group) + CN_BIG[idx]
    text = text.rstrip(CN_DIGITS[0]) or CN_DIGITS[0]
    text += "元"

    jiao, fen = divmod(cents, 10)
    if jiao == 0 and fen == 0:
        return text + "整"
    if jiao:
        text += CN_DIGITS[jiao] + "角"
    else:
        text += CN_DIGITS[0]
    if fen:
        text += CN_DIGITS[fen] + "分"
    return text


def parse_date(text: str):
    try:
        return datetime.strptime((text or "")[:10], "%Y-%m-%d").date()
    except Exception:
        return None


def main() -> int:
    import argparse
    parser = argparse.ArgumentParser(description="识别能力自检 / 单文件抽取")
    parser.add_argument("--probe", action="store_true", help="检查 PDF 与 OCR 后端")
    parser.add_argument("--file", help="单文件抽取预览")
    args = parser.parse_args()
    if args.probe:
        info = probe()
        print("PDF 解析：", "、".join(info["pdf"]) or "无")
        print("OCR 引擎：", "、".join(info["ocr"]) or "无")
        for note in info["notes"]:
            print("提示：", note)
        return 0
    if args.file:
        text, method, note = extract_text(args.file)
        rec = parse_invoice(text, args.file)
        print(f"方式：{method}　文本：{len(text)} 字　置信度：{rec['置信度']}")
        for key in ("发票类型", "发票号码", "开票日期", "购买方", "销售方", "金额", "税额", "价税合计", "项目名称"):
            value = rec[key]
            print(f"  {key}：{fm(value) if isinstance(value, Decimal) else value}")
        if rec["问题"]:
            print("  问题：", "；".join(rec["问题"]))
        if note:
            print("  备注：", note)
        return 0
    parser.print_help()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())