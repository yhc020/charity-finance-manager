#!/usr/bin/env python3
"""xlsx_writer.py —— 纯标准库生成 .xlsx（无需 openpyxl / pandas）

只依赖 zipfile + XML，输出的是真正的 Excel 工作簿：支持多 sheet、列宽、
加粗表头、冻结首行、千分位金额与百分比格式。用于财报、预算、票据台账等交付物。

用法：
    from xlsx_writer import Workbook
    wb = Workbook()
    wb.add_sheet("资产负债表", rows, header_rows=3, widths=[28, 16, 16])
    wb.save("报表.xlsx")
"""

from __future__ import annotations

import re
import zipfile
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from xml.sax.saxutils import escape

_INVALID = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")

# 样式索引：0 普通，1 加粗，2 金额(#,##0.00)，3 百分比，4 标题加粗居中，5 灰色小字
_STYLE_BOLD = 1
_STYLE_MONEY = 2
_STYLE_PERCENT = 3
_STYLE_TITLE = 4
_STYLE_NOTE = 5


def _col_name(index: int) -> str:
    name = ""
    index += 1
    while index:
        index, rem = divmod(index - 1, 26)
        name = chr(65 + rem) + name
    return name


def _cell(ref: str, value, style: int = 0) -> str:
    if value is None or value == "":
        return ""
    if isinstance(value, bool):
        value = "是" if value else "否"
    if isinstance(value, (int, float, Decimal)) and not isinstance(value, bool):
        try:
            num = Decimal(str(value))
        except Exception:
            num = Decimal("0")
        if num == num.to_integral_value():
            text = f"{int(num)}"
        else:
            text = f"{num:.6f}".rstrip("0").rstrip(".")
        return f'<c r="{ref}" s="{style}" t="n"><v>{text}</v></c>'
    if isinstance(value, (date, datetime)):
        value = value.strftime("%Y-%m-%d")
    text = _INVALID.sub("", str(value))
    style_attr = f' s="{style}"' if style else ""
    return f'<c r="{ref}"{style_attr} t="inlineStr"><is><t xml:space="preserve">{escape(text)}</t></is></c>'


STYLES_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0.00;[Red]-#,##0.00"/></numFmts>
<fonts count="4">
<font><sz val="10"/><name val="微软雅黑"/></font>
<font><b/><sz val="10"/><name val="微软雅黑"/></font>
<font><b/><sz val="14"/><name val="微软雅黑"/></font>
<font><sz val="9"/><color rgb="FF808080"/><name val="微软雅黑"/></font>
</fonts>
<fills count="3">
<fill><patternFill patternType="none"/></fill>
<fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFEDF3EF"/><bgColor indexed="64"/></patternFill></fill>
</fills>
<borders count="2">
<border><left/><right/><top/><bottom/><diagonal/></border>
<border><left style="thin"><color rgb="FFBFBFBF"/></left><right style="thin"><color rgb="FFBFBFBF"/></right><top style="thin"><color rgb="FFBFBFBF"/></top><bottom style="thin"><color rgb="FFBFBFBF"/></bottom><diagonal/></border>
</borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="6">
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"><alignment vertical="center" wrapText="0"/></xf>
<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
<xf numFmtId="10" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1"/>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>"""


class Sheet:
    def __init__(self, name: str, rows: list[list], header_rows: int = 1,
                 widths: list[int] | None = None, money_cols: set[int] | None = None,
                 percent_cols: set[int] | None = None, title_rows: int = 0,
                 freeze: bool = True, note_rows: set[int] | None = None):
        self.name = re.sub(r"[\[\]:*?/\\]", "", name)[:31] or "Sheet1"
        self.rows = rows
        self.header_rows = header_rows
        self.widths = widths
        self.money_cols = money_cols or set()
        self.percent_cols = percent_cols or set()
        self.title_rows = title_rows
        self.freeze = freeze
        self.note_rows = note_rows or set()

    def xml(self) -> str:
        max_col = max((len(r) for r in self.rows), default=1)
        max_row = max(len(self.rows), 1)
        cols_xml = ""
        if self.widths:
            parts = []
            for i, width in enumerate(self.widths[:max_col]):
                parts.append(f'<col min="{i + 1}" max="{i + 1}" width="{width}" customWidth="1"/>')
            cols_xml = f"<cols>{''.join(parts)}</cols><sheetFormatPr defaultRowHeight=\"18\"/>"

        body = []
        for r_idx, row in enumerate(self.rows):
            cells = []
            for c_idx, value in enumerate(row):
                style = 0
                if r_idx < self.title_rows:
                    style = _STYLE_TITLE
                elif r_idx < self.title_rows + self.header_rows:
                    style = _STYLE_BOLD
                elif r_idx in self.note_rows:
                    style = _STYLE_NOTE
                elif isinstance(value, (int, float, Decimal)) and not isinstance(value, bool):
                    if c_idx in self.percent_cols:
                        style = _STYLE_PERCENT
                    elif c_idx in self.money_cols:
                        style = _STYLE_MONEY
                cell = _cell(f"{_col_name(c_idx)}{r_idx + 1}", value, style)
                if cell:
                    cells.append(cell)
            body.append(f'<row r="{r_idx + 1}">{"".join(cells)}</row>')

        freeze_xml = ""
        if self.freeze and self.header_rows:
            pane = self.title_rows + self.header_rows
            freeze_xml = (
                f'<sheetViews><sheetView workbookViewId="0">'
                f'<pane ySplit="{pane}" topLeftCell="A{pane + 1}" activePane="bottomLeft" state="frozen"/>'
                f'</sheetView></sheetViews>'
            )
        else:
            freeze_xml = '<sheetViews><sheetView workbookViewId="0"/></sheetViews>'

        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            f"{freeze_xml}{cols_xml}"
            f'<sheetData>{"".join(body)}</sheetData>'
            f'<dimension ref="A1:{_col_name(max_col - 1)}{max_row}"/>'
            "</worksheet>"
        )


class Workbook:
    def __init__(self, creator: str = "公益财务经理 · Loomy Skill"):
        self.sheets: list[Sheet] = []
        self.creator = creator

    def add_sheet(self, name: str, rows: list[list], **kwargs) -> Sheet:
        sheet = Sheet(name, rows, **kwargs)
        self.sheets.append(sheet)
        return sheet

    def save(self, path: str) -> str:
        path = str(Path(path))
        Path(path).parent.mkdir(parents=True, exist_ok=True)
        count = len(self.sheets) or 1
        content_types = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            + "".join(
                f'<Override PartName="/xl/worksheets/sheet{i + 1}.xml" '
                'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                for i in range(count)
            )
            + '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
            "</Types>"
        )
        rels = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            "</Relationships>"
        )
        workbook = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            f"<sheets>{''.join(f'<sheet name=\"{escape(s.name)}\" sheetId=\"{i + 1}\" r:id=\"rId{i + 1}\"/>' for i, s in enumerate(self.sheets))}</sheets>"
            "</workbook>"
        )
        wb_rels = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + "".join(
                f'<Relationship Id="rId{i + 1}" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
                f'Target="worksheets/sheet{i + 1}.xml"/>'
                for i in range(count)
            )
            + f'<Relationship Id="rId{count + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
            "</Relationships>"
        )
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", content_types)
            zf.writestr("_rels/.rels", rels)
            zf.writestr("xl/workbook.xml", workbook)
            zf.writestr("xl/_rels/workbook.xml.rels", wb_rels)
            zf.writestr("xl/styles.xml", STYLES_XML)
            for i, sheet in enumerate(self.sheets):
                zf.writestr(f"xl/worksheets/sheet{i + 1}.xml", sheet.xml())
        return path


def write_simple(path: str, title: str, headers: list[str], rows: list[list],
                 money_cols: set[int] | None = None, widths: list[int] | None = None) -> str:
    """单表快捷方式：标题行 + 表头 + 数据。"""
    wb = Workbook()
    all_rows = [[title], headers] + rows
    wb.add_sheet("Sheet1", all_rows, header_rows=1, title_rows=1,
                 money_cols=money_cols, widths=widths)
    return wb.save(path)