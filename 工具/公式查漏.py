"""扫描工作簿中可直接读取的公式和已保存的错误值。"""
import argparse
import re
import sys
from collections import Counter
from pathlib import Path
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

from 工作簿 import open_workbook

ERRORS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!", "#SPILL!",
          "#CALC!", "#GETTING_DATA", "#FIELD!", "#BLOCKED!", "#CONNECT!", "#BUSY!",
          "#UNKNOWN!", "#PYTHON!", "#CIRC!")
ERROR_PATTERN = "|".join(re.escape(error) for error in ERRORS)
SHEET_PATTERN = r"(?:'(?:[^']|'')+'|(?:\[[^\]]+\])?[\w.]+(?::[\w.]+)?)!"
TOKEN = re.compile(
    rf'(?P<string>"(?:[^"]|"")*")|(?P<sheet>{SHEET_PATTERN})'
    rf'|(?P<error>{ERROR_PATTERN})|(?P<bracket>\[(?:[^\[\]]|\[[^\]]*\])*\])'
    r'|(?P<rowrange>(?<![\w.])\$?\d+:\$?\d+(?![\w.]))'
    r'|(?P<number>(?:\d+(?:\.\d*)?|\.\d+)(?:E[+-]?\d+)?%?)(?![\w.])'
    r'|(?P<word>\$?[\w\\.]+(?:\$\d+)?)|(?P<symbol>[^\s])',
    re.IGNORECASE,
)


def basic_findings(cell):
    formula = cell.formula or ""
    tokens = list(TOKEN.finditer(formula))
    errors = list(dict.fromkeys(
        ([cell.value or "未知错误"] if cell.kind == "e" else [])
        + [token[0].upper() for token in tokens if token.lastgroup == "error"]
    ))
    if errors:
        yield "错误值", "、".join(errors), "回查错误来源和分母，重新计算后保存。"
    numbers = list(dict.fromkeys(token[0] for token in tokens if token.lastgroup == "number"))
    if numbers:
        yield "硬编码数字", "、".join(numbers), "核对数字来源。可变参数宜放到有名称的输入单元格。"


def report(workbook, filename):
    sheets = {name: list(workbook.cells(name)) for name in workbook.sheets}
    counts = Counter()
    issues = []
    formula_count = sum(cell.formula is not None for cells in sheets.values() for cell in cells)
    unexpanded = sum(cell.formula == "" for cells in sheets.values() for cell in cells)

    def add(name, cell, issue):
        category, evidence, action = issue
        counts[category] += 1
        issues.append((category, name, cell, evidence, action))

    for name, cells in sheets.items():
        for cell in cells:
            for issue in basic_findings(cell):
                add(name, cell, issue)

    def one_line(value):
        return value.replace("\r", r"\r").replace("\n", r"\n")

    summary = "，".join(f"{label} {count} 项" for label, count in counts.items()) or "本次规则未命中"
    lines = [
        "Excel 公式查漏报告",
        f"文件 {one_line(filename)}",
        f"工作表 {len(sheets)} 张，公式单元格 {formula_count} 个，发现 {len(issues)} 项",
        summary,
        "同一单元格可能命中多项。Excel 可按表名和地址定位。",
    ]
    if unexpanded:
        lines.append(f"其中 {unexpanded} 个公式单元格没有单独保存公式正文。缓存错误仍会扫描。")
    if not issues:
        lines.append("检查基于已保存的 XML。请在 Excel 重算保存后再核当前结果。")
    for category, name, cell, evidence, action in issues:
        lines.extend(("", f"【{category}】{one_line(name)}!{cell.address}  {one_line(evidence)}"))
        if cell.formula:
            lines.append(f"  公式 ={one_line(cell.formula)}")
        lines.append(f"  复核 {action}")
    return "\n".join(lines) + "\n"


def main():
    parser = argparse.ArgumentParser(description="读取 XLSX 并输出中文公式查漏报告。")
    parser.add_argument("workbook", type=Path, help="待查 .xlsx")
    parser.add_argument("-o", "--output", type=Path, help="另存 UTF-8 文本报告，缺省输出到终端")
    args = parser.parse_args()
    try:
        if args.output and args.output.suffix.lower() != ".txt":
            raise ValueError("报告路径请用 .txt")
        if args.output and args.output.exists() and args.output.samefile(args.workbook):
            raise ValueError("报告路径与输入文件指向同一文件")
        with open_workbook(args.workbook) as workbook:
            result = report(workbook, args.workbook.name)
        if args.output:
            args.output.write_text(result, encoding="utf-8")
            print(f"已保存 {args.output}")
        else:
            print(result, end="")
    except (OSError, ValueError, KeyError, TypeError, RuntimeError, BadZipFile, ParseError) as error:
        print(f"查漏失败：{error}", file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
