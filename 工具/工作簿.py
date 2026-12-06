"""读取 XLSX 工作表和单元格。只访问压缩包内的 XML。"""
import posixpath
import re
from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

XML_LIMIT = 64 * 1024 * 1024
CELL = re.compile(r"([A-Z]{1,3})([1-9][0-9]{0,6})")


def local(tag):
    return tag.rsplit("}", 1)[-1]


def children(node, name):
    return (child for child in node if local(child.tag) == name)


def child(node, name):
    return next(children(node, name), None)


def column_number(letters):
    number = 0
    for letter in letters:
        number = number * 26 + ord(letter) - ord("A") + 1
    return number


def column_letters(number):
    letters = ""
    while number > 0:
        number, digit = divmod(number - 1, 26)
        letters = chr(ord("A") + digit) + letters
    return letters


def coordinates(address):
    match = CELL.fullmatch(address.upper())
    if match:
        column, row = column_number(match[1]), int(match[2])
        if column <= 16384 and row <= 1048576:
            return column, row
    raise ValueError(f"无效的 XLSX 单元格地址 {address}")


def rich_text(node):
    if node is None:
        return ""
    return "".join(
        item.text or ""
        for part in node
        for item in ([part] if local(part.tag) == "t" else
                     children(part, "t") if local(part.tag) == "r" else [])
    )


@dataclass
class Cell:
    address: str
    kind: str
    value: str | None
    formula: str | None
    style: str
    shared_formula: str | None = None


class Workbook:
    def __init__(self, archive):
        self.archive = archive
        self.names = set(archive.namelist())
        if len(self.names) != len(archive.infolist()):
            raise ValueError("XLSX 中存在重复文件路径")
        parts = self.xml("_rels/.rels")
        document = next((r for r in parts if r.get("Type", "").endswith("/officeDocument")), None)
        if document is None:
            raise ValueError("找不到 XLSX 工作簿")
        path = self.target("", document)
        folder, filename = posixpath.split(path)
        relationships = self.xml(posixpath.join(folder, "_rels", filename + ".rels"))
        by_id = {r.get("Id"): r for r in relationships}
        self.sheets = {}
        sheets = child(self.xml(path), "sheets")
        for sheet in sheets if sheets is not None else []:
            rel_id = next((v for k, v in sheet.attrib.items() if local(k) == "id"), None)
            relation = by_id.get(rel_id)
            if relation is None:
                raise ValueError(f"找不到工作表记录 {sheet.get('name')}")
            if relation.get("Type", "").endswith("/worksheet"):
                self.sheets[sheet.attrib["name"]] = self.target(folder, relation)
        if not self.sheets:
            raise ValueError("工作簿中没有可读的数据工作表")
        self.parts = {
            relation.get("Type", "").rsplit("/", 1)[-1]: self.target(folder, relation)
            for relation in relationships
            if relation.get("Type", "").endswith(("/styles", "/sharedStrings"))
        }
        strings = self.parts.get("sharedStrings")
        self.strings = [rich_text(item) for item in children(self.xml(strings), "si")] if strings else []

    @staticmethod
    def target(folder, relation):
        raw = relation.get("Target", "")
        path = posixpath.normpath(raw[1:] if raw.startswith("/") else posixpath.join(folder, raw))
        if (not raw or ":" in raw or "\\" in raw or path in (".", "..") or path.startswith("../")
                or relation.get("TargetMode") == "External"):
            raise ValueError("XLSX 含无效的内部文件路径")
        return path

    def xml(self, path):
        if path not in self.names:
            raise ValueError(f"XLSX 缺少文件 {path}")
        if self.archive.getinfo(path).file_size > XML_LIMIT:
            raise ValueError("单个 XLSX XML 超过 64 MiB，请拆分工作簿")
        data = self.archive.read(path)
        if b"<!DOCTYPE" in data.replace(b"\x00", b"").upper():
            raise ValueError("XLSX XML 含不支持的文档类型声明")
        return ET.fromstring(data)

    def cells(self, name):
        data = child(self.xml(self.sheets[name]), "sheetData")
        if data is None:
            return
        row_number = 0
        for row in children(data, "row"):
            row_number = int(row.get("r", row_number + 1))
            position = 0
            for node in children(row, "c"):
                address = node.get("r", f"{column_letters(position + 1)}{row_number}").upper()
                position, _ = coordinates(address)
                kind = node.get("t", "n")
                raw = child(node, "v")
                value = raw.text if raw is not None else None
                if kind == "inlineStr":
                    value = rich_text(child(node, "is"))
                elif kind == "s":
                    index = int(value)
                    if not 0 <= index < len(self.strings):
                        raise ValueError(f"{name}!{address} 的共享文本索引无效")
                    value = self.strings[index]
                formula = child(node, "f")
                shared = formula.get("si") if formula is not None and formula.get("t") == "shared" else None
                yield Cell(address, kind, value, (formula.text or "") if formula is not None else None,
                           node.get("s", "0"), shared)


@contextmanager
def open_workbook(path):
    if Path(path).suffix.lower() != ".xlsx":
        raise ValueError("请选择 .xlsx 文件")
    with ZipFile(path) as archive:
        yield Workbook(archive)
