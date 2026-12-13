"""构建交付物：示例 Markdown、CSV、Excel 模板，并同步规则文档中的表格。

单一数据源：data/lead-rules.json 与 data/examples.json。
运行：python scripts/build_assets.py（幂等，可重复执行）。
"""
from __future__ import annotations

import csv
import io
import json
import re
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data"
DOCS = ROOT / "docs"
EXAMPLES = ROOT / "examples"
TEMPLATES = ROOT / "templates"
RULES_PATH = DATA / "lead-rules.json"
EXAMPLES_PATH = DATA / "examples.json"

REQUIRED_CASES = [
    ("撞单", "E08"),
    ("请假跳过", "E01"),
    ("私海已满跳过", "E02"),
    ("负载相同", "E05"),
]


def load_json(path: Path) -> dict:
    with path.open(encoding="utf-8") as handle:
        return json.load(handle)


def mapping_table(rules: dict) -> str:
    lines = ["| 来源 | 默认分配方式 | 落地规则 |", "| --- | --- | --- |"]
    for row in rules["mapping"]:
        lines.append(f"| {row['source']} | {row['mode']} | {row['note']} |")
    return "\n".join(lines)


def columns_table(rules: dict) -> str:
    lines = ["| 序号 | 列名 | 含义 | 取值域 / 规则 |", "| --- | --- | --- | --- |"]
    for index, note in enumerate(rules["template"]["column_notes"], start=1):
        lines.append(f"| {index} | {note['column']} | {note['meaning']} | {note['value']} |")
    return "\n".join(lines)


def examples_markdown(data: dict, rules: dict) -> str:
    out: list[str] = []
    out.append("# 10 个分配示例（含期望结果）")
    out.append("")
    out.append("> 本文件由 `scripts/build_assets.py` 从 `data/examples.json` 生成，请勿手工修改；数据变更后重新运行生成命令。")
    out.append(">")
    out.append("> 全部为虚构数据：业务员用「业务员 A/B/C/D」代号，企业用「某…公司 / 某…工作室」虚构名称，时间为虚构的 2026 年 11 月。")
    out.append(">")
    out.append(f"> 判定口径：私海上限 {rules['private_cap']} 条；撞单窗口 {rules['collision_days']} 天；工作时间 {rules['worktime']['label']}；首次响应 {rules['response_hours']} 小时。")
    out.append("")
    out.append("## 示例总表")
    out.append("")
    out.append("| 编号 | 输入线索（来源 · 意向 · 企业 · 进入时间） | 当时状态 | 期望方式 | 期望结果 | 考点 | 判定依据 |")
    out.append("| --- | --- | --- | --- | --- | --- | --- |")
    for example in data["examples"]:
        input_text = f"{example['source']} · {example['intent']} · {example['company']} · {example['received_at']}"
        tag_text = "、".join(example["tags"])
        out.append(
            f"| {example['id']} | {input_text} | {example['state_text']} | "
            f"{example['expected_mode']} | {example['expected_result']} | {tag_text} | {example['reason']} |"
        )
    out.append("")
    out.append("## 必备情形覆盖")
    out.append("")
    out.append("| 必备情形 | 覆盖示例 | 数量 |")
    out.append("| --- | --- | --- |")
    for case, example_id in REQUIRED_CASES:
        matched = [e["id"] for e in data["examples"] if case in e["tags"]]
        out.append(f"| {case} | {example_id} | {len(matched)} |")
    out.append("")
    out.append("## 边界用例（由 tests/test_docs.py 校验）")
    out.append("")
    out.append("| 编号 | 场景 | 输入 | 期望结果 |")
    out.append("| --- | --- | --- | --- |")
    out.append("| B01 | 撞单第 30 天 | 既有线索 2026-10-04，新线索 2026-11-03，间隔 30 天 | 判撞单，不分配，提示原负责人 |")
    out.append("| B02 | 撞单第 31 天 | 既有线索 2026-10-03，新线索 2026-11-03，间隔 31 天 | 不判撞单，按来源默认方式正常分配 |")
    out.append("| B03 | 请假且私海已满 | 游标下一位 A 同时请假、私海 20/20 | 跳过 A 并记录两条原因，顺延 B |")
    out.append("| B04 | 全员不可用 | 组内业务员全部请假 | 进待分配队列并告警主管，不随机兜底分配 |")
    out.append("| B05 | 三方并列 | A/B/C 负载同为 3 且最近分配时间相同 | 取工号最小者，结果确定可复现 |")
    out.append("| B06 | 企业名回退 | 两侧均缺统一社会信用代码 | 规范化名称（去括号内容、去空白、全角转半角、小写）一致即判撞单 |")
    out.append("")
    return "\n".join(out)


def write_csv(data: dict, path: Path) -> int:
    header = [
        "example_id", "source", "loadA", "loadB", "lastA", "lastB",
        "leaveC", "expected_mode", "expected_owner", "reason",
    ]
    buffer = io.StringIO()
    writer = csv.writer(buffer, lineterminator="\n")
    writer.writerow(header)
    count = 0
    for example in data["examples"]:
        by_code = {staff["code"]: staff for staff in example["staff"]}
        staff_a = by_code.get("A", {})
        staff_b = by_code.get("B", {})
        staff_c = by_code.get("C", {})
        writer.writerow([
            example["id"],
            example["source"],
            staff_a.get("load", ""),
            staff_b.get("load", ""),
            staff_a.get("last") or "",
            staff_b.get("last") or "",
            "true" if staff_c.get("leave") else "false",
            example["expected_mode"],
            example["expected_owner"] or "",
            example["reason"],
        ])
        count += 1
    path.write_text(buffer.getvalue(), encoding="utf-8-sig", newline="")
    return count


def _style_header(cell) -> None:
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor="1F4E79")
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def build_xlsx(rules: dict, path: Path) -> dict[str, int]:
    template = rules["template"]
    columns = template["columns"]
    rows = template["rows"]
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "配置模板"
    sheet.append(columns)
    for cell in sheet[1]:
        _style_header(cell)
    for row in rows:
        sheet.append(row)
    thin = Side(style="thin", color="B7C4D1")
    for row in sheet.iter_rows(min_row=1, max_row=len(rows) + 1, max_col=len(columns)):
        for cell in row:
            cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
            if cell.row > 1:
                cell.alignment = Alignment(vertical="center")
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:{chr(64 + len(columns))}{len(rows) + 1}"
    widths = {"A": 12, "B": 14, "C": 14, "D": 18, "E": 10, "F": 20, "G": 10}
    for column, width in widths.items():
        sheet.column_dimensions[column].width = width
    sheet.row_dimensions[1].height = 26
    mode_dv = DataValidation(
        type="list",
        formula1='"' + ",".join(template["dropdowns"]["分配方式"]) + '"',
        allow_blank=False,
        showErrorMessage=True,
        errorTitle="分配方式无效",
        error="请从下拉列表选择四种分配方式之一。",
    )
    status_dv = DataValidation(
        type="list",
        formula1='"' + ",".join(template["dropdowns"]["状态"]) + '"',
        allow_blank=False,
        showErrorMessage=True,
        errorTitle="状态无效",
        error="请从下拉列表选择启用或停用。",
    )
    sheet.add_data_validation(mode_dv)
    sheet.add_data_validation(status_dv)
    mode_dv.add(f"C2:C{len(rows) + 50}")
    status_dv.add(f"G2:G{len(rows) + 50}")

    notes = workbook.create_sheet("说明")
    notes.merge_cells("A1:C1")
    title = notes["A1"]
    title.value = "线索分配配置模板 · 字段说明"
    title.font = Font(bold=True, size=14)
    notes["A3"], notes["B3"], notes["C3"] = "列名", "含义", "取值域 / 规则"
    for cell in notes[3]:
        _style_header(cell)
    for index, note in enumerate(template["column_notes"], start=4):
        notes.cell(row=index, column=1, value=note["column"])
        notes.cell(row=index, column=2, value=note["meaning"])
        notes.cell(row=index, column=3, value=note["value"])
    notes.column_dimensions["A"].width = 16
    notes.column_dimensions["B"].width = 30
    notes.column_dimensions["C"].width = 52
    for row in notes.iter_rows(min_row=3, max_row=10, max_col=3):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)

    notes.merge_cells("A12:C12")
    notes["A12"].value = "模板统计（公式自动计算，随文件写入缓存值）"
    notes["A12"].font = Font(bold=True)
    notes["A13"].value = "规则总数"
    notes["B13"].value = f"=COUNTA('配置模板'!A2:A{len(rows) + 1})"
    notes["A14"].value = "启用规则数"
    notes["B14"].value = f"=COUNTIF('配置模板'!G2:G{len(rows) + 1},\"启用\")"
    notes["A15"].value = "覆盖来源数"
    notes["B15"].value = (
        f"=SUMPRODUCT(--(COUNTIF('配置模板'!B2:B{len(rows) + 1},"
        "{\"官网申请\",\"活动收集\",\"转介绍\",\"电话进线\",\"地推\"})>0))"
    )
    notes["A16"].value = "优先级说明"
    notes["B16"].value = template["priority_note"]
    notes.merge_cells("B16:C16")
    notes["B16"].alignment = Alignment(vertical="top", wrap_text=True)
    for row in range(12, 17):
        notes.cell(row=row, column=1).font = Font(bold=(row == 12))

    workbook.properties.creator = "documentation-team"
    workbook.properties.lastModifiedBy = "documentation-team"
    workbook.properties.title = "线索分配配置模板"
    workbook.properties.description = "四种分配方式与五种来源映射的配置模板（虚构数据）"
    workbook.save(path)

    cached = {
        "B13": str(len(rows)),
        "B14": str(sum(1 for row in rows if row[6] == "启用")),
        "B15": str(len({row[1] for row in rows})),
    }
    _inject_cached_values(path, "说明", cached)
    verify = load_workbook(path, data_only=True)
    sheet_values = verify["说明"]
    for ref, expected in cached.items():
        actual = sheet_values[ref].value
        if str(actual) != expected:
            raise RuntimeError(f"缓存值未写入 {ref}: 期望 {expected}，实际 {actual}")
    return {ref: int(value) for ref, value in cached.items()}


def _sheet_part_path(archive: zipfile.ZipFile, sheet_name: str) -> str:
    workbook_xml = ET.fromstring(archive.read("xl/workbook.xml"))
    ns = {"main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
          "rel": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
    rel_id = None
    for sheet in workbook_xml.findall(".//main:sheets/main:sheet", ns):
        if sheet.get("name") == sheet_name:
            rel_id = sheet.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
            break
    if rel_id is None:
        raise RuntimeError(f"未找到工作表 {sheet_name}")
    rels = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
    for rel in rels:
        if rel.get("Id") == rel_id:
            target = rel.get("Target")
            return "xl/" + target.lstrip("/").removeprefix("xl/")
    raise RuntimeError(f"未找到工作表关系 {sheet_name}")


def _inject_cached_values(path: Path, sheet_name: str, values: dict[str, str]) -> None:
    with zipfile.ZipFile(path) as archive:
        part = _sheet_part_path(archive, sheet_name)
        entries = {name: archive.read(name) for name in archive.namelist()}
    xml = entries[part].decode("utf-8")
    for ref, value in values.items():
        pattern = re.compile(
            r'(<c r="' + ref + r'"[^>]*>)(<f>.*?</f>)(?:<v\s*/>|<v>\s*</v>)?(</c>)'
        )
        xml, count = pattern.subn(
            lambda m, v=value: m.group(1) + m.group(2) + f"<v>{v}</v>" + m.group(3),
            xml,
        )
        if count != 1:
            raise RuntimeError(f"公式单元格 {ref} 替换失败（命中 {count} 次）")
    entries[part] = xml.encode("utf-8")
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, payload in entries.items():
            archive.writestr(name, payload)
    path.write_bytes(buffer.getvalue())


def sync_block(doc: Path, start_marker: str, end_marker: str, table: str) -> None:
    text = doc.read_text(encoding="utf-8")
    pattern = re.compile(re.escape(start_marker) + r".*?" + re.escape(end_marker), re.S)
    replacement = start_marker + "\n" + table + "\n" + end_marker
    updated, count = pattern.subn(replacement, text)
    if count != 1:
        raise RuntimeError(f"{doc} 中未找到唯一标记块 {start_marker}")
    doc.write_text(updated, encoding="utf-8")


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    rules = load_json(RULES_PATH)
    data = load_json(EXAMPLES_PATH)
    for directory in (DOCS, EXAMPLES, TEMPLATES, DOCS / "checks"):
        directory.mkdir(parents=True, exist_ok=True)

    markdown = examples_markdown(data, rules)
    (DOCS / "examples.md").write_text(markdown, encoding="utf-8", newline="\n")
    csv_rows = write_csv(data, EXAMPLES / "lead-assignment-examples.csv")
    cached = build_xlsx(rules, TEMPLATES / "assignment-rules.xlsx")

    sync_block(DOCS / "lead-assignment-rules.md", "<!-- AUTO:mapping:start -->", "<!-- AUTO:mapping:end -->", mapping_table(rules))
    sync_block(DOCS / "lead-assignment-rules.md", "<!-- AUTO:columns:start -->", "<!-- AUTO:columns:end -->", columns_table(rules))

    print(f"examples.md: {len(data['examples'])} 行示例")
    print(f"lead-assignment-examples.csv: {csv_rows} 行数据")
    print(f"assignment-rules.xlsx: {len(rules['template']['rows'])} 条规则，缓存值 {cached}")
    print("docs/lead-assignment-rules.md: 映射表与列说明块已同步")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
