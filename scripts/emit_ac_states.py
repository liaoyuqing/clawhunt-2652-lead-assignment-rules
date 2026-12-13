"""按交付物现算 AC 状态，生成 docs/checks/ac-states.log。

字段固定：AC、状态项、期望值、实测值、证据文件。
用法：
    python scripts/emit_ac_states.py --pytest-log evidence/pytest.log
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tests"))

MODES = ["轮询", "分组轮询", "按负载", "指定分配"]
REQUIRED = ["撞单", "请假跳过", "私海已满跳过", "负载相同"]


def load_json(relative: str) -> dict:
    return json.loads((ROOT / relative).read_text(encoding="utf-8"))


def pytest_passed(path: Path) -> int:
    text = path.read_text(encoding="utf-8", errors="replace")
    match = re.search(r"(\d+) passed", text)
    if not match:
        raise SystemExit(f"未能从 {path} 解析 passed 数")
    return int(match.group(1))


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--pytest-log", type=Path, default=ROOT / "evidence/pytest.log")
    args = parser.parse_args()

    rules = load_json("data/lead-rules.json")
    examples = load_json("data/examples.json")["examples"]
    doc = (ROOT / "docs/lead-assignment-rules.md").read_text(encoding="utf-8")
    chapter = doc.split("## 2. ", 1)[1].split("## 3. ", 1)[0]
    blocks = re.findall(r"```python\n(.*?)```", chapter, re.S)
    workbook = load_workbook(ROOT / "templates/assignment-rules.xlsx", data_only=False)
    sheet = workbook["配置模板"]
    header = [cell.value for cell in sheet[1]]
    mode_count = len(rules["template"]["dropdowns"]["分配方式"])
    status_count = len(rules["template"]["dropdowns"]["状态"])
    owners_ok = sum(
        1
        for item in examples
        if not item["expected_owner"] or re.fullmatch(r"业务员 [A-D]", item["expected_owner"])
    )
    companies_ok = sum(1 for item in examples if item["company"].startswith("某"))
    tags = [set(item["tags"]) for item in examples]

    rows = [
        ("AC1", "分配方式章节数", "4", str(len(rules["modes"])), "docs/lead-assignment-rules.md"),
        ("AC1", "来源默认映射行数", "5", str(len(rules["mapping"])), "docs/lead-assignment-rules.md"),
        ("AC1", "分配方式伪代码段数", "4", str(len(blocks)), "docs/lead-assignment-rules.md"),
        ("AC2", "示例总数", "10", str(len(examples)), "docs/examples.md"),
        ("AC2", "撞单覆盖数", ">=1", str(sum("撞单" in item for item in tags)), "docs/examples.md"),
        ("AC2", "请假跳过覆盖数", ">=1", str(sum("请假跳过" in item for item in tags)), "docs/examples.md"),
        ("AC2", "私海已满跳过覆盖数", ">=1", str(sum("私海已满跳过" in item for item in tags)), "docs/examples.md"),
        ("AC2", "负载相同覆盖数", ">=1", str(sum("负载相同" in item for item in tags)), "docs/examples.md"),
        ("AC3", "配置模板列数", "7", str(len(header)), "templates/assignment-rules.xlsx"),
        ("AC3", "工作表数", "2", str(len(workbook.sheetnames)), "templates/assignment-rules.xlsx"),
        ("AC3", "下拉项数（方式+状态）", "4+2", f"{mode_count}+{status_count}", "templates/assignment-rules.xlsx"),
        ("AC4", "业务员代号合规数", "10/10", f"{owners_ok}/{len(examples)}", "docs/examples.md"),
        ("AC4", "企业虚构名合规数", "10/10", f"{companies_ok}/{len(examples)}", "docs/examples.md"),
        ("验证", "pytest 通过数", ">=20", str(pytest_passed(args.pytest_log)), "evidence/pytest.log"),
    ]
    assert all(len(row) == 5 for row in rows)
    assert len(header) == 7 and len(workbook.sheetnames) == 2
    assert mode_count == 4 and status_count == 2
    assert all(sum(case in item for item in tags) >= 1 for case in REQUIRED)

    lines = ["| AC | 状态项 | 期望值 | 实测值 | 证据文件 |", "| --- | --- | --- | --- | --- |"]
    lines.extend("| " + " | ".join(row) + " |" for row in rows)
    target = ROOT / "docs/checks/ac-states.log"
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_text("\n".join(lines) + "\n", encoding="utf-8", newline="\n")
    print("\n".join(lines))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
