"""交付物自洽校验：文档、示例、CSV、Excel 模板与参考判定器逐条对齐。

运行顺序（README 同）：
    python scripts/build_assets.py
    python -m pytest tests -q
"""
from __future__ import annotations

import csv
import json
import re
import sys
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tests"))
sys.path.insert(0, str(ROOT / "scripts"))

import build_assets  # noqa: E402
import refcheck  # noqa: E402

MODES = ["轮询", "分组轮询", "按负载", "指定分配"]
SOURCES = ["官网申请", "活动收集", "转介绍", "电话进线", "地推"]
CSV_HEADER = [
    "example_id", "source", "loadA", "loadB", "lastA", "lastB",
    "leaveC", "expected_mode", "expected_owner", "reason",
]


def load_json(relative: str) -> dict:
    return json.loads((ROOT / relative).read_text(encoding="utf-8"))


def rules() -> dict:
    return load_json("data/lead-rules.json")


def examples() -> list[dict]:
    return load_json("data/examples.json")["examples"]


def read(relative: str) -> str:
    return (ROOT / relative).read_text(encoding="utf-8")


def rule_doc() -> str:
    return read("docs/lead-assignment-rules.md")


def example_rows() -> list[list[str]]:
    rows: list[list[str]] = []
    for line in read("docs/examples.md").splitlines():
        if re.match(r"^\|\s*E\d{2}\s*\|", line):
            rows.append([cell.strip() for cell in line.strip().strip("|").split("|")])
    return rows


def csv_rows() -> list[dict]:
    with (ROOT / "examples/lead-assignment-examples.csv").open(
        encoding="utf-8-sig", newline=""
    ) as handle:
        return list(csv.DictReader(handle))


# ---------------------------------------------------------------- AC1 方式与映射

def test_four_modes() -> None:
    doc = rule_doc()
    assert [item["name"] for item in rules()["modes"]] == MODES
    for index, name in enumerate(MODES, start=1):
        assert f"### 2.{index} {name}" in doc, f"缺少第 {index} 种方式的章节"


def test_four_pseudocode() -> None:
    chapter = rule_doc().split("## 2. ", 1)[1].split("## 3. ", 1)[0]
    blocks = re.findall(r"```python\n(.*?)```", chapter, re.S)
    assert len(blocks) == 4, "四种分配方式应各有一段伪代码"
    for block in blocks:
        assert "def " in block and "return " in block


def test_mapping_five_rows() -> None:
    mapping = rules()["mapping"]
    assert len(mapping) == 5
    assert [row["source"] for row in mapping] == SOURCES
    assert {row["mode"] for row in mapping} <= set(MODES)

    doc = rule_doc()
    section = doc.split("<!-- AUTO:mapping:start -->")[1].split("<!-- AUTO:mapping:end -->")[0]
    table = [line for line in section.splitlines() if line.startswith("|")]
    rows = [[cell.strip() for cell in line.strip().strip("|").split("|")] for line in table[2:]]
    assert len(rows) == 5, "映射表应恰有 5 行（5 种来源各 1 行）"
    for row, item in zip(rows, mapping):
        assert row[0] == item["source"]
        assert row[1] == item["mode"]


# ---------------------------------------------------------------- AC2 十个示例

def test_ten_examples() -> None:
    rows = example_rows()
    assert len(rows) == 10
    assert [row[0] for row in rows] == [f"E{index:02d}" for index in range(1, 11)]
    rendered = build_assets.examples_markdown(load_json("data/examples.json"), rules())
    assert rendered == read("docs/examples.md"), "示例表与数据源不一致，请重新生成"


def test_four_required_cases() -> None:
    for case, expected_id in [
        ("撞单", "E08"),
        ("请假跳过", "E01"),
        ("私海已满跳过", "E02"),
        ("负载相同", "E05"),
    ]:
        hits = [example["id"] for example in examples() if case in example["tags"]]
        assert expected_id in hits, f"{case} 应由 {expected_id} 覆盖"
        assert len(hits) >= 1


def test_examples_engine_results() -> None:
    for example in examples():
        decision = refcheck.decide(example, rules())
        assert decision.mode == example["expected_mode"], example["id"]
        assert decision.owner == (example["expected_owner"] or None), example["id"]
        assert decision.action == example["expected_action"], example["id"]
        if example["expected_action"] == "queue":
            assert decision.assign_at == "2026-11-04 09:00", example["id"]


def test_reason_has_numbers() -> None:
    for row in example_rows():
        assert re.search(r"\d", row[6]), f"{row[0]} 的判定依据没有具体数字"
        assert len(row[6]) >= 20, f"{row[0]} 的判定依据过短"


def test_csv_matches_table() -> None:
    rows = csv_rows()
    assert len(rows) == 10
    assert list(rows[0].keys()) == CSV_HEADER
    table = {row[0]: row for row in example_rows()}
    by_id = {example["id"]: example for example in examples()}
    for row in rows:
        cells = table[row["example_id"]]
        assert row["source"] == cells[1].split(" · ")[0]
        assert row["expected_mode"] == cells[3] == by_id[row["example_id"]]["expected_mode"]
        if row["expected_owner"]:
            assert row["expected_owner"] in cells[4]
        else:
            assert not cells[4].startswith("业务员")
        assert row["reason"] == cells[6]


# ---------------------------------------------------------------- 规则边界

def test_collision_rules() -> None:
    assert refcheck.has_collision("2026-10-04", "2026-11-03") is True
    assert refcheck.has_collision("2026-10-03", "2026-11-03") is False
    assert refcheck.has_collision("2026-11-03", "2026-11-03") is True

    assert refcheck.normalize_company_name("某智造（集团）有限公司") == refcheck.normalize_company_name("某智造有限公司")
    assert refcheck.normalize_company_name("某 智造 有限公司") == "某智造有限公司"
    assert refcheck.normalize_company_name("ＡＢＣ科技（上海）有限公司") == "abc科技有限公司"
    assert refcheck.collision_keys(None, "某智造（集团）有限公司") == ("name", "某智造有限公司")
    assert refcheck.collision_keys(" 91330100ma2a1b2c3d ", "某甲") == ("uscc", "91330100MA2A1B2C3D")
    assert refcheck.collision_keys("91330100MA2A1B2C3D", "某甲") != refcheck.collision_keys(None, "某甲")


def test_workhours() -> None:
    assert refcheck.in_workhours("2026-11-03 09:00")
    assert refcheck.in_workhours("2026-11-03 17:59")
    assert not refcheck.in_workhours("2026-11-03 18:00")
    assert not refcheck.in_workhours("2026-11-07 10:00")
    assert not refcheck.in_workhours("2026-11-08 10:00")


def test_next_assign() -> None:
    assert refcheck.next_assign_time("2026-11-03 22:30") == "2026-11-04 09:00"
    assert refcheck.next_assign_time("2026-11-06 19:00") == "2026-11-09 09:00"
    assert refcheck.next_assign_time("2026-11-07 10:00") == "2026-11-09 09:00"


def test_skip_reasons() -> None:
    staff = [
        refcheck.Staff("A", load=20, leave=True, full=True, employee_no="E1001"),
        refcheck.Staff("B", load=2, employee_no="E1002"),
        refcheck.Staff("C", load=4, employee_no="E1003"),
    ]
    owner, skipped = refcheck.round_robin(staff, ["A", "B", "C"], "C")
    assert owner == "业务员 B"
    assert "A:请假" in skipped
    assert "A:私海已满" in skipped


def test_all_unavailable() -> None:
    staff = [
        refcheck.Staff(code, leave=True, employee_no=f"E100{index}")
        for index, code in enumerate("ABC", start=1)
    ]
    owner, skipped = refcheck.round_robin(staff, ["A", "B", "C"], "A")
    assert owner is None
    assert len(skipped) == 3

    example = {
        "source": "活动收集",
        "received_at": "2026-11-03 10:12",
        "staff": [
            {"code": "A", "leave": True, "employee_no": "E1001"},
            {"code": "B", "leave": True, "employee_no": "E1002"},
            {"code": "C", "leave": True, "employee_no": "E1003"},
        ],
    }
    decision = refcheck.decide(example, rules())
    assert decision.action == "queue"
    assert decision.owner is None


def test_tie_breaks() -> None:
    staff = [
        refcheck.Staff(code, load=3, last="2026-11-02 10:00", employee_no=f"E100{index}")
        for index, code in enumerate("ABC", start=1)
    ]
    assert refcheck.load_balance(staff)[0] == "业务员 A"
    staff[0] = refcheck.Staff("A", load=3, last="2026-11-02 10:00", employee_no="E1009")
    assert refcheck.load_balance(staff)[0] == "业务员 B"


def test_deadline_and_notify() -> None:
    assert refcheck.response_deadline("2026-11-03 10:12").strftime("%Y-%m-%d %H:%M") == "2026-11-03 12:12"
    assert refcheck.response_deadline("2026-11-04 09:00").strftime("%Y-%m-%d %H:%M") == "2026-11-04 11:00"
    doc = rule_doc()
    for token in ("站内消息", "企业微信", "2 小时", "不自动改派"):
        assert token in doc, f"缺少约定：{token}"


# ---------------------------------------------------------------- AC3 配置模板

def test_template_seven_columns() -> None:
    workbook = load_workbook(ROOT / "templates/assignment-rules.xlsx", data_only=False)
    assert workbook.sheetnames == ["配置模板", "说明"]
    sheet = workbook["配置模板"]
    assert [cell.value for cell in sheet[1]] == rules()["template"]["columns"]
    assert sheet.max_column == 7
    assert sheet.freeze_panes == "A2"
    rows = [
        [sheet.cell(row=row, column=column).value for column in range(1, 8)]
        for row in range(2, sheet.max_row + 1)
        if sheet.cell(row=row, column=1).value
    ]
    assert len(rows) == len(rules()["template"]["rows"]) == 7
    for row in rows:
        assert all(value not in (None, "") for value in row)


def test_dropdowns() -> None:
    sheet = load_workbook(ROOT / "templates/assignment-rules.xlsx", data_only=False)["配置模板"]
    formulas = [validation.formula1 for validation in sheet.data_validations.dataValidation]
    assert any(all(mode in formula for mode in MODES) for formula in formulas)
    assert any("启用" in formula and "停用" in formula for formula in formulas)


def test_template_formulas() -> None:
    path = ROOT / "templates/assignment-rules.xlsx"
    workbook = load_workbook(path, data_only=False)
    template_sheet = workbook["配置模板"]
    notes = workbook["说明"]
    label_rows = {
        notes.cell(row=row, column=1).value: row
        for row in range(1, notes.max_row + 1)
        if notes.cell(row=row, column=1).value
    }
    refs = {
        label: f"B{label_rows[label]}"
        for label in ("规则总数", "启用规则数", "覆盖来源数")
    }
    for ref in refs.values():
        assert str(notes[ref].value).startswith("="), f"{ref} 应为公式"

    rows = [
        [template_sheet.cell(row=row, column=column).value for column in range(1, 8)]
        for row in range(2, template_sheet.max_row + 1)
        if template_sheet.cell(row=row, column=1).value
    ]
    expected = {
        "规则总数": len(rows),
        "启用规则数": sum(1 for row in rows if row[6] == "启用"),
        "覆盖来源数": len({row[1] for row in rows}),
    }
    assert expected == {"规则总数": 7, "启用规则数": 5, "覆盖来源数": 5}

    cached = load_workbook(path, data_only=True)["说明"]
    for label, ref in refs.items():
        assert int(float(cached[ref].value)) == expected[label], f"{ref} 缓存值不符"


# ---------------------------------------------------------------- AC4 代号与脱敏

def test_examples_anonymous() -> None:
    for example in examples():
        assert example["company"].startswith("某"), example["company"]
        assert len(example["company"]) >= 4, example["company"]
        if example["expected_owner"]:
            assert re.fullmatch(r"业务员 [A-D]", example["expected_owner"]), example["expected_owner"]
        for staff in example["staff"]:
            assert staff["code"] in {"A", "B", "C", "D"}

    doc = read("docs/examples.md")
    assert "客户" not in doc
    spreadsheet = load_workbook(ROOT / "templates/assignment-rules.xlsx", data_only=True)
    for sheet in spreadsheet.worksheets:
        for row in sheet.iter_rows(values_only=True):
            for value in row:
                if isinstance(value, str):
                    assert "客户" not in value


def test_no_pii() -> None:
    texts = [
        rule_doc(),
        read("docs/examples.md"),
        read("examples/lead-assignment-examples.csv"),
        read("data/examples.json"),
    ]
    phone = re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)")
    uscc = re.compile(r"(?<![0-9A-Za-z])[0-9A-HJ-NPQRTUWXY]{18}(?![0-9A-Za-z])")
    for text in texts:
        assert not phone.search(text)
        assert not uscc.search(text)
        for banned in ("占" + "位", "place" + "holder", "TO" + "DO", "local" + "host", "127." + "0.0.1"):
            assert banned not in text, f"出现禁用词 {banned}"
