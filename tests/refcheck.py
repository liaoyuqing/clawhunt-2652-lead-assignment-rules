"""文档示例的参考判定器。

只服务于交付物的自洽校验：校验 docs/examples.md、examples/*.csv 与
data/examples.json 三处数字是否按同一套规则算得，不是生产环境的分配算法实现。
"""
from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta

PRIVATE_CAP = 20
COLLISION_DAYS = 30
RESPONSE_HOURS = 2
WORK_START_HOUR = 9
WORK_END_HOUR = 18
DATETIME_FMT = "%Y-%m-%d %H:%M"
MODE_NAMES = ["轮询", "分组轮询", "按负载", "指定分配"]


def parse_dt(value: str | datetime) -> datetime:
    if isinstance(value, datetime):
        return value
    text = value.strip()
    for fmt in (DATETIME_FMT, "%Y-%m-%d"):
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            continue
    raise ValueError(f"时间格式无法识别：{value!r}")


def in_workhours(value: str | datetime) -> bool:
    dt = parse_dt(value)
    return dt.weekday() < 5 and WORK_START_HOUR <= dt.hour < WORK_END_HOUR


def next_assign_time(value: str | datetime) -> str:
    """工作时间外的线索：次日 09:00，遇周六日顺延到周一 09:00。"""
    dt = parse_dt(value)
    day = dt.date() + timedelta(days=1)
    while day.weekday() >= 5:
        day += timedelta(days=1)
    return f"{day.isoformat()} 09:00"


def response_deadline(assigned_at: str | datetime) -> datetime:
    return parse_dt(assigned_at) + timedelta(hours=RESPONSE_HOURS)


def has_collision(existing_date: str, new_date: str, window_days: int = COLLISION_DAYS) -> bool:
    """同一判定键在 <= window_days 个自然日内再次进入算撞单；第 30 天算，第 31 天不算。"""
    old = parse_dt(existing_date).date()
    new = parse_dt(new_date).date()
    delta = (new - old).days
    return 0 <= delta <= window_days


def normalize_company_name(name: str) -> str:
    """缺失统一社会信用代码时的企业名规范化：去括号内容、去空白、全角转半角、小写。"""
    text = unicodedata.normalize("NFKC", name).lower()
    text = re.sub(r"[（(][^）)]*[）)]", "", text)
    text = re.sub(r"\s+", "", text)
    for ch in ("·", "・", "—", "_", "-"):
        text = text.replace(ch, "")
    return text


def collision_keys(uscc: str | None, company: str) -> tuple[str, str]:
    """优先统一社会信用代码，缺失时回退规范化企业名。"""
    if uscc and uscc.strip():
        return ("uscc", uscc.strip().upper())
    return ("name", normalize_company_name(company))


@dataclass(frozen=True)
class Staff:
    code: str
    load: int = 0
    leave: bool = False
    full: bool = False
    last: str | None = None
    employee_no: str = ""

    @property
    def available(self) -> bool:
        return (not self.leave) and (not self.full) and self.load < PRIVATE_CAP

    def skip_reasons(self) -> list[str]:
        reasons: list[str] = []
        if self.leave:
            reasons.append("请假")
        if self.full or self.load >= PRIVATE_CAP:
            reasons.append("私海已满")
        return reasons


@dataclass
class Decision:
    mode: str
    owner: str | None
    action: str
    assign_at: str | None = None
    skipped: list[str] = field(default_factory=list)
    notify: str | None = None


def _staff(example: dict) -> list[Staff]:
    return [
        Staff(
            code=item["code"],
            load=item.get("load", 0),
            leave=item.get("leave", False),
            full=item.get("full", False),
            last=item.get("last"),
            employee_no=item.get("employee_no", ""),
        )
        for item in example["staff"]
    ]


def round_robin(staff: list[Staff], order: list[str], cursor_last: str | None) -> tuple[str | None, list[str]]:
    codes = [s.code for s in staff]
    sequence = [code for code in order if code in codes]
    if not sequence:
        return None, []
    start = sequence.index(cursor_last) if cursor_last in sequence else -1
    skipped: list[str] = []
    for step in range(1, len(sequence) + 1):
        code = sequence[(start + step) % len(sequence)]
        candidate = next(s for s in staff if s.code == code)
        reasons = candidate.skip_reasons()
        if reasons:
            skipped.extend(f"{code}:{reason}" for reason in reasons)
            continue
        return f"业务员 {code}", skipped
    return None, skipped


def load_balance(staff: list[Staff]) -> tuple[str | None, list[str]]:
    skipped = [f"{s.code}:{reason}" for s in staff for reason in s.skip_reasons()]
    candidates = [s for s in staff if s.available]
    if not candidates:
        return None, skipped
    candidates.sort(key=lambda s: (s.load, s.last or "", s.employee_no))
    return f"业务员 {candidates[0].code}", skipped


def decide(example: dict, rules: dict) -> Decision:
    """按 lead-rules.json 的映射与 examples.json 的现场数据复算一例。"""
    received = parse_dt(example["received_at"])
    staff = _staff(example)
    mapping = {row["source"]: row["mode"] for row in rules["mapping"]}
    default_mode = mapping[example["source"]]

    if example.get("collision"):
        return Decision("不分配", None, "reject_duplicate", notify=example["collision"]["existing_owner"])

    if not in_workhours(received):
        return Decision("待分配队列", None, "queue", assign_at=next_assign_time(received))

    if example.get("override_owner"):
        return Decision("指定分配", example["override_owner"], "assign")

    if example["source"] == "转介绍":
        member = example["referral_member"]
        owner = "业务员 " + rules["referral_map"][member]
        return Decision("指定分配", owner, "assign")

    if example["source"] == "电话进线":
        return Decision("指定分配", example["duty"], "assign")

    if example["source"] == "地推":
        if example.get("recorder_left"):
            owner, skipped = load_balance(staff)
            return Decision("按负载", owner, "assign", skipped=skipped)
        return Decision("指定分配", example["recorder"], "assign")

    if default_mode == "按负载":
        owner, skipped = load_balance(staff)
        return Decision("按负载", owner, "assign", skipped=skipped)

    owner, skipped = round_robin(staff, rules["staff_order"], example.get("cursor_last"))
    return Decision(default_mode, owner, "assign" if owner else "queue", skipped=skipped)


def assign_summary(example: dict, rules: dict) -> dict:
    """返回用于示例表/CSV 的紧凑结果。"""
    decision = decide(example, rules)
    return {
        "mode": decision.mode,
        "owner": decision.owner,
        "action": decision.action,
        "assign_at": decision.assign_at,
        "skipped": decision.skipped,
        "notify": decision.notify,
    }