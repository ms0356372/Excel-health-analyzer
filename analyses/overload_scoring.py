"""過負荷問卷、月加班工時與四項分級。"""
from __future__ import annotations

import math
import re
from dataclasses import dataclass
from typing import Mapping, Sequence

from core.excel_reader import UNCACHED_FORMULA
from core.utils import is_blank, normalize_text

PERSONAL_QUESTIONS = (
    "你常覺得疲勞嗎", "你常覺得身體上體力透支嗎", "你常覺得情緒上心力交瘁嗎",
    "我快要撐不下去了", "你常覺得精疲力竭嗎", "你常常覺得虛弱，好像快要生病了嗎",
)
WORK_QUESTIONS = (
    "你的工作會令人情緒上心力交瘁嗎", "你的工作會讓你覺得快要累垮了嗎",
    "你的工作會讓你覺得挫折嗎", "工作一整天之後，你覺得精疲力竭嗎",
    "上班之前只要想到又要工作一整天，你就覺得沒力嗎", "上班時你會覺得每一刻都很難熬嗎",
    "不工作的時候，你有足夠的精力陪朋友或家人嗎",
)
PATTERN_QUESTIONS = (
    "不規則的工作", "經常出差的工作", "異常溫度環境",
    "噪音場所", "有時差性的工作", "伴隨精神緊張的工作",
)
QUESTIONS = PERSONAL_QUESTIONS + WORK_QUESTIONS + PATTERN_QUESTIONS
FREQUENCY = {"總是": 100, "常常": 75, "有時候": 50, "不常": 25, "從未或幾乎從未": 0}
SEVERITY = {"很嚴重": 100, "嚴重": 75, "有一些": 50, "輕微": 25, "非常輕微": 0}
REVERSE = {answer: 100 - score for answer, score in FREQUENCY.items()}
PATTERN = {"是": 1, "否": 0}
SCORE_MAPS = (FREQUENCY,) * 6 + (SEVERITY,) * 3 + (FREQUENCY,) * 3 + (REVERSE,) + (PATTERN,) * 6

FATIGUE_LABELS = ("輕微", "中度", "嚴重")
LOAD_LABELS = ("低負荷", "中負荷", "高負荷")


@dataclass(frozen=True)
class Questionnaire:
    personal: int | None
    work: int | None
    patterns: int | None
    status: str
    # Source field and reason only. Never include the answer in a log.
    issues: tuple[tuple[str, str], ...]


def _total(scores: Sequence[int | None]) -> int | None:
    total = 0
    for score in scores:
        if score is None:
            return None
        total += score
    return total


def score_questionnaire(row: Mapping[str, object]) -> Questionnaire:
    if all(question in row and is_blank(row[question]) for question in QUESTIONS):
        return Questionnaire(None, None, None, "未填答", ())

    scores = []
    issues = []
    for question, table in zip(QUESTIONS, SCORE_MAPS, strict=True):
        answer = row.get(question)
        score = table.get(normalize_text(answer))
        scores.append(score)
        if score is None and question in row:
            if answer is UNCACHED_FORMULA:
                reason = "公式無可用快取"
            else:
                reason = "缺答" if is_blank(answer) else "答案無法辨識"
            issues.append((question, reason))

    personal = _total(scores[:6])
    work = _total(scores[6:13])
    return Questionnaire(
        None if personal is None else personal // 6,
        None if work is None else work // 7,
        _total(scores[13:]),
        "已完成" if None not in scores else "資料不完整",
        tuple(issues),
    )


@dataclass(frozen=True)
class Overtime:
    hours: float | int | None
    source: str
    reason: str = ""


_HOURS = re.compile(
    r"([+-]?(?:(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?)"
    r"\s*(?:小時|h|hrs?|hours?)?", re.IGNORECASE,
)


def parse_overtime(value: object) -> Overtime:
    """Parse one cell from a confirmed monthly overtime column."""
    if value is UNCACHED_FORMULA:
        return Overtime(None, "工時異常", "公式無可用快取")
    if is_blank(value):
        return Overtime(0, "空白補 0")
    text = normalize_text(value)
    if text.startswith("#"):
        return Overtime(None, "工時異常", "Excel 錯誤")
    match = _HOURS.fullmatch(text)
    if not match:
        return Overtime(None, "工時異常", "無法辨識為單一小時數")
    hours = float(match[1].replace(",", ""))
    if not math.isfinite(hours):
        return Overtime(None, "工時異常", "工時不是有限數值")
    if hours < 0:
        return Overtime(None, "工時異常", "工時為負數")
    return Overtime(hours, "原稿工時")


def _level(value: float | None, lower: int, upper: int) -> int | None:
    if value is None:
        return None
    return 0 if value < lower else 1 if value <= upper else 2


def classify(
    personal: int | None, work: int | None, patterns: int | None, hours: float | None,
) -> tuple[str | None, str | None, str | None, str | None, str | None]:
    """Return AD, AF, AH, AI and AJ. Only compare numeric severity ranks."""
    p, w = _level(personal, 50, 70), _level(work, 45, 60)
    pattern, overtime = _level(patterns, 2, 3), _level(hours, 45, 80)
    overall = None
    if p is not None and w is not None and pattern is not None and overtime is not None:
        overall = LOAD_LABELS[max(p, w, pattern, overtime)]
    return (
        None if p is None else FATIGUE_LABELS[p],
        None if w is None else FATIGUE_LABELS[w],
        None if pattern is None else LOAD_LABELS[pattern],
        None if overtime is None else LOAD_LABELS[overtime],
        overall,
    )
