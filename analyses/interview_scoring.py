"""面談報表專用矩陣。NA 暫計分不改變來源分析的風險分級。"""
from __future__ import annotations

from dataclasses import dataclass

from core.utils import normalize_text

WORKLOAD_POINTS = {"低負荷": 0, "中負荷": 1, "高負荷": 2}
CARDIO_POINTS = {"低度": 0, "中度": 1, "高度": 2, "極高": 2}
MISSING_RISK = {"", "未檢", "NA", "N/A", "#N/A"}
RECOMMENDATIONS = ("不需面談", "不需面談", "建議面談", "需要面談", "需要面談")
MEASURES = (
    "不需處理，可從事一般工作。",
    "建議改變生活型態，注意工時的調整，至少每年追蹤一次。",
    "建議改變生活型態，考慮醫療協助，調整工作型態，至少每半年追蹤一次。",
    "建議尋求醫療協助及改變生活型態，需工作限制，至少每3個月追蹤一次。",
    "建議尋求醫療協助及改變生活型態，需工作限制，至少每1至3個月追蹤一次。",
)


@dataclass(frozen=True)
class InterviewResult:
    workload: str | None
    cardio: str
    cardio_points: int | None = None
    provisional_zero: bool = False
    level: int | None = None

    @property
    def recommendation(self) -> str | None:
        return None if self.level is None else RECOMMENDATIONS[self.level]

    @property
    def measure(self) -> str | None:
        return None if self.level is None else MEASURES[self.level]

    def as_cells(self) -> tuple[str | None, ...]:
        level = str(self.level) if self.level is not None else None
        return self.workload, self.cardio, level, self.recommendation, self.measure


def evaluate_interview(workload: str | None, cardio: str | None, *, matched: bool) -> InterviewResult:
    """Keep the original F label separate from the points actually used in G."""
    risk = normalize_text(cardio)
    if risk.upper() in MISSING_RISK:
        risk = "NA"
    load = normalize_text(workload)
    if not matched or load not in WORKLOAD_POINTS:
        return InterviewResult(None, risk)
    provisional = risk == "NA"
    points = 0 if provisional else CARDIO_POINTS.get(risk)
    if points is None:
        return InterviewResult(load, risk)
    return InterviewResult(load, risk, points, provisional, WORKLOAD_POINTS[load] + points)
