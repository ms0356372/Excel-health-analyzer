from abc import ABC, abstractmethod
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, ClassVar
LogCallback = Callable[[str], None]; ProgressCallback = Callable[[int, int], None]


@dataclass
class AnalysisSummary:
    total: int
    incomplete: int = 0
    general_warnings: int = 0

    @property
    def complete(self) -> int:
        return self.total - self.incomplete

    @property
    def details(self) -> tuple[str, ...]:
        return ()

    def log_to(self, log: LogCallback) -> None:
        log("INFO：分析完成。")
        log(f"INFO：總資料筆數：{self.total}")
        log(f"INFO：完整計算筆數：{self.complete}")
        log(f"INFO：計算不完整筆數：{self.incomplete}")
        log(f"INFO：一般資料警示：{self.general_warnings}")
        for line in self.details:
            log(f"INFO：{line}")


SummaryCallback = Callable[[AnalysisSummary], None]


class BaseAnalysis(ABC):
    key: ClassVar[str]; name: ClassVar[str]; required_templates: ClassVar[tuple[str,...]]
    required_headers: ClassVar[tuple[str,...]]; output_headers: ClassVar[tuple[str,...]]
    @abstractmethod
    def run(
        self, templates: dict[str, str], output_dir: str, log: LogCallback = lambda _: None,
        progress: ProgressCallback = lambda _a, _b: None, *,
        report_summary: SummaryCallback = lambda _: None,
    ) -> Path: ...
