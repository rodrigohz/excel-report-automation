"""Collects what the cleaner fixed, skipped, or rejected."""

from __future__ import annotations

from collections import Counter
from dataclasses import dataclass, field

import pandas as pd


@dataclass
class QualityEvent:
    source_file: str
    source_row: int | None
    severity: str
    action: str
    detail: str


@dataclass
class QualityLog:
    events: list[QualityEvent] = field(default_factory=list)
    stats: Counter = field(default_factory=Counter)

    def add(
        self,
        source_file: str,
        action: str,
        detail: str,
        *,
        source_row: int | None = None,
        severity: str = "info",
    ) -> None:
        self.events.append(
            QualityEvent(
                source_file=source_file,
                source_row=source_row,
                severity=severity,
                action=action,
                detail=detail,
            )
        )

    def bump(self, key: str, n: int = 1) -> None:
        self.stats[key] += n

    def issues_frame(self) -> pd.DataFrame:
        """Rows a reviewer should look at: rejections, duplicates, and warnings."""
        rows = [
            {
                "File": event.source_file,
                "Row": event.source_row if event.source_row is not None else "",
                "Severity": event.severity,
                "Action": event.action,
                "Detail": event.detail,
            }
            for event in self.events
            if event.severity in {"warning", "error"} or event.action in ISSUE_ACTIONS
        ]
        columns = ["File", "Row", "Severity", "Action", "Detail"]
        if not rows:
            return pd.DataFrame(columns=columns)
        return pd.DataFrame(rows, columns=columns)

    def summary_frame(self) -> pd.DataFrame:
        labels = [
            ("files_read", "Files read"),
            ("rows_read", "Data rows read"),
            ("blank_rows_skipped", "Blank rows skipped"),
            ("dates_normalized", "Dates normalized"),
            ("currency_parsed", "Currency values parsed"),
            ("regions_normalized", "Region names standardized"),
            ("revenue_computed", "Revenue computed from qty × price"),
            ("duplicates_removed", "Duplicate rows removed"),
            ("rows_rejected", "Rows rejected"),
            ("sales_rows_kept", "Sales rows kept"),
            ("expense_rows_kept", "Expense rows kept"),
        ]
        return pd.DataFrame(
            [{"Check": label, "Count": int(self.stats.get(key, 0))} for key, label in labels]
        )


ISSUE_ACTIONS = {
    "rejected",
    "duplicate_removed",
    "header_not_found",
    "unknown_region",
    "missing_optional",
}
