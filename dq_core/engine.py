import re
from typing import Any, Dict, List, Optional

import pandas as pd


def humanize_pct(x: float) -> str:
    return f"{x:.2f}%"


def safe_filename(s: str) -> str:
    return "".join([c if c.isalnum() or c in " ._-" else "_" for c in s])


class DQEngine:
    @staticmethod
    def completeness(series: pd.Series) -> float:
        total = len(series)
        filled = series.dropna().astype(str).replace('', pd.NA).dropna().shape[0]
        if total == 0:
            return 0.0
        return (filled / total) * 100

    @staticmethod
    def uniqueness(series: pd.Series) -> float:
        total = len(series)
        if total == 0:
            return 0.0
        unique_count = (
            series.dropna().astype(str).replace('', pd.NA).dropna().nunique()
        )
        return (unique_count / total) * 100

    @staticmethod
    def validity(series: pd.Series, rule: Optional[Dict[str, Any]]) -> float:
        """
        rule: dict with keys: type ('regex' or 'list') and value (pattern or list)
        """
        total = len(series)
        if total == 0:
            return 0.0
        s = series.fillna("").astype(str)
        valid = 0
        if rule is None:
            return 0.0
        if rule.get("type") == "regex":
            pattern = rule.get("value")
            try:
                prog = re.compile(pattern)
            except Exception:
                return 0.0
            for v in s:
                if v == "":
                    # treat empty as invalid for validity metric
                    continue
                if prog.fullmatch(v):
                    valid += 1
        elif rule.get("type") == "list":
            allowed = set([str(x).strip() for x in rule.get("value", [])])
            for v in s:
                if v == "":
                    continue
                if str(v).strip() in allowed:
                    valid += 1
        else:
            return 0.0
        return (valid / total) * 100
