import pandas as pd
import pytest

from dq_core.engine import DQEngine


def test_completeness_basic():
    s = pd.Series(["a", None, "", "b"])  # '' dianggap kosong
    # total=4, filled only 'a','b' => 2/4 = 50%
    assert DQEngine.completeness(s) == pytest.approx(50.0)


def test_completeness_empty_series():
    s = pd.Series([], dtype=object)
    assert DQEngine.completeness(s) == 0.0


def test_uniqueness_mixed():
    s = pd.Series(["x", "x", None, "", "y"])  # unique non-empty values: x,y (2)
    # total=5 => 2/5 = 40%
    assert DQEngine.uniqueness(s) == pytest.approx(40.0)


def test_uniqueness_empty_series():
    s = pd.Series([], dtype=object)
    assert DQEngine.uniqueness(s) == 0.0


def test_validity_regex():
    s = pd.Series(["123", "abc", "", None, "456"])  # '' & None invalid by design
    rule = {"type": "regex", "value": r"\d+"}
    # valid: '123','456' => 2/5 = 40%
    assert DQEngine.validity(s, rule) == pytest.approx(40.0)


def test_validity_list():
    s = pd.Series(["A", "B", "", None, "C"])  # '' & None invalid
    rule = {"type": "list", "value": ["A", "C"]}
    # valid: 'A','C' => 2/5 = 40%
    assert DQEngine.validity(s, rule) == pytest.approx(40.0)


def test_validity_no_rule():
    s = pd.Series(["A", "B"])  # rule None => 0
    assert DQEngine.validity(s, None) == 0.0
