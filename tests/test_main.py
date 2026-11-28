import sys
from datetime import date
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "sample_data"))

import main  # noqa: E402
from generate_sample import build  # noqa: E402


@pytest.mark.parametrize(
    "d, expected",
    [
        (date(2026, 4, 1), "2026_27"),
        (date(2026, 11, 15), "2026_27"),
        (date(2027, 3, 31), "2026_27"),
        (date(2099, 12, 1), "2099_00"),
    ],
)
def test_fy_label(d, expected):
    assert main.fy_label(d) == expected


def test_find_col_is_case_and_space_insensitive():
    assert main.find_col(["Product", " Stock Bal ", None], "stock bal") == 1


def test_find_col_missing_raises():
    with pytest.raises(ValueError, match="not found"):
        main.find_col(["a", "b"], "c")


def test_find_low_items_filters_and_sorts():
    items = [
        ("ok", 1000, 200, 300),        # above both -> not low
        ("below_avg", 150, 200, 100),  # <= average
        ("below_th", 250, 100, 300),   # <= threshold
        ("equal", 200, 200, 50),       # boundary counts as low
    ]
    names = [i[0] for i in main.find_low_items(items)]
    assert names == ["below_th", "equal", "below_avg"]


def test_build_html_escapes_names():
    html = main.build_html([("<b>x</b>", 1, 2.0, 3)], [])
    assert "&lt;b&gt;x&lt;/b&gt;" in html


def test_build_outputs_when_nothing_low():
    assert "All's good" in main.build_html([], [])
    assert "All's good" in main.build_plain_text([], ["p1"])


def test_read_sample_workbook(tmp_path):
    path = build(tmp_path / "sample.xlsx")
    details, problems = main.read_stock(path)
    assert len(details) == 20
    assert len(problems) == 2
    assert any("stock balance is 'TBC'" in p for p in problems)
