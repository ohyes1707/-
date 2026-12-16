from datetime import date
import importlib.util
from pathlib import Path

SOURCE = Path(__file__).with_name('WEHAGO_카드매입변환기.py')
spec = importlib.util.spec_from_file_location('wehago_v4', SOURCE)
app = importlib.util.module_from_spec(spec)
spec.loader.exec_module(app)

def test_split_interval_has_no_gap_or_overlap():
    halves = app.split_inclusive(date(2026, 11, 1), date(2026, 11, 30))
    assert halves == ((date(2026, 11, 1), date(2026, 11, 15)),
                      (date(2026, 11, 16), date(2026, 11, 30)))

def test_recursive_partition_stays_under_1000():
    segments = app.adaptive_partition(
        date(2026, 11, 1), date(2026, 11, 30),
        lambda start, end: ((end - start).days + 1) * 100,
        limit=999,
    )
    assert sum(item[2] for item in segments) == 3000
    assert all(item[2] <= 999 for item in segments)
    assert segments[0][0] == date(2026, 11, 1)
    assert segments[-1][1] == date(2026, 11, 30)
    for left, right in zip(segments, segments[1:]):
        assert (left[1] - right[0]).days == -1

def test_single_day_over_limit_is_rejected():
    try:
        app.adaptive_partition(date(2026, 11, 1), date(2026, 11, 1), lambda _a, _b: 1000)
    except ValueError as exc:
        assert '하루 데이터' in str(exc)
    else:
        raise AssertionError('A single day above the limit must require a manual large-data flow.')