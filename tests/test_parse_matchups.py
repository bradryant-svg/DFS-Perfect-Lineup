import pytest

from generate_report import parse_matchups


@pytest.mark.parametrize("text, time, spread, spread_pts, ou", [
    ("BOS@MIL 7:30PM -5.5 O/U:228", "7:30PM", "-5.5", "-5.5", "228"),
    ("BOS@MIL -5.5 O/U:228", "TBD", "-5.5", "-5.5", "228"),
    ("BOS@MIL O/U:228", "TBD", "—", "5", "228"),
    ("BOS@MIL 7:30PM O/U:228", "7:30PM", "—", "5", "228"),
    ("BOS@MIL 10PM +3", "10PM", "+3", "3", "225"),
    ("BOS@MIL", "TBD", "—", "5", "225"),
    ("MIA@CHA 7:00PM CHA-3.5 O/U:233.5", "7:00PM", "CHA-3.5", "-3.5", "233.5"),
    ("det @ was 7:00 pm det -15 o/u 232", "7:00 PM", "DET -15", "-15", "232"),
    ("BOS@MIL 7:30PM ET pk O/U:228", "7:30PM ET", "PK", "0", "228"),
    ("BOS@MIL 7:30PM 5.5 228", "7:30PM", "5.5", "5.5", "228"),
])
def test_fields_are_recognised_by_format(text, time, spread, spread_pts, ou):
    [m] = parse_matchups(text)
    assert (m["time"], m["spread"], m["spread_pts"], m["ou"]) == (time, spread, spread_pts, ou)
    float(m["spread_pts"]), float(m["ou"])   # the report builders need numbers


def test_multiple_games_and_junk():
    games = parse_matchups("BOS@MIL -5.5 O/U:228, nonsense, LAL@GSW 10PM +3 O/U:225")
    assert [(m["away"], m["home"]) for m in games] == [("BOS", "MIL"), ("LAL", "GSW")]
