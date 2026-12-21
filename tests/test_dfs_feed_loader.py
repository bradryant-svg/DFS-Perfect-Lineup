import pandas as pd
import pytest

import dfs_feed_loader
from dfs_feed_loader import (
    find_feed_file, frequency_return, load_dfs_feed, position_weakness_l20,
)


def games(player="Star", team="BOS", opps=("NYK", "MIA", "CHI"), pos="PG",
          salary=5000, pts=30.0):
    return pd.DataFrame({
        "DATE": pd.date_range("2026-01-01", periods=len(opps)),
        "PLAYER": player, "TEAM": team, "OPP": opps,
        "DK_POS": pos, "DK_SAL": salary, "DK_FPTS": pts,
    })


def test_vs_is_tonights_opponent_for_home_and_away_teams():
    df = pd.concat([games("Away Guy", "BOS"), games("Home Guy", "MIL"),
                    games("Idle Guy", "UTA")])
    freq = frequency_return(df, matchups=[{"away": "BOS", "home": "MIL"}])
    vs = freq.set_index("Player")["vs"].to_dict()
    assert vs == {"Away Guy": "MIL", "Home Guy": "BOS", "Idle Guy": "—"}


def test_vs_is_blank_without_matchups():
    assert frequency_return(games())["vs"].tolist() == ["—"]


def test_multi_position_player_counts_half_at_each_position():
    df = pd.concat([
        games("Forward", opps=["NYK"], pos="PF", pts=20.0),
        games("Tweener", opps=["NYK"], pos="PF/C", pts=50.0),
        games("Center", opps=["NYK"], pos="C", pts=35.0),
    ])
    row = position_weakness_l20(df).iloc[0]
    assert row["PF"] == 30.0   # (20 + 50/2) / 1.5
    assert row["C"] == 40.0    # (35 + 50/2) / 1.5


def test_single_position_averages_are_plain_means():
    df = pd.concat([games("A", opps=["NYK"], pts=10.0), games("B", opps=["NYK"], pts=30.0)])
    assert position_weakness_l20(df).iloc[0]["PG"] == 20.0


def write_feed(path, sheets):
    header = ["DATE", "PLAYER", "OWN\nTEAM", "OPPONENT\nTEAM", "DRAFTKINGS"]
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        for name, player in sheets.items():
            rows = [["group"] * 5, header, ["note"] * 5,
                    ["2026-01-01", player, "Boston", "Miami", "PG"]]
            pd.DataFrame(rows).to_excel(writer, sheet_name=name, header=False, index=False)


@pytest.mark.parametrize("sheets, expected", [
    ({"NBA-2026-27-DFS": "First", "METADATA": "Other"}, "First"),
    ({"METADATA": "Other", "NBA-2025-26-DFS": "Named"}, "Named"),
])
def test_feed_sheet_falls_back_to_first(tmp_path, sheets, expected):
    path = tmp_path / "feed.xlsx"
    write_feed(path, sheets)
    df = load_dfs_feed(str(path))
    assert df["PLAYER"].tolist() == [expected]
    assert df["TEAM"].tolist() == ["BOS"]


@pytest.mark.parametrize("name", [
    "03-17-2026-nba-season-dfs-feed.xlsx",
    "03-17-2026-NBA-Season-DFS-Feed.XLSX",
])
def test_find_feed_file_ignores_case(tmp_path, monkeypatch, name):
    monkeypatch.setattr(dfs_feed_loader, "BASE_DIR", tmp_path)
    for f in (name, "zzz.xlsx", "SAMPLE.xlsx"):
        (tmp_path / f).touch()
    assert find_feed_file().name == name


def test_find_feed_file_never_returns_the_sample(tmp_path, monkeypatch):
    monkeypatch.setattr(dfs_feed_loader, "BASE_DIR", tmp_path)
    (tmp_path / "SAMPLE.xlsx").touch()
    assert find_feed_file() is None
