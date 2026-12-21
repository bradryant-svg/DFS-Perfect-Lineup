from itertools import combinations

import pandas as pd

from generate_pdf import MAX_SHARED_PLAYERS, SALARY_CAP, build_lineups


def pool(per_position):
    rows = [
        {"Player": f"{pos}{i}", "Tm": "BOS", "vs": "MIL", "Pos": pos,
         "Salary": "$5,000", "L20 Avg": 30.0, "_6x_pct": 1 - i / 100}
        for pos in ("PG", "SG", "SF", "PF", "C") for i in range(per_position)
    ]
    return pd.DataFrame(rows)


def names(lineup):
    return {s["player"] for s in lineup}


def test_lineups_overlap_up_to_the_limit():
    lineups = build_lineups(pool(10))
    assert len(lineups) == 3
    for a, b in combinations(lineups, 2):
        assert len(names(a) & names(b)) == MAX_SHARED_PLAYERS
    for lineup in lineups:
        assert len(names(lineup)) == 8
        assert sum(s["salary"] for s in lineup) <= SALARY_CAP


def test_later_lineups_keep_the_best_plays_whatever_slot_they_fill():
    players = pool(10)
    players.loc[players["Player"] == "C0", "_6x_pct"] = 2.0
    for lineup in build_lineups(players):
        assert "C0" in names(lineup)


def test_zero_overlap_can_be_requested():
    a, b = build_lineups(pool(10), count=2, max_shared=0)
    assert not names(a) & names(b)


def test_small_slate_relaxes_limit_instead_of_leaving_holes():
    for lineup in build_lineups(pool(2)):
        assert "—" not in names(lineup)
        assert len(names(lineup)) == 8
