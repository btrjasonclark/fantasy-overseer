"""Thin wrapper around espn_api for pulling all 10 leagues' data."""

from espn_api.football import League


def load_leagues(config):
    """Connect to every league in the config. Returns list of (league_cfg, League) tuples.

    Leagues that fail to load (bad ID, bad auth) are skipped with a warning
    printed to stderr so one typo doesn't kill the whole run.
    """
    season = config["season"]
    default_swid = config.get("swid") or None
    default_espn_s2 = config.get("espn_s2") or None

    loaded = []
    for league_cfg in config["leagues"]:
        swid = league_cfg.get("swid") or default_swid
        espn_s2 = league_cfg.get("espn_s2") or default_espn_s2
        try:
            league = League(
                league_id=int(league_cfg["league_id"]),
                year=int(season),
                espn_s2=espn_s2,
                swid=swid,
            )
            loaded.append((league_cfg, league))
        except Exception as exc:  # noqa: BLE001 - report and keep going
            print(f"  [!] Could not load '{league_cfg.get('name', league_cfg['league_id'])}': {exc}")
    return loaded


def bench_points(box_team_lineup):
    """Sum of points scored by players parked on the bench (slot BE/IR)."""
    return round(sum(p.points for p in box_team_lineup if p.slot_position in ("BE", "IR")), 2)


def starter_points(box_team_lineup):
    return round(sum(p.points for p in box_team_lineup if p.slot_position not in ("BE", "IR")), 2)
