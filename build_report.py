#!/usr/bin/env python3
"""
Fantasy Overseer — pulls all 10 ESPN leagues and builds:
  - output/FantasyOverseer_<season>.xlsx   (full workbook)
  - output/dashboard_data.json             (raw data, for re-use/debugging)
  - output/dashboard.html                  (self-contained dashboard)

Run this weekly (e.g. every Tuesday morning after Monday Night Football)
to refresh everything:

    python3 build_report.py
"""

import json
import sys
from collections import Counter, defaultdict
from datetime import datetime

import yaml
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from espn_client import load_leagues, bench_points, starter_points

CONFIG_PATH = "config.yaml"
OUTPUT_DIR = "output"


# ---------------------------------------------------------------- data pull

def pull_all_data(config):
    loaded = load_leagues(config)
    if not loaded:
        sys.exit("No leagues could be loaded — check config.yaml league_ids and credentials.")

    configured_week = int(config.get("current_week") or 0)
    current_week = configured_week or max(l.current_week for _, l in loaded)
    print(f"Pulling weeks 1-{current_week} across {len(loaded)} leagues...")

    records = []          # one row per team per week
    standings = []        # one row per team, season-to-date

    for league_cfg, league in loaded:
        league_name = league_cfg.get("name") or f"League {league_cfg['league_id']}"
        player_team_cache = {}

        for week in range(1, current_week + 1):
            try:
                boxes = league.box_scores(week, player_team_cache=player_team_cache)
            except Exception as exc:  # noqa: BLE001
                print(f"  [!] {league_name} week {week}: {exc}")
                continue

            for box in boxes:
                for side, opp_side in (("home", "away"), ("away", "home")):
                    team = getattr(box, f"{side}_team")
                    if team is None:
                        continue
                    score = getattr(box, f"{side}_score")
                    lineup = getattr(box, f"{side}_lineup")
                    opp_team = getattr(box, f"{opp_side}_team")
                    opp_score = getattr(box, f"{opp_side}_score")

                    if opp_team is None:
                        result, margin, opp_name = "BYE", None, "BYE"
                    else:
                        opp_name = opp_team.team_name
                        margin = round(score - opp_score, 2)
                        result = "W" if score > opp_score else ("L" if score < opp_score else "T")

                    records.append({
                        "week": week,
                        "league_id": league_cfg["league_id"],
                        "league_name": league_name,
                        "team_id": team.team_id,
                        "team_name": team.team_name,
                        "score": round(score, 2),
                        "opponent": opp_name,
                        "opponent_score": round(opp_score, 2) if opp_team else None,
                        "margin": margin,
                        "result": result,
                        "bench_points": bench_points(lineup),
                        "starter_points": starter_points(lineup),
                        "is_playoff": box.is_playoff,
                    })

        for team in league.teams:
            games = team.wins + team.losses + team.ties
            win_pct = (team.wins + 0.5 * team.ties) / games if games else 0.0
            standings.append({
                "league_id": league_cfg["league_id"],
                "league_name": league_name,
                "team_id": team.team_id,
                "team_name": team.team_name,
                "wins": team.wins,
                "losses": team.losses,
                "ties": team.ties,
                "win_pct": round(win_pct, 4),
                "points_for": round(team.points_for, 2),
                "points_against": round(team.points_against, 2),
            })

    return records, standings, current_week


# ------------------------------------------------------------ power score

def add_power_scores(standings):
    """Combined 0-100 power score: 60% season win% + 40% points-for percentile
    *within the team's own league* (so leagues with different scoring settings
    stay comparable). This is a fun/relative ranking, not an official one."""
    by_league = defaultdict(list)
    for row in standings:
        by_league[row["league_id"]].append(row)

    for rows in by_league.values():
        n = len(rows)
        rows_sorted = sorted(rows, key=lambda r: r["points_for"], reverse=True)
        for rank, row in enumerate(rows_sorted, start=1):
            row["points_percentile"] = (n - rank) / (n - 1) if n > 1 else 1.0

    for row in standings:
        row["power_score"] = round(60 * row["win_pct"] + 40 * row["points_percentile"], 2)

    standings.sort(key=lambda r: r["power_score"], reverse=True)
    for i, row in enumerate(standings, start=1):
        row["overall_rank"] = i
    return standings


# --------------------------------------------------------------- awards

def weekly_awards(records):
    by_week = defaultdict(list)
    for r in records:
        if r["result"] != "BYE":
            by_week[r["week"]].append(r)

    awards = {}
    boss_counts = Counter()
    for week, rows in sorted(by_week.items()):
        top = max(rows, key=lambda r: r["score"])
        bottom = min(rows, key=lambda r: r["score"])
        wins = [r for r in rows if r["result"] == "W"]
        blowout = max(wins, key=lambda r: r["margin"]) if wins else None
        nailbiter = min(wins, key=lambda r: r["margin"]) if wins else None
        bench_leader = max(rows, key=lambda r: r["bench_points"])

        boss_counts[(top["league_id"], top["team_id"], top["team_name"], top["league_name"])] += 1

        awards[week] = {
            "boss_of_the_week": top,
            "kitchen_table_award": bottom,
            "biggest_blowout": blowout,
            "nailbiter": nailbiter,
            "left_on_the_bench": bench_leader,
        }

    boss_leaderboard = [
        {"league_name": k[3], "team_name": k[2], "weekly_high_scores": v}
        for k, v in sorted(boss_counts.items(), key=lambda kv: kv[1], reverse=True)
    ]
    return awards, boss_leaderboard


# -------------------------------------------------------------- bracket

def seed_order(size):
    order = [1, 2]
    while len(order) < size:
        s = len(order) * 2 + 1
        order = [x for seed in order for x in (seed, s - seed)]
    return order


def round_name(num_matchups):
    return {1: "Final", 2: "Semifinals", 4: "Quarterfinals"}.get(num_matchups, f"Round of {num_matchups * 2}")


def build_bracket(standings, records, config):
    bcfg = config.get("bracket", {})
    end_week = int(bcfg.get("regular_season_end_week", 14))
    teams_per_league = int(bcfg.get("teams_per_league", 1))
    seed_by = bcfg.get("seed_by", "power_score")

    max_week_pulled = max((r["week"] for r in records), default=0)
    if max_week_pulled <= end_week:
        return {"status": "not_started", "message": f"Bracket seeds after week {end_week}."}

    by_league = defaultdict(list)
    for row in standings:
        by_league[row["league_id"]].append(row)

    entrants = []
    for rows in by_league.values():
        ranked = sorted(rows, key=lambda r: r[seed_by], reverse=True)
        entrants.extend(ranked[:teams_per_league])
    entrants = sorted(entrants, key=lambda r: r[seed_by], reverse=True)
    for i, e in enumerate(entrants):
        e = dict(e)
        e["seed"] = i + 1
        entrants[i] = e

    n = len(entrants)
    if n < 2:
        return {"status": "not_started", "message": "Not enough entrants configured."}

    bracket_size = 1
    while bracket_size * 2 <= n:
        bracket_size *= 2
    num_playin_games = n - bracket_size

    scores_by_key = {(r["league_id"], r["team_id"], r["week"]): r["score"] for r in records}

    def get_score(entrant, week):
        return scores_by_key.get((entrant["league_id"], entrant["team_id"], week))

    def label(p):
        if p is None:
            return "TBD"
        if isinstance(p, dict) and "placeholder" in p:
            return p["placeholder"]
        return f"({p['seed']}) {p['team_name']} [{p['league_name']}]"

    rounds = []
    week = end_week + 1

    # play-in round
    slots = list(entrants)  # entrants indexed 0..n-1 by seed order
    if num_playin_games > 0:
        playin_pool = slots[-(num_playin_games * 2):]
        bye_pool = slots[: n - num_playin_games * 2]
        matchups = []
        winners_for_next = list(bye_pool)
        for i in range(num_playin_games):
            a = playin_pool[i]
            b = playin_pool[len(playin_pool) - 1 - i]
            sa, sb = get_score(a, week), get_score(b, week)
            winner = None
            if sa is not None and sb is not None:
                winner = a if sa >= sb else b
            matchups.append({"a": a, "b": b, "score_a": sa, "score_b": sb, "winner": winner})
            winners_for_next.append(winner or {"placeholder": f"Winner: {a['team_name']} vs {b['team_name']}"})
        rounds.append({"name": "Play-In", "week": week, "matchups": matchups})
        current_participants = winners_for_next
        week += 1
    else:
        current_participants = slots

    # standard power-of-two rounds
    order = seed_order(bracket_size)
    # map seed number (1..bracket_size) -> participant, in the order entrants/play-in-winners were assembled
    seeded_participants = current_participants[:bracket_size]
    ordered_participants = [seeded_participants[s - 1] for s in order]

    round_participants = ordered_participants
    while len(round_participants) >= 2:
        matchups = []
        next_round = []
        for i in range(0, len(round_participants), 2):
            a, b = round_participants[i], round_participants[i + 1]
            resolvable = isinstance(a, dict) and isinstance(b, dict) and "placeholder" not in a and "placeholder" not in b
            sa = get_score(a, week) if resolvable else None
            sb = get_score(b, week) if resolvable else None
            winner = None
            if sa is not None and sb is not None:
                winner = a if sa >= sb else b
            matchups.append({"a": a, "b": b, "score_a": sa, "score_b": sb, "winner": winner})
            if winner:
                next_round.append(winner)
            else:
                a_name = a.get("team_name") if isinstance(a, dict) and "placeholder" not in a else "TBD"
                b_name = b.get("team_name") if isinstance(b, dict) and "placeholder" not in b else "TBD"
                next_round.append({"placeholder": f"Winner: {a_name} vs {b_name}"})
        rounds.append({"name": round_name(len(matchups)), "week": week, "matchups": matchups})
        round_participants = next_round
        week += 1

    champion = None
    if rounds and rounds[-1]["name"] == "Final" and rounds[-1]["matchups"][0]["winner"]:
        champion = rounds[-1]["matchups"][0]["winner"]

    # make matchups JSON-friendly (labels instead of raw dicts-with-placeholder ambiguity)
    for rnd in rounds:
        for m in rnd["matchups"]:
            m["label_a"] = label(m["a"])
            m["label_b"] = label(m["b"])
            m["a"] = m["a"] if isinstance(m["a"], dict) and "placeholder" not in m["a"] else None
            m["b"] = m["b"] if isinstance(m["b"], dict) and "placeholder" not in m["b"] else None

    return {
        "status": "in_progress" if not champion else "complete",
        "entrants": entrants,
        "rounds": rounds,
        "champion": champion,
    }


# ---------------------------------------------------------------- excel

HEADER_FILL = PatternFill(start_color="1F2937", end_color="1F2937", fill_type="solid")
HEADER_FONT = Font(color="FFFFFF", bold=True)


def _write_table(ws, headers, rows, start_row=1):
    for c, h in enumerate(headers, start=1):
        cell = ws.cell(row=start_row, column=c, value=h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center")
    for r, row in enumerate(rows, start=start_row + 1):
        for c, h in enumerate(headers, start=1):
            ws.cell(row=r, column=c, value=row.get(h))
    for c, h in enumerate(headers, start=1):
        width = max(12, len(h) + 2, *(len(str(row.get(h, ""))) + 2 for row in rows) if rows else [12])
        ws.column_dimensions[get_column_letter(c)].width = min(width, 40)


def write_excel(path, standings, records, awards, boss_leaderboard, bracket, season):
    wb = Workbook()

    ws = wb.active
    ws.title = "Combined Standings"
    _write_table(ws, ["overall_rank", "team_name", "league_name", "wins", "losses", "ties",
                      "win_pct", "points_for", "points_against", "power_score"], standings)

    ws2 = wb.create_sheet("Weekly Scores")
    _write_table(ws2, ["week", "league_name", "team_name", "score", "opponent", "opponent_score",
                       "margin", "result", "bench_points", "starter_points"], records)

    ws3 = wb.create_sheet("Weekly Awards")
    award_rows = []
    for week, a in sorted(awards.items()):
        for award_name, r in a.items():
            if r is None:
                continue
            award_rows.append({
                "week": week,
                "award": award_name.replace("_", " ").title(),
                "team_name": r["team_name"],
                "league_name": r["league_name"],
                "score": r.get("score"),
                "margin": r.get("margin"),
                "bench_points": r.get("bench_points"),
            })
    _write_table(ws3, ["week", "award", "team_name", "league_name", "score", "margin", "bench_points"], award_rows)

    ws4 = wb.create_sheet("Boss of the Week Leaders")
    _write_table(ws4, ["team_name", "league_name", "weekly_high_scores"], boss_leaderboard)

    ws5 = wb.create_sheet("Bracket")
    if bracket.get("status") == "not_started":
        ws5["A1"] = bracket.get("message", "Bracket not started yet.")
    else:
        row = 1
        for rnd in bracket["rounds"]:
            ws5.cell(row=row, column=1, value=f'{rnd["name"]} (Week {rnd["week"]})').font = Font(bold=True)
            row += 1
            for m in rnd["matchups"]:
                ws5.cell(row=row, column=1, value=m["label_a"])
                ws5.cell(row=row, column=2, value=m["score_a"])
                ws5.cell(row=row, column=3, value="def." if m.get("winner") and m["winner"] is m.get("a") else "")
                row += 1
                ws5.cell(row=row, column=1, value=m["label_b"])
                ws5.cell(row=row, column=2, value=m["score_b"])
                row += 1
            row += 1
        if bracket.get("champion"):
            ws5.cell(row=row, column=1, value=f'CHAMPION: {bracket["champion"]["team_name"]}').font = Font(bold=True, size=14)

    wb.save(path)


# --------------------------------------------------------------- dashboard

def write_dashboard(path, template_path, payload):
    with open(template_path) as f:
        template = f.read()
    html = template.replace("__DASHBOARD_DATA__", json.dumps(payload))
    with open(path, "w") as f:
        f.write(html)


# -------------------------------------------------------------------- main

def main():
    with open(CONFIG_PATH) as f:
        config = yaml.safe_load(f)

    records, standings, current_week = pull_all_data(config)
    standings = add_power_scores(standings)
    awards, boss_leaderboard = weekly_awards(records)
    bracket = build_bracket(standings, records, config)

    season = config["season"]
    import os
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    xlsx_path = f"{OUTPUT_DIR}/FantasyOverseer_{season}.xlsx"
    write_excel(xlsx_path, standings, records, awards, boss_leaderboard, bracket, season)
    print(f"Wrote {xlsx_path}")

    payload = {
        "season": season,
        "generated_at": datetime.now().isoformat(timespec="minutes"),
        "current_week": current_week,
        "standings": standings,
        "records": records,
        "awards": {str(k): v for k, v in awards.items()},
        "boss_leaderboard": boss_leaderboard,
        "bracket": bracket,
    }
    with open(f"{OUTPUT_DIR}/dashboard_data.json", "w") as f:
        json.dump(payload, f, indent=2)
    print(f"Wrote {OUTPUT_DIR}/dashboard_data.json")

    write_dashboard(f"{OUTPUT_DIR}/dashboard.html", "dashboard_template.html", payload)
    print(f"Wrote {OUTPUT_DIR}/dashboard.html")

    write_dashboard(f"{OUTPUT_DIR}/dashboard_artifact.html", "dashboard_artifact_template.html", payload)
    print(f"Wrote {OUTPUT_DIR}/dashboard_artifact.html (publish this one via the Artifact tool)")


if __name__ == "__main__":
    main()
