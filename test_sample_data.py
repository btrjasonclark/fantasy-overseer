"""Smoke test: fabricate 10 leagues x 10 teams x 16 weeks of scores and
run them through the same pipeline as build_report.py, without touching
the real ESPN API. Verifies standings/awards/bracket/excel/dashboard all work."""

import random
import yaml

from build_report import add_power_scores, weekly_awards, build_bracket, write_excel, write_dashboard

random.seed(7)

NUM_LEAGUES = 10
TEAMS_PER_LEAGUE = 10
WEEKS = 16

records = []
standings = []

for lid in range(1, NUM_LEAGUES + 1):
    league_name = f"League {lid}"
    team_names = [f"L{lid} Team {t}" for t in range(1, TEAMS_PER_LEAGUE + 1)]
    scores_by_team_week = {t: {} for t in range(1, TEAMS_PER_LEAGUE + 1)}
    wins = {t: 0 for t in range(1, TEAMS_PER_LEAGUE + 1)}
    losses = {t: 0 for t in range(1, TEAMS_PER_LEAGUE + 1)}
    points_for = {t: 0.0 for t in range(1, TEAMS_PER_LEAGUE + 1)}
    points_against = {t: 0.0 for t in range(1, TEAMS_PER_LEAGUE + 1)}

    for week in range(1, WEEKS + 1):
        team_ids = list(range(1, TEAMS_PER_LEAGUE + 1))
        random.shuffle(team_ids)
        for i in range(0, len(team_ids), 2):
            a, b = team_ids[i], team_ids[i + 1]
            score_a = round(random.uniform(70, 145), 2)
            score_b = round(random.uniform(70, 145), 2)
            scores_by_team_week[a][week] = score_a
            scores_by_team_week[b][week] = score_b
            points_for[a] += score_a
            points_for[b] += score_b
            points_against[a] += score_b
            points_against[b] += score_a
            if score_a >= score_b:
                wins[a] += 1
                losses[b] += 1
            else:
                wins[b] += 1
                losses[a] += 1
            is_playoff = week > 14
            for (me, opp, my_score, opp_score) in ((a, b, score_a, score_b), (b, a, score_b, score_a)):
                bench = round(random.uniform(5, 40), 2)
                records.append({
                    "week": week,
                    "league_id": lid,
                    "league_name": league_name,
                    "team_id": me,
                    "team_name": team_names[me - 1],
                    "score": my_score,
                    "opponent": team_names[opp - 1],
                    "opponent_score": opp_score,
                    "margin": round(my_score - opp_score, 2),
                    "result": "W" if my_score > opp_score else ("L" if my_score < opp_score else "T"),
                    "bench_points": bench,
                    "starter_points": round(my_score - bench, 2) if my_score > bench else my_score,
                    "is_playoff": is_playoff,
                })

    for t in range(1, TEAMS_PER_LEAGUE + 1):
        standings.append({
            "league_id": lid,
            "league_name": league_name,
            "team_id": t,
            "team_name": team_names[t - 1],
            "wins": wins[t],
            "losses": losses[t],
            "ties": 0,
            "win_pct": wins[t] / (wins[t] + losses[t]),
            "points_for": round(points_for[t], 2),
            "points_against": round(points_against[t], 2),
        })

standings = add_power_scores(standings)
awards, boss_leaderboard = weekly_awards(records)

config = {
    "season": 2026,
    "bracket": {"teams_per_league": 1, "seed_by": "power_score", "regular_season_end_week": 14},
}
bracket = build_bracket(standings, records, config)

print("Top 5 combined standings:")
for row in standings[:5]:
    print(f"  #{row['overall_rank']:>3} {row['team_name']:<16} {row['league_name']:<10} "
          f"{row['wins']}-{row['losses']} PF={row['points_for']:<7} power={row['power_score']}")

print("\nBoss of the week leaders (top 5):")
for row in boss_leaderboard[:5]:
    print(f"  {row['team_name']} ({row['league_name']}): {row['weekly_high_scores']}x")

print(f"\nBracket status: {bracket['status']}")
for rnd in bracket.get("rounds", []):
    print(f"  {rnd['name']} (week {rnd['week']}):")
    for m in rnd["matchups"]:
        print(f"    {m['label_a']} ({m['score_a']}) vs {m['label_b']} ({m['score_b']})")
if bracket.get("champion"):
    print(f"  CHAMPION: {bracket['champion']['team_name']}")

import os
os.makedirs("output", exist_ok=True)
write_excel("output/FantasyOverseer_TEST.xlsx", standings, records, awards, boss_leaderboard, bracket, 2026)
print("\nWrote output/FantasyOverseer_TEST.xlsx")

payload = {
    "season": 2026,
    "generated_at": "2026-08-17T09:00",
    "current_week": WEEKS,
    "standings": standings,
    "records": records,
    "awards": {str(k): v for k, v in awards.items()},
    "boss_leaderboard": boss_leaderboard,
    "bracket": bracket,
}
write_dashboard("output/dashboard_TEST.html", "dashboard_template.html", payload)
print("Wrote output/dashboard_TEST.html")

write_dashboard("output/dashboard_artifact_TEST.html", "dashboard_artifact_template.html", payload)
print("Wrote output/dashboard_artifact_TEST.html")
