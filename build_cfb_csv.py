"""
Build a weekly-updatable CFB games CSV from the CollegeFootballData (CFBD) free API,
matching the columns of demo_file.xlsx:

season, week, date, time_et, game_type, away, home, rank_away, rank_home,
conf_away, conf_home, neutral, score_away, score_home, wl_home,
first_downs_away, first_downs_home,
third_down_comp_away, third_down_att_away, third_down_comp_home, third_down_att_home,
fourth_down_comp_away, fourth_down_att_away, fourth_down_comp_home, fourth_down_att_home,
total_yards_away, total_yards_home,
fum_away, fum_home, int_away, int_home,
pen_num_away, pen_yards_away, pen_num_home, pen_yards_home

SETUP
-----
1. Get a free API key: https://collegefootballdata.com/key
2. pip install requests
   (on Windows, also run: pip install tzdata -- Windows has no built-in IANA
   timezone database, which is what zoneinfo needs)
3. Set your key as an env var:  export CFBD_API_KEY="your_key_here"
   (on Windows PowerShell:  $env:CFBD_API_KEY="your_key_here")
4. Run:  python build_cfb_csv.py --season 2026 --weeks 0 1
   (omit --weeks to pull the whole season so far)
5. If team names / dates / scores come back blank again, rerun with --debug added:
     python build_cfb_csv.py --season 2026 --weeks 1 --debug
   This prints the raw JSON for the first game and first box-score entry so we can
   see CFBD's exact field names and fix the lookup precisely instead of guessing.

CFBD's API has grown organically and mixes camelCase and snake_case field names
across endpoints (e.g. /games vs /games/teams), so this script checks both styles
for every field via the pick() helper below.
"""

import argparse
import csv
import json
import os
import sys
import time
from datetime import datetime

import requests

try:
    from zoneinfo import ZoneInfo  # Python 3.9+
    EASTERN = ZoneInfo("America/New_York")
except Exception:
    EASTERN = None

BASE_URL = "https://api.collegefootballdata.com"

COLUMNS = [
    "season", "week", "date", "time_et", "game_type", "away", "home",
    "rank_away", "rank_home", "conf_away", "conf_home", "neutral",
    "score_away", "score_home", "wl_home",
    "first_downs_away", "first_downs_home",
    "third_down_comp_away", "third_down_att_away",
    "third_down_comp_home", "third_down_att_home",
    "fourth_down_comp_away", "fourth_down_att_away",
    "fourth_down_comp_home", "fourth_down_att_home",
    "total_yards_away", "total_yards_home",
    "fum_away", "fum_home", "int_away", "int_home",
    "pen_num_away", "pen_yards_away", "pen_num_home", "pen_yards_home",
]


def get_session(api_key: str) -> requests.Session:
    s = requests.Session()
    s.headers.update({
        "Authorization": f"Bearer {api_key}",
        "Accept": "application/json",
    })
    return s


def api_get(session, path, params=None, retries=3):
    url = f"{BASE_URL}{path}"
    for attempt in range(retries):
        resp = session.get(url, params=params, timeout=30)
        if resp.status_code == 200:
            return resp.json()
        if resp.status_code == 429:  # rate limited
            time.sleep(2 ** attempt)
            continue
        resp.raise_for_status()
    resp.raise_for_status()


def split_date_time(start_date_iso):
    """CFBD start_date is ISO 8601 UTC, e.g. '2026-08-29T23:00:00.000Z'."""
    if not start_date_iso:
        return None, None
    dt_utc = datetime.strptime(start_date_iso.split(".")[0], "%Y-%m-%dT%H:%M:%S")
    if EASTERN:
        from datetime import timezone as _tz
        dt_utc = dt_utc.replace(tzinfo=_tz.utc)
        dt_et = dt_utc.astimezone(EASTERN)
    else:
        dt_et = dt_utc  # fallback: no tz conversion if zoneinfo/tzdata unavailable
    return dt_et.date().isoformat(), dt_et.strftime("%H:%M")


def pick(d, *keys):
    """Return the first present, non-None value for any of the given keys.
    Handles CFBD's inconsistent camelCase/snake_case field naming across endpoints."""
    for k in keys:
        if k in d and d[k] is not None:
            return d[k]
    return None


def parse_eff(stat_str):
    """Parse CFBD 'X-Y' efficiency strings (e.g. thirdDownEff '5-12') -> (5, 12)."""
    if not stat_str or "-" not in str(stat_str):
        return None, None
    a, b = str(stat_str).split("-", 1)
    try:
        return int(a), int(b)
    except ValueError:
        return None, None


def build_rankings_lookup(session, season):
    """Returns {(week, team_name): rank} using the AP Top 25 poll."""
    data = api_get(session, "/rankings", params={"year": season})
    lookup = {}
    for week_entry in data:
        week = week_entry.get("week")
        for poll in week_entry.get("polls", []):
            if poll.get("poll") != "AP Top 25":
                continue
            for r in poll.get("ranks", []):
                lookup[(week, r.get("school"))] = r.get("rank")
    return lookup


def build_boxscore_lookup(session, season, week, season_type, debug=False):
    """Returns {game_id: {"home": {...}, "away": {...}}} of parsed box-score stats."""
    data = api_get(
        session, "/games/teams",
        params={"year": season, "week": week, "seasonType": season_type,
                "classification": "fbs", "division": "fbs"},
    )
    if debug and data:
        print("\n--- DEBUG: raw /games/teams first entry ---")
        print(json.dumps(data[0], indent=2)[:3000])
        print("--- end debug ---\n")

    lookup = {}
    for game in data:
        game_id = pick(game, "id", "gameId", "game_id")
        entry = {}
        for team in game.get("teams", []):
            side = pick(team, "homeAway", "home_away")  # "home" or "away"
            stats = {}
            for s in team.get("stats", []):
                cat = pick(s, "category", "type", "stat_type")
                val = pick(s, "stat", "value", "stat_value")
                if cat is not None:
                    stats[cat] = val
            third_comp, third_att = parse_eff(stats.get("thirdDownEff"))
            fourth_comp, fourth_att = parse_eff(stats.get("fourthDownEff"))
            pen_num, pen_yds = parse_eff(stats.get("penalties"))
            entry[side] = {
                "first_downs": stats.get("firstDowns"),
                "third_comp": third_comp, "third_att": third_att,
                "fourth_comp": fourth_comp, "fourth_att": fourth_att,
                "total_yards": stats.get("totalYards"),
                "fum": stats.get("fumblesLost"),
                "int": stats.get("interceptions"),
                "pen_num": pen_num, "pen_yards": pen_yds,
            }
        lookup[game_id] = entry
    return lookup


def build_rows_for_week(session, season, week, season_type, rankings, debug=False):
    games = api_get(
        session, "/games",
        params={"year": season, "week": week, "seasonType": season_type,
                "classification": "fbs", "division": "fbs"},
    )
    if debug and games:
        print("\n--- DEBUG: raw /games first entry ---")
        print(json.dumps(games[0], indent=2)[:3000])
        print("--- end debug ---\n")

    boxscores = build_boxscore_lookup(session, season, week, season_type, debug=debug)

    rows = []
    for g in games:
        start_date = pick(g, "start_date", "startDate")
        date_str, time_str = split_date_time(start_date)
        away = pick(g, "away_team", "awayTeam")
        home = pick(g, "home_team", "homeTeam")
        game_id = pick(g, "id", "gameId", "game_id")
        box = boxscores.get(game_id, {})
        away_box = box.get("away", {})
        home_box = box.get("home", {})

        away_pts = pick(g, "away_points", "awayPoints")
        home_pts = pick(g, "home_points", "homePoints")
        wl_home = None
        if away_pts is not None and home_pts is not None:
            wl_home = home_pts > away_pts

        rows.append({
            "season": season,
            "week": week,
            "date": date_str,
            "time_et": time_str,
            "game_type": season_type,
            "away": away,
            "home": home,
            "rank_away": rankings.get((week, away)),
            "rank_home": rankings.get((week, home)),
            "conf_away": pick(g, "away_conference", "awayConference"),
            "conf_home": pick(g, "home_conference", "homeConference"),
            "neutral": pick(g, "neutral_site", "neutralSite"),
            "score_away": away_pts,
            "score_home": home_pts,
            "wl_home": wl_home,
            "first_downs_away": away_box.get("first_downs"),
            "first_downs_home": home_box.get("first_downs"),
            "third_down_comp_away": away_box.get("third_comp"),
            "third_down_att_away": away_box.get("third_att"),
            "third_down_comp_home": home_box.get("third_comp"),
            "third_down_att_home": home_box.get("third_att"),
            "fourth_down_comp_away": away_box.get("fourth_comp"),
            "fourth_down_att_away": away_box.get("fourth_att"),
            "fourth_down_comp_home": home_box.get("fourth_comp"),
            "fourth_down_att_home": home_box.get("fourth_att"),
            "total_yards_away": away_box.get("total_yards"),
            "total_yards_home": home_box.get("total_yards"),
            "fum_away": away_box.get("fum"),
            "fum_home": home_box.get("fum"),
            "int_away": away_box.get("int"),
            "int_home": home_box.get("int"),
            "pen_num_away": away_box.get("pen_num"),
            "pen_yards_away": away_box.get("pen_yards"),
            "pen_num_home": home_box.get("pen_num"),
            "pen_yards_home": home_box.get("pen_yards"),
        })
    return rows


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--season", type=int, required=True, help="e.g. 2026")
    parser.add_argument("--weeks", type=int, nargs="+", default=None,
                         help="Specific weeks to pull, e.g. --weeks 0 1. Omit for weeks 0-15.")
    parser.add_argument("--season-type", default="regular",
                         choices=["regular", "postseason"])
    parser.add_argument("--out", default="cfb_games_week4.csv")
    parser.add_argument("--debug", action="store_true",
                         help="Print raw JSON from the first game/box-score entry to verify field names.")
    args = parser.parse_args()

    api_key = os.environ.get("CFBD_API_KEY")
    if not api_key:
        sys.exit("Set CFBD_API_KEY environment variable with your free CFBD API key.")

    session = get_session(api_key)
    weeks = args.weeks if args.weeks is not None else list(range(0, 16))

    print(f"Fetching AP rankings for {args.season}...")
    rankings = build_rankings_lookup(session, args.season)

    all_rows = []
    for i, week in enumerate(weeks):
        print(f"Fetching week {week}...")
        try:
            rows = build_rows_for_week(session, args.season, week, args.season_type,
                                        rankings, debug=(args.debug and i == 0))
        except requests.HTTPError as e:
            print(f"  skipped week {week}: {e}")
            continue
        all_rows.extend(rows)
        time.sleep(0.5)  # be polite to the free tier rate limit

    with open(args.out, "w", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=COLUMNS)
        writer.writeheader()
        writer.writerows(all_rows)

    print(f"Wrote {len(all_rows)} rows to {args.out}")


if __name__ == "__main__":
    main()