"""Build Power BI-ready CSVs of 4th-quarter NFL factors from nflverse data.

Question: Have the factors that influence late-game (4th quarter) success for the
top NFL teams changed over time?

Scope: regular season, 4th quarter only (overtime excluded), seasons 2001-2025,
grouped into five 5-year eras. "Top 8" = the 8 best regular-season records each
season (win % then point differential then points scored as tiebreakers).

Run from the project root:
    .venv/bin/python scripts/build_nfl_data.py
"""

from pathlib import Path
import urllib.request

import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
RAW_DIR = ROOT / "data" / "raw"
OUT_DIR = ROOT / "data"

SEASONS = list(range(2001, 2026))
ERA_LENGTH = 5
TOP_N = 8
CLOSE_MARGIN = 8  # one-score game
ALL_YEARS_LABEL = f"All years ({SEASONS[0]}-{str(SEASONS[-1])[-2:]})"

PBP_URL = "https://github.com/nflverse/nflverse-data/releases/download/pbp/play_by_play_{season}.parquet"
GAMES_URL = "https://github.com/nflverse/nfldata/raw/master/data/games.csv"

PBP_COLUMNS = [
    "game_id", "season", "season_type", "week", "home_team", "away_team",
    "home_score", "away_score", "total_home_score", "total_away_score",
    "qtr", "down", "ydstogo", "yardline_100", "game_seconds_remaining",
    "posteam", "defteam", "score_differential", "play_type", "pass",
    "qb_dropback", "qb_scramble", "shotgun", "no_huddle", "yards_gained",
    "air_yards", "cpoe", "epa", "success", "wpa", "sack", "interception",
    "fumble_lost", "third_down_converted", "third_down_failed",
    "fourth_down_converted", "fourth_down_failed", "two_point_attempt",
    "two_point_conv_result", "extra_point_attempt", "extra_point_result",
    "field_goal_attempt", "field_goal_result", "kick_distance", "penalty",
    "penalty_team", "penalty_yards", "penalty_type", "timeout", "timeout_team",
    "touchdown", "td_team", "fixed_drive", "fixed_drive_result",
]

SCHEDULE_COLUMNS = [
    "game_id", "gameday", "overtime", "div_game", "roof", "surface",
    "temp", "wind", "spread_line", "total_line", "stadium",
]

# Factors that rely on charting nflverse only has from 2006 onward.
CHARTED_FROM_2006 = 2006

# name, numerator, denominator ("games" = per game), category, label, description, first reliable season
FACTORS = [
    # Outcome: late-game success
    ("close_game_win_pct", "close_win_points", "close_games", "Late-game outcome", "Close-game win %",
     "Win % in games within one score (8 pts) entering the 4th quarter (ties = half a win)", None),
    ("comeback_win_rate", "comeback_wins", "trailing_games", "Late-game outcome", "Comeback win rate",
     "Share of games trailing entering the 4th quarter that were won", None),
    ("blown_lead_rate", "blown_leads", "leading_games", "Late-game outcome", "Blown lead rate",
     "Share of games leading entering the 4th quarter that were lost", None),
    ("q4_points_for_per_game", "q4_points_for", "games", "Late-game outcome", "4th-quarter points scored / game",
     "Points scored in the 4th quarter per game", None),
    ("q4_points_against_per_game", "q4_points_against", "games", "Late-game outcome", "4th-quarter points allowed / game",
     "Points allowed in the 4th quarter per game", None),
    ("q4_point_diff_per_game", "q4_point_diff", "games", "Late-game outcome", "4th-quarter point differential / game",
     "4th-quarter points scored minus allowed, per game", None),
    # Run vs pass
    ("pass_rate", "pass_plays", "off_plays", "Run vs pass", "Pass rate (all 4th-quarter plays)",
     "Share of offensive plays that were dropbacks (includes sacks and scrambles)", None),
    ("pass_rate_close", "close_pass_plays", "close_plays", "Run vs pass", "Pass rate in close games",
     "Pass rate on plays where the score was within 8 points at the snap", None),
    ("off_plays_per_game", "off_plays", "games", "Run vs pass", "Offensive plays / game",
     "4th-quarter offensive plays (runs + dropbacks) per game", None),
    # 4th down
    ("fourth_down_go_rate", "fourth_go", "fourth_decisions", "4th-down aggressiveness", "4th-down go-for-it rate",
     "Share of 4th downs where the team ran or passed instead of punting or kicking a FG", None),
    ("fourth_down_go_rate_close", "close_fourth_go", "close_fourth_decisions", "4th-down aggressiveness",
     "4th-down go-for-it rate in close games", "Go-for-it rate on 4th downs with the score within 8 points", None),
    ("fourth_down_conv_rate", "fourth_conv", "fourth_conv_att", "4th-down aggressiveness", "4th-down conversion rate",
     "Share of 4th-down attempts that gained a first down or TD", None),
    ("fourth_down_att_per_game", "fourth_go", "games", "4th-down aggressiveness", "4th-down attempts / game",
     "4th-down go-for-it attempts per game", None),
    # 2-point conversions
    ("two_pt_try_rate", "two_pt_att", "pat_tries", "2-point conversions", "2-point try rate",
     "Share of post-touchdown tries that were 2-point attempts (vs kicked extra points)", None),
    ("two_pt_success_rate", "two_pt_made", "two_pt_att", "2-point conversions", "2-point success rate",
     "Share of 2-point attempts that succeeded", None),
    ("two_pt_att_per_game", "two_pt_att", "games", "2-point conversions", "2-point attempts / game",
     "2-point conversion attempts per game", None),
    ("xp_pct", "xp_made", "xp_att", "2-point conversions", "Extra point %",
     "Kicked extra point success rate (the kick moved back in 2015)", None),
    # Field goals
    ("fg_att_per_game", "fg_att", "games", "Field goals", "FG attempts / game",
     "Field goal attempts per game", None),
    ("fg_pct", "fg_made", "fg_att", "Field goals", "FG %", "Field goal success rate", None),
    ("fg50_att_per_game", "fg50_att", "games", "Field goals", "50+ yd FG attempts / game",
     "Field goal attempts of 50+ yards per game", None),
    ("fg50_pct", "fg50_made", "fg50_att", "Field goals", "50+ yd FG %", "Success rate on 50+ yard field goals", None),
    ("avg_fg_distance", "fg_distance_sum", "fg_att", "Field goals", "Average FG distance (yds)",
     "Average field goal attempt distance", None),
    # Penalties
    ("penalties_per_game", "penalties", "games", "Penalties", "Penalties committed / game",
     "Accepted penalties committed by the team per game", None),
    ("penalty_yards_per_game", "penalty_yards", "games", "Penalties", "Penalty yards committed / game",
     "Penalty yards committed by the team per game", None),
    ("penalties_drawn_per_game", "penalties_drawn", "games", "Penalties", "Penalties drawn / game",
     "Accepted penalties committed by opponents per game", None),
    ("penalty_yards_drawn_per_game", "penalty_yards_drawn", "games", "Penalties", "Penalty yards drawn / game",
     "Penalty yards committed by opponents per game", None),
    ("net_penalties_per_game", "net_penalties", "games", "Penalties", "Net penalties / game",
     "Penalties drawn minus committed per game (positive = more disciplined than opponent)", None),
    # Ball security
    ("giveaways_per_game", "giveaways", "games", "Ball security", "Giveaways / game",
     "Interceptions thrown + fumbles lost on offensive plays per game", None),
    ("takeaways_per_game", "takeaways", "games", "Ball security", "Takeaways / game",
     "Interceptions + fumbles recovered by the defense per game", None),
    ("turnover_margin_per_game", "turnover_margin", "games", "Ball security", "Turnover margin / game",
     "Takeaways minus giveaways per game", None),
    # 3rd down
    ("third_down_conv_rate", "third_conv", "third_att", "3rd down", "3rd-down conversion rate",
     "Share of 3rd downs converted", None),
    ("third_down_conv_rate_allowed", "def_third_conv", "def_third_att", "3rd down", "3rd-down conversion rate allowed",
     "Share of opponent 3rd downs converted", None),
    # Efficiency
    ("off_epa_per_play", "off_epa", "off_plays", "Efficiency", "Offensive EPA / play",
     "Expected points added per offensive play (higher = better offense)", None),
    ("off_success_rate", "off_success", "off_plays", "Efficiency", "Offensive success rate",
     "Share of offensive plays with positive EPA", None),
    ("def_epa_per_play", "def_epa", "def_plays", "Efficiency", "Defensive EPA / play allowed",
     "Expected points added per opponent play (lower = better defense)", None),
    ("def_success_rate", "def_success", "def_plays", "Efficiency", "Defensive success rate allowed",
     "Share of opponent plays with positive EPA (lower = better defense)", None),
    # Explosive plays
    ("explosive_play_rate", "explosive_plays", "off_plays", "Explosive plays", "Explosive play rate",
     "Share of plays that were 20+ yd passes or 10+ yd runs", None),
    ("explosive_pass_rate", "explosive_passes", "pass_plays", "Explosive plays", "Explosive pass rate",
     "Share of dropbacks gaining 20+ yards", None),
    ("explosive_run_rate", "explosive_runs", "rush_plays", "Explosive plays", "Explosive run rate",
     "Share of designed runs gaining 10+ yards", None),
    ("explosive_allowed_rate", "def_explosive_plays", "def_plays", "Explosive plays", "Explosive plays allowed rate",
     "Share of opponent plays that were explosive", None),
    # Sacks
    ("sack_rate_taken", "sacks_taken", "dropbacks", "Sacks", "Sack rate (offense)",
     "Share of the team's dropbacks that ended in a sack", None),
    ("sack_rate_made", "sacks_made", "def_dropbacks", "Sacks", "Sack rate (defense)",
     "Share of opponent dropbacks that ended in a sack", None),
    ("sacks_made_per_game", "sacks_made", "games", "Sacks", "Sacks made / game", "Defensive sacks per game", None),
    # Red zone
    ("red_zone_td_rate", "rz_tds", "rz_drives", "Red zone", "Red zone TD rate",
     "Share of 4th-quarter drives reaching the opponent 20 that ended in a touchdown", None),
    ("red_zone_drives_per_game", "rz_drives", "games", "Red zone", "Red zone drives / game",
     "4th-quarter drives reaching the opponent 20 per game", None),
    # Clock and tempo
    ("timeouts_per_game", "timeouts", "games", "Clock and tempo", "Timeouts used / game",
     "Timeouts called by the team in the 4th quarter per game", None),
    ("shotgun_rate", "shotgun_plays", "off_plays", "Clock and tempo", "Shotgun rate",
     "Share of offensive plays from shotgun formation", None),
    ("no_huddle_rate", "no_huddle_plays", "off_plays", "Clock and tempo", "No-huddle rate",
     "Share of offensive plays run without a huddle", CHARTED_FROM_2006),
    # Quarterback play
    ("scramble_rate", "scrambles", "dropbacks", "Quarterback play", "QB scramble rate",
     "Share of dropbacks where the QB scrambled", None),
    ("avg_air_yards", "air_yards_sum", "air_yards_att", "Quarterback play", "Average air yards",
     "Average distance the ball travels past the line of scrimmage on pass attempts", CHARTED_FROM_2006),
    ("deep_pass_rate", "deep_passes", "air_yards_att", "Quarterback play", "Deep pass rate",
     "Share of pass attempts thrown 20+ air yards", CHARTED_FROM_2006),
    ("cpoe", "cpoe_sum", "cpoe_att", "Quarterback play", "Completion % over expected",
     "Completion percentage above expected, in percentage points", CHARTED_FROM_2006),
    # Close-game versions (score within 8 points at the snap)
    ("giveaway_rate_close", "close_giveaways", "close_plays", "Close-game separators", "Giveaway rate (close)",
     "Share of close-game offensive plays that ended in an interception or lost fumble", None),
    ("takeaway_rate_close", "def_close_takeaways", "def_close_plays", "Close-game separators",
     "Takeaway rate (close)", "Share of opponent close-game plays that ended in a takeaway", None),
    ("third_down_conv_rate_close", "close_third_conv", "close_third_att", "Close-game separators",
     "3rd-down conversion rate (close)", "Share of close-game 3rd downs converted", None),
    ("off_success_rate_close", "close_off_success", "close_plays", "Close-game separators",
     "Offensive success rate (close)", "Share of close-game offensive plays with positive EPA", None),
    ("off_epa_per_play_close", "close_off_epa", "close_plays", "Close-game separators",
     "Offensive EPA / play (close)", "Expected points added per close-game offensive play", None),
    ("def_success_rate_close", "def_close_success", "def_close_plays", "Close-game separators",
     "Defensive success rate allowed (close)", "Share of opponent close-game plays with positive EPA", None),
    ("def_epa_per_play_close", "def_close_epa", "def_close_plays", "Close-game separators",
     "Defensive EPA / play allowed (close)", "Expected points added per opponent close-game play", None),
    ("explosive_play_rate_close", "close_explosive_plays", "close_plays", "Close-game separators",
     "Explosive play rate (close)", "Share of close-game offensive plays that were 20+ yd passes or 10+ yd runs",
     None),
    ("penalty_rate_close", "close_penalties", "close_snaps", "Close-game separators", "Penalty rate (close)",
     "Penalties committed per close-game snap (offence + defence)", None),
]

OUTPUT_COLUMN_NAMES = {
    "season": "year",
    "era": "year_group",
    "era_order": "year_group_order",
    "first_season": "first_year",
    "season_rank": "year_rank",
}

FACTOR_INFO = pd.DataFrame(
    FACTORS, columns=["factor", "numerator", "denominator", "category", "label", "description", "first_season"]
)


def era_label(season):
    start = SEASONS[0] + (season - SEASONS[0]) // ERA_LENGTH * ERA_LENGTH
    return f"{start}-{str(start + ERA_LENGTH - 1)[-2:]}"


def era_order(season):
    return (season - SEASONS[0]) // ERA_LENGTH + 1


def download(url, path):
    if not path.exists():
        print(f"Downloading {path.name}")
        urllib.request.urlretrieve(url, path)
    return path


def load_pbp():
    RAW_DIR.mkdir(parents=True, exist_ok=True)
    frames = []
    for season in SEASONS:
        path = download(PBP_URL.format(season=season), RAW_DIR / f"play_by_play_{season}.parquet")
        frames.append(pd.read_parquet(path, columns=PBP_COLUMNS))
    pbp = pd.concat(frames, ignore_index=True)
    return pbp[pbp["season_type"] == "REG"].drop(columns="season_type")


def load_schedule():
    path = download(GAMES_URL, RAW_DIR / "games.csv")
    games = pd.read_csv(path)
    games = games[(games["game_type"] == "REG") & games["season"].isin(SEASONS)]
    return games[SCHEDULE_COLUMNS]


def build_team_games(pbp, schedule):
    """One row per team per game, with score entering the 4th quarter and the final result."""
    games = pbp.groupby("game_id").agg(
        season=("season", "first"), week=("week", "first"),
        home_team=("home_team", "first"), away_team=("away_team", "first"),
        home_final=("home_score", "first"), away_final=("away_score", "first"),
    )
    thru_q3 = pbp[pbp["qtr"] <= 3].groupby("game_id")[["total_home_score", "total_away_score"]].max()
    thru_q4 = pbp[pbp["qtr"] <= 4].groupby("game_id")[["total_home_score", "total_away_score"]].max()
    games["home_q4_start"] = thru_q3["total_home_score"]
    games["away_q4_start"] = thru_q3["total_away_score"]
    games["home_q4_end"] = thru_q4["total_home_score"]
    games["away_q4_end"] = thru_q4["total_away_score"]
    games = games.reset_index().merge(schedule, on="game_id", how="left")

    sides = []
    for side, other in (("home", "away"), ("away", "home")):
        df = games.rename(columns={
            f"{side}_team": "team", f"{other}_team": "opponent",
            f"{side}_final": "points_for", f"{other}_final": "points_against",
            f"{side}_q4_start": "score_for_entering_q4", f"{other}_q4_start": "score_against_entering_q4",
            f"{side}_q4_end": "score_for_end_q4", f"{other}_q4_end": "score_against_end_q4",
        })
        df["home_away"] = side.title()
        # spread_line is from the home team's perspective (positive = home favoured)
        df["team_spread_line"] = df["spread_line"] if side == "home" else -df["spread_line"]
        sides.append(df.drop(columns="spread_line"))
    tg = pd.concat(sides, ignore_index=True)

    tg["margin_entering_q4"] = tg["score_for_entering_q4"] - tg["score_against_entering_q4"]
    tg["q4_points_for"] = tg["score_for_end_q4"] - tg["score_for_entering_q4"]
    tg["q4_points_against"] = tg["score_against_end_q4"] - tg["score_against_entering_q4"]
    tg["final_margin"] = tg["points_for"] - tg["points_against"]
    tg["outcome"] = np.select([tg["final_margin"] > 0, tg["final_margin"] < 0], ["W", "L"], "T")
    tg["q4_situation"] = np.select(
        [tg["margin_entering_q4"] > 0, tg["margin_entering_q4"] < 0], ["Leading", "Trailing"], "Tied"
    )
    tg["close_entering_q4"] = tg["margin_entering_q4"].abs() <= CLOSE_MARGIN
    tg["comeback_win"] = (tg["q4_situation"] == "Trailing") & (tg["outcome"] == "W")
    tg["blown_lead"] = (tg["q4_situation"] == "Leading") & (tg["outcome"] == "L")
    return tg


def build_standings(team_games):
    tg = team_games
    s = tg.groupby(["season", "team"]).agg(
        games=("game_id", "size"),
        wins=("outcome", lambda o: (o == "W").sum()),
        losses=("outcome", lambda o: (o == "L").sum()),
        ties=("outcome", lambda o: (o == "T").sum()),
        points_for=("points_for", "sum"),
        points_against=("points_against", "sum"),
    ).reset_index()
    s["win_pct"] = (s["wins"] + 0.5 * s["ties"]) / s["games"]
    s["point_diff"] = s["points_for"] - s["points_against"]
    s = s.sort_values(["season", "win_pct", "point_diff", "points_for"], ascending=[True, False, False, False])
    s["season_rank"] = s.groupby("season").cumcount() + 1
    s["is_top8"] = s["season_rank"] <= TOP_N
    s["team_group"] = np.where(s["is_top8"], "Top 8", "Rest of league")
    s["era"] = s["season"].map(era_label)
    s["era_order"] = s["season"].map(era_order)
    return s.reset_index(drop=True)


def prepare_q4_plays(pbp):
    q4 = pbp[pbp["qtr"] == 4].copy()
    q4["is_scrimmage"] = q4["play_type"].isin(["pass", "run"]) & (q4["two_point_attempt"] != 1)
    q4["is_pass"] = q4["is_scrimmage"] & (q4["pass"] == 1)
    q4["is_rush"] = q4["is_scrimmage"] & (q4["pass"] != 1)
    q4["is_close"] = q4["score_differential"].abs() <= CLOSE_MARGIN
    q4["is_explosive"] = (q4["is_pass"] & (q4["yards_gained"] >= 20)) | (q4["is_rush"] & (q4["yards_gained"] >= 10))
    q4["fourth_down_decision"] = np.select(
        [
            (q4["down"] == 4) & q4["is_scrimmage"],
            (q4["down"] == 4) & (q4["play_type"] == "punt"),
            (q4["down"] == 4) & (q4["play_type"] == "field_goal"),
        ],
        ["Go for it", "Punt", "Field goal"],
        None,
    )
    q4["is_air_yards_att"] = q4["is_pass"] & (q4["sack"] != 1) & q4["air_yards"].notna()
    q4["is_turnover"] = q4["is_scrimmage"] & ((q4["interception"] == 1) | (q4["fumble_lost"] == 1))
    return q4


def offense_counts(q4):
    p = q4.assign(
        off_plays=q4["is_scrimmage"],
        pass_plays=q4["is_pass"],
        rush_plays=q4["is_rush"],
        close_plays=q4["is_scrimmage"] & q4["is_close"],
        close_pass_plays=q4["is_pass"] & q4["is_close"],
        shotgun_plays=q4["is_scrimmage"] & (q4["shotgun"] == 1),
        no_huddle_plays=q4["is_scrimmage"] & (q4["no_huddle"] == 1),
        off_epa=q4["epa"].where(q4["is_scrimmage"], 0),
        off_success=q4["is_scrimmage"] & (q4["success"] == 1),
        explosive_plays=q4["is_explosive"],
        explosive_passes=q4["is_explosive"] & q4["is_pass"],
        explosive_runs=q4["is_explosive"] & q4["is_rush"],
        dropbacks=q4["is_pass"],
        sacks_taken=q4["is_scrimmage"] & (q4["sack"] == 1),
        scrambles=q4["is_scrimmage"] & (q4["qb_scramble"] == 1),
        air_yards_att=q4["is_air_yards_att"],
        air_yards_sum=q4["air_yards"].where(q4["is_air_yards_att"], 0),
        deep_passes=q4["is_air_yards_att"] & (q4["air_yards"] >= 20),
        cpoe_att=q4["is_pass"] & q4["cpoe"].notna(),
        cpoe_sum=q4["cpoe"].where(q4["is_pass"], 0).fillna(0),
        third_att=q4["is_scrimmage"] & (q4["down"] == 3),
        third_conv=q4["is_scrimmage"] & (q4["down"] == 3) & (q4["third_down_converted"] == 1),
        fourth_decisions=q4["fourth_down_decision"].notna(),
        fourth_go=q4["fourth_down_decision"] == "Go for it",
        close_fourth_decisions=q4["fourth_down_decision"].notna() & q4["is_close"],
        close_fourth_go=(q4["fourth_down_decision"] == "Go for it") & q4["is_close"],
        fourth_conv=(q4["fourth_down_decision"] == "Go for it") & (q4["fourth_down_converted"] == 1),
        fourth_conv_att=(q4["fourth_down_decision"] == "Go for it")
        & ((q4["fourth_down_converted"] == 1) | (q4["fourth_down_failed"] == 1)),
        two_pt_att=q4["two_point_attempt"] == 1,
        two_pt_made=q4["two_point_conv_result"] == "success",
        xp_att=q4["extra_point_attempt"] == 1,
        xp_made=q4["extra_point_result"] == "good",
        fg_att=q4["field_goal_attempt"] == 1,
        fg_made=q4["field_goal_result"] == "made",
        fg50_att=(q4["field_goal_attempt"] == 1) & (q4["kick_distance"] >= 50),
        fg50_made=(q4["field_goal_result"] == "made") & (q4["kick_distance"] >= 50),
        fg_distance_sum=q4["kick_distance"].where(q4["field_goal_attempt"] == 1, 0).fillna(0),
        giveaways=q4["is_turnover"],
        close_giveaways=q4["is_turnover"] & q4["is_close"],
        close_off_epa=q4["epa"].where(q4["is_scrimmage"] & q4["is_close"], 0),
        close_off_success=q4["is_scrimmage"] & q4["is_close"] & (q4["success"] == 1),
        close_explosive_plays=q4["is_explosive"] & q4["is_close"],
        close_third_att=q4["is_scrimmage"] & q4["is_close"] & (q4["down"] == 3),
        close_third_conv=q4["is_scrimmage"] & q4["is_close"] & (q4["down"] == 3)
        & (q4["third_down_converted"] == 1),
    )
    cols = [
        "off_plays", "pass_plays", "rush_plays", "close_plays", "close_pass_plays", "shotgun_plays",
        "no_huddle_plays", "off_epa", "off_success", "explosive_plays", "explosive_passes", "explosive_runs",
        "dropbacks", "sacks_taken", "scrambles", "air_yards_att", "air_yards_sum", "deep_passes", "cpoe_att",
        "cpoe_sum", "third_att", "third_conv", "fourth_decisions", "fourth_go", "close_fourth_decisions",
        "close_fourth_go", "fourth_conv", "fourth_conv_att", "two_pt_att", "two_pt_made", "xp_att", "xp_made",
        "fg_att", "fg_made", "fg50_att", "fg50_made", "fg_distance_sum", "giveaways", "close_giveaways",
        "close_off_epa", "close_off_success", "close_explosive_plays", "close_third_att", "close_third_conv",
    ]
    out = p.groupby(["season", "posteam"])[cols].sum().astype(float)
    out.index.names = ["season", "team"]
    return out


def defense_counts(q4):
    p = q4.assign(
        def_plays=q4["is_scrimmage"],
        def_epa=q4["epa"].where(q4["is_scrimmage"], 0),
        def_success=q4["is_scrimmage"] & (q4["success"] == 1),
        def_explosive_plays=q4["is_explosive"],
        def_dropbacks=q4["is_pass"],
        sacks_made=q4["is_scrimmage"] & (q4["sack"] == 1),
        takeaways=q4["is_turnover"],
        def_third_att=q4["is_scrimmage"] & (q4["down"] == 3),
        def_third_conv=q4["is_scrimmage"] & (q4["down"] == 3) & (q4["third_down_converted"] == 1),
        def_close_plays=q4["is_scrimmage"] & q4["is_close"],
        def_close_epa=q4["epa"].where(q4["is_scrimmage"] & q4["is_close"], 0),
        def_close_success=q4["is_scrimmage"] & q4["is_close"] & (q4["success"] == 1),
        def_close_takeaways=q4["is_turnover"] & q4["is_close"],
    )
    cols = ["def_plays", "def_epa", "def_success", "def_explosive_plays", "def_dropbacks", "sacks_made",
            "takeaways", "def_third_att", "def_third_conv", "def_close_plays", "def_close_epa",
            "def_close_success", "def_close_takeaways"]
    out = p.groupby(["season", "defteam"])[cols].sum().astype(float)
    out.index.names = ["season", "team"]
    return out


def penalty_counts(q4):
    pen = q4[(q4["penalty"] == 1) & q4["penalty_team"].notna()].copy()
    pen["drawn_by"] = np.where(pen["penalty_team"] == pen["home_team"], pen["away_team"], pen["home_team"])
    committed = pen.groupby(["season", "penalty_team"]).agg(
        penalties=("penalty", "size"), penalty_yards=("penalty_yards", "sum"), close_penalties=("is_close", "sum"))
    committed.index.names = ["season", "team"]
    drawn = pen.groupby(["season", "drawn_by"]).agg(
        penalties_drawn=("penalty", "size"), penalty_yards_drawn=("penalty_yards", "sum"))
    drawn.index.names = ["season", "team"]
    return committed.join(drawn, how="outer").astype(float)


def timeout_counts(q4):
    t = q4[(q4["timeout"] == 1) & q4["timeout_team"].notna()]
    out = t.groupby(["season", "timeout_team"]).size().rename("timeouts").to_frame().astype(float)
    out.index.names = ["season", "team"]
    return out


def red_zone_counts(q4):
    rz = q4[q4["is_scrimmage"] & (q4["yardline_100"] <= 20)]
    drives = rz.groupby(["season", "posteam", "game_id", "fixed_drive"])["fixed_drive_result"].first().reset_index()
    drives["is_td"] = drives["fixed_drive_result"] == "Touchdown"
    out = drives.groupby(["season", "posteam"]).agg(rz_drives=("is_td", "size"), rz_tds=("is_td", "sum")).astype(float)
    out.index.names = ["season", "team"]
    return out


def game_counts(team_games):
    tg = team_games.assign(
        close_games=team_games["close_entering_q4"],
        close_win_points=team_games["close_entering_q4"]
        * team_games["outcome"].map({"W": 1.0, "T": 0.5, "L": 0.0}),
        close_wins=team_games["close_entering_q4"] & (team_games["outcome"] == "W"),
        trailing_games=team_games["q4_situation"] == "Trailing",
        leading_games=team_games["q4_situation"] == "Leading",
        tied_games=team_games["q4_situation"] == "Tied",
        overtime_games=team_games["overtime"] == 1,
    )
    cols = ["close_games", "close_wins", "close_win_points", "trailing_games", "comeback_win", "leading_games",
            "blown_lead", "tied_games", "overtime_games", "q4_points_for", "q4_points_against"]
    out = tg.groupby(["season", "team"])[cols].sum().astype(float)
    return out.rename(columns={"comeback_win": "comeback_wins", "blown_lead": "blown_leads"})


def add_derived_counts(df):
    df["pat_tries"] = df["two_pt_att"] + df["xp_att"]
    df["net_penalties"] = df["penalties_drawn"] - df["penalties"]
    df["turnover_margin"] = df["takeaways"] - df["giveaways"]
    df["q4_point_diff"] = df["q4_points_for"] - df["q4_points_against"]
    df["close_snaps"] = df["close_plays"] + df["def_close_plays"]
    return df


def apply_factors(counts):
    """Compute every factor from summed counts, so group summaries are weighted correctly."""
    rates = pd.DataFrame(index=counts.index)
    for f in FACTOR_INFO.itertuples():
        den = counts[f.denominator]
        rates[f.factor] = counts[f.numerator] / den.where(den > 0)
        if pd.notna(f.first_season):
            rates.loc[counts["min_season"] < f.first_season, f.factor] = np.nan
    return rates


def summarise(team_season, count_cols, by):
    """Sum counts across teams, then recompute rates. Adds an 'All teams' group."""
    both = team_season.assign(team_group="All teams")
    frame = pd.concat([team_season, both], ignore_index=True)
    sums = frame.groupby(by)[count_cols].sum()
    sums["min_season"] = frame.groupby(by)["season"].min()
    sums["team_seasons"] = frame.groupby(by).size()
    rates = apply_factors(sums)
    return sums[["team_seasons", "games"]].join(rates).reset_index()


def main():
    pbp = load_pbp()
    schedule = load_schedule()
    print(f"Loaded {len(pbp):,} regular-season plays")

    team_games = build_team_games(pbp, schedule)
    standings = build_standings(team_games)
    team_games = team_games.merge(
        standings[["season", "team", "season_rank", "is_top8", "team_group", "era", "era_order"]],
        on=["season", "team"], how="left")
    opp = standings[["season", "team", "is_top8"]].rename(columns={"team": "opponent", "is_top8": "opponent_is_top8"})
    team_games = team_games.merge(opp, on=["season", "opponent"], how="left")

    q4 = prepare_q4_plays(pbp)
    counts = (
        offense_counts(q4)
        .join(defense_counts(q4), how="outer")
        .join(penalty_counts(q4), how="outer")
        .join(timeout_counts(q4), how="outer")
        .join(red_zone_counts(q4), how="outer")
        .join(game_counts(team_games), how="outer")
        .fillna(0)
    )
    counts = add_derived_counts(counts)
    count_cols = list(counts.columns)

    team_season = standings.set_index(["season", "team"]).join(counts, how="left")
    team_season["min_season"] = team_season.index.get_level_values("season")
    factor_values = apply_factors(team_season)
    team_season = team_season.drop(columns="min_season").join(factor_values).reset_index()
    count_cols = ["games"] + [c for c in count_cols if c != "games"]

    id_cols = ["season", "era", "era_order", "team", "team_group", "is_top8", "season_rank",
               "wins", "losses", "ties", "win_pct", "points_for", "points_against", "point_diff"]
    era_summary = summarise(team_season, count_cols, ["era", "era_order", "team_group"])
    all_years = team_season.assign(era=ALL_YEARS_LABEL, era_order=len(SEASONS) // ERA_LENGTH + 1)
    era_summary = pd.concat(
        [era_summary, summarise(all_years, count_cols, ["era", "era_order", "team_group"])], ignore_index=True)
    season_summary = summarise(team_season, count_cols, ["season", "era", "era_order", "team_group"])

    # Play-level file for anyone who wants to build their own measures in Power BI
    top8 = standings.set_index(["season", "team"])["is_top8"]
    q4["posteam_is_top8"] = top8.reindex(pd.MultiIndex.from_arrays([q4["season"], q4["posteam"]])).to_numpy()
    q4["defteam_is_top8"] = top8.reindex(pd.MultiIndex.from_arrays([q4["season"], q4["defteam"]])).to_numpy()
    q4["era"] = q4["season"].map(era_label)
    q4["era_order"] = q4["season"].map(era_order)
    play_cols = [
        "game_id", "season", "era", "era_order", "week", "posteam", "defteam", "posteam_is_top8",
        "defteam_is_top8", "home_team", "away_team", "game_seconds_remaining", "down", "ydstogo",
        "yardline_100", "score_differential", "is_close", "play_type", "is_scrimmage", "is_pass", "is_rush",
        "qb_scramble", "shotgun", "no_huddle", "yards_gained", "is_explosive", "air_yards", "cpoe", "epa",
        "success", "wpa", "sack", "interception", "fumble_lost", "is_turnover", "third_down_converted",
        "fourth_down_decision", "fourth_down_converted", "two_point_attempt", "two_point_conv_result",
        "extra_point_attempt", "extra_point_result", "field_goal_attempt", "field_goal_result", "kick_distance",
        "penalty", "penalty_team", "penalty_type", "penalty_yards", "timeout", "timeout_team", "touchdown",
        "td_team", "fixed_drive", "fixed_drive_result",
    ]
    plays = q4[play_cols].copy()
    for col in ["is_close", "is_scrimmage", "is_pass", "is_rush", "is_explosive", "is_turnover"]:
        plays[col] = plays[col].astype(int)

    team_game_cols = [
        "game_id", "season", "era", "era_order", "week", "gameday", "team", "opponent", "home_away",
        "team_group", "is_top8", "season_rank", "opponent_is_top8", "points_for", "points_against",
        "final_margin", "outcome", "overtime", "score_for_entering_q4", "score_against_entering_q4",
        "margin_entering_q4", "q4_situation", "close_entering_q4", "comeback_win", "blown_lead",
        "q4_points_for", "q4_points_against", "team_spread_line", "total_line", "div_game", "roof", "surface",
        "temp", "wind", "stadium",
    ]

    factor_dictionary = FACTOR_INFO.assign(
        first_season=FACTOR_INFO["first_season"].fillna(SEASONS[0]).astype(int),
        source="nflverse play-by-play (regular season, 4th quarter)",
    )

    OUT_DIR.mkdir(exist_ok=True)
    outputs = {
        "team_season_factors.csv": team_season[id_cols + FACTOR_INFO["factor"].tolist() + count_cols],
        "year_group_summary.csv": era_summary,
        "year_summary.csv": season_summary,
        "team_games.csv": team_games[team_game_cols].sort_values(["season", "week", "game_id", "home_away"]),
        "q4_plays.csv": plays,
        "factor_dictionary.csv": factor_dictionary,
    }
    for name, df in outputs.items():
        df = df.rename(columns=OUTPUT_COLUMN_NAMES)
        df.to_csv(OUT_DIR / name, index=False, float_format="%.4f")
        print(f"Wrote {name}: {len(df):,} rows x {df.shape[1]} cols")


if __name__ == "__main__":
    main()
