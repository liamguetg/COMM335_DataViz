"""Generate NFL_Data_Guide.docx: a reference for every CSV in data/ and every column in it.

Run from the project root after build_nfl_data.py:
    .venv/bin/python scripts/build_data_guide.py
"""

import csv
import sys
from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

sys.path.insert(0, str(Path(__file__).resolve().parent))
from build_nfl_data import FACTORS, CHARTED_FROM_2006  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = ROOT / "data"
OUT_PATH = ROOT / "NFL_Data_Guide.docx"

NAVY = "1F3864"
LIGHT = "D9E2F3"
COL_WIDTHS = [Inches(1.5), Inches(2.25), Inches(1.6), Inches(1.95)]
FROM_NFLVERSE = "Taken directly from nflverse"

# ---------------------------------------------------------------------------
# Column metadata: name -> (definition, calculation, notes)
# ---------------------------------------------------------------------------

IDENTIFIERS = {
    "year": ("NFL season", "", "A season is labelled by the year it starts (2025 = Sept 2025 to Jan 2026)."),
    "year_group": ("Five-year group the season belongs to",
                   "2001-05, 2006-10, 2011-15, 2016-20, 2021-25", "Text label. Sort it using year_group_order."),
    "year_group_order": ("Sort order for year_group", "1 = 2001-05 ... 5 = 2021-25",
                         "In Power BI, use 'Sort by column' on year_group so groups appear in time order."),
    "team": ("Team abbreviation", "",
             "nflverse uses current team codes for every year, so relocated teams line up "
             "(Raiders = LV, Chargers = LAC, Rams = LA)."),
    "is_top8": ("Whether the team finished in the top 8 that year", "TRUE if year_rank <= 8", ""),
    "year_rank": ("Team's rank among all teams that year", "Sorted by win_pct, then point_diff, then points_for",
                  "1 = best record. 2001 has 31 teams; every other year has 32."),
    "games": ("Regular-season games played", "Count of games", "16 games per team until 2020, 17 from 2021."),
    "wins": ("Regular-season wins", "Count of games won (including overtime)", "Whole game, not just the 4th quarter."),
    "losses": ("Regular-season losses", "Count of games lost", "Whole game."),
    "ties": ("Regular-season ties", "Count of tied games", "Rare (about one per season)."),
    "win_pct": ("Regular-season win percentage", "(wins + 0.5 x ties) / games",
                "Used instead of total wins because seasons from 2021 have 17 games."),
    "points_for": ("Total points scored in the season", "Sum of final scores", "Whole game, including overtime."),
    "points_against": ("Total points allowed in the season", "Sum of opponents' final scores", "Whole game."),
    "point_diff": ("Season point differential", "points_for - points_against", "Second tiebreaker for year_rank."),
}

SUMMARY_IDENTIFIERS = {
    "year_group": ("Five-year group the row covers", "2001-05, 2006-10, 2011-15, 2016-20, 2021-25",
                   "year_group_summary.csv also has an 'All years (2001-25)' row (order 6) combining every year. "
                   "Filter it out of charts comparing the five groups. Factors only recorded from 2006 are blank "
                   "in that row."),
    "team_group": ("Which teams the row combines", "",
                   "'Top 8', 'Rest of league', or 'All teams' (every team, a league-wide baseline)."),
    "team_seasons": ("Number of team-years combined in the row", "Count of team-year rows",
                     "The sample size. Top 8 = 40 per year group (8 teams x 5 years) or 8 per year."),
    "games": ("Total team-games combined in the row", "Sum of games played by every team in the row",
              "Used as the denominator for all per-game factors."),
}

FACTOR_NOTES = {
    "close_game_win_pct": "Close = within 8 points (one score) entering the 4th quarter. Final result includes "
                          "overtime. Ties count as half a win. 'All teams' is always 0.500.",
    "comeback_win_rate": "Trailing by any margin entering the 4th quarter. Overtime wins count.",
    "blown_lead_rate": "Leading by any margin entering the 4th quarter. Overtime losses count; ties do not.",
    "q4_points_for_per_game": "4th quarter only (overtime excluded). Includes offensive, defensive and "
                              "special-teams points.",
    "q4_points_against_per_game": "4th quarter only (overtime excluded).",
    "q4_point_diff_per_game": "Positive = outscored opponents in the 4th quarter. 'All teams' = 0.",
    "pass_rate": "Sacks and scrambles count as passes because the play was called as a pass. Strongly affected "
                 "by the score (teams ahead run to drain the clock), so use pass_rate_close to compare strategy.",
    "pass_rate_close": "Close = score within 8 points at the snap. Best measure of run vs pass choice.",
    "off_plays_per_game": "Excludes kneel-downs, spikes, 2-point tries, kicks and plays cancelled by a penalty.",
    "fourth_down_go_rate": "Decisions = 4th-down runs or passes, punts and field goal attempts. Plays cancelled by "
                           "penalty are excluded. Teams trailing late are often forced to go for it, so compare "
                           "with the close-game version.",
    "fourth_down_go_rate_close": "Close = within 8 points at the snap.",
    "fourth_down_conv_rate": "Converted = gained a first down or scored. Small samples for single teams.",
    "fourth_down_att_per_game": "Go-for-it attempts only (punts and field goals not counted).",
    "two_pt_try_rate": "Tries = 2-point attempts + kicked extra points after touchdowns. In 2015 the extra-point "
                       "kick moved back to the 15-yard line, making 2-point tries relatively more attractive.",
    "two_pt_success_rate": "Very small samples for single teams (often 0-2 attempts, sometimes blank). "
                           "Use the summary files.",
    "two_pt_att_per_game": "",
    "xp_pct": "Kicked extra points only. Blocked and missed kicks count as misses. Drops after the 2015 rule change.",
    "fg_att_per_game": "Includes blocked kicks.",
    "fg_pct": "Blocked kicks count as misses.",
    "fg50_att_per_game": "Kick distance as recorded by nflverse.",
    "fg50_pct": "Blank for team-years with no 50+ yard attempts (common). Use the summary files.",
    "avg_fg_distance": "Average of all field goal attempts, made or missed.",
    "penalties_per_game": "Accepted penalties only (declined penalties not counted). Includes special-teams "
                          "penalties and penalties that cancel the play.",
    "penalty_yards_per_game": "",
    "penalties_drawn_per_game": "Penalties called on the opponent in the team's games.",
    "penalty_yards_drawn_per_game": "",
    "net_penalties_per_game": "Positive = the opponent was penalised more than the team. 'All teams' = 0.",
    "giveaways_per_game": "Offensive plays only. Special-teams fumbles (e.g. muffed punts) are not counted.",
    "takeaways_per_game": "Defensive plays only. Special-teams fumble recoveries are not counted.",
    "turnover_margin_per_game": "Positive = won the turnover battle. 'All teams' = 0.",
    "third_down_conv_rate": "Converted = gained a first down or scored on 3rd down.",
    "third_down_conv_rate_allowed": "Lower = better defence.",
    "off_epa_per_play": "EPA (expected points added) comes from nflverse's model of how much each play changed the "
                        "expected score. Positive = the offence added points on average.",
    "off_success_rate": "A play is a 'success' if its EPA is above zero.",
    "def_epa_per_play": "Lower (more negative) = better defence.",
    "def_success_rate": "Lower = better defence.",
    "explosive_play_rate": "Explosive = pass gaining 20+ yards or run gaining 10+ yards.",
    "explosive_pass_rate": "Sacks count as dropbacks in the denominator.",
    "explosive_run_rate": "Designed runs only; QB scrambles count as passes.",
    "explosive_allowed_rate": "Lower = better defence.",
    "sack_rate_taken": "Lower = better pass protection.",
    "sack_rate_made": "Higher = better pass rush.",
    "sacks_made_per_game": "",
    "red_zone_td_rate": "A drive counts if the team ran a 4th-quarter offensive play inside the opponent's 20. "
                        "TD = the drive ended in a touchdown.",
    "red_zone_drives_per_game": "",
    "timeouts_per_game": "Team-called timeouts only (not official or injury timeouts).",
    "shotgun_rate": "Recorded for all years.",
    "no_huddle_rate": "Tempo measure.",
    "scramble_rate": "Scramble = the QB dropped back to pass but ran instead.",
    "avg_air_yards": "Excludes sacks. Measures how far downfield teams throw.",
    "deep_pass_rate": "Deep = 20+ air yards.",
    "cpoe": "In percentage points: +2 means the QB completed 2% more passes than expected given how hard the "
            "throws were. Based on nflverse's completion probability model.",
    "giveaway_rate_close": "Close = score within 8 points at the snap. Offensive plays only (special-teams fumbles "
                           "not counted). Format as % in Power BI (0.021 = 2.1% of plays).",
    "takeaway_rate_close": "Close = score within 8 points at the snap. Defensive plays only.",
    "third_down_conv_rate_close": "Close = score within 8 points at the snap.",
    "off_success_rate_close": "A play is a 'success' if its EPA is above zero.",
    "off_epa_per_play_close": "Do not show as a % difference between groups: the rest of the league is below zero, "
                              "so percentage comparisons are meaningless. Compare the raw values instead.",
    "def_success_rate_close": "Lower = better defence.",
    "def_epa_per_play_close": "Lower = better defence. Same warning as offensive EPA: compare raw values, not % "
                              "differences.",
    "explosive_play_rate_close": "Explosive = pass gaining 20+ yards or run gaining 10+ yards.",
    "penalty_rate_close": "Accepted penalties committed by the team on any close-game play (including special "
                          "teams), divided by the team's close-game offensive and defensive plays. An approximate "
                          "rate for comparing groups.",
}

COUNTS = {
    "off_plays": ("4th-quarter offensive plays", "Count of runs + dropbacks",
                  "Excludes kneels, spikes, 2-point tries, kicks and plays cancelled by penalty."),
    "pass_plays": ("Dropbacks (called passes)", "Count", "Includes sacks and scrambles."),
    "rush_plays": ("Designed runs", "Count", "Excludes QB scrambles."),
    "close_plays": ("Offensive plays with the score within 8 points", "Count", ""),
    "close_pass_plays": ("Dropbacks with the score within 8 points", "Count", ""),
    "shotgun_plays": ("Offensive plays from shotgun formation", "Count", ""),
    "no_huddle_plays": ("Offensive plays run without a huddle", "Count", "Not recorded before 2006."),
    "off_epa": ("Total EPA on offensive plays", "Sum of EPA", ""),
    "off_success": ("Offensive plays with positive EPA", "Count", ""),
    "explosive_plays": ("Explosive offensive plays", "Count of 20+ yd passes and 10+ yd runs", ""),
    "explosive_passes": ("Dropbacks gaining 20+ yards", "Count", ""),
    "explosive_runs": ("Designed runs gaining 10+ yards", "Count", ""),
    "dropbacks": ("Dropbacks", "Count", "Same as pass_plays; used as the denominator for sack and scramble rates."),
    "sacks_taken": ("Sacks suffered by the offence", "Count", ""),
    "scrambles": ("QB scrambles", "Count", ""),
    "air_yards_att": ("Pass attempts with air yards recorded", "Count", "Excludes sacks. 0 before 2006."),
    "air_yards_sum": ("Total air yards on those attempts", "Sum", "0 before 2006."),
    "deep_passes": ("Pass attempts of 20+ air yards", "Count", "0 before 2006."),
    "cpoe_att": ("Dropbacks with a CPOE value", "Count", "0 before 2006."),
    "cpoe_sum": ("Total CPOE on those dropbacks", "Sum", "0 before 2006."),
    "third_att": ("3rd-down offensive plays", "Count", ""),
    "third_conv": ("3rd downs converted", "Count", ""),
    "fourth_decisions": ("4th downs where the team went for it, punted or kicked a field goal", "Count", ""),
    "fourth_go": ("4th-down go-for-it attempts", "Count", ""),
    "close_fourth_decisions": ("4th-down decisions with the score within 8 points", "Count", ""),
    "close_fourth_go": ("4th-down go-for-it attempts with the score within 8 points", "Count", ""),
    "fourth_conv": ("4th-down attempts converted", "Count", ""),
    "fourth_conv_att": ("4th-down attempts with a recorded result", "Count of converted + failed",
                        "Almost always equal to fourth_go."),
    "two_pt_att": ("2-point conversion attempts", "Count", ""),
    "two_pt_made": ("Successful 2-point conversions", "Count", ""),
    "xp_att": ("Kicked extra point attempts", "Count", ""),
    "xp_made": ("Successful extra points", "Count", ""),
    "fg_att": ("Field goal attempts", "Count", "Includes blocked kicks."),
    "fg_made": ("Field goals made", "Count", ""),
    "fg50_att": ("Field goal attempts of 50+ yards", "Count", ""),
    "fg50_made": ("Field goals made from 50+ yards", "Count", ""),
    "fg_distance_sum": ("Total distance of all field goal attempts", "Sum of kick_distance", ""),
    "giveaways": ("Interceptions thrown + fumbles lost", "Count", "Offensive plays only."),
    "def_plays": ("Opponent offensive plays", "Count", ""),
    "def_epa": ("Total EPA allowed on opponent plays", "Sum of EPA", ""),
    "def_success": ("Opponent plays with positive EPA", "Count", ""),
    "def_explosive_plays": ("Explosive plays allowed", "Count", ""),
    "def_dropbacks": ("Opponent dropbacks", "Count", ""),
    "sacks_made": ("Sacks made by the defence", "Count", ""),
    "takeaways": ("Interceptions + fumbles recovered by the defence", "Count", "Defensive plays only."),
    "def_third_att": ("Opponent 3rd-down plays", "Count", ""),
    "def_third_conv": ("Opponent 3rd downs converted", "Count", ""),
    "penalties": ("Accepted penalties committed by the team", "Count", ""),
    "penalty_yards": ("Penalty yards committed by the team", "Sum", ""),
    "penalties_drawn": ("Accepted penalties committed by opponents", "Count", ""),
    "penalty_yards_drawn": ("Penalty yards committed by opponents", "Sum", ""),
    "timeouts": ("Timeouts called by the team", "Count", ""),
    "rz_drives": ("Drives reaching the opponent's 20", "Count of distinct drives", ""),
    "rz_tds": ("Red zone drives that ended in a touchdown", "Count", ""),
    "close_games": ("Games within 8 points entering the 4th quarter", "Count", ""),
    "close_wins": ("Close games won", "Count", ""),
    "close_win_points": ("Close-game wins with ties as half", "close_wins + 0.5 x close ties", ""),
    "trailing_games": ("Games trailing entering the 4th quarter", "Count", ""),
    "comeback_wins": ("Games trailing entering the 4th quarter that were won", "Count", ""),
    "leading_games": ("Games leading entering the 4th quarter", "Count", ""),
    "blown_leads": ("Games leading entering the 4th quarter that were lost", "Count", ""),
    "tied_games": ("Games tied entering the 4th quarter", "Count", ""),
    "overtime_games": ("Games that went to overtime", "Count", ""),
    "q4_points_for": ("Points scored in the 4th quarter", "Sum", ""),
    "q4_points_against": ("Points allowed in the 4th quarter", "Sum", ""),
    "pat_tries": ("All post-touchdown tries", "two_pt_att + xp_att", ""),
    "net_penalties": ("Penalties drawn minus committed", "penalties_drawn - penalties", ""),
    "turnover_margin": ("Takeaways minus giveaways", "takeaways - giveaways", ""),
    "q4_point_diff": ("4th-quarter point differential", "q4_points_for - q4_points_against", ""),
    "close_giveaways": ("Giveaways on close-game offensive plays", "Count", "Close = within 8 points at the snap."),
    "close_off_epa": ("Total EPA on close-game offensive plays", "Sum of EPA", ""),
    "close_off_success": ("Close-game offensive plays with positive EPA", "Count", ""),
    "close_explosive_plays": ("Explosive close-game offensive plays", "Count", ""),
    "close_third_att": ("Close-game 3rd-down plays", "Count", ""),
    "close_third_conv": ("Close-game 3rd downs converted", "Count", ""),
    "def_close_plays": ("Opponent close-game offensive plays", "Count", ""),
    "def_close_epa": ("Total EPA allowed on opponent close-game plays", "Sum of EPA", ""),
    "def_close_success": ("Opponent close-game plays with positive EPA", "Count", ""),
    "def_close_takeaways": ("Takeaways on opponent close-game plays", "Count", ""),
    "close_penalties": ("Accepted penalties committed by the team with the score within 8", "Count", ""),
    "close_snaps": ("Close-game offensive + defensive plays", "close_plays + def_close_plays",
                    "Denominator for penalty_rate_close."),
}

TEAM_GAMES = {
    "game_id": ("Unique game ID", FROM_NFLVERSE,
                "Format year_week_away_home. Uses the team codes of the time (e.g. OAK, SD, STL)."),
    "week": ("Week of the regular season", FROM_NFLVERSE, ""),
    "gameday": ("Date of the game", FROM_NFLVERSE + " (schedule file)", ""),
    "opponent": ("The other team in the game", "Created by splitting each game into one row per team", ""),
    "home_away": ("Whether the team was at home", "'Home' or 'Away'", ""),
    "team_group": ("'Top 8' or 'Rest of league'", "Based on is_top8", ""),
    "opponent_is_top8": ("Whether the opponent was a top-8 team that year", "Looked up from the standings",
                         "Useful for 'top teams vs top teams' comparisons."),
    "points_for": ("Team's final score", FROM_NFLVERSE, "Includes overtime."),
    "points_against": ("Opponent's final score", FROM_NFLVERSE, "Includes overtime."),
    "final_margin": ("Final point margin", "points_for - points_against", "Positive = won."),
    "outcome": ("Game result", "W, L or T from final_margin", ""),
    "overtime": ("Whether the game went to overtime", FROM_NFLVERSE + " (schedule file)", "1 = yes, 0 = no."),
    "score_for_entering_q4": ("Team's score at the end of the 3rd quarter", "Last running score in quarters 1-3", ""),
    "score_against_entering_q4": ("Opponent's score at the end of the 3rd quarter",
                                  "Last running score in quarters 1-3", ""),
    "margin_entering_q4": ("Score margin entering the 4th quarter",
                           "score_for_entering_q4 - score_against_entering_q4", "Positive = leading."),
    "q4_situation": ("Game state entering the 4th quarter", "'Leading', 'Trailing' or 'Tied' from margin_entering_q4", ""),
    "close_entering_q4": ("Whether the game was close entering the 4th quarter", "|margin_entering_q4| <= 8",
                          "Close = one score (8 points: touchdown + 2-point conversion)."),
    "comeback_win": ("Trailing entering the 4th quarter and won", "q4_situation = Trailing AND outcome = W",
                     "Overtime wins count."),
    "blown_lead": ("Leading entering the 4th quarter and lost", "q4_situation = Leading AND outcome = L",
                   "Overtime losses count."),
    "q4_points_for": ("Points scored in the 4th quarter", "Score at end of Q4 - score at end of Q3",
                      "Overtime points excluded."),
    "q4_points_against": ("Points allowed in the 4th quarter", "Score at end of Q4 - score at end of Q3",
                          "Overtime points excluded."),
    "team_spread_line": ("Pre-game betting spread from this team's point of view",
                         "nflverse spread_line, sign flipped for the away team",
                         "Positive = the team was favoured by that many points. A measure of expected strength."),
    "total_line": ("Pre-game betting over/under for total points", FROM_NFLVERSE + " (schedule file)", ""),
    "div_game": ("Whether the opponent was in the same division", FROM_NFLVERSE + " (schedule file)",
                 "1 = yes, 0 = no."),
    "roof": ("Stadium roof type", FROM_NFLVERSE + " (schedule file)", "outdoors, dome, closed or open."),
    "surface": ("Playing surface", FROM_NFLVERSE + " (schedule file)", "e.g. grass, fieldturf. Some blanks."),
    "temp": ("Temperature at kickoff (F)", FROM_NFLVERSE + " (schedule file)", "Blank for domes and closed roofs."),
    "wind": ("Wind speed at kickoff (mph)", FROM_NFLVERSE + " (schedule file)", "Blank for domes and closed roofs."),
    "stadium": ("Stadium name", FROM_NFLVERSE + " (schedule file)", ""),
}

PLAYS = {
    "game_id": TEAM_GAMES["game_id"],
    "week": TEAM_GAMES["week"],
    "posteam": ("Team with the ball (offence)", FROM_NFLVERSE, ""),
    "defteam": ("Team on defence", FROM_NFLVERSE, ""),
    "posteam_is_top8": ("Whether the offence was a top-8 team that year", "Looked up from the standings", ""),
    "defteam_is_top8": ("Whether the defence was a top-8 team that year", "Looked up from the standings", ""),
    "home_team": ("Home team", FROM_NFLVERSE, ""),
    "away_team": ("Away team", FROM_NFLVERSE, ""),
    "game_seconds_remaining": ("Seconds left in the game at the snap", FROM_NFLVERSE, "900 to 0 in the 4th quarter."),
    "down": ("Down (1-4)", FROM_NFLVERSE, "Blank on kickoffs, extra points and 2-point tries."),
    "ydstogo": ("Yards needed for a first down", FROM_NFLVERSE, ""),
    "yardline_100": ("Distance to the opponent's end zone", FROM_NFLVERSE, "20 = at the opponent's 20 (red zone)."),
    "score_differential": ("Offence score minus defence score before the play", FROM_NFLVERSE, ""),
    "is_close": ("Whether the score was within 8 points at the snap", "|score_differential| <= 8", "1 = yes."),
    "play_type": ("Type of play", FROM_NFLVERSE,
                  "pass, run, punt, field_goal, extra_point, kickoff, no_play (cancelled by penalty), "
                  "qb_kneel, qb_spike."),
    "is_scrimmage": ("Whether the play was a normal offensive play",
                     "play_type is pass or run AND not a 2-point try",
                     "1 = yes. This is the set of plays used for all offensive factors."),
    "is_pass": ("Whether the play was a called pass", "is_scrimmage AND nflverse pass flag = 1",
                "Includes sacks and scrambles."),
    "is_rush": ("Whether the play was a designed run", "is_scrimmage AND not is_pass", ""),
    "qb_scramble": ("QB dropped back but ran", FROM_NFLVERSE, "1 = yes."),
    "shotgun": ("Offence lined up in shotgun formation", FROM_NFLVERSE, "1 = yes."),
    "no_huddle": ("Offence ran the play without a huddle", FROM_NFLVERSE,
                  "1 = yes. Not recorded before 2006 (shows as 0)."),
    "yards_gained": ("Yards gained on the play", FROM_NFLVERSE, ""),
    "is_explosive": ("Whether the play was explosive", "Pass of 20+ yards OR run of 10+ yards", "1 = yes."),
    "air_yards": ("How far the pass travelled past the line of scrimmage", FROM_NFLVERSE, "Blank before 2006."),
    "cpoe": ("Completion % over expected for the pass", FROM_NFLVERSE,
             "Percentage points. Blank before 2006 and on non-passes."),
    "epa": ("Expected points added by the play", FROM_NFLVERSE,
            "How much the play changed the expected score. Positive = good for the offence."),
    "success": ("Whether EPA was above zero", FROM_NFLVERSE, "1 = yes."),
    "wpa": ("Win probability added by the play", FROM_NFLVERSE,
            "Change in the offence's chance of winning (e.g. +0.20 = 20 points more likely to win). "
            "Not used in any factor."),
    "sack": ("Quarterback was sacked", FROM_NFLVERSE, "1 = yes."),
    "interception": ("Pass was intercepted", FROM_NFLVERSE, "1 = yes."),
    "fumble_lost": ("Offence fumbled and lost the ball", FROM_NFLVERSE, "1 = yes."),
    "is_turnover": ("Whether the play was a turnover", "is_scrimmage AND (interception OR fumble_lost)", "1 = yes."),
    "third_down_converted": ("3rd down converted to a first down", FROM_NFLVERSE, "1 = yes."),
    "fourth_down_decision": ("What the team did on 4th down", "Go for it (run/pass), Punt or Field goal",
                             "Blank on other downs."),
    "fourth_down_converted": ("4th down converted to a first down", FROM_NFLVERSE, "1 = yes."),
    "two_point_attempt": ("Play was a 2-point conversion try", FROM_NFLVERSE, "1 = yes."),
    "two_point_conv_result": ("Result of the 2-point try", FROM_NFLVERSE, "success or failure."),
    "extra_point_attempt": ("Play was a kicked extra point", FROM_NFLVERSE, "1 = yes."),
    "extra_point_result": ("Result of the extra point", FROM_NFLVERSE, "good, failed, blocked or aborted."),
    "field_goal_attempt": ("Play was a field goal attempt", FROM_NFLVERSE, "1 = yes."),
    "field_goal_result": ("Result of the field goal", FROM_NFLVERSE, "made, missed or blocked."),
    "kick_distance": ("Distance of the kick in yards", FROM_NFLVERSE, ""),
    "penalty": ("An accepted penalty occurred on the play", FROM_NFLVERSE, "1 = yes."),
    "penalty_team": ("Team that committed the penalty", FROM_NFLVERSE, ""),
    "penalty_type": ("Type of penalty (e.g. Offensive Holding)", FROM_NFLVERSE, ""),
    "penalty_yards": ("Penalty yards", FROM_NFLVERSE, ""),
    "timeout": ("A timeout was called after the play", FROM_NFLVERSE, "1 = yes."),
    "timeout_team": ("Team that called the timeout", FROM_NFLVERSE, ""),
    "touchdown": ("A touchdown was scored on the play", FROM_NFLVERSE, "1 = yes."),
    "td_team": ("Team that scored the touchdown", FROM_NFLVERSE, ""),
    "fixed_drive": ("Drive number within the game", FROM_NFLVERSE, ""),
    "fixed_drive_result": ("How the drive ended", FROM_NFLVERSE,
                           "Touchdown, Field goal, Punt, Turnover, Turnover on downs, etc."),
}

DICTIONARY = {
    "factor": ("Column name of the factor", "", "Matches the column names in the summary and team files."),
    "numerator": ("Count column on top of the division", "", "Count columns are in team_season_factors.csv."),
    "denominator": ("Count column on the bottom of the division", "", "'games' = a per-game factor."),
    "category": ("Topic the factor belongs to", "", "e.g. Run vs pass, 4th-down aggressiveness."),
    "label": ("Readable name for chart titles", "", ""),
    "description": ("Plain-English definition", "", ""),
    "first_year": ("First year the factor has reliable data", "", "2006 for four factors; 2001 for all others."),
    "source": ("Where the underlying data came from", "", ""),
}


def factor_rows():
    rows = {}
    for name, num, den, _category, _label, description, first in FACTORS:
        notes = FACTOR_NOTES.get(name, "")
        if first == CHARTED_FROM_2006:
            notes = ("Blank before 2006 (not recorded by nflverse for 2001-05). " + notes).strip()
        rows[name] = (description, f"{num} / {den}", notes)
    return rows


FACTOR_META = factor_rows()
N_FACTORS = len(FACTORS)
FACTOR_CATEGORY = {f[0]: f[3] for f in FACTORS}

# ---------------------------------------------------------------------------
# File descriptions
# ---------------------------------------------------------------------------

FILES = [
    {
        "file": "year_group_summary.csv",
        "title": "Year group summary",
        "what": "The main comparison file. One row per five-year group and team group "
                "(5 year groups plus an 'All years' row, x 3 team groups = 18 rows).",
        "contains": f"All {N_FACTORS} factors for the Top 8, the Rest of league, and All teams in each five-year group, "
                    "plus an 'All years (2001-25)' row that combines every year. "
                    "Each factor was calculated by adding up the counts for every team in the group first and "
                    "then dividing, so every play is weighted equally. The calculations below refer to count "
                    "columns found in team_season_factors.csv.",
        "uses": "The core of the dashboard: comparing how each factor changed across the five year groups, and "
                "whether the top 8 differ from the rest of the league. Ideal for clustered bar charts and small "
                "multiples.",
        "sections": [("Identifiers", ["year_group", "year_group_order", "team_group", "team_seasons", "games"])],
        "meta": {**IDENTIFIERS, **SUMMARY_IDENTIFIERS},
        "factors": True,
    },
    {
        "file": "year_summary.csv",
        "title": "Year summary",
        "what": "The same as the year group summary but for each individual year "
                "(25 years x 3 team groups = 75 rows).",
        "contains": f"All {N_FACTORS} factors for the Top 8, the Rest of league, and All teams in every year from 2001 to "
                    "2025, calculated the same way (counts added up first, then divided).",
        "uses": "Line charts showing trends year by year, such as the jump in 2-point tries after the 2015 rule "
                "change or the rise in 4th-down attempts. Single-year Top 8 values are based on only 8 teams, so "
                "they bounce around more than the year group figures.",
        "sections": [("Identifiers", ["year", "year_group", "year_group_order", "team_group", "team_seasons", "games"])],
        "meta": {**IDENTIFIERS, **SUMMARY_IDENTIFIERS},
        "factors": True,
    },
    {
        "file": "team_season_factors.csv",
        "title": "Team season factors",
        "what": "One row per team per year (799 rows: 31 teams in 2001 and 32 in every year after).",
        "contains": "Each team's regular-season record and rank (whole game, not just the 4th quarter), whether "
                    f"it was a top-8 team, all {N_FACTORS} factors for that team, and about 80 raw count columns that the "
                    "factors are calculated from.",
        "uses": "Looking at individual teams (e.g. which teams were the top 8 each year), scatter plots such as "
                "win % against turnover margin, and checking or rebuilding any factor from its counts. Rates for "
                "rare events (2-point tries, 50+ yard field goals) are unreliable for a single team in a single "
                "year; use the summary files for those.",
        "sections": [("Identifiers and standings", ["year", "year_group", "year_group_order", "team", "team_group",
                                                    "is_top8", "year_rank", "wins", "losses", "ties", "win_pct",
                                                    "points_for", "points_against", "point_diff"])],
        "meta": {**IDENTIFIERS,
                 "team_group": ("'Top 8' or 'Rest of league'", "Based on is_top8", "")},
        "factors": True,
        "counts": True,
    },
    {
        "file": "team_games.csv",
        "title": "Team games",
        "what": "One row per team per game (12,942 rows: every regular-season game appears twice, once from "
                "each team's point of view).",
        "contains": "The score entering the 4th quarter, 4th-quarter points, the final result, whether the game "
                    "was close, comebacks and blown leads, plus game context from the nflverse schedule file "
                    "(home/away, overtime, betting lines, division game, roof, surface, weather, stadium).",
        "uses": "Close-game and comeback visuals (e.g. how often top teams win games that are close entering "
                "the 4th), how top teams do against other top teams, and context such as home field or weather.",
        "sections": [("All columns", None)],
        "meta": {**IDENTIFIERS, **TEAM_GAMES},
    },
    {
        "file": "q4_plays.csv",
        "title": "4th-quarter plays",
        "what": "One row per 4th-quarter regular-season play (309,208 rows, about 82 MB).",
        "contains": "The individual plays every factor was built from: situation (down, distance, field "
                    "position, score, time left), what happened, and the tags we created (close, offensive "
                    "play, pass, run, explosive, turnover, 4th-down decision, top-8 flags). Yes/no columns use "
                    "1 = yes and 0 = no.",
        "uses": "Building a custom measure the summary files don't cover, or filtering to specific situations "
                "(e.g. only the final 2 minutes). Most visuals will not need this file.",
        "sections": [("All columns", None)],
        "meta": {**IDENTIFIERS, **PLAYS},
    },
    {
        "file": "factor_dictionary.csv",
        "title": "Factor dictionary",
        "what": f"One row per factor ({N_FACTORS} rows).",
        "contains": "Each factor's column name, the count columns used to calculate it, its category, a "
                    "readable label, a description, the first year with reliable data, and the source.",
        "uses": "Keeping definitions consistent across the group, labelling charts, grouping factors by "
                "category in Power BI (link its 'factor' column to unpivoted factor columns), and writing the "
                "memo.",
        "sections": [("All columns", None)],
        "meta": DICTIONARY,
    },
]

# ---------------------------------------------------------------------------
# Word helpers
# ---------------------------------------------------------------------------


def shade(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def repeat_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:tblHeader")
    el.set(qn("w:val"), "true")
    tr_pr.append(el)


def write_cell(cell, text, bold=False, color=None, mono=False, size=8.5):
    cell.text = ""
    run = cell.paragraphs[0].add_run(text)
    run.bold = bold
    run.font.size = Pt(size)
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    if mono:
        run.font.name = "Consolas"


def add_column_table(doc, sections):
    table = doc.add_table(rows=1, cols=4)
    table.style = "Table Grid"
    table.autofit = False
    header = table.rows[0]
    repeat_header(header)
    for cell, text, width in zip(header.cells, ["Column", "Definition", "Calculation", "Notes"], COL_WIDTHS):
        write_cell(cell, text, bold=True, color="FFFFFF", size=9)
        shade(cell, NAVY)
        cell.width = width

    for title, rows in sections:
        sec = table.add_row()
        merged = sec.cells[0].merge(sec.cells[3])
        write_cell(merged, title, bold=True, size=9)
        shade(merged, LIGHT)
        for name, (definition, calculation, notes) in rows:
            cells = table.add_row().cells
            write_cell(cells[0], name, bold=True, mono=True)
            write_cell(cells[1], definition)
            write_cell(cells[2], calculation)
            write_cell(cells[3], notes)
            for cell, width in zip(cells, COL_WIDTHS):
                cell.width = width


def csv_header(file_name):
    with open(DATA_DIR / file_name, newline="") as f:
        return next(csv.reader(f))


def build_sections(spec):
    columns = csv_header(spec["file"])
    meta = spec["meta"]
    sections = []
    used = set()

    for title, cols in spec["sections"]:
        cols = cols if cols is not None else columns
        sections.append((title, [(c, meta[c]) for c in cols]))
        used.update(cols)

    if spec.get("factors"):
        by_category = {}
        for name, *_ in FACTORS:
            by_category.setdefault(FACTOR_CATEGORY[name], []).append((name, FACTOR_META[name]))
        for category, rows in by_category.items():
            sections.append((f"Factors: {category}", rows))
            used.update(name for name, _ in rows)

    if spec.get("counts"):
        rows = [(c, COUNTS.get(c) or meta[c]) for c in columns if c not in used]
        sections.append(("Raw counts (the building blocks of the factors)", rows))
        used.update(c for c, _ in rows)

    missing = [c for c in columns if c not in used]
    if missing:
        raise ValueError(f"{spec['file']}: no description for {missing}")
    return sections, len(columns)


def bullet(doc, label, text):
    p = doc.add_paragraph(style="List Bullet")
    p.add_run(label).bold = True
    p.add_run(text)


def main():
    doc = Document()
    section = doc.sections[0]
    section.orientation = WD_ORIENT.PORTRAIT
    for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(section, side, Inches(0.6))
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(10.5)

    doc.add_heading("NFL Late-Game Factors: Data Guide", level=0)
    doc.add_paragraph("COMM 335 Data Viz group project. A reference for every CSV file in the data folder and "
                      "every column in it.")
    p = doc.add_paragraph()
    p.add_run("Question: ").bold = True
    p.add_run("Have the factors that influence late-game (4th quarter) success for the top NFL teams changed "
              "over time?")

    doc.add_heading("Key definitions", level=1)
    bullet(doc, "Source: ", "nflverse play-by-play data (nflfastR) and the nflverse schedule file (nfldata), "
           "both free on GitHub.")
    bullet(doc, "Scope: ", "regular season only, 4th quarter only (overtime excluded), 2001-2025.")
    bullet(doc, "Top 8: ", "the 8 best regular-season records each year, ranked by win %, then point "
           "differential, then points scored.")
    bullet(doc, "Year groups: ", "2001-05, 2006-10, 2011-15, 2016-20, 2021-25.")
    bullet(doc, "Close: ", "score within 8 points (one score). For plays, measured at the snap; for games, "
           "measured entering the 4th quarter.")
    bullet(doc, "Offensive play: ", "a run or a called pass (sacks and scrambles count as passes). Kneel-downs, "
           "spikes, 2-point tries, kicks and plays cancelled by penalty are excluded.")
    bullet(doc, "Rates: ", "stored as decimals (0.25 = 25%). Per-game factors are divided by games played so the "
           "17-game seasons (2021 onward) are comparable.")
    bullet(doc, "Missing early data: ", "no-huddle rate, average air yards, deep pass rate and CPOE are blank "
           "before 2006 because nflverse did not record them.")

    doc.add_heading("Files at a glance", level=1)
    glance = doc.add_table(rows=1, cols=3)
    glance.style = "Table Grid"
    for cell, text in zip(glance.rows[0].cells, ["File", "One row per", "Main use"]):
        write_cell(cell, text, bold=True, color="FFFFFF", size=9)
        shade(cell, NAVY)
    glance_rows = [
        ("year_group_summary.csv", "Year group x team group (18)", "Main five-year-group comparison"),
        ("year_summary.csv", "Year x team group (75)", "Year-by-year trend lines"),
        ("team_season_factors.csv", "Team x year (799)", "Team-level detail, standings, raw counts"),
        ("team_games.csv", "Team x game (12,942)", "Close games, comebacks, game context"),
        ("q4_plays.csv", "4th-quarter play (309,208)", "Custom measures from individual plays"),
        ("factor_dictionary.csv", f"Factor ({N_FACTORS})", "Definitions and chart labels"),
    ]
    for row in glance_rows:
        cells = glance.add_row().cells
        for i, text in enumerate(row):
            write_cell(cells[i], text, bold=(i == 0), mono=(i == 0), size=9)

    for spec in FILES:
        doc.add_page_break()
        doc.add_heading(f"{spec['title']} ({spec['file']})", level=1)
        sections, n_cols = build_sections(spec)
        bullet(doc, "What it is: ", spec["what"])
        bullet(doc, "What it contains: ", f"{spec['contains']} ({n_cols} columns.)")
        bullet(doc, "What it can be used to analyze: ", spec["uses"])
        add_column_table(doc, sections)

    doc.save(OUT_PATH)
    print(f"Wrote {OUT_PATH.name}")


if __name__ == "__main__":
    main()
