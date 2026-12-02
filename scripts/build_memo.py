"""Generate Memo_Draft.docx (one-page memo + draft references page).

Re-running overwrites Memo_Draft.docx, so make edits in Word after generating.
"""

from pathlib import Path

from docx import Document
from docx.shared import Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
OUT_PATH = ROOT / "Memo_Draft.docx"
FONT_SIZE = Pt(10)


def para(doc, parts, style=None, space_after=3):
    """parts: list of (text, bold) tuples or a plain string."""
    p = doc.add_paragraph(style=style)
    if isinstance(parts, str):
        parts = [(parts, False)]
    for text, bold in parts:
        run = p.add_run(text)
        run.bold = bold
        run.font.size = FONT_SIZE
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.space_before = Pt(0)
    return p


def heading(doc, text):
    p = para(doc, [(text, True)], space_after=1)
    p.paragraph_format.space_before = Pt(4)
    p.runs[0].font.size = Pt(10.5)


def bullet(doc, label, text):
    p = para(doc, [(label, True), (text, False)], style="List Bullet", space_after=1)
    p.paragraph_format.left_indent = Inches(0.2)


def main():
    doc = Document()
    sec = doc.sections[0]
    for side in ("left_margin", "right_margin"):
        setattr(sec, side, Inches(0.7))
    for side in ("top_margin", "bottom_margin"):
        setattr(sec, side, Inches(0.6))
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = FONT_SIZE

    title = para(doc, [("MEMO", True)], space_after=2)
    title.runs[0].font.size = Pt(14)
    para(doc, [("To: ", True), ("COMM 335 Teaching Team     ", False), ("From: ", True),
               ("Group [#]     ", False), ("Date: ", True), ("[Date]", False)], space_after=0)
    para(doc, [("Re: ", True), ("Have the factors that influence late-game (4th quarter) success for the NFL's top "
                                "teams changed from 2001 to 2025?", False)], space_after=4)

    heading(doc, "Our question")
    para(doc, "We asked whether the way the NFL's best teams win late in games has changed over the last 25 years. "
              "We defined \"late game\" as the 4th quarter of regular-season games, \"top teams\" as the 8 best "
              "regular-season records each year, and compared five 5-year periods (2001-05 to 2021-25). Every "
              "factor is also shown for the rest of the league, so readers can tell whether a trend belongs to "
              "top teams or to the whole NFL.")

    heading(doc, "Data and source")
    para(doc, "We used play-by-play data from nflverse (nflverse, 2026), an open-source project that records every "
              "NFL play with about 370 variables, including analytics measures such as expected points added "
              "(EPA). We downloaded all regular-season plays from 2001 to 2025 (1.14 million plays) and added game "
              "details from the nflverse schedule file (Sharpe, 2026). We chose play-level data because published "
              "season statistics cannot be split by quarter; play-by-play data let us isolate the 4th quarter and "
              "the score at every snap.")

    heading(doc, "Methodology and data transformations (Python, then Power BI)")
    bullet(doc, "Ranking teams: ", "We calculated each team's win % (ties = half a win) from game results and ranked "
                                   "teams within each year, using point differential and then points scored as "
                                   "tiebreakers. We used win % instead of wins because seasons since 2021 have 17 "
                                   "games. Ranks 1-8 became \"Top 8\" and all others \"Rest of league.\"")
    bullet(doc, "Isolating the late game: ", "We kept only 4th-quarter plays (overtime excluded), leaving 309,208 "
                                             "plays, and tagged each one: offensive play (runs and called passes, "
                                             "with sacks and scrambles counted as passes; kneel-downs, spikes and "
                                             "2-point tries removed), close (score within 8 points), explosive, "
                                             "turnover, and 4th-down decision (go for it, punt or field goal). We "
                                             "also calculated the score entering the 4th quarter to identify close "
                                             "games, comebacks and blown leads.")
    bullet(doc, "Building factors: ", "We counted events for each of the 799 team-seasons and converted them into "
                                      "rates or per-game values (e.g. 4th-down go rate = go-for-it attempts / all "
                                      "4th-down decisions), creating 52 factors. The dashboard focuses on [pass rate "
                                      "in close games, 4th-down go rate, 2-point try rate, field goals, penalties and "
                                      "turnover margin], with close-game win % as the measure of success.")
    bullet(doc, "Comparing periods: ", "For each 5-year period we added up the counts across all teams before "
                                       "dividing, so every play is weighted equally rather than averaging team "
                                       "rates. The results were exported as CSV files and loaded into Power BI "
                                       "[describe any relationships or measures created in Power BI].")

    heading(doc, "Key insights")
    bullet(doc, "Success itself is stable: ", "Top-8 teams won 68-70% of games that were close entering the 4th "
                                              "quarter in every period, compared with about 44% for the rest of the "
                                              "league.")
    bullet(doc, "What has not changed is ball security: ", "Top-8 teams won the 4th-quarter turnover battle by "
                                                          "+0.23 to +0.27 per game in every period and converted "
                                                          "more 3rd downs (39-42% vs 36-37%).")
    bullet(doc, "What has changed is strategy: ", "In close games, the top 8's 4th-down go rate rose from 14.7% to "
                                                  "22.9%, mostly in 2021-25. Their 2-point try rate roughly doubled "
                                                  "after the 2015 extra-point rule change (8-12% to 16-18%), and "
                                                  "accuracy on 50+ yard field goals rose from 67% to 73%.")
    bullet(doc, "Some factors do not separate top teams: ", "Penalties per game were nearly identical to the rest "
                                                            "of the league (1.54 each in 2021-25), and top teams "
                                                            "passed slightly less in close games in every period.")

    heading(doc, "Conclusion and limitations")
    para(doc, "The foundations of late-game success (protecting the ball and sustaining drives) have stayed "
              "constant, while top teams' decisions have become more aggressive, following league-wide trends "
              "rather than leading them. Limitations: four measures (no-huddle, air yards, deep passes and "
              "completion % over expected) are unavailable before 2006, rare events such as 2-point tries are "
              "noisy for single teams, and the results show associations, not causes.", space_after=0)

    doc.add_page_break()
    head = para(doc, [("References", True)], space_after=6)
    head.runs[0].font.size = Pt(12)
    refs = [
        "Carl, S., & Baldwin, B. (2026). nflfastR: Functions to efficiently access NFL play by play data "
        "[Computer software]. https://www.nflfastr.com/",
        "nflverse. (2026). nflverse-data: Play-by-play data, 2001-2025 [Data set]. GitHub. "
        "https://github.com/nflverse/nflverse-data",
        "Sharpe, L. (2026). nfldata: NFL schedule and game results [Data set]. GitHub. "
        "https://github.com/nflverse/nfldata",
    ]
    for ref in refs:
        p = para(doc, ref, space_after=6)
        p.paragraph_format.left_indent = Inches(0.5)
        p.paragraph_format.first_line_indent = Inches(-0.5)

    head = para(doc, [("GenAI Statement of Acknowledgement", True)], space_after=6)
    head.paragraph_format.space_before = Pt(10)
    head.runs[0].font.size = Pt(12)
    para(doc, "[Draft: replace with the exact wording required by the course guide.] Our group used Claude "
              "(Anthropic), accessed through the Cursor code editor, to refine our research question, write Python "
              "code that downloaded and transformed the nflverse data, create a data dictionary, and draft this "
              "memo. All AI-generated output was reviewed, verified against the data, and edited by group members.")

    doc.save(OUT_PATH)
    print(f"Wrote {OUT_PATH.name}")


if __name__ == "__main__":
    main()
