"""
MGA Ryder Cup Points - 2025-26 season settings (season closed).

Loaded by mga_standings.py. Everything that belongs to one season lives in this
file: the event list, schedule labels and the match play brackets. The points
tables and all scoring rules stay in mga_standings.py and are shared by every season.
"""

SEASON = "2025-26"

# Line under the qualifier table heading on the overview page.
QUALIFIER_SUB = "Top {n} in Final Pts Standings"

# Tournament definitions:
# (display_name, sheet_name, event_type, team_size, places_paid, has_flights, date_str, participation_pts, season)
TOURNAMENTS = [
    # ── 2025-26 Season ──
    ("Member-Member '25",      "Member-Member 2025", "2man_mm",  2,  3,  False, "2025-11-01", 25,  "2025-26"),
    ("2-Man Scramble",         "2-Man Scramble",   "2man",       2,  4,  True,  "2025-12-06", 10,  "2025-26"),
    ("ABCD Scramble",          "ABCD Scramble",    "4man",       4,  5,  False, "2026-01-10", 10,  "2025-26"),
    ("2-Man Shamble",          "2-Man Shamble",    "2man",       2,  4,  True,  "2026-02-21", 10,  "2025-26"),
    ("Lonely Guy - Qualifier", None,               "lonely_guy", 1,  0,  False, "2026-03-07", 0,  "2025-26"),
    ("Quota",                  "Quota",            "individual", 1,  3,  True,  "2026-04-11", 10,  "2025-26"),
    ("The Gerald",             "The Gerald",       "individual", 1,  3,  True,  "2026-05-02", 10,  "2025-26"),
    ("Lonely Guy",             None,               "lonely_guy_mp", 1,  0,  False, "2026-07-12", 50,  "2025-26"),
    ("2 Man Match Play",       None,               "2man_mp", 2,  0,  False, "2026-05-11", 25,  "2025-26"),
    ("Member-Member '26",      "Member-Member 2026", "2man_mm",  2,  3,  True,  "2026-06-06", 25,  "2025-26"),
    ("Presidents Cup",         "Presidents Cup",   "presidents", 1,  5,  True,  "2026-07-11", 50,  "2025-26"),
    ("6-6-6",                  "6-6-6",            "2man",       2,  4,  True,  "2026-08-08", 10,  "2025-26"),
    # The Eldo Cup was played and carried no points (Ryan 2026-12-14), so it has no sheet.
    ("Eldo Cup",               None,               "eldo_cup",   0,  0,  False, "2026-09-18", 0,   "2025-26"),
]

# Schedule annotations
SCHEDULE_NOTES = {
    "Eldo Cup": "Qualification / Captain's picks",
    "6-6-6": "Last qualifying event",
}

MULTI_DAY_END = {
    "Member-Member '25": "2025-11-02",
    "Member-Member '26": "2026-06-07",
    "Presidents Cup": "2026-07-12",
    "Eldo Cup": "2026-09-20",
}

CANCELLED_EVENTS = {"Lonely Guy - Qualifier"}

# Eldo Cup field: the top N in the final points standings qualify, the rest of
# the field is captain's picks. Confirmed at 20 for the 2025-26 season.
QUALIFY_SPOTS = 20

# ── Match-play bracket results ───────────────────────────────────────────────
# Entered manually from the GolfGenius bracket JPGs (sources/Lonely_Guy_*.jpg,
# sources/2_Man_Match_Play_*.jpg). Each round win is scored as it completes;
# remaining rounds are appended to round_winners as they are played. Both
# brackets are now complete (champions crowned).
#
# Per-player scoring (points_structure/RYAN PARKS RYDER CUP RECOMMENDATIONS.xlsx,
# rows 25-29 - the "Field / N" / "Champion" columns):
#   - Participation (set per-tournament in TOURNAMENTS) to EVERY entrant.
#   - round_pts[r] added for each round r the player/team WON.
#   Each round win is a flat step on the ladder, with a 2x kicker at the top.
#   Lonely Guy: 64-player field, 6 rounds. +50 for R1-R5, +100 for the Champion
#               (the only 2x on this ladder). R1 Field/32, R2 Field/16,
#               R3 Field/8 (Round of 16, Jun 14), R4 Field/4 (Quarterfinals,
#               Jul 12), R5 Field/2 (Semifinals), R6 Champion.
#               Champion = 400/player (50 participation + 350 round points).
#   2 Man MP:   32-team field, 5 rounds. +25 for R1-R3, then BOTH of the last
#               two rounds pay 2x: +50 for R4 Field/2 (Semifinals - the win that
#               puts a team in the final) and +50 for R5 Champion.
#               R1 Field/16, R2 Field/8, R3 Field/4 (Quarterfinals).
#               Champion = 200/player (25 participation + 175 round points).
# Names are normalized to the canonical "Last, First" roster used across events.
MATCH_PLAY_RESULTS = {
    "Lonely Guy": {
        "round_pts": [50, 50, 50, 50, 50, 100],
        "entrants": [
            # 32 R1 matches (winner listed first in each pair)
            "Parks, Ryan", "Trevino, Bradley",
            "Harnett, William", "Dorrance, Will",
            "Wojnas, Jay", "Lanford, Mike",
            "Ludwig, George", "Collins, Don",
            "Harper, Ron", "Byrns, Ray",
            "Jones, Brent", "Phillips, Jason",
            "Russell, Jr", "Kelley, Mike",
            "Cottam, Ryan", "Tryggestad, Devon",
            "Quarles, Aaron", "Badgley, Rick",
            "Bolen, Trey", "Peirson, Matt",
            "Fry, Brett", "Rush, Jim",
            "Wells, Daniel", "McCall, Cam",
            "Parks, Mike", "Nelson, Brandon",
            "Coffin, Greg", "Liepins, Eric",
            "Donovan, John", "Girot, Robert",
            "Bruegel, Michael", "Novich, Darren",
            "Newbrough, Stu", "Hawley, Clay",
            "Spencer, Steve", "Novak, Dite",
            "Finnin, Michael", "Cross, Jeremy",
            "Lowe, Kevin", "Dunsworth, Michael",
            "Harless, Garrett", "Mendoza, Daniel",
            "Girot, Geoffrey", "Tredinnick, Rick",
            "Brown, Chris", "Ampaipitakwong, Pete",
            "Finn, Kelly", "Agnew, Mark",
            "Dowling, Patrick", "Weiss, Brian",
            "Miles, Ryan", "Recker, Thomas",
            "Anders, Ken", "Kiernan, John",
            "Bennett, Dustan", "Lavalette, John",
            "Morrone, Jeff", "Flanders, Andrew",
            "Locke, Tom", "Thomas, Bobby",
            "Butler, Terry", "Moore, Joseph",
            "Michelsen, John", "Larkin, Tripp",
        ],
        "round_winners": [
            # R1 winners (32)
            [
                "Parks, Ryan", "Harnett, William", "Wojnas, Jay", "Ludwig, George",
                "Harper, Ron", "Jones, Brent", "Russell, Jr", "Cottam, Ryan",
                "Quarles, Aaron", "Bolen, Trey", "Fry, Brett", "Wells, Daniel",
                "Parks, Mike", "Coffin, Greg", "Donovan, John", "Bruegel, Michael",
                "Newbrough, Stu", "Spencer, Steve", "Finnin, Michael", "Lowe, Kevin",
                "Harless, Garrett", "Girot, Geoffrey", "Brown, Chris", "Finn, Kelly",
                "Dowling, Patrick", "Miles, Ryan", "Anders, Ken", "Bennett, Dustan",
                "Morrone, Jeff", "Locke, Tom", "Butler, Terry", "Michelsen, John",
            ],
            # R2 winners (16)
            [
                "Harnett, William", "Ludwig, George", "Jones, Brent", "Cottam, Ryan",
                "Quarles, Aaron", "Wells, Daniel", "Parks, Mike", "Bruegel, Michael",
                "Spencer, Steve", "Lowe, Kevin", "Harless, Garrett", "Brown, Chris",
                "Miles, Ryan", "Anders, Ken", "Morrone, Jeff", "Butler, Terry",
            ],
            # R3 winners (8) - Round of 16, played Jun 14
            [
                "Harnett, William", "Jones, Brent", "Quarles, Aaron", "Bruegel, Michael",
                "Lowe, Kevin", "Brown, Chris", "Anders, Ken", "Butler, Terry",
            ],
            # R4 winners (4) - Quarterfinals, played Jul 12 (semifinalists)
            [
                "Harnett, William", "Bruegel, Michael", "Brown, Chris", "Butler, Terry",
            ],
            # R5 winners (2) - Semifinals (finalists)
            # Harnett def. Bruegel; Brown def. Butler
            [
                "Harnett, William", "Brown, Chris",
            ],
            # R6 winner (1) - Final: Harnett def. Brown
            [
                "Harnett, William",
            ],
        ],
    },
    "2 Man Match Play": {
        # R4 (Semifinals) and R5 (Champion) both pay the 2x step: 100/50 team/player
        "round_pts": [25, 25, 25, 50, 50],
        "entrants": [
            # 32 R1 matches (winner listed first in each pair)
            "Harless, Garrett + Harnett, William", "Girot, Geoffrey + Girot, Robert",
            "Brown, Chris + Finnin, Michael", "Tryggestad, Devon + Cross, Jeremy",
            "Ludwig, George + Novak, Dite", "Agnew, Mark + Morrone, Jeff",
            "Trevino, Bradley + Quarles, Aaron", "Alt, Kyle + Switser, Chris",
            "Dunsworth, Michael + Wells, Daniel", "Dowling, Patrick + Ampaipitakwong, Pete",
            "Wojnas, Jay + Locke, Tom", "Terranova, Adrian + Newbrough, Stu",
            "Dorrance, Will + Springer, Chris", "Rush, Jim + Avila, Tom",
            "Lang, Stuart + Adler, John", "Bausch, Marty + Thomas, Bobby",
            "Anders, Ken + Kiernan, John", "Parks, Mike + Cottam, Ryan",
            "Byrns, Ray + Desing, Patrick", "Bolen, Trey + Mueller, Shawn",
            "Coffin, Greg + Hawley, Clay", "Jones, Brent + Lowe, Kevin",
            "Swartz, Michael + Spencer, Steve", "Butler, Terry + Kelley, Mike",
            "Jones, Steve + Meredith, Mike", "Phillips, Jason + Larkin, Tripp",
            "Bruegel, Michael + Strickland, Joshua", "Nelson, Brandon + Badgley, Rick",
            "Recker, Thomas + Russell, Jr", "Wood, Peter + Lanford, Mike",
            "Collins, Don + Lavalette, John", "Novich, Darren + Reyes, Marvin",
        ],
        "round_winners": [
            # R1 winning teams (16)
            [
                "Harless, Garrett + Harnett, William", "Alt, Kyle + Switser, Chris",
                "Dunsworth, Michael + Wells, Daniel", "Dorrance, Will + Springer, Chris",
                "Rush, Jim + Avila, Tom", "Anders, Ken + Kiernan, John",
                "Parks, Mike + Cottam, Ryan", "Coffin, Greg + Hawley, Clay",
                "Jones, Brent + Lowe, Kevin", "Swartz, Michael + Spencer, Steve",
                "Phillips, Jason + Larkin, Tripp", "Bruegel, Michael + Strickland, Joshua",
                "Nelson, Brandon + Badgley, Rick", "Recker, Thomas + Russell, Jr",
                "Wood, Peter + Lanford, Mike", "Collins, Don + Lavalette, John",
            ],
            # R2 winning teams (8)
            [
                "Dunsworth, Michael + Wells, Daniel", "Dorrance, Will + Springer, Chris",
                "Rush, Jim + Avila, Tom", "Anders, Ken + Kiernan, John",
                "Jones, Brent + Lowe, Kevin", "Swartz, Michael + Spencer, Steve",
                "Nelson, Brandon + Badgley, Rick", "Collins, Don + Lavalette, John",
            ],
            # R3 winning teams (4) - Quarterfinals
            [
                "Anders, Ken + Kiernan, John", "Dorrance, Will + Springer, Chris",
                "Collins, Don + Lavalette, John", "Jones, Brent + Lowe, Kevin",
            ],
            # R4 winning teams (2) - Semifinals (finalists)
            [
                "Dorrance, Will + Springer, Chris", "Jones, Brent + Lowe, Kevin",
            ],
            # R5 winning team (1) - Final: Dorrance + Springer def. Jones + Lowe
            [
                "Dorrance, Will + Springer, Chris",
            ],
        ],
    },
}

# Schedule display for the match-play brackets. A finished bracket (mp_complete)
# renders as one Completed row spanning done_dates, with the champion's round
# points from fmt_first. A bracket still running renders the played rounds under
# Completed (done_label / done_best) plus an Ongoing row for the next round.
# Update done_* and next_round / next_date as later rounds finish.
MATCH_PLAY_ROUNDS = {
    "Lonely Guy": {
        "label": "Lonely Guy",
        "team_size": 1,
        "done_dates": "Apr 30 - Aug 2",
        "sort_date": "2026-08-02",   # bracket completion, for Completed ordering
        # done_label / done_best only render while a bracket is mid-flight
        "done_label": "Rounds 1-6",
        "done_best": "350",   # champion's round points per player (participation shown separately)
        "part": "50",
        "next_round": None,
        "next_date": None,
    },
    "2 Man Match Play": {
        "label": "2 Man Match Play",
        "team_size": 2,
        "done_dates": "Mar 21 - Aug 2",
        "sort_date": "2026-08-02",
        "done_label": "Rounds 1-5",
        "done_best": "175",
        "part": "25",
        "next_round": None,
        "next_date": None,
    },
}
