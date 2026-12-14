"""
MGA Ryder Cup Points - 2026-27 season settings.

Loaded by mga_standings.py. Everything that belongs to one season lives in this
file: the event list, schedule labels and the match play brackets. The points
tables and all scoring rules stay in mga_standings.py and are shared by every
season, so this season scores exactly like 2025-26 until the committee says otherwise.

Calendar source: sources/2027_MGA_Tournament_Calendar.pdf ("schedule subject to
final club approval"). The By-Laws set the tournament year as September 1 through
August 31, so this season runs from the October 2026 event to the September 2027
Eldo Cup. The calendar's October, November and December 2027 events belong to 2027-28.
"""

SEASON = "2026-27"

# Line under the qualifier table heading on the overview page.
# {shown} = spots listed, {n} = qualifying spots, {done} / {total} = events finished / scheduled.
QUALIFIER_SUB = "Top {shown} - after {done} of {total} events"

# How many spots the overview lists while the season runs (ties at the last spot
# are all shown). The top QUALIFY_SPOTS still qualify. Ryan 2026-12-14.
OVERVIEW_SPOTS = 10

# Tournament definitions:
# (display_name, sheet_name, event_type, team_size, places_paid, has_flights, date_str, participation_pts, season)
#   sheet_name = None until the event's sheet is added to the root Results.xlsx.
TOURNAMENTS = [
    # Fall 2026, played. Points are allocated the way 2025-26 allocated them (Ryan 2026-12-14).
    #   Member-Member-Member: flights of 7-8 teams, top third = 3 places.
    #   Red White Blue: 4 places, as every 2-man flighted event paid in 2025-26
    #     (Scramble, Shamble, 6-6-6). The top-third rule alone would give 3.
    #   One-Man Mulligan: flights of 11-12 players, top third = 4 places.
    ("Member-Member-Member",   "Member-Member-Member", "3man",   3,  3,  True,  "2026-10-17", 10,  "2026-27"),
    ("Red White Blue",         "Red-White-Blue",   "2man",       2,  4,  True,  "2026-11-14", 10,  "2026-27"),
    ("One-Man Mulligan",       "1 Man Mulligan ",  "individual", 1,  4,  True,  "2026-12-12", 10,  "2026-27"),
    # 2027, from the club calendar. Places paid and flights are last season's
    # values and get set for real when each event's sheet comes in.
    ("ABCD",                   None,               "4man",       4,  5,  False, "2027-01-09", 10,  "2026-27"),
    ("2-Man Shamble",          None,               "2man",       2,  4,  True,  "2027-02-20", 10,  "2026-27"),
    ("Lonely Guy",             None,               "lonely_guy_mp", 1,  0,  False, "2027-03-02", 50,  "2026-27"),
    ("Quota",                  None,               "individual", 1,  3,  True,  "2027-03-13", 10,  "2026-27"),
    ("2-Man Match Play",       None,               "2man_mp",    2,  0,  False, "2027-03-16", 25,  "2026-27"),
    ("President's Cup",        None,               "presidents", 1,  5,  True,  "2027-04-03", 50,  "2026-27"),
    ("The Gerald",             None,               "individual", 1,  3,  True,  "2027-05-15", 10,  "2026-27"),
    ("Member-Member",          None,               "2man_mm",    2,  3,  True,  "2027-06-12", 25,  "2026-27"),
    ("2-Man Scramble",         None,               "2man",       2,  4,  True,  "2027-07-10", 10,  "2026-27"),
    ("6-6-6",                  None,               "2man",       2,  4,  True,  "2027-08-07", 10,  "2026-27"),
    ("Eldo Cup",               None,               "eldo_cup",   0,  0,  False, "2027-09-10", 20,  "2026-27"),
]

# Schedule annotations: {display_name: grey note shown in the Status column}
SCHEDULE_NOTES = {
    "Lonely Guy": "Match play starts",
    "2-Man Match Play": "Match play starts",
    "Quota": "Date requested",
    "Eldo Cup": "Invites based on points",
}

# Last day of an event that runs more than one day: {display_name: "YYYY-MM-DD"}
MULTI_DAY_END = {
    "President's Cup": "2027-04-04",
    "Member-Member": "2027-06-13",
    "Eldo Cup": "2027-09-12",
}

# Events that were called off: {display_name, ...}
CANCELLED_EVENTS = set()

# Eldo Cup field: the top N in the final points standings qualify, the rest of
# the field is captain's picks. 20 was confirmed for 2025-26 and is carried
# over here; not yet confirmed for 2026-27.
QUALIFY_SPOTS = 20

# Match play brackets. Empty until a bracket is drawn. Copy the shape (and the
# round_pts ladders) from seasons/2025-26/config.py when the first round is played.
MATCH_PLAY_RESULTS = {}
MATCH_PLAY_ROUNDS = {}
