# MGA Results - Project Instructions

## On Every Conversation Start

1. Read `CURRENT_SEASON` in `mga_standings.py`, then the `TOURNAMENTS` list in `seasons/<current season>/config.py`
2. Open the root `Results.xlsx` (the current season's workbook) and compare sheet names against configured `sheet_name` values. Ignore the `Notes` sheet.
3. If there are NEW sheets not yet in the config, ask the user to confirm:
   - Which tournament in the config does this sheet belong to (match by name/date)
   - Date played (YYYY-MM-DD) - verify against existing config for weather fetch
   - Event type and team size (if not already in config)
   - Number of places paid
   - Flighted? (yes/no)
4. Set the `sheet_name` in the matching `TOURNAMENTS` entry
5. Run `python mga_standings.py` to regenerate outputs
6. If no new sheets found, tell the user "Config is up to date" and ask what they'd like to work on

## Key Files

- `mga_standings.py` - the generator: parsing, scoring, points tables, HTML/PDF output. Shared by every season.
- `seasons/<season>/config.py` - everything that belongs to one season: `TOURNAMENTS`, schedule notes, cancelled events, `QUALIFY_SPOTS`, match play brackets
- `seasons/<season>/weather.json` - weather saved on first lookup, so a published page never shifts when the weather service revises its history
- `Results.xlsx` (root) - the CURRENT season's results, one sheet per event
- `seasons/<past season>/Results.xlsx` - a closed season's results
- `mga_standings.html` / `index.html` / `mga_standings.pdf` - the current season's generated outputs (index.html is the GitHub Pages copy)
- `<past season>/index.html` (e.g. `2025-26/index.html`) - a closed season's page, served at `.../mga_standings/2025-26/`

## Seasons

- `python mga_standings.py` builds the current season to the root. `python mga_standings.py 2025-26` rebuilds a past season into its own folder.
- The current page has a small grey footer link, "Past seasons: 2025-26". A past season's page says "Final Standings" in place of an "Updated" time and links back to the current page. Neither link prints.
- A closed season's page treats every event as finished (Ryan 2026-12-14): Season Progress reads full, the schedule has only a Completed section, Event Spotlights shows every scored event (the current page shows only the most recent), and the points breakdown has a card per scored event, match play included. The 2025-26 Eldo Cup carried no points, so it has no sheet and no card.
- The points tables and scoring rules live in the generator, so a past season rebuilt today uses today's rules. If the committee changes points for a new season, the old values must move into the old season's `config.py` first, or the archive will rescore.

### Season Rollover

1. Tag the last commit of the closing season (`git tag season-YYYY-YY`).
2. Move the root `Results.xlsx` to `seasons/<closing season>/Results.xlsx`; start a new root `Results.xlsx` with a `Notes` sheet.
3. Create `seasons/<new season>/config.py` (copy the newest one, clear the events and brackets).
4. Set `CURRENT_SEASON` in `mga_standings.py` to the new season.
5. Build both: `python mga_standings.py <closing season>` then `python mga_standings.py`.
6. Compare the closing season's page against the last published page. Only the subtitle, the Next Up card and the footer should differ.

## Folder Layout

- Root - the live build only: `mga_standings.py`, `Results.xlsx`, generated HTML/PDF, `CLAUDE.md`
- `seasons/` - one folder per season: settings, saved weather, and a closed season's workbook (tracked)
- `2025-26/` - the closed season's published page (tracked). Not to be confused with `archive/`, which is old local material and is git-ignored.
- `sources/` - raw source inputs kept for manual data entry (bracket JPGs/PDFs, leaderboards, schedule); not read by the script
- `points_structure/` - points-restructure workstream: `build_proposed.py`, `gen_analysis.py`, points reference/proposed xlsx, and the generated `points_analysis` outputs
  - `RYDER CUP POINTS 2026.xlsx` - points structure reference
  - `RYDER CUP POINTS 2026 - PROPOSED.xlsx` - proposed restructure (pending committee approval)
- `archive/` - old-season material (2021/2022, Eldorado FedX) and unused avatar assets
- `handicaps/` - GHIN Handicap Index pull for Eldo Cup team selection; see its `_context.md`

`sources/`, `points_structure/`, `archive/`, and `handicaps/` are git-ignored (local-only); only the live build is tracked and deployed.

**`handicaps/` must stay git-ignored** - this repo is public via GitHub Pages, and member names paired with handicap indexes is personal data that must never deploy.

## Tournament Config Format

Each tournament in `TOURNAMENTS` (in `seasons/<season>/config.py`) is a 9-element tuple:
```python
(display_name, sheet_name, event_type, team_size, places_paid, has_flights, date_str, participation_pts, season)
```

- `sheet_name = None` means the tournament hasn't been played yet
- `date_str` is `"YYYY-MM-DD"` or `None` - used for weather auto-fetch (Open-Meteo, Eldorado CC, McKinney TX)
- `participation_pts` is always per-player (e.g., 25 for Member-Member, 10 for most others)
- `season` matches the season folder the config file sits in

## Sheet Format Types

### Standard (GolfGenius export)
- `Pos. | Players | To Par | Thru | Total` (or with a GolfGenius link in col A). Both layouts work: `parse_flighted_sheet` shifts a sheet that starts with `Pos.` in column A.
- A place that is not a number (`NC`, `DNF`, `WD`, `DQ`) earns participation and no placement points
- Player names in `"Last, First + Last, First"` format
- Flighted sheets have `"Flight N"` header rows separating sections

### Member-Member (match play)
Auto-detected when column G row 1 = `"Results"`:
- Column A: match play brackets with all participants
- Columns G & H: finishing place + player name in `"First Last"` format
- Names normalized to `"Last, First"` with last-name fallback matching

## Points System

- Placement points from `POINTS_TABLE`, keyed by `(event_type, places_paid)`
- Points source: "points_structure/RYAN PARKS RYDER CUP RECOMMENDATIONS.xlsx" (transcribed into `POINTS_TABLE` in the script; the xlsx is reference only, not read at runtime)
- Participation points: per-player flat amount, awarded to every participant regardless of finish
- Ties within paid places: average points across all positions occupied (e.g. 4-way T1 with 4 places = (100+80+60+40)/4 = 70)
- Ties straddling the last paid place: extend phantom places using the established increment between consecutive places (floored at 0), then average (e.g. 2-way T4 with 4 places = (40+20)/2 = 30)
- Ties entirely outside paid places: 0 points
- All values displayed as per-player only - no team totals or `/pl` caveats

### Match Play Ladders

Scored from `MATCH_PLAY_RESULTS`, not a sheet: participation to every entrant, plus `round_pts[r]` per round won. Flat steps with a 2x kicker at the top of the ladder (recommendations xlsx rows 25-29, the `Field / N` and `Champion` columns):
- **Lonely Guy** (64 players, 6 rounds): +50 for R1-R5, +100 Champion. Champion = 400/player (50 participation + 350).
- **2 Man Match Play** (32 teams, 5 rounds): +25 for R1-R3, then 2x on BOTH of the last two - +50 R4 (Semifinals, the win that reaches the final) and +50 R5 (Champion). Champion = 200/player (25 participation + 175).

`fmt_first()` hardcodes the 350 / 175 shown on the schedule page; keep it in sync with `round_pts`.

## Places Paid Rule (Standard Events)

For standard events (Individual, 2-Man, 3-Man, 4-Man): target **1/3 of the field** getting performance points.
- Use `calc_places_paid(event_type, total_teams, num_flights)` to pick the closest available option
- Equal payout across all flights - every flight pays the same number of places
- **Minimum 3 places paid**, always
- Available options: Individual/2-Man/3-Man: 3, 4, or 5 | 4-Man: 4, 5, or 6
- Special events (Member/Member, Presidents Cup, Lonely Guy, 2-Man Match Play, Eldo Cup) have places_paid set explicitly - do NOT apply the 1/3 rule

## Schedule Sections

Three sections in Season Schedule & Points:
- **Completed**: tournaments with results, plus cancelled events as `Cancelled*`, plus finished match play brackets (one row spanning `done_dates`, sorted in by `sort_date`)
- **Ongoing**: match play brackets still in progress, with deadline disclaimer. Only renders while at least one bracket is live - `mp_complete()` (final round has a single winner) moves a bracket to Completed
- **Upcoming**: future tournaments

The overview's **Season Progress** stat uses the same definition of "done" as the Completed section: events with a results sheet, plus cancelled events, plus match play brackets where `mp_complete()` is true. Counting `sheet_name is not None` alone undercounts, because the brackets score from `MATCH_PLAY_RESULTS` and never get a sheet.

## Club Documents

Filed in `sources/` (local only): `2027_MGA_Tournament_Calendar.pdf`, `Final Eldorado_MGA_Standing_Rules_2026_Dec14.pdf` (a Board review draft), `Eldorado MGA By-Laws.pdf`.

- By-Laws Article VII: the tournament year is September 1 through August 31.
- Ryan 2026-12-14: 2026-27 uses the same tournaments and the same point allocation as 2025-26. The points tables in the generator are unchanged.
- Known difference, not acted on: Standing Rule 15.7 lists the President's Cup as 300 / 225 / 150 / 75 / 25. The generator pays 300 / 240 / 180 / 120 / 60, which is what 2025-26 paid.
- Standing Rule 15.8 gives 20 participation points to the Club Championship. The schedule gives 20 to the Eldo Cup, carried over from 2025-26.

## Eldo Cup Qualifiers

The overview page's right-hand table is the qualifier list, not a generic leaderboard: **top `QUALIFY_SPOTS` (20) in the final points standings** qualify, remainder of the field is captain's picks. Hard cutoff at 20 on a closed season; if a tie straddles it the build prints a warning, since breaking that tie is a club decision, not a scoring rule. While a season is running the overview lists only the top `OVERVIEW_SPOTS` (10, set in the season file) plus everyone level with the last listed spot, with a note that the top 20 qualify.

## Standings

- Full table has all columns: Rank | +/- | Player | [Tournament columns] | Events | Participation Pts | Total Pts
- On screen (all widths) the table collapses to a compact card - Rank | +/- | Player | Total - with a tap/click-to-expand detail panel per player. The full wide grid is restored only for print. This keeps it from overflowing as tournament columns accumulate.
- Detail panel: one line per event the player entered, built from `player_detail` (computed in `process_all`) and injected as the `STANDINGS_DETAIL` JSON blob for the expander JS.
  - Match play: achievement badge + match wins + points, e.g. "Semifinalist - 4 match wins - +200 (+50 part.)". Badge from `mp_badge(wins, field)`: Champion / Finalist / Semifinalist / Quarterfinalist / Round of N / Round 1.
  - Stroke/flighted: finish + where + points, e.g. "1st, Flight 3 - +100" or "T2 of 15 - +50"; no placement points shows "... - participation".
- Footer (tfoot): right-aligned participation pts reference, repeats on every printed page

## Formatting Standards

- No em dashes - use hyphens (-) everywhere
- The look follows the club's printed pieces (Ryan 2026-12-14): the 2027 Tournament Calendar and the Standing Rules / By-Laws, both filed in `sources/`. Deep green #123d35, teal #0e7c7b for small labels, cream paper, Manrope for labels and tables. Titles use the original 'Segoe UI' stack: Ryan found the calendar's typeface (Cormorant Garamond) hard to read on screen and had it removed the same day.
- All of it lives in one block, `THEME_CSS` in `mga_standings.py`, which sits last in the stylesheet. Change the look there, not in the older rules above it.
- Fonts are served from the site's own `fonts/` folder (tracked, open license). No outside font service.
- Page top: green band with the club line, the title and the season. Section titles: bold, green rule under, a plain line below.
- Table headers: deep green with white text; pale green stripes
- The page title is "MGA Points Standings" (Ryan 2026-12-14; "Ryder Cup" dropped from the title) and the page carries no logo
- QR code (Ryan 2026-12-14): `SITE_URL` in the generator. The current page shows a Share block right under the overview section, the PDF carries the code in the green band, and each build writes `locker_room_sign.pdf` (git-ignored) to print and post. The archive page carries no code.
- The +/- column stays hidden until `RANK_CHANGE_MIN_EVENTS` (4) events are scored
- One hue: rank arrows are teal (up) and tan (down); amber only for a cancelled event
- Schedule page: must fit on one PDF page
- PDF: Letter size, landscape, 10mm margins, Playwright, backgrounds printed (the green table heads need them)

## Adding a New Tournament

1. Check the new sheet name in Results.xlsx
2. Match it to the correct unplayed tournament in `TOURNAMENTS` (by name/date)
3. Confirm the date with the user (weather will be fetched for that date)
4. Update `sheet_name` in the config tuple (`seasons/<current season>/config.py`)
5. Sheet format is auto-detected by the parser
6. Run `python mga_standings.py` to regenerate
