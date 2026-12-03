# UKU SpiritHub

An Apps Script for Google Sheets designed to aid the spirit committee in understanding spirit data across a ultimate season.

It collects data from individual tournament results, maps teams to clubs, tracks issues and calculates statistics for spirit awards.

One hub covers one season, or whatever dates are set on the Settings tab.

> **In progress:** international tournaments will be added by hand, not through the Schedule Manager.

## Schedule Manager

Tournaments are read from the **Schedule List** tab of the UKU Schedule Manager, set on the Settings tab. The hub reads these columns from row 1, by name:

| Column                     | Used for                                                                                          |
| -------------------------- | ------------------------------------------------------------------------------------------------- |
| Event Name                 | the tournament's name                                                                             |
| Start date                 | the tournament's date, and whether it is within the dates                                         |
| End date                   | shown on the Tournaments tab                                                                      |
| Schedule URL               | the tournament's schedule                                                                         |
| SOTG Sheet                 | the tournament's Form Responses, which identifies it                                              |
| SOTG Folder                | the Drive folder the Results and Breakdown file is published in, blank until the chair creates it |
| SOTG Results and Breakdown | the file the Schedule Manager published, whatever its name                                        |

Rows without a Schedule URL or SOTG Sheet, or starting outside the Start Date and End Date on the Settings tab, are left out.

On the Tournaments tab grey columns are filled on refresh and white columns are yours to edit:

| Column              | What it's for                                                                                                                                                                                      |
| ------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Event Name Override | A name to use instead of the Schedule Manager's. Event Name is the name used on every other tab                                                                                                    |
| Schedule Status     | Whether the schedule needs importing, set REFRESH to import it again                                                                                                                               |
| Spirit Form Status  | Whether the Form Responses need importing, set REFRESH to import them again                                                                                                                        |
| Include Results     | Import this tournament's results. Unticked for new tournaments                                                                                                                                     |
| International       | Only the receiving teams are UK teams. The scoring teams are left off the Teams and Clubs tabs, and NO-SCORES and UNDER-SUBMITTED are not checked, as only one or two scores per game are expected |

Each file's status is **NEW** (not imported yet), **EDITED** (changed since it was imported), **REFRESH**, **ERROR** (cannot be read, see Message), **MISSING** (no longer on the Schedule List) or **OK**. Event Status is **NOT INCLUDED** when Include Results is unticked, otherwise the first of MISSING, ERROR, REFRESH, EDITED, NEW that either file has, otherwise OK.

A tournament that leaves the Schedule List is removed, unless something was imported from it, then it stays as MISSING.

**Publish Status** says whether the tournament's Results and Breakdown file exists, named by the **Published File Name** on the Settings tab (`{event_name} Spirit Results and Breakdown` to begin with, change it to publish test copies without touching existing files). Files this hub publishes carry a hidden label only it can read, so it can tell them from files made by the Schedule Manager, by hand or by another hub. This hub's own file with the published name comes first, wherever it is found. Otherwise the file the Schedule Manager links to counts, whatever its name, as published files' names often differ from the Event Name, or failing that a file with the published name in the SOTG Folder. It is checked by Refresh Tournaments and Refresh Results and Issues, reading only file names and dates:

| Publish Status       | Meaning                                                                                                                        |
| -------------------- | ------------------------------------------------------------------------------------------------------------------------------ |
| NO FOLDER            | the Schedule Manager has no SOTG Folder for it yet, expected until the chair creates one                                       |
| NOT PUBLISHED        | no linked file, and no file with the published name in the SOTG Folder                                                         |
| PUBLISHED            | this hub's file, written after the Form Responses and schedule last imported changed                                           |
| OUT OF DATE          | this hub's file, but the Form Responses or schedule changed after it was written                                               |
| PUBLISHED EXTERNALLY | a file this hub did not create: the Schedule Manager's link, or one with the published name in the folder. It is never changed |
| ERROR                | the folder link is not a Drive folder, or cannot be read, see Message                                                          |

Results and Breakdown URL links to the file when there is one.

### Publishing

**SpiritHub > Publish Results** writes the Results and Breakdown file of every tournament with Include Results ticked, Event Status OK, an SOTG Folder, and Publish Status NOT PUBLISHED, OUT OF DATE or PUBLISHED EXTERNALLY:

- a new Google Sheet is made in the SOTG Folder with the Published File Name and this hub's hidden label. Next time the same file is rewritten, so its link never changes
- the file looks like the ones the Schedule Manager published: `<Event Name> SOTG Results` (each receiving team's count and averages, highest Total first, categories at or below 1.8 and totals at or below 9 coloured) and `<Event Name> SOTG Breakdown` (every form, by receiving team, each team's in the order its games were played, red lines between teams)
- only counted forms matched to a game go in, so duplicates, self scores, forms for games that did not happen, forms at a tournament without a schedule and deleted forms are left out
- a file with the published name that this hub did not make is never touched: the tournament is skipped with a note in Message. Rename it, or change the Published File Name
- File > Share > Publish to web, and copying the link to the Schedule Manager, are still done by hand

Tabs from an earlier version that lack columns added at the end, like these three, have them added on their own, keeping everything else.

Refresh Results and Issues reads the **Gamelist** tab of each included tournament's schedule onto the Games tab. Columns are read by position, as both team columns are headed "Team" and the score columns have no header: A Game, C Day, D Time, E Pitch, F and J the teams, G and I the scores. Games without both teams are left out, and 1-0 results are kept with Played unticked.

Refresh Results and Issues also reads each included tournament's **Form Responses**, finding two tabs by their header row rather than their name:

- the responses tab (today `Form responses 2`): every tab with the form's headers. There must be exactly one. Its rows go onto the Results tab. Rows with a missing team or a score that is not 0–4 are left out and listed in Message, placeholder rows with "Your Team Name" as the team are skipped
- the Deleted forms tab: the one with the form's headers and "Reason for deletion". Optional. Its rows go onto the Deleted Forms tab as they are, as a record of what the chair moved out. Some are scores taken out, others the original of a response that was edited and is still on Results, so they are never used in statistics

Then every response and deleted form is **matched to its game**, for tournaments whose schedule has been imported and is not ERROR or MISSING. For each scoring team → receiving team at a tournament, the forms on Results and on Deleted Forms are taken in the order they were submitted:

- a form can only be for a game that had started when it was submitted, and takes the earliest such game without a form
- with no game free, a form on Results takes the game of a deleted form, as a resubmission, or of a form on Results it beats (a comment first, then the later one)
- forms on Results left without a game are **Duplicate**, a team scoring itself is **Self score**, and a form with no game between the two teams is **No such game**. None of these count
- deleted forms never count, but take their game, so the forms on Results go to the right games. A deleted form that is a copy of a form still on Results (an edited comment, same submission time) takes that form's game, and one whose reason mentions "duplicate" takes none
- without a usable schedule every form is **No schedule** and counts as it is

Results and Deleted Forms show the Game, and Results a Counted tick and the Match. Only counted forms go into Counts for Award, Club Statistics and the Club Report. On Games, Team 1 Submitted and Team 2 Submitted are ticked when that team has a form for the game, counted or deleted, as a team whose form was deleted did submit, and a 1-0 game is Played if anyone submitted for it

International tournaments will be added by hand, not through the Schedule Manager. Not built yet.

## Setting up a hub

### If using the online editor

1. Create a Google Sheet
2. Open the Apps Script Editor from the top menu **Extensions > Apps Script**
3. Select **Settings** in the left hand menu and tick _"Show 'appsscript.json' manifest file in editor"_
4. Return to the **Editor** page from the left hand menu
5. Copy the contents of `appsscript.json` and `SpiritHub-<version>.js` into the editor, replacing what is there
6. Close the editor tab and refresh the Hub sheet
7. Run setup with the top menu **SpiritHub > SpiritHub Settings**. The first time, Google asks you to approve the hub's permissions:
   1. **Authorisation required** appears: click **Review permissions** (sometimes **OK**)
   2. Choose your Google account
   3. **Google hasn't verified this app** appears. This is expected, the hub is a private script, not a published app. Click **Advanced** (bottom left), then **Go to SpiritHub (unsafe)**
   4. The permission list appears. Tick **Select all** and click **Continue**. The hub asks for:
      - view and edit this spreadsheet only
      - see your Google Sheets, to read the results files (never to change them)
      - see information about your Google Drive files (names and dates, not their contents), to spot files that changed since they were imported
      - see, edit, create and delete only the specific Google Drive files you use with this app, to publish each tournament's Results and Breakdown file. It cannot open or change any other file
      - connect to an external service, to read all the results files at once from Google's own Drive and Sheets APIs
   5. The menu item does not carry on after approving: click **SpiritHub > SpiritHub Settings** again

   You only do this once per person. It happens again only when a new version of the hub asks for different permissions.
8. Wait until it stops saying Running Script
9. In the Hub section, paste the Schedule Manager link and set the Start Date and End Date of the tournaments this hub covers
10. Check the other settings to see if everything looks about right
11. Gather tournaments, from the top menu click **SpiritHub > Refresh Tournaments**
12. Gather results and raise issues, from the top menu click **SpiritHub > Refresh Results and Issues**
13. Look in the _Teams_ and _Clubs_ tabs, if you want to adjust a team's assigned club then type it in the _Club Override_ column
14. Generate statistics for determining Spirit Award Winner, from the top menu click **SpiritHub > Refresh Club Statistics**
15. If you want to adjust any of the settings for how the hub functions, from the top menu click **SpiritHub > SpiritHub Settings**, this will hide all tabs except settings, select any other menu items to hide settings and unhide all content tabs

### If using the clasp CLI

1. Create a Google Sheet
2. Open the Apps Script Editor from the top menu **Extensions > Apps Script**
3. Select **Settings** in the left hand menu and copy the Script ID
4. Copy the script ID into `.clasp.json`
5. Run `just push` which will format, build and push the current code to the sheet
6. Continue from step 6 in the above instruction

## Using the hub

Everything runs from the **SpiritHub** menu.

| Menu item                  | What it does                                                                                                                                                                                                                                                    |
| -------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| SpiritHub Settings         | Creates any missing tabs, then shows only the Settings tab. Safe to rerun                                                                                                                                                                                       |
| Version x.y.z              | Its name shows the version this hub runs, clicking it does nothing                                                                                                                                                                                              |
| Refresh Tournaments        | Reads the Schedule List of the Schedule Manager and updates the Tournaments tab, see [Schedule Manager](#schedule-manager)                                                                                                                                      |
| Refresh Results and Issues | Imports every included tournament's files marked NEW, EDITED or REFRESH: schedules onto Games, Form Responses onto Results and Deleted Forms. Then updates Teams and Clubs, and adds any new issues. With nothing to import it just runs the issue checks again |
| Publish Results            | Writes the Results and Breakdown file of every tournament ready to publish, see [publishing](#publishing)                                                                                                                                                       |
| Refresh Club Statistics    | Recalculates the Club Statistics, Division Report and Team Results tabs, no data import                                                                                                                                                                         |

A normal update after uploading tournament results:

1. **Refresh Tournaments.**
2. On the Tournaments tab, tick **Include Results** for this hub's tournaments and **International** for international events, set each tournament's **Div** (O, W or X), and set any file you want re-imported to **REFRESH**.
3. **Refresh Results and Issues.**
4. Check the Clubs tab for any duplicate looking clubs and set **Club Override** on the Teams tab to correct them. Clubs, and the Club column of Issues, update on edit.
5. **Refresh Club Statistics** to calculate spirit award winners.

Each tab has an info row at the top saying what it is, which columns you can edit and how it refreshes.

Every refresh logs how long each step took to the Apps Script **Executions** log, to find slow steps.

## Tabs

| Tab             | What it's for                                                                                                                                                                                                                                                            |
| --------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| Instructions    | The first tab, always shown: the steps after a tournament weekend, what each Deleted forms reason raises, and where to look when something says ERROR. Rewritten by SpiritHub Settings, so it matches the hub's version                                                  |
| Issues          | A working tracker of automatically flagged spirit issues. Each row is one team in one game, or one team at one tournament, see [issues](#issues) for more detail                                                                                                         |
| Tournaments     | The tournaments found by the tool, their metadata and tournament level controls. Duplicate or blank tournament names are highlighted red                                                                                                                                 |
| Games           | Every game on the Gamelist of each included schedule, one import per schedule even when divisions share it. Played is unticked for 1-0 results (forfeits and cancelled games)                                                                                            |
| Results         | All spirit results imported into a single table, this is automatically generated and used as the data source                                                                                                                                                             |
| Deleted Forms   | Every row of each included tournament's Deleted forms tab, with the chair's reason. A record only, never used in statistics                                                                                                                                              |
| Teams           | Every team seen in results and its club. Based on Name Rules a club is suggested but can be overridden here if suggestion is wrong                                                                                                                                       |
| Clubs           | All the clubs present in the Teams table, used to check for duplicates                                                                                                                                                                                                   |
| Club Statistics | Statistics of club spirit across a season, used to determine spirit award winner                                                                                                                                                                                         |
| Club Report     | Pick a club, then one of its teams, to see the totals and category scores each received, totals split by tournament. Teams ignore trailing brackets, so Birmingham 1 (WW4) and Birmingham 1 (WW2) are one team                                                           |
| Division Report | Totals by tournament and category scores, for All tournaments and for each Div (O, W, X) set on the Tournaments tab. Rebuilt by Refresh Club Statistics                                                                                                                  |
| Team Results    | One row per team per tournament: Club, Scores received, Mean, Median, the five category averages, and Position, Reverse Position and Teams at that tournament (e.g. 16, 2, 17). Counts the same scores as the published Results file. Rebuilt by Refresh Club Statistics |
| Club Contacts   | Email address for each club. New clubs are added at the bottom, the script never changes existing rows                                                                                                                                                                   |
| Email Templates | Hidden while refreshing. One subject and body per issue check, plus MULTIPLE for issues with several checks, with placeholders filled from the issue                                                                                                                     |
| Settings        | Hidden while refreshing. Sections for the Hub (Schedule Manager and dates), Spirit Award (minimum tournaments, international), Name Rules and Issue Rules                                                                                                                |

## Issues

Issues are about one team, at one of three levels:

| Level      | One issue per        | From                                      |
| ---------- | -------------------- | ----------------------------------------- |
| Play       | team in a game       | the scores the team received in that game |
| Scoring    | team in a game       | the form the team gave for that game      |
| Tournament | team at a tournament | the whole tournament                      |

Columns run Issue ID, Issue Date, Level, Club, Team, Tournament, Tournament Date, Game, Opponent, Score, Spirit, Comment, Checks, Details, Status, Committee Member, Notes, then the email columns. Score is the game's result from the team's side, e.g. 15-12W, 12-15L or 10-10D, blank without a game. Spirit is the spirit score behind the issue as total (rules, fouls, fair-mindedness, attitude, communication), e.g. 10 (2, 2, 2, 2, 2): the score the team received for Play issues, the score it gave for Scoring issues, blank for Tournament issues. A MULTIPLE-LOW-SCORE fills Game, Opponent, Score, Spirit and Comment with one entry per low score, separated by a blank line, with each comment under its team's name. For a DUPLICATE they are the counted form's. Comment is the comment from the same form, in quotes. For a REDACTED-COMMENT it shows both: Original comment and Redacted comment.

Everything found for the same issue goes into it: the Checks column lists every check, and Details has a short line for each, e.g. "Received a zero in Rules and Fair-Mindedness". A deleted form is a REDACTED-COMMENT when a form with the same teams and submission time is still on Results with a different comment. When its reason is one the Schedule Manager's delete step writes for a missing comment ("Total>14 & Comment required", "Total<6 & Comment required", "Comment required") or the check code itself, it raises TOTAL-NO-COMMENT or CATEGORY-NO-COMMENT as if it were still on Results. Otherwise it is a DELETED-ROW. Deleted forms use the game they were matched to. When a form has no game (a duplicate, a deleted form submitted before the teams played, or a tournament without a schedule) the issue is for the opponent instead of the game.

| Check               | Level      | Raised when                                                                                                                                                                                                                                                                                                                                           | Source |
| ------------------- | ---------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ------ |
| SINGLE-LOW-SCORE    | Play       | received a total of 6 or below in a game                                                                                                                                                                                                                                                                                                              | extra  |
| DANGEROUS-PLAY      | Play       | comment received mentions dangerous play                                                                                                                                                                                                                                                                                                              | policy |
| CHEATING            | Play       | comment received mentions cheating                                                                                                                                                                                                                                                                                                                    | extra  |
| HARASSMENT          | Play       | comment received mentions harassment or abuse                                                                                                                                                                                                                                                                                                         | extra  |
| MIN-CATEGORY        | Play       | received 0 in a category                                                                                                                                                                                                                                                                                                                              | extra  |
| TOTAL-NO-COMMENT    | Scoring    | gave a total above 14 or below 6 without a comment                                                                                                                                                                                                                                                                                                    | policy |
| CATEGORY-NO-COMMENT | Scoring    | gave a 0 or 4 in a category without a comment                                                                                                                                                                                                                                                                                                         | policy |
| DELETED-ROW         | Scoring    | a form was taken out and is on the Deleted Forms tab for any other reason, the details are the chair's reason                                                                                                                                                                                                                                         | extra  |
| REDACTED-COMMENT    | Scoring    | a comment was redacted: Comment shows the original and redacted versions, the details are the chair's reason                                                                                                                                                                                                                                          | extra  |
| SELF-SCORE          | Scoring    | a team scored itself                                                                                                                                                                                                                                                                                                                                  | extra  |
| NO-SUCH-GAME        | Scoring    | a form for two teams with no game on the schedule                                                                                                                                                                                                                                                                                                     | extra  |
| DUPLICATE           | Scoring    | more forms to an opponent than games, or a form the chair moved to Deleted forms with "duplicate" in the reason. The issue is in the game of the counted form the duplicate is closest to in time, with that form's Score, Spirit and Comment. Details list only the duplicates, deleted ones with their reason, ones still on Results as not counted | extra  |
| NO-SCORES           | Tournament | a team submitted no scores                                                                                                                                                                                                                                                                                                                            | policy |
| MULTIPLE-LOW-SCORE  | Tournament | a team received a total of 6 or below in 2 or more games. Details list each low score                                                                                                                                                                                                                                                                 | policy |
| UNDER-SUBMITTED     | Tournament | a team submitted for fewer than 50% of the games it played                                                                                                                                                                                                                                                                                            | policy |
| IMMEDIATE-AVERAGE   | Tournament | a team averaged below 8. Details list the club's earlier averages below 9 this season                                                                                                                                                                                                                                                                 | policy |
| MONITORING-AVERAGE  | Tournament | a team averaged below 9, but not below 8. Same details                                                                                                                                                                                                                                                                                                | policy |

Thresholds, keywords and on/off switches are in the Issue Rules section of the Settings tab. Rules added in later versions appear there on their own, rules from earlier versions can be deleted.

- Only tournaments ticked **Include Results** are checked
- Play checks and averages only use counted forms, so a duplicate is never held against the opponent
- Submission checks need the tournament's schedule. A team's games are the played games on the schedule, so a 1-0 is not expected to have scores unless someone submitted for it
- Comment checks and submission checks skip international tournaments, comments are not available and scoring teams are not necessarily UK teams
- "Earlier" averages are from tournaments with an earlier start date, among included tournaments

Refresh Results and Issues puts the tab back in order every time: club, then tournament (date, then name), team, level, checks and opponent, so a club's issues sit together. Filters are kept through every refresh, on this tab and every other.

Each refresh adds issues that are not already on the tab. When it finds a new check for an existing issue, the check is added to Checks and its section to Details, and a CLOSED issue goes back to NEW. Status, Committee Member and Notes are otherwise never changed, so filter and edit freely.

## Emails

The Issues tab drafts an email for each issue, ready to copy into whatever mail you use. SpiritHub never sends anything.

| Column        | What it holds                                                                                                                                                                                                                                                                                                     |
| ------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Email Address | the club's address from Club Contacts, on every issue so they can be searched by address, a formula so it is always current. "No email for club" when there is none, "n/a" when DELETED-ROW is the only check, as a form can be deleted for something either team did. Email Subject and Email Body say "n/a" too |
| Email Subject | filled from the issue's template while the issue is NEW                                                                                                                                                                                                                                                           |
| Email Body    | filled from the issue's template while the issue is NEW                                                                                                                                                                                                                                                           |

1. Fill in each club's address on the **Club Contacts** tab (several addresses separated by commas)
2. Check the wording on the **Email Templates** tab (open it with **SpiritHub > SpiritHub Settings**). An issue with one check uses that check's template, one with several uses **MULTIPLE**, one with none (e.g. added by hand) uses **MANUAL**. Every template is enabled to begin with, untick Enabled to stop drafting a check's emails. CHEATING, HARASSMENT, SELF-SCORE, NO-SUCH-GAME, DUPLICATE and DELETED-ROW have no template
3. **Refresh Results and Issues** fills Email Subject and Email Body for NEW issues whose template is enabled. Editing the Email Templates tab fills them again straight away
4. Copy the address, subject and body into your mail, check it and send it
5. Set the issue's Status to IN PROGRESS or CLOSED. Subject and body clear straight away, setting it back to NEW fills them again. What was sent is kept by your mail, not the hub

An issue added by hand gets an Email Address by copying the formula down from the row above.

Templates use placeholders such as `{club_name}`, `{team_name}`, `{tournament_name}`, `{game}`, `{opponent}`, `{score}`, `{spirit}`, `{comment}`, `{checks}`, `{missing_count}` and `{missing_opponents}`; the full list is in the tab's info row. An unknown placeholder is reported by Refresh Results and Issues, or when the template is edited, and nothing is filled until it is fixed.

## Club Statistics

Counts scores from tournaments ticked **Include Results**, between different clubs (inter-club scores are excluded). International tournaments count unless **Include International** is unticked in the Spirit Award section of the Settings tab.

A club qualifies for the award once it has entered the minimum number of tournaments in the Spirit Award section of the Settings tab (default 3), and ranks are among qualifying clubs.

- **Mean, SD, median, min, max, % 6 or below, 95% CI** of the scores each club received. The CI uses the t distribution, as was used in R script `group.CI`.
- **Club Model / Team Model**: the R script mixed model, `lmer(total ~ club + (1 | scorer/tournament))`, fitted by REML in `src/Model.ts`. It adjusts each club's mean for scorers who give higher or lower scores than others. It is fitted twice, with scorers grouped by club (as in R) and by team. Checked against statsmodels' REML fit: means and scorer effects agree to 4d.p.
- **Average Given** and **Scorer Effect**: how a club scores others.

## Development

Needs Node.js and [just](https://github.com/casey/just).

```
just install     # install TypeScript, Apps Script types, dprint, clasp and ts-blank-space
just login       # log in to Google for clasp, once
just check       # format and type check
just push        # check, build and push to Apps Script
```

- `src/` contains all the source code in seperate files, written in TypeScript.
- `src/appsscript.json` is the Apps Script manifest, pushed as it is. It turns on the Drive and Sheets advanced services and lists the permissions (`oauthScopes`), so change them there rather than in the editor, where the next push would undo them. Because the permissions are listed, Apps Script no longer works them out from the code: new code that needs another permission fails with "You do not have permission to call …" until the scope is added here
- `just build` strips the types from all `.ts` files in `src/` and joins them into a single JavaScript file `dist/SpiritHub-<version>.js`
  - Types are removed rather than compiled (using `ts-blank-space`), so the code comes out as written, then dprint tidies the spacing
  - Comments are left out of the build, they live in `src/`. Only the version header and a `// ---- File.ts ----` marker per file are added
  - Only TypeScript that can be removed this way is allowed (`erasableSyntaxOnly` in `tsconfig.json`): no `enum`, `namespace` or constructor parameter properties
  - Files are plain scripts sharing one global scope, as in Apps Script: never add `import` or `export`
  - This is the code pushed by `just push`
  - The idea here is that someone can easily copy this script into a sheet without having to set up all the development environment. They can copy straight from a GitHub release version.
- The version is controlled by `HUB_VERSION` in `src/Consts.ts`. Each change is its own commit with its own version: patch for changes you would not notice in the sheet, minor for new features.

Conventions:

- Private functions are named `_name_` so they do not appear in the Apps Script run menu. `onOpen` and `onEdit` are reserved names
- Checks and calculations are pure functions with no Google calls, so they can be tested outside Apps Script
- Formula columns get a formula on every row (not an ARRAYFORMULA), so tabs can be sorted. `_fillFormulaColumns_` writes each formula column in one call, Sheets copies the first row's formula down
- Every tab has an info row, a header row, then data from row 3 (`INFO_ROW`, `HEADER_ROW`, `DATA_ROW`)

### Keeping it fast

Apps Script time goes almost entirely on calls to Google, not on the code itself, so:

- The Schedule List is read in one call, and every file's modified time is fetched at once with `UrlFetchApp.fetchAll` (`_readFileVersions_`)
- Results files are fetched all at once with `UrlFetchApp.fetchAll`: every modified time, then every file's contents (`_readResultsFiles_`). Requests Google asks to slow down are retried once
- Tables are written as one block of values, then one call per formula column
- Clubs are rebuilt from data already in memory, never by waiting for formulas and reading them back
- The Settings tab is read in one call and only repaired when a section or rule is missing
- Issues look scores up in an index built once per refresh, and the club model packs its data into arrays once per fit

Typical University season (30 tournaments, about 3,000 responses) with the old Drive scan: Refresh Tournaments about 5s, Refresh Results about 10s.
