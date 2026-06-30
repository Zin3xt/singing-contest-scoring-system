# Singing Contest Scoring System

This package contains a Google Sheets + Google Apps Script scoring system for a singing contest.

## Files

- `Code.gs` - sheet setup, admin menu, voting logic, judge scoring logic, tally refresh, scoreboard data.
- `Index.html` - mobile audience voting page.
- `Judge.html` - judge scoring page.
- `Scoreboard.html` - live public scoreboard page.
- `appsscript.json` - optional Apps Script manifest.
- `singing-contest-scoring-template.xlsx` - optional workbook template with the required sheets and headers.

## Setup

1. Create a new Google Sheet.
2. Open `Extensions > Apps Script`.
3. Create these script files and paste the matching contents:
   - `Code.gs`
   - `Index.html`
   - `Judge.html`
   - `Scoreboard.html`
4. Optional: open Project Settings, enable `Show appsscript.json manifest file in editor`, then paste `appsscript.json`.
5. In Apps Script, run `setupContestWorkbook()` once and approve permissions.
6. Deploy the script:
   - Click `Deploy > New deployment`.
   - Choose `Web app`.
   - Execute as: `Me`.
   - Who has access: `Anyone` or `Anyone with the link`.
7. Copy the deployed Web App URL.
8. Return to the Google Sheet and paste the Web App URL in `Settings!B7`.
9. Reload the spreadsheet so the `Contest Admin` menu appears.
10. Use `Contest Admin > Add Contestant`.
11. Use `Contest Admin > Show Main Voting Link` if you want one voting link or one QR code for all voters.
12. Optional: use `Contest Admin > Generate QR Codes` if you also want one QR code per contestant.
13. Use `Contest Admin > Open Voting` when voting starts.
14. Use `Contest Admin > Close Voting` when voting ends.
15. Use `Contest Admin > Refresh Tally` before displaying final results.

## URLs

Use these after deployment:

- Main audience voting page for one shared QR/link: `WEB_APP_URL`.
- Optional per-contestant voting QR links: generated as `WEB_APP_URL?id=C001`.
- Judge scoring page: `WEB_APP_URL?page=judge`.
- Live scoreboard page: `WEB_APP_URL?page=scoreboard`.

## Settings

The `Settings` sheet uses these rows:

- `B2` Contest name.
- `B3` Judge score weight percentage, default `70%`.
- `B4` Audience vote weight percentage, default `30%`.
- `B5` Show names on public scoreboard, `TRUE` or `FALSE`.
- `B6` Voting status, `OPEN` or `CLOSED`.
- `B7` Web App URL.

## Formula Reference

The Apps Script `refreshTally()` function is the primary tally engine. These are the equivalent Google Sheets formulas if you want to audit or adapt the workbook manually.

QR code image formula for `Contestants!F2`:

```gs
=IMAGE("https://quickchart.io/qr?size=220&text="&ENCODEURL(E2))
```

Default criteria:

- Overall Performance - 30%
- Entertainment Value - 25%
- Audience Impact - 20%
- Song Interpretation - 15%
- Voice Quality - 10%

Judge total score formula for `Judge Scores!I2`, assuming criteria are in `Criteria!A2:C6` and raw scores are in `D2:H2`:

```gs
=SUMPRODUCT(D2:H2/TRANSPOSE(Criteria!B2:B6),TRANSPOSE(Criteria!C2:C6))
```

Tally formula examples, assuming `Tally!B2` contains the contestant ID:

```gs
A2: =IF(J2="","",RANK(J2,$J$2:$J$501,0))
C2: =IF(Settings!$B$5,XLOOKUP(B2,Contestants!$A$2:$A$501,Contestants!$B$2:$B$501,""),XLOOKUP(B2,Contestants!$A$2:$A$501,Contestants!$C$2:$C$501,""))
D2: =IFERROR(INDEX(FILTER('Judge Scores'!$I$2:$I$1001,'Judge Scores'!$B$2:$B$1001="Judge 1",'Judge Scores'!$C$2:$C$1001=$B2),1),"")
E2: =IFERROR(INDEX(FILTER('Judge Scores'!$I$2:$I$1001,'Judge Scores'!$B$2:$B$1001="Judge 2",'Judge Scores'!$C$2:$C$1001=$B2),1),"")
F2: =IFERROR(INDEX(FILTER('Judge Scores'!$I$2:$I$1001,'Judge Scores'!$B$2:$B$1001="Judge 3",'Judge Scores'!$C$2:$C$1001=$B2),1),"")
G2: =IF(COUNT(D2:F2)=0,0,AVERAGE(D2:F2))
H2: =SUMIFS('Audience Votes'!$D$2:$D$5000,'Audience Votes'!$C$2:$C$5000,$B2,'Audience Votes'!$E$2:$E$5000,"Valid")
I2: =IF(MAX($H$2:$H$501)=0,0,H2/MAX($H$2:$H$501)*100)
J2: =G2*Settings!$B$3+I2*Settings!$B$4
K2: =XLOOKUP(B2,Contestants!$A$2:$A$501,Contestants!$G$2:$G$501,"")
```

Public scoreboard dynamic formula, if you choose a formula-only scoreboard instead of the script-rendered sheet:

```gs
=SORT(FILTER({Tally!A2:A501,Tally!C2:C501,Tally!J2:J501,Tally!H2:H501},Tally!B2:B501<>""),3,FALSE)
```

## Behavior Notes

- Audience voting is blocked when `Settings!B6` is `CLOSED`.
- If voters open the main `WEB_APP_URL`, they choose a contestant from one mobile voting page.
- If voters open a per-contestant QR link like `WEB_APP_URL?id=C001`, that contestant is preselected.
- Duplicate audience voting is blocked with a browser/device ID stored in `localStorage`; this is useful for casual contests but is not a strong identity system.
- Duplicate judge scores are not appended. If the same judge submits for the same contestant again, the existing row is updated.
- Criteria max scores and weights can be edited in the `Criteria` sheet. The default weights sum to 100.
- Public names are controlled by `Settings!B5`. When `FALSE`, the public scoreboard shows display codes only.
- The QR service used is `quickchart.io`, a free QR image endpoint.
