# AttenHut

Session attendance tracker, live at https://alwaysvolleyball.github.io/attenhut/

- Pick a date (defaults to today), a session type (Practice, S&A, Tournament, Other) and a group, tap Yes / No / Late per person (Notes appear for No and Late), Submit.
- **Stats** (top right) shows a bar per athlete: Yes / Late / No counts and attendance %, filterable by group, session type and period.
- Data goes to a Google Sheet in your Drive through `Code.gs`, a small Apps Script pasted into that Sheet and deployed as a Web app. The app's first screen walks through it and has a "Copy Sheet code" button.
- Sheet tabs: `Groups` (Group | Name) and `Attendance` (Saved At | Session Date | Session Type | Group | Name | Status | Notes | Saved By). Re-submitting the same date + session type + group replaces the earlier entries.
- The Web app URL is stored only in the browser on each device (not in this repo).
