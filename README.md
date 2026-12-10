# PHD

**Website:** https://sharifah-phd.netlify.app/ (also https://sharifahmanaf91-gif.github.io/PHD/) (supervision log, research progress, publications, conferences and literature matrix, read live from the Excel files).

## Literature Review Matrix: Masterlist Database

- `Literature_Review_Matrix_Masterlist.xlsx`: the Excel masterlist (69 columns: material profile, Chapters 1–5, methodology, findings, future research). The **Guide** sheet explains every column.
- Articles are added on the Literature Review Matrix web page in Claude: upload a PDF/Word file and Claude fills a row.
- `tools/sync-matrix.ps1`: copies the web page's rows into the Excel file (rows 6 onward, oldest first). The web page is the source of truth, so make edits there; anything typed directly into rows 6+ of the Excel file is replaced on the next sync.

To sync, ask Claude: "sync GitHub". Claude exports the page's articles, runs the script and pushes the updated Excel file.

## Supervision log

- [`supervision/Supervision_Log.xlsx`](supervision/Supervision_Log.xlsx): one Excel tab per supervision meeting (M1, M2, … kept in date order, oldest first, even when an earlier meeting is added later) listing each supervisor comment with its time in the recording, the chapter/section, my correction and its status (To do → In progress → Done → Verified). The **Summary** tab lists all meetings with progress totals; **How to use** explains the steps.
- **From a video recording:** make a transcript (Word for the web → Transcribe, or Clipchamp auto captions on Windows 11, or an unlisted YouTube upload), then ask Claude: "Add a supervision meeting on <date> from this transcript". Claude extracts the comments and adds the tab with `tools/add-meeting.ps1`, then pushes it. Check the extracted comments against the recording.
- **Recording corrections:** fill in "My correction" and Status in the meeting tab, or tell Claude, e.g. "Meeting 2, comment 4 is done: added Table 3.2 on page 61".
- Supervisors can download the latest file from this branch, or be added as collaborators (repository Settings → Collaborators) and watch the repository for updates.

## Progress tracker

- [`progress/PhD_Progress_Tracker.xlsx`](progress/PhD_Progress_Tracker.xlsx), with these sheets:
  - **Research progress:** the Gantt chart from the proposal defence (Mar 2026 to Feb 2029). Update Status, % done and notes, and the month bars colour themselves.
  - **Publications:** each paper with its Status (Planned, Drafting, With SV for review, Submitted, Under review, First correction, Second correction, Resubmitted, Accepted, Published or Rejected).
  - **Conferences attended** and **Conference plan**.
- Edit the file in Excel and push it, or tell Claude, e.g. "SLR paper is now in first correction" or "add conference X, abstract deadline 1 Mar 2027". The website's Research progress, Publications and Conferences tabs update after the push.
