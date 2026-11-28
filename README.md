# PHD

## Literature Review Matrix: Masterlist Database

- `Literature_Review_Matrix_Masterlist.xlsx`: the Excel masterlist (69 columns: material profile, Chapters 1–5, methodology, findings, future research). The **Guide** sheet explains every column.
- Articles are added on the Literature Review Matrix web page in Claude: upload a PDF/Word file and Claude fills a row.
- `tools/sync-matrix.ps1`: copies the web page's rows into the Excel file (rows 6 onward, oldest first). The web page is the source of truth, so make edits there; anything typed directly into rows 6+ of the Excel file is replaced on the next sync.

To sync, ask Claude: "sync GitHub". Claude exports the page's articles, runs the script and pushes the updated Excel file.

## Supervision log

- [`supervision/Supervision_Log.md`](supervision/Supervision_Log.md): every supervision meeting with its date, the supervisor's comments, my corrections and their status (To do → In progress → Done → Verified).
- To add a meeting, ask Claude: "Add a supervision meeting on <date>: <comments>". It updates the log and pushes it. You can also edit the file on GitHub using the template at the bottom of the file.
- Supervisors can follow along by opening the file on GitHub, or by being added as collaborators (repository Settings → Collaborators) and watching the repository.
