# GitHub Pages Static Scoring App

This folder contains a browser-only version of the profile photo scoring app.

## Use Locally

Open `index.html` through any static server, then upload an `.xlsx` workbook.

```powershell
cd github-pages
& "$env:USERPROFILE\AppData\Local\miniconda3\python.exe" -m http.server 8001
```

Then open `http://localhost:8001`.

## Deploy To GitHub Pages

1. Commit the `github-pages/` folder.
2. Push the branch to GitHub.
3. In the repository settings, enable Pages.
4. Set the source folder to `/github-pages` if your Pages workflow supports folders, or copy these files to the branch/folder configured for Pages.

The workbook is processed in the browser. It is not uploaded to a server by this static app.

## Notes

- Progress is saved in browser `localStorage`, keyed by workbook file name, size, modified time, and a fingerprint.
- After refreshing or reopening the page, choose the same workbook again to resume saved progress. Browsers do not allow a static page to silently reopen a local file without user selection.
- Export downloads a complete `.xlsx` copy with current scores written into the answer column.
- The original uploaded file is not modified.
