# Profile Photo Scoring App

Local web app for scoring embedded profile photos from `data/打分表800张图片-V2.xlsx`.

The original workbook is never modified. The app extracts images into `app_data/`, saves progress after every score, and writes exported workbooks to `outputs/`.

## Setup

```powershell
& "$env:USERPROFILE\AppData\Local\miniconda3\python.exe" -m pip install -r requirements.txt
```

## Run

```powershell
$env:PYTHONPATH = "src"
& "$env:USERPROFILE\AppData\Local\miniconda3\python.exe" -m profile_scoring.server
```

Open the printed local URL in a browser.

## Workflow

- Click a score from `1` to `10`.
- The score is saved immediately.
- The app automatically advances to the next image in the fixed random queue.
- Use `Previous` and `Next` to review and modify scores.
- Use `Export current results` any time. The exported workbook keeps all rows, writes scored rows, and leaves unscored rows blank.
