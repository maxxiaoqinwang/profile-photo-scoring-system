# Profile Photo Scoring App Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build a local web app for scoring embedded profile photos from `data/打分表800张图片-V2.xlsx` with fixed random order, autosaved progress, backward/forward review, and partial/full Excel export.

**Architecture:** A small Python HTTP server owns Excel preprocessing, progress persistence, and export. A vanilla HTML/CSS/JS frontend provides Focus Mode scoring and calls JSON endpoints. Image identity is preserved through `excel_row` and original `Image Id`; randomization affects only presentation order.

**Tech Stack:** Python 3, stdlib `http.server`, `openpyxl`, vanilla JavaScript, CSS, stdlib `unittest`.

---

## File Structure

- `requirements.txt`: Python dependency list (`openpyxl`).
- `.gitignore`: excludes extracted images, progress state, outputs, caches, and visual-companion files.
- `README.md`: setup, run, scoring, resume, and export instructions.
- `src/profile_scoring/__init__.py`: package marker.
- `src/profile_scoring/config.py`: central paths and constants.
- `src/profile_scoring/models.py`: typed helpers for manifest and progress records.
- `src/profile_scoring/excel_io.py`: workbook inspection, image extraction, manifest creation, and export.
- `src/profile_scoring/state.py`: progress creation, loading, scoring updates, navigation helpers.
- `src/profile_scoring/server.py`: local HTTP server and API routes.
- `web/index.html`: scoring app shell.
- `web/styles.css`: Focus Mode layout and controls.
- `web/app.js`: browser state, API calls, scoring, navigation, export interactions.
- `tests/test_state.py`: progress and navigation behavior.
- `tests/test_excel_io.py`: manifest/export behavior against the real workbook when present.

## Task 1: Project Skeleton And Ignores

**Files:**
- Create: `requirements.txt`
- Create: `.gitignore`
- Create: `src/profile_scoring/__init__.py`
- Create: `src/profile_scoring/config.py`
- Create: `README.md`

- [ ] **Step 1: Create dependency and ignore files**

`requirements.txt`:

```txt
openpyxl>=3.1
```

`.gitignore`:

```gitignore
__pycache__/
*.pyc
.pytest_cache/
.mypy_cache/
.ruff_cache/
.superpowers/
app_data/
outputs/
extracted_images/
```

- [ ] **Step 2: Create config**

`src/profile_scoring/config.py`:

```python
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
DATA_DIR = ROOT / "data"
SOURCE_WORKBOOK = DATA_DIR / "打分表800张图片-V2.xlsx"
APP_DATA_DIR = ROOT / "app_data"
IMAGE_DIR = APP_DATA_DIR / "images"
MANIFEST_PATH = APP_DATA_DIR / "manifest.json"
PROGRESS_PATH = APP_DATA_DIR / "progress.json"
OUTPUT_DIR = ROOT / "outputs"
WEB_DIR = ROOT / "web"

SHEET_NAME = "Sample1"
IMAGE_NAME_COLUMN = "Image Name"
IMAGE_ID_COLUMN = "Image Id"
ANSWER_COLUMN = "Please Enter Your Answer (1-10)"
EXAMPLE_IMAGE_ID = "Example"
```

- [ ] **Step 3: Create README**

`README.md` should include these commands:

```powershell
& "$env:USERPROFILE\AppData\Local\miniconda3\python.exe" -m pip install -r requirements.txt
& "$env:USERPROFILE\AppData\Local\miniconda3\python.exe" -m profile_scoring.server
```

It should state that the original workbook is never modified and exports are written to `outputs/`.

- [ ] **Step 4: Commit**

```powershell
git add requirements.txt .gitignore README.md src/profile_scoring/__init__.py src/profile_scoring/config.py
git commit -m "chore: add scoring app project skeleton"
```

## Task 2: State Model And Navigation Tests

**Files:**
- Create: `src/profile_scoring/models.py`
- Create: `src/profile_scoring/state.py`
- Create: `tests/test_state.py`

- [ ] **Step 1: Write state tests**

`tests/test_state.py`:

```python
import tempfile
import unittest
from pathlib import Path

from profile_scoring.state import create_progress, load_progress, set_score


class StateTests(unittest.TestCase):
    def test_create_progress_keeps_fixed_random_order(self):
        records = [{"record_id": "r1"}, {"record_id": "r2"}, {"record_id": "r3"}]
        progress = create_progress(records, seed=7)
        self.assertEqual(sorted(progress["random_order"]), ["r1", "r2", "r3"])
        self.assertEqual(progress["scores"], {})

    def test_set_score_saves_integer_and_current_index(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "progress.json"
            progress = create_progress([{"record_id": "r1"}, {"record_id": "r2"}], seed=1)
            set_score(progress, "r1", 8, current_index=0, path=path)
            loaded = load_progress(path)
            self.assertEqual(loaded["scores"]["r1"], 8)
            self.assertEqual(loaded["current_index"], 1)

    def test_rejects_invalid_scores(self):
        progress = create_progress([{"record_id": "r1"}], seed=1)
        with self.assertRaises(ValueError):
            set_score(progress, "r1", 0, current_index=0)
        with self.assertRaises(ValueError):
            set_score(progress, "r1", 11, current_index=0)


if __name__ == "__main__":
    unittest.main()
```

- [ ] **Step 2: Run tests and see import failure**

Run:

```powershell
$env:PYTHONPATH = "src"
& "$env:USERPROFILE\AppData\Local\miniconda3\python.exe" -m unittest tests.test_state -v
```

Expected: fails because `profile_scoring.state` does not exist.

- [ ] **Step 3: Implement models and state**

`src/profile_scoring/models.py`:

```python
from typing import TypedDict


class ManifestRecord(TypedDict):
    record_id: str
    excel_row: int
    image_name: str
    image_id: str
    image_file: str
    initial_score: int | None


class Progress(TypedDict):
    source_workbook: str
    source_sheet: str
    answer_column: str
    random_seed: int
    random_order: list[str]
    current_index: int
    scores: dict[str, int]
    updated_at: str
```

`src/profile_scoring/state.py`:

```python
import json
import random
from datetime import datetime
from pathlib import Path
from typing import Iterable

from .config import ANSWER_COLUMN, SHEET_NAME, SOURCE_WORKBOOK


def utc_now() -> str:
    return datetime.utcnow().replace(microsecond=0).isoformat() + "Z"


def create_progress(records: Iterable[dict], seed: int = 20260822) -> dict:
    order = [str(record["record_id"]) for record in records]
    rng = random.Random(seed)
    rng.shuffle(order)
    return {
        "source_workbook": str(SOURCE_WORKBOOK),
        "source_sheet": SHEET_NAME,
        "answer_column": ANSWER_COLUMN,
        "random_seed": seed,
        "random_order": order,
        "current_index": 0,
        "scores": {},
        "updated_at": utc_now(),
    }


def load_progress(path: Path) -> dict:
    return json.loads(path.read_text(encoding="utf-8"))


def save_progress(progress: dict, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    progress["updated_at"] = utc_now()
    path.write_text(json.dumps(progress, ensure_ascii=False, indent=2), encoding="utf-8")


def set_score(progress: dict, record_id: str, score: int, current_index: int, path: Path | None = None) -> dict:
    if not isinstance(score, int) or score < 1 or score > 10:
        raise ValueError("score must be an integer from 1 to 10")
    progress["scores"][record_id] = score
    progress["current_index"] = min(current_index + 1, max(len(progress["random_order"]) - 1, 0))
    if path is not None:
        save_progress(progress, path)
    return progress
```

- [ ] **Step 4: Run tests and commit**

```powershell
$env:PYTHONPATH = "src"
& "$env:USERPROFILE\AppData\Local\miniconda3\python.exe" -m unittest tests.test_state -v
git add src/profile_scoring/models.py src/profile_scoring/state.py tests/test_state.py
git commit -m "feat: add scoring progress state"
```

Expected: all tests pass.

## Task 3: Excel Preprocessing And Export

**Files:**
- Create: `src/profile_scoring/excel_io.py`
- Create: `tests/test_excel_io.py`

- [ ] **Step 1: Write Excel tests**

`tests/test_excel_io.py`:

```python
import tempfile
import unittest
from pathlib import Path

import openpyxl

from profile_scoring.config import SOURCE_WORKBOOK
from profile_scoring.excel_io import build_manifest, export_scores


class ExcelIoTests(unittest.TestCase):
    @unittest.skipUnless(SOURCE_WORKBOOK.exists(), "source workbook not present")
    def test_manifest_excludes_example_and_preserves_ids(self):
        with tempfile.TemporaryDirectory() as tmp:
            manifest = build_manifest(SOURCE_WORKBOOK, Path(tmp) / "images")
            self.assertGreater(len(manifest), 700)
            self.assertNotIn("Example", {row["image_id"] for row in manifest})
            self.assertTrue(Path(manifest[0]["image_file"]).exists())
            self.assertIsInstance(manifest[0]["excel_row"], int)

    @unittest.skipUnless(SOURCE_WORKBOOK.exists(), "source workbook not present")
    def test_export_writes_scored_rows_and_keeps_unscored_blank(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            manifest = build_manifest(SOURCE_WORKBOOK, tmp_path / "images")
            output = tmp_path / "out.xlsx"
            first = manifest[0]
            export_scores(SOURCE_WORKBOOK, output, manifest, {first["record_id"]: 7})
            wb = openpyxl.load_workbook(output, data_only=False)
            ws = wb["Sample1"]
            self.assertEqual(ws.cell(row=first["excel_row"], column=4).value, 7)
            second = manifest[1]
            self.assertIsNone(ws.cell(row=second["excel_row"], column=4).value)


if __name__ == "__main__":
    unittest.main()
```

- [ ] **Step 2: Implement Excel IO**

`src/profile_scoring/excel_io.py` should:

```python
from __future__ import annotations

import shutil
from pathlib import Path

import openpyxl

from .config import ANSWER_COLUMN, EXAMPLE_IMAGE_ID, IMAGE_ID_COLUMN, IMAGE_NAME_COLUMN, SHEET_NAME


def _header_map(ws) -> dict[str, int]:
    return {cell.value: cell.column for cell in ws[2] if cell.value}


def _image_by_excel_row(ws) -> dict[int, object]:
    images = {}
    for image in getattr(ws, "_images", []):
        row = image.anchor._from.row + 1
        images[row] = image
    return images


def _image_extension(image) -> str:
    fmt = (getattr(image, "format", None) or "png").lower()
    return "jpg" if fmt == "jpeg" else fmt


def build_manifest(workbook_path: Path, image_dir: Path) -> list[dict]:
    wb = openpyxl.load_workbook(workbook_path, read_only=False, data_only=False)
    ws = wb[SHEET_NAME]
    headers = _header_map(ws)
    for name in (IMAGE_NAME_COLUMN, IMAGE_ID_COLUMN, ANSWER_COLUMN):
        if name not in headers:
            raise ValueError(f"Missing required column: {name}")
    images = _image_by_excel_row(ws)
    image_dir.mkdir(parents=True, exist_ok=True)
    manifest = []
    for row in range(3, ws.max_row + 1):
        image_id = ws.cell(row=row, column=headers[IMAGE_ID_COLUMN]).value
        if image_id in (None, EXAMPLE_IMAGE_ID):
            continue
        image = images.get(row)
        if image is None:
            continue
        ext = _image_extension(image)
        record_id = f"row-{row}"
        image_path = image_dir / f"{record_id}.{ext}"
        image_path.write_bytes(image._data())
        score = ws.cell(row=row, column=headers[ANSWER_COLUMN]).value
        manifest.append({
            "record_id": record_id,
            "excel_row": row,
            "image_name": str(ws.cell(row=row, column=headers[IMAGE_NAME_COLUMN]).value or ""),
            "image_id": str(image_id),
            "image_file": str(image_path),
            "initial_score": score if isinstance(score, int) and 1 <= score <= 10 else None,
        })
    return manifest


def export_scores(source_workbook: Path, output_path: Path, manifest: list[dict], scores: dict[str, int]) -> Path:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(source_workbook, output_path)
    wb = openpyxl.load_workbook(output_path, read_only=False, data_only=False)
    ws = wb[SHEET_NAME]
    headers = _header_map(ws)
    answer_col = headers[ANSWER_COLUMN]
    for record in manifest:
        record_id = record["record_id"]
        value = scores.get(record_id)
        ws.cell(row=record["excel_row"], column=answer_col).value = value if isinstance(value, int) else None
    wb.save(output_path)
    return output_path
```

- [ ] **Step 3: Run Excel tests and commit**

```powershell
$env:PYTHONPATH = "src"
& "$env:USERPROFILE\AppData\Local\miniconda3\python.exe" -m unittest tests.test_excel_io -v
git add src/profile_scoring/excel_io.py tests/test_excel_io.py
git commit -m "feat: add workbook preprocessing and export"
```

Expected: tests pass against the real workbook.

## Task 4: Local API Server

**Files:**
- Create: `src/profile_scoring/server.py`

- [ ] **Step 1: Implement server routes**

`src/profile_scoring/server.py` should expose:

- `GET /`: serve `web/index.html`
- `GET /static/styles.css`: serve CSS
- `GET /static/app.js`: serve JS
- `GET /images/<filename>`: serve extracted image
- `GET /api/session`: create/load manifest and progress, return ordered records and scores
- `POST /api/score`: validate `{record_id, score, current_index}`, save progress, return updated progress
- `POST /api/current-index`: save current index on manual navigation
- `POST /api/export`: export full workbook with current scores, return output path

Use `json.loads`, `json.dumps`, and `BaseHTTPRequestHandler`. Return `400` for invalid score data and `500` for unexpected export/preprocess failures.

- [ ] **Step 2: Manual API smoke test**

Run:

```powershell
$env:PYTHONPATH = "src"
& "$env:USERPROFILE\AppData\Local\miniconda3\python.exe" -m profile_scoring.server
```

Expected: terminal prints a local URL such as `http://localhost:8000`.

Open:

```text
http://localhost:8000/api/session
```

Expected: JSON includes `records`, `progress`, `total`, `scored`, and `remaining`.

- [ ] **Step 3: Commit**

```powershell
git add src/profile_scoring/server.py
git commit -m "feat: add local scoring API server"
```

## Task 5: Frontend Focus Mode

**Files:**
- Create: `web/index.html`
- Create: `web/styles.css`
- Create: `web/app.js`

- [ ] **Step 1: Create UI shell**

`web/index.html` should include:

- top bar with title, progress text, save state, export button
- main image stage with `<img id="photo">`
- side panel with `Image Id`, `Image Name`, current position, score buttons, previous and next buttons
- no keyboard event handler

- [ ] **Step 2: Create frontend behavior**

`web/app.js` should:

- load `/api/session`
- resolve the current record from `progress.random_order[progress.current_index]`
- render the image, metadata, and selected score
- on score button click, call `/api/score`, update local progress, then render the next image
- on previous/next click, adjust current index and call `/api/current-index`
- on export click, call `/api/export` and display the returned output path
- disable previous at index `0` and next at the last index

- [ ] **Step 3: Create responsive styling**

`web/styles.css` should:

- use a two-column desktop layout
- keep the image large and contained
- use ten clear score buttons
- highlight selected score
- collapse to a single-column layout on narrow screens
- avoid keyboard shortcut copy

- [ ] **Step 4: Browser smoke test and commit**

Run the server, open `http://localhost:8000`, then verify:

- first unscored image appears
- click score `10`
- page advances
- click `Previous`
- prior score `10` is highlighted
- click a new score to overwrite
- export creates a full workbook

Commit:

```powershell
git add web/index.html web/styles.css web/app.js
git commit -m "feat: add focus mode scoring UI"
```

## Task 6: End-To-End Verification And Polish

**Files:**
- Modify as needed: `README.md`
- Modify as needed: app files from earlier tasks

- [ ] **Step 1: Run automated tests**

```powershell
$env:PYTHONPATH = "src"
& "$env:USERPROFILE\AppData\Local\miniconda3\python.exe" -m unittest discover -s tests -v
```

Expected: all tests pass.

- [ ] **Step 2: Verify progress resume**

Run the app, score at least three images, stop the app, restart it, and confirm:

- `app_data/progress.json` still contains the scores
- random order did not change
- app resumes at the first unscored image

- [ ] **Step 3: Verify partial export**

Export before all images are scored. Open the exported workbook with `openpyxl` and confirm:

- workbook contains all original rows
- the example row remains unchanged
- scored rows have values
- unscored rows are blank
- `Image Id` values match source workbook rows

- [ ] **Step 4: Commit final polish**

```powershell
git add README.md src/profile_scoring web tests
git commit -m "docs: document scoring app workflow"
```

