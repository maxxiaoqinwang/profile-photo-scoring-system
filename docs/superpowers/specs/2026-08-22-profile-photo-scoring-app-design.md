# Profile Photo Scoring App Design

Date: 2026-08-22

## Goal

Build a local web app that helps one human scorer rate profile photos from the workbook at `data/打分表800张图片-V2.xlsx`.

The app should optimize for a long scoring session across about 800 embedded images:

- show one image at a time
- score only from 1 to 10
- preserve the original Excel `Image Id`
- support a fixed random presentation order
- save progress after every score
- allow continuous backward and forward navigation
- allow changing previous scores
- export a new Excel file at any point, including partial progress

The original workbook must never be modified.

## Source Workbook

Observed source file:

- Path: `data/打分表800张图片-V2.xlsx`
- Sheet: `Sample1`
- Rows: 803
- Columns: 4
- Embedded images: 801

Observed column structure:

- `Image Name`
- `Image Id`
- `Image`
- `Please Enter Your Answer (1-10)`

The workbook includes one example row and around 800 scoring rows. The scoring queue should exclude the example row where `Image Id` is `Example`. Export should preserve that row and its existing answer unchanged, while writing user scores only to actual scoring rows in the copied workbook.

## Recommended Approach

Use a local web app with a preprocessing step.

Preprocessing reads the Excel workbook, extracts embedded images to local files, and creates a stable manifest. The web app reads that manifest, presents images in a saved random order, stores progress locally, and exports a copied workbook with the current scores written in.

Reasons for this approach:

- Embedded Excel images are easier and safer to handle once extracted.
- Scoring sessions are fast because the web app only loads ordinary image files.
- The original Excel file remains untouched.
- Progress and random order can be stored independently from the workbook.
- Partial export can be generated at any time.

## Data Model

Each image record in the manifest should contain:

- `record_id`: app-level stable ID, derived from workbook row or a generated sequence
- `excel_row`: original worksheet row number
- `image_name`: value from the `Image Name` column
- `image_id`: value from the `Image Id` column
- `image_file`: extracted local image path
- `initial_score`: any existing score found in the answer column

The manifest should only include actual scoring rows. The example row should be tracked as non-scorable workbook content for export preservation, not presented in the random scoring queue.

The progress file should contain:

- `source_workbook`: original workbook path
- `source_sheet`: worksheet name
- `answer_column`: answer column name or index
- `random_seed`: seed used to create the random order
- `random_order`: array of `record_id` values
- `current_index`: current position in `random_order`
- `scores`: object keyed by `record_id`, value is integer 1 to 10
- `updated_at`: timestamp of the last save

`Image Id` must not be regenerated, reordered in exported data, or used as the only write-back key. Export writes by `excel_row` to avoid mismatches.

## Scoring Workflow

The app uses Focus Mode:

- main area shows one large profile photo
- side panel shows position, total count, scored count, remaining count, `Image Id`, and `Image Name`
- score controls are ten clickable buttons labeled `1` through `10`
- no keyboard scoring support
- clicking a score immediately saves progress
- after save, the app automatically moves to the next image in the fixed random queue
- if the current image already has a score, the selected score is highlighted
- clicking a different score overwrites the previous score and saves immediately

Navigation:

- `Previous` moves one position backward in the fixed random queue
- `Next` moves one position forward in the fixed random queue
- both controls can be clicked repeatedly for continuous review
- moving backward or forward does not change scores
- after editing a previous score, the app saves and then advances one position

Resume behavior:

- on startup, if progress exists, load saved scores and random order
- resume at the first unscored image in the saved random order
- if all images are scored, open at the last image or a completion state with export controls
- if the current index in progress is useful for review, the UI may expose a "return to last viewed" action, but the default resume target should be first unscored

## Export Behavior

The app supports export at any point.

Export creates a new Excel file by copying the original workbook and writing all currently saved scores into the answer column:

- scored rows receive their saved 1 to 10 value
- unscored rows remain blank
- the example row remains unchanged
- all original rows are retained
- original `Image Id` values remain unchanged
- original workbook is not modified

Recommended file naming:

`outputs/scored-progress-<scored>-of-<total>-<YYYYMMDD-HHMMSS>.xlsx`

Example:

`outputs/scored-progress-100-of-800-20260822-1530.xlsx`

The export button should be available during the whole session, not only after completion.

## Interface Layout

Primary screen:

- top bar: app title, source workbook name, autosave status, export button
- image stage: current image with fit-to-screen behavior
- side panel:
  - current position in random queue
  - scored and remaining counts
  - `Image Id`
  - `Image Name`
  - current score state
  - score buttons `1` to `10`
  - `Previous` and `Next`

The app should avoid dense grids for the core scoring task because profile-photo scoring depends on visual details. A single-image view reduces fatigue and accidental comparison effects.

## Error Handling

Preprocessing errors:

- if no workbook is found, show a clear setup error
- if embedded image extraction fails for a row, include the row in the manifest with an error state and continue where possible
- if required columns are missing, stop and report the missing column names

Runtime errors:

- if an image file is missing, show the row metadata and a missing-image message
- if progress cannot be saved, block auto-advance and show a visible error
- if export fails, keep the current progress file intact and show the failure reason

Data validation:

- scores must be integers from 1 to 10
- invalid score values must not be written to progress or export
- export should verify that every score maps to a known `excel_row`

## Testing And Verification

Minimum verification before calling the app complete:

- preprocess the real workbook and confirm manifest count matches expected scoring rows
- confirm extracted images render in the browser
- score several images and verify `progress.json` updates immediately
- close and restart the app, then confirm scores and random order are preserved
- navigate backward several times and modify a prior score
- confirm modified score persists after refresh
- export partial progress and verify:
  - output workbook keeps all rows
  - original workbook is unchanged
  - scored rows are written into the answer column
  - unscored rows are blank
  - `Image Id` values match the original rows
- test final export after all images are scored

## Out Of Scope

This first version will not include:

- multiple scorers
- keyboard scoring
- comments, tags, uncertainty flags, or review status
- cloud sync
- authentication
- statistical dashboards
- changing the scoring scale
