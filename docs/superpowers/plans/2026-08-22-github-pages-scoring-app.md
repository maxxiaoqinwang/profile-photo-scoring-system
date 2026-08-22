# GitHub Pages Scoring App Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build a static GitHub Pages version that accepts an uploaded `.xlsx`, scores embedded profile photos in the browser, persists progress locally, and exports a complete scored workbook at any time.

**Architecture:** Create a separate `github-pages/` static app that uses JSZip in the browser to read and rewrite OOXML files. It parses `sharedStrings.xml`, `sheet1.xml`, `drawing1.xml`, and drawing relationship files to map image anchors to worksheet rows, then stores scores and random order in `localStorage` keyed by workbook fingerprint.

**Tech Stack:** Static HTML/CSS/JavaScript, JSZip CDN, browser DOMParser/XMLSerializer, localStorage, existing Python `unittest` for static checks, Playwright for browser upload smoke testing.

---

## Files

- Create `github-pages/index.html`: upload screen and scoring shell.
- Create `github-pages/styles.css`: deployable static app styling.
- Create `github-pages/app.js`: browser-only Excel parsing, scoring state, and export.
- Create `github-pages/README.md`: GitHub Pages deployment and use instructions.
- Create `tests/test_github_pages_static.py`: static checks for required controls and browser-only constraints.

## Tasks

- [ ] Add static tests requiring upload controls, scoring controls, distribution, export controls, JSZip usage, and no server API calls.
- [ ] Build the static UI shell.
- [ ] Implement workbook parsing: shared strings, worksheet rows, drawing anchors, drawing relationships, media blobs.
- [ ] Implement scoring state: fixed random order, localStorage progress, restart from scratch, navigation, score overwrite, distribution.
- [ ] Implement workbook export by editing answer column cells in `sheet1.xml` and re-zipping the original workbook.
- [ ] Write usage and GitHub Pages deployment instructions.
- [ ] Run unit/static tests and a browser upload/export smoke test against the real workbook.

