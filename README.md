# Writing Goal

A daily word-count goal tracker for Microsoft Word on Windows, built as an Office Add-in (a side panel in Word).

- **Install and use:** https://wangy113.github.io/MS-Word-Daily-Writing-Goal/install.html
- **How it works, privacy, troubleshooting:** https://wangy113.github.io/MS-Word-Daily-Writing-Goal/help.html

Your word counts and history stay on your own PC. This repository and its website contain only the program.

## Status

Stage 1 (this version) installs the add-in and runs **Check my setup**, which measures how the tracker behaves in your Word and produces a numbers-only report. The tracker itself (targets, deadline pacing, history, streaks, sprints, dashboard) follows as an automatic update, with no reinstall.

## Layout

| Path | What it is |
|---|---|
| `docs/` | The published site (GitHub Pages: branch `main`, folder `/docs`). |
| `docs/manifest.xml` | The add-in definition Word loads. **Do not change it after installing**: a changed manifest means reinstalling. |
| `docs/taskpane.html`, `docs/dashboard.html`, `docs/boot.js` | Thin page shells and start-up. |
| `docs/app/`, `docs/version.json` | Built from `src/` by `npm run build`. Do not edit by hand. |
| `src/js/core/` | Pure logic (no browser or Office code). |
| `src/js/office/host-word.js` | The only file that calls Office or Word. |
| `src/js/store/` | The only code that touches browser storage. |
| `tests/` | Unit tests, end-to-end tests with a stand-in for Office, manifest and site checks. |

## Working on it

```bash
npm install
```

```bash
npm run build
```

```bash
npm test && npm run check && npm run e2e
```

`npm run e2e` needs Playwright with Chromium available on the machine. `npm run check` type-checks every Office call against the published Office type definitions.

To publish a change: build, run the tests, commit, and merge to `main`. The panel picks up the new version when it is next opened, or on **Reload**.

## Security note

Word runs whatever this repository publishes, with permission to read and change the open document. Keep two-factor authentication on the GitHub account that owns it, and only merge changes you trust.
