# Deploy CSHS to Apps Script HEAD

[Set up the yearly spreadsheets](README.md) before testing. The existing web app's `/dev` address serves saved HEAD code. The [deployment workflow](.github/workflows/deploy-apps-script.yml) uploads source and its manifest. It leaves versioned `/exec` deployments, Script Properties and spreadsheet contents unchanged. Both URLs can still reach the same data. Use a separate project with synthetic spreadsheets for write tests.

## Configure an existing project

1. Confirm that GitHub contains all project files. Back up any editor-only work. Check the target script ID in **Apps Script → Project Settings**. Spreadsheet IDs belong in Script Properties.
2. With an account that can edit this project, enable the [Apps Script API](https://script.google.com/home/usersettings). Use Node.js 22 and run `npx --package=@google/clasp@3.4.1 clasp login --user cshs-ci` on a trusted computer. Keep other accounts in separate profiles.
3. Under **GitHub → Settings → Secrets and variables → Actions**, set the repository secrets below. Never commit credentials or print their contents in logs.

| Secret | Value |
| --- | --- |
| `GAS_SCRIPT_ID` | CSHS Apps Script project ID |
| `CLASP_CREDENTIALS` | clasp 3.x credentials JSON containing only the authorized `tokens.cshs-ci` profile |

4. Compare the current Apps Script source with the repository before enabling uploads. The historical read-only verification workflow runs only on changes to its own file on `feature/auto-deploy`. It does not check normal merges.
5. Set repository **variable** `GAS_AUTO_DEPLOY` to `true` to enable uploads. Set it to `false` to pause them. Keep direct edits out of the Apps Script editor while automatic deployment is enabled.

## Run tests from the repository root

Use Node.js 22, Python 3 and an isolated Python environment. The browser test uses a system `chromium` executable when available. Otherwise install Playwright's browser as shown below.

```bash
node tests/calendar.cjs
node tests/integration.cjs
python3 -m venv /tmp/cshs-qa
source /tmp/cshs-qa/bin/activate
python -m pip install playwright==1.62.0
python -m playwright install chromium
python tests/responsive.py
git diff --check
```

- The Node suite checks Apps Script and client syntax, manifest parsing, calendar boundaries and write guards. The deployment job repeats it before installing clasp or loading deployment secrets.
- Run the browser suite locally. Expect six passes for desktop (1920 × 1080), laptop (1366 × 768), iPhone 11 (414 × 896), iPhone 14 Pro (393 × 852), small portrait (320 × 640) and landscape (852 × 393). It exercises navigation, accessibility, draft recovery and school-year changes with mocked Apps Script calls. Physical Safari and Google Sheets require separate checks.

## Merge and verify

1. Merge tested changes into `main`. A push changing root `.gs` or `.html` files, `appsscript.json` or the deployment workflow triggers **Deploy Apps Script HEAD**. Feature branches and documentation-only pushes skip deployment.
2. Open [Actions](https://github.com/tohoanglinh/cshs/actions/workflows/deploy-apps-script.yml) and match the run to the merged commit. The job compares remote HEAD with the desired source or the pre-push commit. It uploads only after a match, downloads the result and compares all files again. Look for **CSHS HEAD verified**. A skipped job is not verification.
3. For a manual check and re-upload, select **Run workflow → main**. Manual runs require HEAD to already match the repository because they have no pre-push commit.
4. In Apps Script, open **Deploy → Test deployments → Web app**. Reload the existing `/dev` URL as an editor. Check the default year, dashboard, all six modules, tab navigation and return to home. Record the commit, run URL, browser and results.
5. On an isolated test copy, check a save and read-back, cancellation, export and year isolation. Check table scrolling, keyboard focus and touch targets on desktop and both phones. Resolve any failures before a separately authorized production release. Keep the existing versioned deployment ID and record the previous version for rollback.

## Troubleshooting and recovery

- **Skipped or missing run** — Check the branch, changed paths and repository variable. A credentials error calls for checking API access, account permissions and the dedicated profile.
- **Unreviewed changes** — Pause uploads. Compare editor HEAD with both Git revisions in a separate directory. Preserve remote edits, review the differences and reconcile them in GitHub. A manual run cannot override the comparison.
- **Upload or verification failure** — Inspect the job summary and compare remote files before retrying. If HEAD already matches, rerun verification on main. If HEAD still matches the original baseline, rerun the failed push job while its commit is still current.
- **Regression after a verified upload** — Revert the offending source commit on a branch, test, then merge the revert into main. Confirm the new run and repeat smoke checks. Source rollback cannot undo spreadsheet writes or property changes.

## Spreadsheet regression tests

The deployment workflow runs `node tests/integration.cjs` with [synthetic rows](tests/synthetic.json) before uploading. Node runs the six service modules with a local adapter for spreadsheet ranges, properties, dates and locks. The browser suite sends the resulting payloads to the UI callbacks. Neither test has access to school files.

For a separate Google Sheets round trip, create a disposable workbook from the fixture using the JSON keys as tab titles. Read each tab into an array of rows and save the same JSON structure outside the repository. Run `node tests/integration.cjs /tmp/qa.json --json` and write its generated `row` to the empty range `BaoCao!A2:J2` in that workbook only. Fetch all tabs again into a fresh snapshot and run `python tests/responsive.py /tmp/readback.json`. The suite reads an existing report instead of appending a duplicate. Keep real staff data and credentials out of the fixture. This check does not exercise Google's Apps Script runtime or replace the authenticated smoke test.
