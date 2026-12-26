# Automatic Apps Script deployment

This workflow pushes HEAD (/dev) only. It does not update the versioned /exec deployment or write spreadsheet data or Script Properties.

1. Enable the Apps Script API in your Google account and authorize clasp with `clasp login --user cshs-ci` using the Google account with edit access to the existing CSHS project. Keep the Finance account in its separate profile.
2. In this repository's Settings > Secrets and variables > Actions, create repository secrets `GAS_SCRIPT_ID` (the existing CSHS script ID from Apps Script Project Settings) and `CLASP_CREDENTIALS` (a clasp 3.x credentials JSON containing only the authorized `tokens.cshs-ci` profile). Never commit credentials. Do not reuse the Finance script ID.
3. Verify that the read-only workflow on `feature/auto-deploy` succeeds. Confirm that the repository contains all current Apps Script source files. The deployment workflow reads HEAD first and refuses to overwrite editor changes unless HEAD matches the desired source or the preceding GitHub commit; after uploading, it reads HEAD again to verify all source files.
4. Only when ready to deploy, set repository variable `GAS_AUTO_DEPLOY` to `true` and merge the branch into main. Subsequent main pushes changing Apps Script files trigger the workflow. You can also run Deploy Apps Script HEAD manually from Actions on main when the variable is true (manual runs require HEAD already matches GitHub). Set the variable to `false` or leave it unset to prevent deployment.
5. Check the Actions run and test the existing /dev URL. For /exec, manually update the existing deployment to a new version if desired.

Feature branch pushes do not deploy. Do not edit Apps Script HEAD directly while automatic deployment is enabled; if editor changes are detected, reconcile them in GitHub before deploying.
