# Automatic Apps Script deployment

This workflow pushes HEAD (/dev) only. It does not update the versioned /exec deployment or write spreadsheet data or Script Properties.

1. Enable the Apps Script API in your Google account and authorize clasp using the account with edit access to the existing CSHS project.
2. In this repository's Settings > Secrets and variables > Actions, create repository secrets `GAS_SCRIPT_ID` (the existing CSHS script ID from Apps Script Project Settings) and `CLASP_CREDENTIALS` (the complete authorized clasp `.clasprc.json` contents). Never commit credentials. Do not reuse the Finance script ID.
3. Confirm that the repository contains all current Apps Script source files and back up remote HEAD: the workflow uses `clasp push --force` and replaces remote source.
4. Only when ready to deploy, set repository variable `GAS_AUTO_DEPLOY` to `true` and merge the branch into main. Subsequent main pushes changing Apps Script files trigger the workflow. Leave the variable unset or false to prevent deployment.
5. Check the Actions run and test the existing /dev URL. For /exec, manually update the existing deployment to a new version if desired.

Do not merge or enable deployment until approved. Feature branch pushes do not deploy.
