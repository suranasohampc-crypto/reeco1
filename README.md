# GST REECO

Upload these files to a private GitHub repository. In Streamlit Community Cloud select the repository, branch main, and app.py. Verify private access before uploading audit data. Do not commit client workbooks.

## Password protection

In the deployed app's Streamlit settings, open Secrets and add `APP_PASSWORD = "your unique password of at least 16 characters"` (replace the example). Save and reload the app. Never commit the real password to GitHub. The app stays locked until configured. Keep the Streamlit app private as well; this is a shared password, not individual user authentication.

## Enable or disable the password screen

In Streamlit Settings → Secrets, set `PASSWORD_PROTECTION = true` to enable the password screen or `PASSWORD_PROTECTION = false` to disable it. Use unquoted TOML booleans. Keep `APP_PASSWORD` configured so you can re-enable protection later. If the toggle is omitted, protection is on. This does not change Streamlit's private app setting.

## Batch uploads

Select multiple offset summaries. Download each workbook or all successful workbooks as a ZIP. Invalid inputs are reported separately.

## Verification table

Under each client's download, the app shows reco sheet totals (read back from the generated workbook, including its total formulas) beside the offset summary totals (summed from the uploaded file), plus a month-by-month check. If anything differs, the download for that client is blocked.
