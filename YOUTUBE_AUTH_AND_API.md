# YouTube Auth And API Notes

This Apps Script manages YouTube Live broadcast links from a Google Sheet.

## Project Links

- Google Cloud project: https://console.cloud.google.com/auth/overview?project=trans-airfoil-492309-m2
- Google Sheet: https://docs.google.com/spreadsheets/d/1i4tIdrEzZaG6rRZvHjIeQ68jpQ8gyG0oZ12ixkA19K0/edit?gid=0#gid=0
- Apps Script project: https://script.google.com/u/0/home/projects/1XYyL_vk0PQramlWA7fH6pNEmCbf3ofVczneHQ9Zg5IxfoQvort5Hc0Rt/edit

## Current Auth Model

The project uses two separate authorization layers:

1. Apps Script / Google Sheet authorization
   - Runs as the spreadsheet user, typically `j32b41@jungto.org`.
   - Allows the script to read/write the bound spreadsheet, create installable triggers, show UI dialogs, and use `UrlFetchApp`.
   - Does not include the YouTube scope in `appsscript.json`.

2. YouTube Brand Account authorization
   - Uses the Apps Script OAuth2 library.
   - Stores a separate OAuth token in user properties.
   - The user selects the `Ven. Pomnyun Sunim` YouTube Brand Account during this flow.
   - YouTube API calls use this Brand Account token, not `ScriptApp.getOAuthToken()`.

This separation avoids the authorization loop that can happen when a document-bound Apps Script tries to use the native YouTube advanced service with a Brand Account.

## Manifest

`appsscript.json` includes:

- OAuth2 library:
  - `userSymbol`: `OAuth2`
  - library id: `1B7FSrk5Zi6L1rSxxTDgDEUsPzlukDsi4KGuTMorsTQHhGBzBkMun4iDF`
- Apps Script scopes:
  - `https://www.googleapis.com/auth/spreadsheets.currentonly`
  - `https://www.googleapis.com/auth/script.container.ui`
  - `https://www.googleapis.com/auth/script.scriptapp`
  - `https://www.googleapis.com/auth/script.external_request`
  - `https://www.googleapis.com/auth/userinfo.email`

The manifest intentionally does not include `https://www.googleapis.com/auth/youtube`.
That scope is requested by the separate YouTube Brand Account OAuth service.

## Google Cloud Setup

Use the same Google Cloud project linked to the Apps Script project.

Required setup:

1. Enable YouTube Data API v3.
2. Configure OAuth consent screen.
3. In Testing mode, add the real Google users who will authorize the app as test users.
   - Example: `j32b41@jungto.org`
4. Create an OAuth 2.0 Client ID with application type `Web application`.
5. Add the Apps Script callback URL as an authorized redirect URI.

The redirect URI is shown from the spreadsheet menu:

`YouTube Live > Show YouTube OAuth Redirect URI`

It has this shape:

```text
https://script.google.com/macros/d/<SCRIPT_ID>/usercallback
```

Do not use a Desktop app OAuth client. It must be a Web application client.

## Script Properties

The OAuth client values are stored in Script Properties:

- `YOUTUBE_OAUTH_CLIENT_ID`
- `YOUTUBE_OAUTH_CLIENT_SECRET`

Use the spreadsheet menu:

`YouTube Live > Configure YouTube OAuth Client`

Do not hard-code the client ID or client secret in `Code.gs`.

## Brand Account Authorization Flow

After the OAuth client is configured:

1. Open the spreadsheet as the Apps Script user.
2. Run `YouTube Live > Authorize YouTube Brand Channel`.
3. Choose the Google account that has access to the Brand Account.
4. On the next screen, choose `Ven. Pomnyun Sunim`.
5. Approve YouTube access.
6. Return to the spreadsheet.
7. Run `YouTube Live > Debug Authorized Channel`.

Healthy debug output should show:

- `YouTube Brand OAuth Access: OK`
- `YouTube Brand OAuth Token` with `https://www.googleapis.com/auth/youtube`
- Authorized channel title: `Ven. Pomnyun Sunim`
- Channel ID: `UCzfKXReow3r5n1JR5nVlJZw`
- `Brand liveBroadcasts.list(mine=true): OK`

The Apps Script token should not include the YouTube scope. The Brand OAuth token should include it.

## Runtime Menu

The spreadsheet menu is `YouTube Live`.

Important items:

- `Setup Sheet`: prepares the main sheet columns, validation, and audit log.
- `Setup Audit Log`: creates/protects the `Audit Log` tab.
- `Test Audit Log`: writes a test audit row.
- `Run Action For Active Row`: creates/updates one selected row.
- `Run Pending Row Actions`: processes all rows with `ACTION` = `CREATE` or `UPDATE`.
- `Debug Authorized Channel`: verifies Apps Script auth and Brand Account YouTube auth.
- `Configure YouTube OAuth Client`: stores OAuth client ID/secret.
- `Authorize YouTube Brand Channel`: starts the Brand Account OAuth flow.
- `Reset YouTube Brand Authorization`: clears the stored Brand Account token.
- `Install Edit Trigger`: installs the `onEdit` trigger.

## YouTube API Calls

The script uses `UrlFetchApp` against YouTube Data API v3 with the Brand Account access token.

Main endpoints:

- `liveBroadcasts.insert`
  - Creates the scheduled live broadcast.
  - Sets title, description, scheduled start time, privacy, and content defaults.

- `liveBroadcasts.update`
  - Updates title, description, scheduled start time, and privacy.
  - Uses `part=snippet,status`.
  - Does not send `contentDetails` during update to avoid overwriting existing live settings.

- `videos.list`
  - Reads video metadata after broadcast creation.

- `videos.update`
  - Applies default video metadata:
    - category id `22`
    - tags: `Sunim`, `Ven. Pomnyun`, `Pomnyun`
    - made-for-kids flag
    - privacy status

- `thumbnails.set`
  - Uploads a thumbnail from `THUMBNAIL_URL` if present.

## Sheet Columns

The main sheet is `시트1`.

Core columns:

- `ACTION`
- `TITLE`
- `DESCRIPTION`
- `START_AT`
- `PRIVACY`
- `THUMBNAIL_URL`
- `WATCH_URL`
- `BROADCAST_ID`
- `STATUS`
- `RESULT`

`ACTION` values:

- `CREATE`: create a new live broadcast.
- `UPDATE`: update the broadcast in `BROADCAST_ID` or `WATCH_URL`.
- `DONE`: completed successfully.
- `DONE_WITH_WARNING`: completed but with warnings.

`PRIVACY` values:

- `Private`
- `Unlisted`
- `Public`

`START_AT` should be a visible future date/time in the sheet timezone, Asia/Seoul.

## Audit Log

The script creates a protected `Audit Log` tab.

Columns:

- `TIMESTAMP`
- `ACTOR`
- `ACTION`
- `ROW`
- `TITLE`
- `BROADCAST_ID`
- `WATCH_URL`
- `STATUS`
- `RESULT`
- `BEFORE_JSON`
- `AFTER_JSON`
- `CHANGES_JSON`

The audit log records:

- `CREATE`
- `UPDATE`
- `SKIPPED`
- `ERROR`
- warning outcomes
- before/after snapshots
- field-level diff JSON

Audit writes are best-effort. If audit writing fails, the source row `RESULT` gets an `AUDIT_LOG_FAILED` message.

## Private Video Sharing Limitation

YouTube Studio supports sharing a private video with specific emails through:

`Visibility > Private > Share privately`

The YouTube Data API does not expose a supported field or endpoint to manage that private email share list.

Therefore:

- The script can set `privacyStatus` to `private`.
- The script cannot grant private-video access to specific email addresses.
- Private email sharing must be done manually in YouTube Studio.

## Operational Checklist

After updating code in Apps Script:

1. Save `Code.gs` and `appsscript.json`.
2. Reload the spreadsheet.
3. Run `YouTube Live > Debug Authorized Channel`.
4. Confirm the Brand Account is `Ven. Pomnyun Sunim`.
5. Run `YouTube Live > Test Audit Log`.
6. Reinstall trigger with `YouTube Live > Install Edit Trigger`.

For a new live broadcast:

1. Fill `TITLE`.
2. Fill `DESCRIPTION` if needed.
3. Fill `START_AT` as a future Seoul time.
4. Set `PRIVACY`.
5. Fill `THUMBNAIL_URL` if needed.
6. Set `ACTION` to `CREATE`.
7. Confirm `WATCH_URL`, `BROADCAST_ID`, `STATUS`, and `RESULT`.
8. Check `Audit Log`.

For update:

1. Ensure `BROADCAST_ID` or `WATCH_URL` exists.
2. Edit the row values.
3. Set `ACTION` to `UPDATE`.
4. Check `RESULT` and `Audit Log`.

## Troubleshooting

Authorization loops:

- Confirm the Apps Script manifest does not include the YouTube scope.
- Confirm Brand Account auth is done through `Authorize YouTube Brand Channel`.
- Reset Brand auth and authorize again if the wrong channel was chosen.

`access_denied` in testing:

- Add the real Google account as a test user in the OAuth consent screen.

`The user is not enabled for live streaming`:

- Run `Debug Authorized Channel`.
- Confirm the Brand Account channel is selected and live streaming is enabled for that channel.

Audit log not writing:

- Run `Setup Audit Log`.
- Run `Test Audit Log`.
- Reinstall the edit trigger as the intended Apps Script user.
- Check the source row `RESULT` for `AUDIT_LOG_FAILED`.
