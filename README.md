# Zoom meeting user examples

This repository contains two independent examples for joining Zoom meetings
with different display names. They do **not** create Zoom user accounts or
provision users in a Zoom account.

## Choose an example

| Folder | Approach | What it does |
| --- | --- | --- |
| [`zoom-bot/`](./zoom-bot/) | Python + Playwright | Automates the Zoom web-join page using rows from an Excel workbook. This is browser UI automation, not a Python web server or the Meeting SDK. |
| [`meetingsdk-auth-endpoint-sample/`](./meetingsdk-auth-endpoint-sample/) | Zoom Meeting SDK for the web | Serves a browser client and a Node.js/Express endpoint that signs Meeting SDK JWTs. Its Excel queue joins one user at a time from the browser. |

Use the Meeting SDK example when building an application with the Zoom SDK.
The Node server keeps the SDK secret out of the browser. The Python example is
a separate, UI-driven demonstration; Zoom page changes can break it.

## Repository layout

```text
.
|-- .gitignore
|-- POLICY.md
|-- README.md
|-- meetingsdk-auth-endpoint-sample/
|   |-- .env.example
|   |-- package.json
|   |-- public/
|   |   |-- app.js
|   |   `-- index.html
|   `-- src/
|       |-- index.js
|       `-- validations.js
`-- zoom-bot/
    |-- create_sample_excel.py
    |-- requirements.txt
    |-- setup.bat
    `-- zoom_bot.py
```

Local spreadsheets, credentials, logs, screenshots, virtual environments, and
installed dependencies are excluded by the root `.gitignore`. Keep real meeting
links and participant information out of commits, issues, and screenshots.

## Python + Playwright setup (Windows)

From PowerShell or Command Prompt:

```powershell
cd zoom-bot
.\setup.bat
.\venv\Scripts\python.exe .\create_sample_excel.py
```

Fill in `users.xlsx` with participants and meeting links for a meeting you are
authorized to use. Required columns are `identity` and `zoom_url`; the script
adds a `status` column. A meeting link may contain a passcode, so treat this
workbook as a secret and do not commit it.

Run the joiner:

```powershell
.\venv\Scripts\python.exe .\zoom_bot.py
```

The script opens a browser for each non-empty row and leaves joined browsers
open until you press Ctrl+C. Review the current Zoom meeting controls and
participant consent before use; see [POLICY.md](./POLICY.md).

## Meeting SDK web setup

1. Install Node.js (an active LTS release) and npm.
2. In a terminal, run:

   ```sh
   cd meetingsdk-auth-endpoint-sample
   npm ci
   ```

3. Copy `.env.example` to `.env`. Set `ZOOM_MEETING_SDK_KEY` and
   `ZOOM_MEETING_SDK_SECRET` using credentials for your Zoom Meeting SDK app.
   Never put the secret in `public/` or commit `.env`.
4. Start the server with `npm start`, then open <http://localhost:4000>.
5. Enter meeting details and a display name, or select a local spreadsheet.
   The first worksheet needs `meetingNumber` and `userName`; `password` and
   `userEmail` are optional. The spreadsheet is parsed in the browser and is
   not uploaded to the server.

The browser example joins one participant at a time. Leave the meeting before
selecting another row. The Express endpoint signs a Meeting SDK JWT; it does
not add users to a Zoom account. For deployment, configure the same two
credentials as server-side environment variables and serve the app over HTTPS.
See the sample's [README](./meetingsdk-auth-endpoint-sample/README.md) for
endpoint and deployment details.

There is no Python HTTP server or Zoom account user-provisioning API in this
repository. If by "add users" you mean creating Zoom user accounts, that is a
different integration and is not implemented here.

## Licensing and attribution

The Meeting SDK sample includes its own [`LICENSE.md`](./meetingsdk-auth-endpoint-sample/LICENSE.md)
and refers to Zoom's [Terms of Use](https://explore.zoom.us/en/legal/zoom-api-license-and-tou/).
That nested license does not automatically license every file in this
repository. Confirm the license and redistribution rights for the Python
example and any third-party assets before publishing or reusing them. This
repository is not affiliated with or endorsed by Zoom.
