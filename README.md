# NextRep

Strength workout tracker. An installable web app that saves to a Google Sheet.

- `index.html`, `manifest.webmanifest`, `sw.js`, `icons/`: the app.
- `apps-script/Code.gs`: runs inside the NextRep Google Sheet and stores the data there.

The app saves on the phone first, then sends to the sheet when there is internet.

## Connect the sheet

1. In the sheet, open Extensions, then Apps Script, and paste `Code.gs`. Run `setup` once.
2. Deploy as a web app: execute as yourself, access "Anyone". Requests without the key are refused.
3. The connection code is the web app link, then `#`, then the `key` from the App Settings tab. Paste it in the app under Timers.

Never put the connection code in this repo. To cut off a phone, change the key in App Settings.
