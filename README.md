# GH Approvals (Teams channel tab)

React + Vite + Mantine single-page app pinned as a **static tab in a Teams channel**.
It's hosted on GitHub Pages at `https://johall-mttsvc.github.io/gh-approvals/` and
the app package is uploaded to Teams manually.

## Configuration

Per-tab settings live in the tab's `contentUrl` as search params
(`clientId`, `spHost`, `siteId`, `webId`). If any are missing the tab shows a
setup form that saves them with `pages.config.setConfig` and reloads.

## Local debugging

Requires the Microsoft 365 Agents Toolkit VS Code extension.

1. Run **Debug in Teams (Edge/Chrome/Desktop)** from the Run and Debug view.
2. The toolkit registers a dev app (`env/.env.local`), installs a trusted
   localhost cert, writes `.localConfigs`, and starts Vite at
   `https://localhost:53000/gh-approvals/` with hot reload.

`npm run dev` starts Vite on its own (plain http unless the cert env vars are set).

## Build & publish

```powershell
npm run build
```

1. Publish the contents of `dist/` to the `gh-approvals` GitHub Pages site.
2. In the Agents Toolkit sidebar run **Zip Teams App Package** and choose the
   `dev` environment (or run Provision for `dev`, which only zips + validates).
3. Upload `appPackage/build/appPackage.dev.zip` to Teams.

Keep `TEAMS_APP_ID` in `env/.env.dev` stable so uploads update the same app.
