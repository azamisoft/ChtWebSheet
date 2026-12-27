# Shared cell versions

CWS can share individual cell values between independent browser sessions through an optional service. It never connects in the background before the user chooses **Connect**. The static editor still works without the service.

## Operator setup

Use Node.js 22.13 or later with `node:sqlite`. Create a private configuration file outside the site, repository and document root. Set `filename` to a database path in a private, writable directory. The service uses one SQLite file. The service process needs read access to the configuration and exclusive administrative control over the directory.

```json
{
  "port": 8793,
  "filename": "/private/path/workbook-history.sqlite",
  "accounts": [
    {
      "user": "editor1",
      "token": "REPLACE_WITH_UNIQUE_RANDOM_SECRET",
      "rooms": { "sample": "owner" }
    }
  ]
}
```

Replace each placeholder with an independent random secret. For example, generate one with `openssl rand -hex 32`. Use a different secret for each user and distribute it privately. Restrict file permissions to the operator. Start the service manually with `node scripts/workbook-revisions.mjs /private/path/accounts.json`. It binds to IPv4 loopback. Route only the same-origin HTTPS path `/cws-revisions` to the matching loopback path. Forward the Authorization header, avoid logging it or request bodies, and disable caching. Restart the process when changing account access.

Assign `read` for history access, `edit` to append values or `owner` to also restore historical values. A room grants access to its shared history for all sheets and cells in that room. Assign a distinct room to each workbook. A room, worksheet name, row and column identify a history. The service does not follow sheet renames or row moves. Reconcile coordinates before using the same room after a structural change. The database holds historical values in clear text, including replaced values. Protect backups and define retention before using it with sensitive data.

## Using the editor

1. Select a scalar cell. Open **Compatibility** from the sheet tabs, then **Shared cell versions**. Enter the room name and service access key. Use an HTTPS site or loopback for local testing.
2. **Connect** sends the room, sheet name and coordinate. Verify the current version before choosing **Share value**. The editor submits only the selected text, number, Boolean or blank. Formula cells and rich values are excluded.
3. While the panel is open, another user's update triggers a conflict notice. Review the latest version. **Apply to cell** uses the editor's normal validation, permissions, undo and recalculation path. Text that begins with an equals sign stays text.
4. An owner can append an older value as a new head with **Restore version**. Earlier versions remain in history. Apply it locally and save the workbook separately.

Closing the panel ends polling. If disconnected, do not assume a write succeeded. Reconnect and inspect history. The service compares the base version inside a transaction. A stale write returns HTTP 409. Replaying the same operation with the same request ID and author returns the original version. Reusing the ID for a different operation is rejected. There is no silent reconciliation of offline copies, workbook-wide autosave, directory sign-in or OneDrive integration.
