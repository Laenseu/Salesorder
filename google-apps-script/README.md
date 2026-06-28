# Google Apps Script Backend

Copy `Code.gs` into the Apps Script project for the datastore spreadsheet:

```text
https://docs.google.com/spreadsheets/d/1wfnkDGz8KABGxCx4njkNX0cR3H2hvarSn0bFh5VtQFI/edit
```

## Required Deployment

1. Run `setupDatabaseSheet`.
2. Deploy as a Web App.
3. Set `Execute as` to `Me`.
4. Set access to `Anyone with the link`.
5. Copy the Web App URL into `config.js`.

The script writes to a sheet named `Database` and preserves the old A-to-DC column layout.
