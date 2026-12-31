# ISP Stock Management

Stock management software for an internet service provider.

Live software: https://isp-stock-management.github.io/isp-stock-management/

## Features

- Available Stock dashboard for WiFi Routers, Fiber Patch Cords, Chargers, Fiber Sleeves and Fiber Wire
- Stock Received entries
- Used Today entries
- Evening Day Close
- Undo Last Entry and Delete for wrong entries
- Daily Summary and Monthly Summary
- Available Stock graph
- Attached Google Sheet dashboard with graphs
- PIN lock — the software opens only with the owner/client PIN, and the Apps Script rejects requests without it
- CSV export and data backup

## Attach the Google Sheet (one-time setup)

Entries update the Google Sheet through a Google Apps Script web app
(`Code.gs` in this repository). Set it up once:

1. Open the **ISP Stock Management — Google Sheet**.
2. Go to **Extensions > Apps Script**.
3. Delete the sample code, paste the full contents of `Code.gs`, and save.
4. Click **Deploy > New deployment**.
5. Choose type **Web app**.
6. Set **Execute as: Me**.
7. Set **Who has access: Anyone**.
8. Click **Deploy**, approve the permissions, and copy the **Web app URL**.
9. In `index.html`, set that URL as the `SCRIPT_URL` constant and push.

After that, opening the software loads entries from the sheet, and every
Stock Received, Used Today and Day Close entry is written to the sheet.
The script rebuilds the Dashboard, Stock Summary, Daily Summary,
Monthly Summary and chart data tabs after each entry.

Note: the software is protected by a PIN lock, and the Apps Script
rejects requests without the correct PIN. Keep the link and PIN with
the owner and the client only. The Google Sheet itself stays private
to the people it is shared with. After updating `Code.gs`, redeploy
the web app as a new version so the PIN check goes live.

## Run on localhost

Open `index.html` directly in a browser, or run:

```bash
python -m http.server 8000
```

Then open:

```text
http://localhost:8000
```

Without `SCRIPT_URL`, entries are saved in the browser only.
