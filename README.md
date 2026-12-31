# Vehicle Log

A small self-hosted web app that lets a site's security staff record vehicle departures and returns from their phones, replacing a manual Excel sheet. It runs on an office Windows PC, and phones on the same network connect with a browser.

![App screens with made-up data](docs/screenshots.png)

## Features

- Departure and return records with automatic date and time
- Separate totals for km driven off site and on site
- Checks and warnings for mistyped odometer readings
- Tracking of replacement vehicles when one breaks down
- Corrections and cancellations, with the old values kept in the database
- Excel export by date range
- Automatic daily backups (last 30 days)

## Setup (Windows)

1. Install [Python 3](https://www.python.org/downloads/).
2. Download the project and double-click `start.bat`. The first run downloads the packages.
3. On the PC, open `http://localhost:8080/connect` and scan the QR code with a phone on the same Wi-Fi.

If Windows Firewall asks, allow access on private networks. If the PC's IP address changes, phone shortcuts stop working, so give it a fixed IP.

## Demo data

A new database starts with a few made-up vehicles and trips. For real use, set `LOAD_DEMO_DATA = False` in `app.py` before the first run. If the app has already run, stop it and delete the `data` folder first. This also deletes every record in it.

Records are stored in `data/vehicle_log.db` and backups in `data/backups`. Both are ignored by Git.

## Built with

Python, Flask, Waitress, SQLite, openpyxl, HTML/CSS/JavaScript

## Tests

```
pip install -r requirements.txt
python tests/test_flow.py
```

## Known limits

- There is no login yet: anyone on the same network can view and change records. Do not expose it to the internet.
- Nothing can be saved while the network connection is down.

Developed with AI assistance (Claude).
