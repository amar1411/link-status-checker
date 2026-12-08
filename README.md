# Link Status Checker

Chrome extension that opens YouTube links and marks each one Working or Down.

## Brief
Paste YouTube or Shorts links, or import them from Excel/CSV (up to 1000). The tool opens 10 links at a time, checks whether the video really plays (time moves forward) and marks it Working or Down. Results export to Excel.

## Features
- Import from Excel / CSV; 1000-link limit
- Configurable number of links checked at a time (default 10)
- Two statuses only: Working / Down
- Excel export of results

## Installation
1. Download or clone this repository.
2. Open `chrome://extensions` in Chrome and turn on **Developer mode**.
3. Click **Load unpacked** and select this folder.
4. Pin the extension and open it from the toolbar.

## Usage
1. Log in to the required platforms in Chrome yourself.
2. Enter your keywords or links (and the date range where needed).
3. Run the tool and export the results to Excel.

## Tech Stack
Chrome Extension (Manifest V3), JavaScript, HTML, CSS, SheetJS-style Excel export.

## Disclaimer
Use only on accounts you own and in line with each platform's terms of service. No login details, API keys or collected data are stored in this repository.

---
Made by Amar
