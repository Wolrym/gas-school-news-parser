# School News Parser (Google Docs Add-on)

A Google Docs add-on that automatically parses and format school news directly into a document.

## Features
- **Smart Check:** Ask to clear or append data if the document isn't empty.
- **Date Picker:** HTML modal dialog to filter news by timeframe.
- **Auto-Parsing:** Uses Cheerio to extract structured data from school HTML.

## Tech Stack
- Google Apps Script
- Cheerio
- HTML / CSS
- CLASP & Git

## Setup
1. Clone the repo and run `npm install` for typings.
2. Enable Apps Script API at [script.google.com/home/usersettings](https://script.google.com/home/usersettings).
3. Log in via `clasp login` and deploy using `clasp push`.