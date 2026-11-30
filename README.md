# Master Dataset · Metafore

A simple web interface for collecting, browsing, and managing a dataset of metaphors.

## Features

- Search and filter metaphor records
- Add and edit entries
- Browse linguistic, semantic, and annotation fields
- Export the dataset as CSV
- Store data in Google Sheets via Google Apps Script

## Structure

- `index.html`: web interface
- `apps-script/`: Google Apps Script backend

## Setup

The interface is configured to connect to a Google Apps Script web app. To use it with your own dataset, configure the backend and spreadsheet, then set the web app URL in `index.html`.

