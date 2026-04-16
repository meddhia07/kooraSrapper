# UEFA Champions League Results Scraper

A professional CLI tool that collects UEFA Champions League results by season year and exports a styled Excel workbook.

## Features
- Interactive CLI with Rich UI and progress bars
- Year-based workflow: enter a season year and export automatically
- Full season coverage (group or league phase plus knockout rounds)
- Styled Excel export with three sheets:
  - All Matches
  - By Stage
  - Summary
- Built-in fallback source logic when FBref blocks automated requests

## Project Structure
- src/cl_scraper.py: Main application
- requirements.txt: Python dependencies
- outputs/: Generated Excel files
- docs/images/: README screenshots

## Screenshots
Terminal preview:

![Terminal Preview](docs/images/terminal-preview.png)

Excel export preview:

![Excel Preview](docs/images/excel-preview.png)

## Setup
1. Create and activate a virtual environment (recommended).
2. Install dependencies:

   pip install -r requirements.txt

## Run
python src/cl_scraper.py

Then enter a supported year when prompted.

## Supported Seasons
2015 to 2024 (labels shown as UCL 2014-15 through UCL 2023-24).

## Output
The tool generates an .xlsx file containing:
- Complete match rows
- Stage breakdown
- Summary statistics (wins, draws, goals, notable matches)

## Notes
- Primary source is FBref.
- If FBref returns bot protection (HTTP 403), the tool automatically falls back to an open dataset so the year-based workflow remains automatic.
