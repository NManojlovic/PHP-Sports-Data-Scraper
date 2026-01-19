# PHP Sports Data Scraper

## Overview
A PHP utility script designed to scrape sports match results from raw HTML and export them into a structured Excel spreadsheet using DOM parsing.

## Features
*   **DOM Parsing:** Extracts team names and scores using `simple_html_dom`.
*   **Excel Export:** Generates formatted `.xlsx` reports using `PhpSpreadsheet`.
*   **Data Formatting:** Applies automatic styling to headers for readability.

## Technologies
*   PHP
*   Simple HTML DOM Parser
*   PhpSpreadsheet

## Usage
Run the script via command line:
```bash
php SportsScraper.php