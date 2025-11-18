# TrustedChoice.com Public Data Scraper

A Node.js-based web scraper that extracts publicly available agent/agency data from [TrustedChoice.com](https://www.trustedchoice.com) using **Selenium WebDriver** and exports the results to Excel (.xlsx) using the `xlsx` library.

> **Legal Note**: This script only collects data that is already publicly accessible without authentication. Always respect `robots.txt`, rate limits, and TrustedChoice's Terms of Service.

## Features
- Fully automated browsing with Selenium WebDriver (Chrome)
- Automatic ChromeDriver management (Selenium Manager – no manual driver downloads)
- Extracts agent/agency details (name, location, phone, website, etc. – customize as needed)
- Exports clean, structured data to Excel (.xlsx)
- Headless mode support for running on servers/VPS
- Easy to extend for specific states

## Tech Stack
- Node.js
- Selenium WebDriver (`selenium-webdriver`)
- XLSX (`xlsx` – sheetJS)
- Chrome/Chromium browser

## Prerequisites
- Node.js (v16 or higher recommended)
- npm
- Google Chrome (or Chromium) installed (for non-headless mode)
