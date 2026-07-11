# API to Excel Report

A Python project that extracts public API data, transforms JSON responses into clean datasets, calculates useful metrics, and generates a multi-sheet Excel report.

## Purpose

This project demonstrates how to automate a basic data reporting workflow:

1. Extract data from a public API
2. Convert JSON data into pandas DataFrames
3. Clean and transform the data
4. Calculate summary metrics
5. Export everything into a professional Excel report

## Data source

This project uses the JSONPlaceholder public API:

- Users endpoint: `https://jsonplaceholder.typicode.com/users`
- Posts endpoint: `https://jsonplaceholder.typicode.com/posts`
- Comments endpoint: `https://jsonplaceholder.typicode.com/comments`

The API provides sample data for users, posts, and comments.

## Features

- Connects to multiple API endpoints
- Extracts users, posts, and comments
- Cleans text fields by removing line breaks and extra spaces
- Calculates post word counts
- Counts comments per post
- Creates user-level metrics
- Identifies top posts by engagement
- Generates a multi-sheet Excel report
- Automatically adjusts Excel column widths
- Freezes header rows for easier navigation

## Output

The script generates an Excel file:

```text
output/api_report.xlsx
```

The Excel report includes the following sheets:

- `users` — user information with post and comment metrics
- `posts` — post data with word counts and comment counts
- `comments` — cleaned comments data
- `summary` — key report metrics
- `top_posts` — top posts ranked by comments and word count

## Project files

- `report_generator.py` — main Python script
- `requirements.txt` — required Python libraries
- `README.md` — project documentation
- `output/api_report.xlsx` — generated Excel report

## Technologies

- Python 3
- requests
- pandas
- openpyxl

## How to run

1. Install the required libraries:

```bash
python -m pip install -r requirements.txt
```

2. Run the report generator:

```bash
python report_generator.py
```

3. Open the generated Excel file:

```text
output/api_report.xlsx
```

## Example terminal output

```text
--- REPORT GENERATED ---
Users extracted: 10
Posts extracted: 100
Comments extracted: 500
Excel file created: output/api_report.xlsx
```

## Why this project is useful

Many businesses work with data from APIs, spreadsheets, CRMs, ecommerce platforms, or internal tools. This project shows how Python can automate the process of extracting raw data, transforming it, calculating useful metrics, and creating an Excel report that is easy to read and share.

## Author

Roger Fernández