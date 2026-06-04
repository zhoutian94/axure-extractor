# Axure Extractor

Automatically extract the feature list from Axure RP 10 published HTML prototypes and generate a structured Excel file, making it easy to review all functional modules and assign them to developers.

## Features

- ✅ Supports both **online URL** and **local folder** input methods
- ✅ Automatically parses the Axure RP 10 sitemap tree
- ✅ Configurable extraction depth (defaults to 2 levels)
- ✅ Generates **clickable hyperlinks** in Excel that jump directly to prototype pages
- ✅ Hierarchical indentation for clear parent-child module relationships
- ✅ Pre-defined empty columns (Assignee, Estimated Hours, Priority, Status) for project management

## Installation

```bash
pip install -r requirements.txt
python -m playwright install chromium
```

## Usage

```bash
# Extract from an online URL (default depth: 2 levels)
python axure_extractor.py --url "http://your-server/prototype/start.html"

# Extract from a local folder
python axure_extractor.py --path "./prototype_folder"

# Set extraction depth to 3 levels
python axure_extractor.py --url "http://your-server/prototype/start.html" --depth 3

# Specify output filename
python axure_extractor.py --url "http://your-server/prototype/start.html" --output "feature_list.xlsx"
```

## Parameters

| Parameter | Short | Description | Default |
|-----------|-------|-------------|---------|
| `--url` | `-u` | Online URL of the Axure prototype | — |
| `--path` | `-p` | Path to the local Axure published folder | — |
| `--depth` | `-d` | Extraction depth | 2 |
| `--output` | `-o` | Output Excel file path | `功能清单.xlsx` |

> Either `--url` or `--path` must be provided (mutually exclusive).

## Output Example

The generated Excel contains the following columns:

| # | Module | Parent Page | Level | Prototype Link | Assignee | Est. Hours | Priority | Status |
|---|--------|-------------|-------|----------------|----------|------------|----------|--------|
| 1 | System Management | (root) | L1 | [Link] | | | | |
| 2 | &nbsp;&nbsp;&nbsp;&nbsp;User Management | System Management | L2 | [Link] | | | | |

## Tech Stack

- Python 3.x
- Playwright (browser automation for online mode)
- openpyxl (Excel generation)
