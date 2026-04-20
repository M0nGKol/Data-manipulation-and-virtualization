# CSV Data Explorer

Interactive Python CLI application to load CSV/Excel data, inspect statistics, clean data, generate charts, and export HTML reports.

## Features

- Load `.csv`, `.xlsx`, or `.xls` files
- View automatic statistics for numeric/text columns
- Filter, sort, and clean data
- Generate charts (Bar, Line, Histogram, Scatter, Pie)
- Export an HTML report with:
  - summary stats
  - embedded chart images
  - data preview

## Output Folders

The app creates and uses these folders automatically:

- `image_output/` for chart PNG files
- `outputs_html/` for exported HTML reports

## Requirements

- Python 3.9+ (recommended: Python 3.10 or newer)
- `pip`

## Setup

### 1) Clone the project

```bash
git clone <your-repo-url>
cd csv-upload-and-virtualization
```

### 2) (Recommended) Create a virtual environment

```bash
python3 -m venv venv
source venv/bin/activate
```

On Windows (PowerShell):

```powershell
python -m venv venv
venv\Scripts\Activate.ps1
```

### 3) Install dependencies

```bash
pip install -r requirements.txt
```

## Run the App

You can run either command:

```bash
./run_explorer.sh
```

or

```bash
python3 run.py
```

## How to Use

1. Start the app
2. Choose **Load file**
3. Explore stats / filter / clean / chart
4. Choose **Export HTML report**
5. Open report from:
   - printed path in terminal, or
   - printed clickable `file://...` URL

## Troubleshooting

- If dependencies are missing:
  ```bash
  pip install -r requirements.txt
  ```
- If script is not executable:
  ```bash
  chmod +x run_explorer.sh
  ```

## Project Files

- `run.py` - main application
- `run_explorer.sh` - helper launcher script
- `image_output/` - generated charts
- `outputs_html/` - exported reports
