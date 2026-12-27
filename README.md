# Roboflow Excel Sync Automation

A Python-based automation system that retrieves images and annotations from Roboflow and synchronizes the data into project-specific 24-zone Excel workbooks.

## Features

- Connects to Roboflow using API authentication.
- Retrieves images and annotations with pagination.
- Supports project selection from the available Roboflow projects.
- Organizes images into 24 predefined zones (MA1–MD6).
- Uses full image filenames as unique identifiers.
- Synchronizes new images while preserving existing human-review records.
- Detects annotation changes and reports them as warnings.
- Maintains separate Excel workbooks for different projects.
- Updates summary formulas across all 24 zones.

## Project Structure

```text
roboflow-excel-sync/
├── backend/
│   ├── main.py
│   ├── excel_manager.py
│   ├── zone_extractor.py
│   └── __init__.py
├── .gitignore
├── README.md
└── requirements.txt
```

## Technologies Used

- Python
- Roboflow API
- Requests
- Pandas
- OpenPyXL
- Python Dotenv

## Installation

Install Python 3 and the required dependencies:

```powershell
py -m pip install -r requirements.txt
```

## Configuration

Create a `.env` file in the project root:

```text
ROBOFLOW_API_KEY=your_api_key_here
```

Keep your API key private. Never commit the `.env` file to GitHub.

## Running the Application

Run the following command from the project root:

```powershell
py -m backend.main
```

The application connects to Roboflow, displays the available projects and prompts the user to select a project for image retrieval and synchronization.

## Excel Synchronization Logic

- Uses the full image filename as a unique identifier.
- Preserves existing image records and human-review decisions.
- Inserts only new images into the selected project's workbook.
- Reports annotation changes without overwriting existing review records.
- Recalculates summary formulas across all 24 zones.
- Keeps the original Excel template unchanged.
- Reuses the existing workbook when the same project is selected again.

## Security

API credentials, generated Excel workbooks, datasets and other sensitive files are excluded from version control.

## Author

Iskandar

**Project:** Roboflow Excel Sync Automation