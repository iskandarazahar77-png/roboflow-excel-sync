# Roboflow-to-Excel Automation

A Python automation tool that retrieves image and annotation data from Roboflow and synchronizes it into structured, project-specific Excel workbooks for human review.

## Overview

The workflow reduces repetitive manual data preparation while keeping human validation records intact.

## Key Features

- Connects to Roboflow using environment-based API authentication.
- Retrieves project images and annotations with pagination.
- Lets the user select the Roboflow project to process.
- Organizes records across 24 predefined zones (MA1–MD6).
- Uses the full image filename as a stable unique identifier.
- Synchronizes newly retrieved images into the relevant workbook.
- Preserves existing human-review decisions and records.
- Flags annotation changes for review instead of silently overwriting decisions.
- Maintains a separate workbook for each selected Roboflow project.
- Updates workbook summaries across all supported zones.

## Workflow

```text
Roboflow Workspace
       |
       v
Select Project
       |
       v
Retrieve Images & Annotations
       |
       v
Extract Zone and Image Identifiers
       |
       v
Synchronize Project-Specific Excel Workbook
       |
       v
Human Review and Decision Tracking
```

## Technology Stack

- Python
- Roboflow API
- Requests
- Pandas
- OpenPyXL
- python-dotenv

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

## Getting Started

### Prerequisites

- Python 3
- Access to a Roboflow workspace and project
- A valid Roboflow API key

### 1. Clone the repository

```bash
git clone https://github.com/iskandarazahar77-png/roboflow-excel-sync.git
cd roboflow-excel-sync
```

### 2. Install dependencies

**Windows PowerShell**

```powershell
py -m pip install -r requirements.txt
```

**macOS/Linux**

```bash
python -m pip install -r requirements.txt
```

### 3. Configure environment variables

Create a `.env` file in the project root:

```env
ROBOFLOW_API_KEY=your_api_key_here
```

Keep the `.env` file private. Never commit API keys or workspace credentials.

### 4. Run the application

From the project root:

```bash
python -m backend.main
```

The application connects to Roboflow, presents the available projects, and prompts you to select the project for synchronization.

## Data Integrity

The synchronization process is designed around preserving human-review work:

- Existing records are matched using the full image filename.
- New images are added without replacing existing review decisions.
- Annotation changes are surfaced as warnings for human attention.
- Each Roboflow project uses its own workbook.
- The source Excel template is kept separate from generated workbooks.

Always keep a backup of review workbooks and verify the output before operational use.

## Security

- Store credentials in local environment files.
- Exclude `.env`, generated workbooks, private datasets, and credentials from version control.
- Review files before committing to ensure no confidential operational data is included.

## Author

**Iskandar**  
Python Automation | Computer Vision Data Workflows | Data Analytics
