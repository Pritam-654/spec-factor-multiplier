# Specification Factor Multiplier

A Streamlit application for applying model-specific multiplication factors to Excel specification workbooks.

## Features

### National Spec Multiplication
- Reads model names from Row 1, starting at Column B, in the factor workbook.
- Reads variable names from Column A, starting at Row 2.
- Finds the matching specification workbook by model name.
- Updates only the `Base Hypothesis` worksheet.
- Matches variables in Column K.
- Multiplies numeric values from Columns L through AQ.
- Leaves blank and non-numeric cells unchanged.
- Processes repeated occurrences of a variable.

### Granular Spec Multiplication
- Reads model names and variables from the same factor workbook layout.
- Finds the matching specification workbook by model name.
- Updates only the `OVERRIDE` worksheet.
- Matches variables in Column B.
- Multiplies numeric Min and Max values in Columns D and E.
- Leaves blank and non-numeric cells unchanged.
- Processes repeated occurrences of a variable.

## Project files

```text
Spec_Factor_Multiplier/
├── app.py
├── requirements.txt
└── README.md
```

## Requirements

- Python 3.9 or later recommended
- Access to the input Excel workbooks and factor workbook
- For local use, access to any configured network or mapped drives

## Installation

Open a terminal or Command Prompt in the project folder and run:

```bash
python -m pip install -r requirements.txt
```

## Run locally

Start the application with:

```bash
streamlit run app.py
```

Streamlit will display a local URL in the terminal. Open that URL in your browser.

## Configure file locations

The application includes default paths for the National and Granular workflows. You can edit the paths in the application before starting a run.

The computer running Streamlit must have access to the configured factor workbook, input folder, and output folder.

> Important: A mapped Windows drive such as `M:` is available only to a machine and user session where that drive is mapped and accessible. A cloud deployment such as Streamlit Community Cloud cannot directly access your computer's `M:` drive. For cloud deployment, the app must be adapted to accept uploaded factor/specification files or use an appropriately secured shared storage location.

## GitHub setup

1. Create a GitHub repository.
2. Add `app.py`, `requirements.txt`, and `README.md` to the repository.
3. Commit the files to the repository.

## Streamlit Community Cloud

To deploy through Streamlit Community Cloud:

1. Push the project files to GitHub.
2. Sign in to Streamlit Community Cloud using GitHub.
3. Create a new app and select the repository and branch.
4. Set the main file path to `app.py`.
5. Deploy.

**Deployment note:** The current application uses local/network file paths. It will not be able to read your Windows `M:` drive from Streamlit Community Cloud without changing the file-input and storage approach.

## Excel file handling notes

- The app supports `.xlsx` and `.xlsm` specification workbooks.
- Original input workbooks are not intentionally overwritten; processed files are saved to the configured output folder.
- Formula cells are not recalculated by `openpyxl`. The multiplication routines update numeric cell values and leave formula cells unchanged.
- Keep backups of important workbooks before processing.
