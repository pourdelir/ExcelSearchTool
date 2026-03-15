### How to add this to GitHub:
1.  Create a new file in your project folder named `README.md`.
2.  Paste the content below into it.
3.  Save, commit, and push it to GitHub.

***

```markdown
# Excel Content Search Tool

A powerful Python CLI tool designed to scan directories for Excel files and search for specific values across every sheet and every cell. It simplifies the process of auditing large datasets by generating a consolidated report of all matches.

## Features

- **Deep Scanning:** Recursively searches through all subfolders.
- **Multi-Format Support:** Works with `.xlsx`, `.xlsm`, and `.xls` files.
- **Flexible Search Modes:**
  - **Contains:** Finds cells containing the search string.
  - **Starts With:** Finds cells beginning with the search string.
- **Case Control:** Toggle case-sensitive search on or off.
- **Safe Execution:** Uses read-only mode to ensure original data files remain untouched.
- **Export Results:** Generates a clean Excel report listing the File Name, Sheet Name, Cell Location, and the Found Value.

## Prerequisites

You need Python installed on your machine. This script uses `pandas` for data handling and `openpyxl` for reading Excel files.

## Installation

1. Clone this repository or download the `search_excel.py` script.
2. Install the required packages via pip:

```bash
pip install pandas openpyxl
```

## Usage

1. Run the script from your terminal:
   ```bash
   python search_excel.py
   ```
2. **Follow the prompts:**
   - Enter the local folder path containing your Excel files.
   - Enter the value you want to search for.
   - Select the match mode (`1` for Contains, `2` for Starts with).
   - Specify if the search should be case sensitive (`y`/`n`).
3. **Review Results:** A preview of matches will be shown in the terminal.
4. **Save:** Choose to save the results to `search_results.xlsx` for further analysis.

## Output Format

The result file (`search_results.xlsx`) contains the following columns:

| Column Name | Description |
| :--- | :--- |
| **File Name** | The name of the Excel file where the match was found. |
| **Sheet Name** | The specific sheet within the file. |
| **Location** | The cell coordinate (e.g., A1, C42). |
| **Found Value** | The actual content of the cell. |

## Roadmap (Coming Soon)

- [ ] **Multiple Search Terms:** Ability to search for a list of values in a single run.
- [ ] **Progress Bar:** Visual indicator of scanning progress for large folders.
- [ ] **Regex Support:** Search using Regular Expressions for complex patterns.
- [ ] **Configuration File:** Save default search preferences.

## License

This project is open source and available for educational and personal use.
```

### Next Steps
Once you have added this `README.md` to your GitHub, let me know! We can then start adding the **Multiple Search Terms** and **Progress Bar** features.
