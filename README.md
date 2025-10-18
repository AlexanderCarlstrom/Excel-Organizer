# Excel Organizer

A Python tool that organizes Excel files by selecting, reordering, and sorting columns according to your specifications. Perfect for standardizing data exports and creating clean, organized spreadsheets.

## Features

- ✅ Select specific columns from Excel files
- ✅ **Wildcard support** for matching multiple columns (e.g., `"cost price -*"`)
- ✅ Reorder columns in a specified sequence
- ✅ Sort rows by a single column (ascending or descending)
- ✅ Optional duplicate row removal
- ✅ Automatic timestamped output files
- ✅ JSON configuration for easy customization
- ✅ Case-insensitive column matching
- ✅ Comprehensive error handling and validation

## Project Structure

```
excel-comparer/
├── src/
│   ├── __init__.py          # Package initialization
│   ├── config.py            # Configuration loader and validator
│   ├── excel_processor.py   # Main Excel processing logic
│   └── utils.py             # Utility functions
├── input/                   # Place your input Excel files here
├── output/                  # Processed files are saved here
├── venv/                    # Virtual environment
├── main.py                  # Entry point
├── config.json              # Your configuration file (create from example)
├── config.json.example      # Example configuration
├── requirements.txt         # Python dependencies
└── README.md                # This file
```

## Installation

### 1. Prerequisites

- Python 3.8 or higher
- pip (Python package installer)

### 2. Set Up Virtual Environment

The virtual environment already exists. Activate it:

```bash
# On macOS/Linux
source venv/bin/activate

# On Windows
venv\Scripts\activate
```

### 3. Install Dependencies

```bash
pip install -r requirements.txt
```

This will install:
- `pandas` - For Excel file manipulation
- `openpyxl` - For Excel file reading/writing

## Configuration

### 1. Create Configuration File

Copy the example configuration and customize it:

```bash
cp config.json.example config.json
```

### 2. Edit config.json

Open `config.json` and customize the settings:

```json
{
  "input_file": "input/data.xlsx",
  "output_file": "organized_data.xlsx",
  "sheet_name": "Sheet1",
  "columns": [
    "Customer Name",
    "Order Date",
    "cost price -*",
    "Amount",
    "Status"
  ],
  "sort_by": {
    "column": "Order Date",
    "ascending": true
  },
  "remove_duplicates": false
}
```

### Configuration Options

| Field | Type | Required | Description |
|-------|------|----------|-------------|
| `input_file` | string | ✅ | Path to input Excel file (relative to project root) |
| `output_file` | string | ✅ | Base name for output file (timestamp will be added) |
| `sheet_name` | string/int | ❌ | Sheet name or index (default: 0 = first sheet) |
| `columns` | array | ✅ | List of column names to keep, in desired order. **Supports wildcards** (`*` and `?`) |
| `sort_by.column` | string | ✅ | Column name to sort by |
| `sort_by.ascending` | boolean | ✅ | Sort order: `true` for A→Z, `false` for Z→A |
| `remove_duplicates` | boolean | ❌ | Remove duplicate rows (default: `false`) |

### Wildcard Patterns

The `columns` field supports wildcard patterns for flexible column matching:

- **`*`** - Matches zero or more characters
- **`?`** - Matches exactly one character

**Examples:**

| Pattern | Matches |
|---------|---------|
| `"cost price -*"` | `"cost price - item a"`, `"cost price - item b"`, etc. |
| `"total*"` | `"total"`, `"total amount"`, `"total_sum"`, etc. |
| `"id"` | `"id"` (exact match, no wildcard) |
| `"quarter_?"` | `"quarter_1"`, `"quarter_a"`, etc. (single character) |
| `"*_amount"` | `"sales_amount"`, `"tax_amount"`, etc. |

**Wildcard Behavior:**
- Wildcards are expanded in order of appearance in the `columns` list
- Matching columns appear in the order they're found in the Excel file
- Duplicate matches are automatically removed
- Matching is case-insensitive

## Usage

### 1. Prepare Your Input File

Place your Excel file in the `input/` directory:

```bash
cp /path/to/your/file.xlsx input/data.xlsx
```

### 2. Update Configuration

Edit `config.json` to specify:
- The input file path
- Which columns to keep
- Column order
- Sort criteria

### 3. Run the Processor

```bash
python main.py
```

### 4. Check Output

The processed file will be saved in the `output/` directory with a timestamp:

```
output/organized_data_2025-10-17_14-30-45.xlsx
```

## Example Workflow

### Input Excel File (`input/sales_data.xlsx`)

| Order ID | Customer Name | Order Date | Amount | Status | Notes |
|----------|---------------|------------|--------|--------|-------|
| 103 | John Doe | 2024-03-15 | 250.00 | Complete | ... |
| 101 | Jane Smith | 2024-03-10 | 150.00 | Pending | ... |
| 102 | Bob Wilson | 2024-03-12 | 300.00 | Complete | ... |

### Configuration

```json
{
  "input_file": "input/sales_data.xlsx",
  "output_file": "sales_report",
  "sheet_name": "Sheet1",
  "columns": [
    "Customer Name",
    "Order Date",
    "Amount",
    "Status"
  ],
  "sort_by": {
    "column": "Order Date",
    "ascending": true
  },
  "remove_duplicates": false
}
```

### Output File (`output/sales_report_2025-10-17_14-30-45.xlsx`)

| Customer Name | Order Date | Amount | Status |
|---------------|------------|--------|--------|
| Jane Smith | 2024-03-10 | 150.00 | Pending |
| Bob Wilson | 2024-03-12 | 300.00 | Complete |
| John Doe | 2024-03-15 | 250.00 | Complete |

**Changes Applied:**
- ✅ Selected only 4 columns (removed Order ID and Notes)
- ✅ Reordered columns as specified
- ✅ Sorted rows by Order Date (ascending)

## Example with Wildcards

### Input Excel File (`input/pricing_data.xlsx`)

| Product ID | Name | Cost Price - Supplier A | Cost Price - Supplier B | Cost Price - Supplier C | Sale Price | Status |
|------------|------|------------------------|------------------------|------------------------|------------|--------|
| P001 | Widget | 10.00 | 9.50 | 11.00 | 15.00 | Active |
| P002 | Gadget | 25.00 | 24.00 | 26.50 | 35.00 | Active |

### Configuration with Wildcards

```json
{
  "input_file": "input/pricing_data.xlsx",
  "output_file": "pricing_report",
  "sheet_name": "Sheet1",
  "columns": [
    "Product ID",
    "Name",
    "cost price -*",
    "Sale Price"
  ],
  "sort_by": {
    "column": "Name",
    "ascending": true
  },
  "remove_duplicates": false
}
```

### Output File

| Product ID | Name | Cost Price - Supplier A | Cost Price - Supplier B | Cost Price - Supplier C | Sale Price |
|------------|------|------------------------|------------------------|------------------------|------------|
| P002 | Gadget | 25.00 | 24.00 | 26.50 | 35.00 |
| P001 | Widget | 10.00 | 9.50 | 11.00 | 15.00 |

**Changes Applied:**
- ✅ Used wildcard `"cost price -*"` to match all three supplier cost columns
- ✅ Automatically included all matching columns in order
- ✅ Removed Status column
- ✅ Sorted by Name (ascending)

## Error Handling

The tool provides clear error messages for common issues:

- **Configuration file not found**: Create `config.json` from the example
- **Invalid JSON**: Check for syntax errors in `config.json`
- **Input file not found**: Verify the file path in configuration
- **Column not found**: Check that column names match (case-insensitive)
- **No columns matched**: Wildcard patterns didn't match any columns
- **Invalid Excel file**: Ensure file has `.xlsx` or `.xls` extension

## Tips & Best Practices

1. **Column Names**: Column matching is case-insensitive (all columns are converted to lowercase)
2. **Wildcards**: Use `*` to match multiple columns at once (e.g., `"cost price -*"`)
3. **Sheet Names**: If you don't specify a sheet name, the first sheet will be used
4. **Backups**: Original files are never modified; outputs are always new files
5. **Large Files**: The tool handles large Excel files efficiently using pandas
6. **Date Sorting**: Dates are sorted correctly if properly formatted in Excel
7. **Empty Cells**: Empty cells are handled gracefully and sorted to the end
8. **Order Matters**: Columns appear in the order specified in your config (wildcards expand in place)

## Troubleshooting

### "Column not found" error
- Column matching is now case-insensitive, but check spelling
- For wildcards, verify the pattern matches actual column names
- Open the Excel file and verify the column headers

### "Failed to read Excel file" error
- Ensure the file is a valid Excel file (.xlsx or .xls)
- Check that the file isn't open in another application
- Verify the sheet name is correct

### Missing dependencies
```bash
pip install --upgrade pip
pip install -r requirements.txt
```

## Development

### Running Tests

```bash
# Add tests in the future
python -m pytest tests/
```

### Project Dependencies

- Python 3.8+
- pandas >= 2.0.0
- openpyxl >= 3.1.0

## License

This project is provided as-is for personal and commercial use.

## Support

For issues or questions:
1. Check the configuration file syntax
2. Verify input file format and column names
3. Review error messages for specific guidance

---

**Version**: 1.0.0
**Last Updated**: October 17, 2025
