# Python Header Cleaner

A simple, reusable Python tool for automatically cleaning and standardising column headers in CSV and Excel files.

Designed for data analysts, BI developers and data professionals who want to reduce repetitive data preparation tasks before importing datasets into Power BI, SQL, Python or other analytical tools.

You can use this tool in two ways:
- **Python Script:** Run the script locally on your computer.
- **Google Colab:** Open the notebook in your browser, upload your dataset and download the cleaned Excel file without installing Python locally.

## Features

- Convert column headers to lowercase.
- Replace spaces and special characters with underscores.
- Standardise inconsistent column naming conventions.
- Automatically handle duplicate column names.
- Generate names for blank column headers.
- Support CSV and Excel input files.
- Process multiple worksheets in an Excel workbook.
- Export cleaned datasets into an Excel workbook.
- Display original and cleaned header names for comparison.
- Keep the original source file unchanged.

## Example

| Original Header | Cleaned Header |
|---|---|
| Unit Price | unit_price |
| Property Address | property_address |
| DATE OF INSPECTION | date_of_inspection |
| Asset-ID | asset_id |
| Rent (£) | rent |
| UPRN | uprn |

Duplicate headers are also handled automatically:

| Original Header | Cleaned Header |
|---|---|
| Unit Price | unit_price |
| unit_price | unit_price_2 |
| UNIT PRICE | unit_price_3 |

## Getting Started

### Option 1: Use Google Colab (No Local Installation Required)

This is the easiest way to use the tool.

1. Download `Python_Header_Cleaner_Colab.ipynb` from this repository.
2. Open [Google Colab](https://colab.research.google.com/).
3. Select **File → Upload notebook**.
4. Upload the downloaded notebook.
5. Run the notebook cells from top to bottom.
6. Upload your CSV or Excel dataset when prompted.
7. Download your cleaned Excel workbook.

The notebook automatically processes your file and generates an Excel output.

### Option 2: Run the Python Script Locally

#### Requirements

- Python 3.9 or later.
- pandas
- openpyxl

#### Installation

Clone this repository:

```bash
git clone https://github.com/YOUR-USERNAME/python-header-cleaner.git
```

Navigate into the project folder:

```bash
cd python-header-cleaner
```

Install the dependencies:

```bash
pip install -r requirements.txt
```

#### Run the script

For an Excel file:

```bash
python clean_headers.py housing_data.xlsx
```

For a CSV file:

```bash
python clean_headers.py housing_data.csv
```

Specify an output filename:

```bash
python clean_headers.py housing_data.xlsx -o cleaned_data.xlsx
```

The cleaned file will be saved as an Excel workbook.

## Project Structure

```text
python-header-cleaner/
│
├── clean_headers.py
├── Python_Header_Cleaner_Colab.ipynb
├── requirements.txt
├── README.md
├── LICENSE
└── .gitignore
```

## Use Cases

- Power BI data preparation.
- Housing and asset management datasets.
- Public-sector reporting.
- Data migration and ETL workflows.
- Data standardisation before SQL imports.
- General data cleaning and preparation.

## Important Notes

- The tool standardises column headers, not the actual data values.
- The original source file is not overwritten.
- Duplicate cleaned headers are automatically assigned unique names.
- Excel input files can contain multiple worksheets, all of which are processed.
- The output is a new Excel workbook.
- Original Excel formatting, charts, macros and formula features are not preserved. This tool is intended for tabular data preparation.

## Future Improvements

Potential features for future releases:

- Custom header naming rules.
- Batch processing of multiple files.
- Header cleaning reports.
- Automatic detection of inconsistent column names.
- Integration with automated ETL workflows.

## Contributing

Contributions, suggestions and improvements are welcome.

If you find a bug or have an idea for an improvement, feel free to open an issue or submit a pull request.

## Licence

This project is released under the MIT License.

You are free to use, modify and distribute this tool in accordance with the licence terms.

---

**Keep your headers clean. Make your data analysis easier.**
