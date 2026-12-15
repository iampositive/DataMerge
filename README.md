# DataMerge

One Python script, `datamerge.py`, that merges messy CSV and Excel files from
different sources into **one merged, standardised Excel workbook**. It runs in
Google Colab or on your own computer.

DataMerge first *suggests* how the columns of your files line up. For example,
`Property ID`, `Prop Ref` and `UPRN` are the same field. You **approve, reject or
rename** each suggestion. Then it merges the files and writes `merged_output.xlsx`:

| Sheet | What's in it |
|---|---|
| `Consolidated_Data` | Every source merged, with standardised headers |
| `Data_Quality` | Rows read, missing values per column, duplicate records, repeated or missing join keys, keys found in only one file, conflict counts |
| `Field_Mapping` | For each column of each file: source file, original header, standardised header, suggested field, canonical field, confidence, match method, approved |
| `Conflicts` | Each key and field where the files disagree: the value from each file and the value that was kept |

It was built with UK property data in mind, such as joining council tax, EPC and
housing records on the **UPRN** (Unique Property Reference Number). It works for
any tabular data, for example sales exports, CRM extracts or stock lists.

## Run it in Google Colab

[![Open In Colab](https://colab.research.google.com/assets/colab-badge.svg)](https://colab.research.google.com/github/iampositive/datamerge/blob/main/DataMerge.ipynb)


**The easy way: use the ready-made notebook.**

1. Click the badge above. Or go to [colab.research.google.com](https://colab.research.google.com),
   choose **File → Upload notebook**, and pick `DataMerge.ipynb`.
2. Run the **Step 1** cell. It loads `datamerge.py`, either from GitHub or from a
   file you upload when the **Choose Files** button appears.
3. Run the **Step 2** cell. A **Choose Files** button appears: upload your CSV and
   Excel files. Then answer the questions, and `merged_output.xlsx` downloads.

**Or in any notebook:** upload `datamerge.py` through the **Files** pane (the
folder icon on the left), then run a cell with:

```python
%run datamerge.py
```

What happens in the cell:
   1. **Upload your files.** The **Choose Files** button opens straight away.
      Hold Ctrl or Cmd to pick several files. You can upload more files afterwards,
      or type the path of a file already in Colab or Google Drive. The first file
      is treated as the most trusted when values disagree.
   2. **Check how the columns line up.** For each uncertain suggestion, press
      Enter to accept it, type `n` to keep the column's own name, or type the
      field name you want. Then you can change any line by its number.
   3. **Choose how to combine the files:** append, join or consolidate.
   4. **Choose the shared ID field,** for example `uprn`. One is suggested for you.
   5. **Name the output file.** `merged_output.xlsx` then **downloads automatically**.

To skip the questions, pass the options after `%run datamerge.py`:

```python
%run datamerge.py council_tax.csv epc.xlsx housing.csv --key uprn --yes
```

`!python datamerge.py ...` also works. In that form the script runs outside the
notebook, so it can't open the upload button or start the download. Upload
through the Files pane instead, pass the file paths, and download
`merged_output.xlsx` from the Files pane afterwards.

Colab already has everything the script needs (pandas, openpyxl, PyYAML).

## Run it on your computer

Requires Python 3.9 or later.

```bash
pip install -r requirements.txt     # pandas, openpyxl, pyyaml (+ optional rapidfuzz)
python datamerge.py                 # guided: answer a few questions
python datamerge.py examples/council_tax.csv examples/epc_register.xlsx examples/housing_stock.csv
python datamerge.py data/*.csv --key uprn --mode consolidate --yes -o merged_output.xlsx
python datamerge.py --help
```

## What it does

- **Header standardisation.** `UNIT_PRICE`, ` unit price `, `UnitPrice` and
  `Price per Unit (£)` all become tidy `snake_case`. Title rows above the table
  are skipped. Duplicate headers in one file get a suffix (`owner`, `owner_2`).
- **Suggested field mapping.** Suggestions come from a built-in alias list (the
  `DEFAULT_ALIASES` dict near the top of the script) and from fuzzy matching. Each
  suggestion has a confidence score. Fuzzy matching uses rapidfuzz if it is
  installed and Python's `difflib` otherwise.
  - Abbreviations are expanded first, so `Prop Ref` matches `property reference`.
  - Columns are also matched across files, so `Widget Colour` matches `Widget Color`.
  - Suggestions with confidence of 0.85 or above are pre-approved. You are asked
    about the rest.
- **Three ways to combine:**
  - `append` stacks the rows from all files and adds a `source_file` column.
  - `join` lines records up on a shared key, such as UPRN, using an outer, inner,
    left or right join. A field that appears in several files is kept once per
    file, as `field [file]`.
  - `consolidate` lines records up on the key and keeps **one column per field**.
    It takes the first non-empty value, in the order you listed the files.
    Duplicate columns within a file are merged the same way. Every disagreement is
    listed in `Conflicts`.
- **Data quality checks:**
  - missing values
  - exact duplicate rows, with their spreadsheet row numbers
  - repeated and blank join keys
  - keys found in only one file
  - conflicting values

  Formatting differences don't count as conflicts: `£1,250.00` matches `1250`,
  and `tn23 1aa` matches `TN23 1AA`.
- **Clean output.** IDs stay as text, so Excel won't show `1.00023E+11`.
  Columns that hold only numbers become real numbers.

## Options

| Option | Meaning |
|---|---|
| `-o, --output FILE` | Output workbook. Default: `merged_output.xlsx` |
| `-m, --mode` | `auto` (default), `append`, `join` or `consolidate`. Auto uses consolidate if a shared key is found, otherwise append |
| `-k, --key FIELD` | Join key, e.g. `uprn`. Detected if you leave it out |
| `--how` | Join type: `outer` (default), `inner`, `left` or `right` |
| `-a, --aliases FILE` | Your own aliases (JSON or YAML), added to the built-in list. Add `--no-default-aliases` to use only yours |
| `--map "HEADER=FIELD"` | Force one mapping. You can repeat it |
| `--save-mapping FILE` / `--mapping FILE` | Save your mapping decisions, and reuse them next time |
| `--auto-approve 0.85` | Confidence needed to accept a suggestion without asking |
| `--min-score 0.6` | Fuzzy matches below this score aren't suggested |
| `-y, --yes` | Don't ask any questions |
| `--review-all` | Ask about every suggestion, not just the uncertain ones |
| `--suggest-only` | Show the suggested mappings without merging |
| `-c, --config FILE` | Read settings from a JSON or YAML file. See [`examples/property_job.yaml`](examples/property_job.yaml) |

### Your own aliases

Use a file like this:

```json
{"uprn": ["Asset Ref", "Property Number"], "site_code": ["Depot Ref"]}
```

Each entry names a field, then lists the other names it appears under. Case,
spacing and punctuation don't matter.

### Reusing mapping decisions

```bash
python datamerge.py a.csv b.csv --suggest-only --save-mapping mapping.yaml   # then edit mapping.yaml
python datamerge.py a.csv b.csv --mapping mapping.yaml --yes
```

## Use from Python

```python
import datamerge as dm

result = dm.run(dm.Settings(
    inputs=[dm.InputSpec("council_tax.csv"), dm.InputSpec("epc.xlsx", sheet="Certificates")],
    mode="consolidate", key="uprn", output="merged_output.xlsx",
))
result.data.head()        # the merged pandas DataFrame
```

## Example files

The files in `examples/` hold small, fictional data with deliberately messy headers:

- `council_tax.csv` has a duplicated `Owner` header, a repeated row, a row with no
  UPRN, and `£` amounts with thousands separators.
- `epc_register.xlsx` has a title row, SHOUTY headers, UPRNs stored as numbers,
  and a postcode that disagrees with council tax.
- `housing_stock.csv` is separated by semicolons, calls the UPRN `Property ID`,
  has a typo in `Property Typ`, and repeats a UPRN with different rents.
- `sales_jan.csv` and `sales_feb.csv` use `UNIT_PRICE` in one file and
  `Price per Unit` in the other, and `Qty` vs `Quantity`.

```bash
python datamerge.py examples/council_tax.csv examples/epc_register.xlsx examples/housing_stock.csv --yes
```

## Tests

```bash
pip install pytest
pytest
```

## License

MIT.
