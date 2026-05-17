# XLSX Library Reference

Quick reference for selecting and using Python Excel libraries.

## Library Compatibility Matrix

| Library | .xlsx read | .xlsx write | .xls read | .xls write | Streaming | Formatting |
|---------|-----------|------------|----------|-----------|-----------|-----------|
| openpyxl | ✓ | ✓ | ✗ | ✗ | read_only | Full |
| pandas (via openpyxl) | ✓ | ✓ | ✗ | ✗ | chunksize | Via openpyxl |
| xlrd 1.x | ✓ | ✗ | ✓ | ✗ | ✗ | None |
| xlrd 2.x | ✗ | ✗ | ✓ | ✗ | ✗ | None |
| xlwt | ✗ | ✗ | ✗ | ✓ | ✗ | Basic |
| xlsxwriter | ✗ | ✓ | ✗ | ✗ | ✗ | Full |
| pyxlsb | .xlsb | ✗ | ✗ | ✗ | ✗ | None |

## openpyxl Key Patterns

```python
# Read with cached formula values
wb = openpyxl.load_workbook(path, data_only=True)

# Memory-efficient read (no mutation)
wb = openpyxl.load_workbook(path, read_only=True)

# Access sheet by name (safer than index)
ws = wb["Sheet Name"]

# Iterate rows as tuples
for row in ws.iter_rows(min_row=2, values_only=True):
    process(row)

# Detect merged cells
print(ws.merged_cells.ranges)

# Named ranges
for name, defn in wb.defined_names.items():
    print(name, list(defn.destinations))
```

## pandas Key Patterns

```python
# Preview without loading
xl = pd.ExcelFile(path)
print(xl.sheet_names)
sample = xl.parse(xl.sheet_names[0], nrows=5)

# Targeted column read
df = pd.read_excel(path, sheet_name="Data", usecols=["A", "B", "D"])

# Skip non-data rows (blank spacer rows, metadata rows)
df = pd.read_excel(path, header=2, skiprows=[3])  # header at row 3, skip row 4

# Multi-sheet read into dict
sheets = pd.read_excel(path, sheet_name=None)  # {name: DataFrame}

# Write multiple sheets
with pd.ExcelWriter(path, engine="openpyxl") as writer:
    df1.to_excel(writer, sheet_name="Sheet1", index=False)
    df2.to_excel(writer, sheet_name="Sheet2", index=False)
```

## Common Installation Commands

```bash
# Standard xlsx workflow
pip install openpyxl pandas

# Legacy .xls support
pip install "xlrd==1.2.0"

# Write-only with charts
pip install xlsxwriter

# Binary xlsb format
pip install pyxlsb

# Encrypted files
pip install msoffcrypto-tool
```

## Engine Specification in pandas

pandas silently picks an engine. Specify explicitly to avoid surprises:

```python
pd.read_excel(path, engine="openpyxl")   # .xlsx
pd.read_excel(path, engine="xlrd")       # .xls (requires xlrd 1.x)
pd.read_excel(path, engine="pyxlsb")     # .xlsb
```

## Detecting File Format Before Reading

```python
import zipfile

def get_excel_format(path: str) -> str:
    if path.endswith(".xlsb"):
        return "xlsb"
    try:
        with zipfile.ZipFile(path):
            return "xlsx"
    except zipfile.BadZipFile:
        return "xls"  # Old binary format or encrypted
```

## Handling Encrypted Files

```python
import msoffcrypto
import io

def decrypt_workbook(path: str, password: str) -> io.BytesIO:
    with open(path, "rb") as f:
        office_file = msoffcrypto.OfficeFile(f)
        if office_file.is_encrypted():
            office_file.load_key(password=password)
            decrypted = io.BytesIO()
            office_file.decrypt(decrypted)
            return decrypted
    return open(path, "rb")  # Not encrypted, return as-is
```
