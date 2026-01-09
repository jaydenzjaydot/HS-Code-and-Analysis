# HS Code CSV Loading Guide

This guide explains how to load HS code data from `data/harmonized-system.csv` in the system.

## CSV File Format

The CSV file should have the following columns (minimum required columns are marked with *):

| Column | Required | Description | Example |
|--------|----------|-------------|---------|
| `hs_code` | * | HS code (4-10 digits) | `8471.30` |
| `description` | * | Product description | `Portable automatic data processing machines` |
| `chapter` | | Chapter number/name | `84 - Machinery` |
| `duty_rate` | | Duty rate percentage | `0.0` or `12.5` |
| `requirements` | | Special requirements | `Certificate of origin required` |
| `keywords` | | Search keywords (comma-separated) | `laptop,computer,notebook` |

### Example CSV Content

```csv
hs_code,description,chapter,duty_rate,requirements,keywords
8471.30,Portable automatic data processing machines,84 - Machinery,0.0,Certificate of origin,laptop computer notebook
0901.21,Coffee roasted not decaffeinated,09 - Coffee/Tea,7.5,No special permits,coffee beans roasted beverage
8703.24,Motor cars with spark-ignition engine exceeding 3000 cc,87 - Vehicles,30.0,Roadworthiness certificate,car vehicle automobile luxury
```

## Usage in complete_hs_system.py

### Method 1: Using HSCodeDatabase class

```python
from complete_hs_system import HSCodeDatabase

# Initialize database
db = HSCodeDatabase()

# Load CSV and import to database
df = db.load_from_csv(
    'data/harmonized-system.csv',
    import_to_db=True,        # Import to database
    replace_existing=False     # Don't replace existing records
)

# Or just load without importing
df = db.load_from_csv('data/harmonized-system.csv', import_to_db=False)
print(df.head())
```

### Method 2: Using standalone function

```python
from complete_hs_system import load_hs_code_data

# Load CSV file (doesn't require database connection)
df = load_hs_code_data('data/harmonized-system.csv')

# Use the dataframe
print(f"Loaded {len(df)} HS codes")
print(df.head())
```

## Usage in GUI (gui_interface.py)

1. **Open the GUI:**
   ```python
   python gui_interface.py
   ```

2. **Navigate to "Import Data" tab**

3. **Enter CSV file path** (default: `data/harmonized-system.csv`)

4. **Select options:**
   - ☑ Import to Database: Import loaded data into SQLite database
   - ☐ Replace Existing Records: Replace existing records (use with caution)

5. **Click "Load and Import Data"**

6. **View results** in the results text area

### Programmatic Usage in GUI

```python
from complete_hs_system import load_hs_code_data, HSCodeDatabase

# Load data
df = load_hs_code_data('data/harmonized-system.csv')

# Or load and import to database
db = HSCodeDatabase()
df = db.load_from_csv(
    'data/harmonized-system.csv',
    import_to_db=True,
    replace_existing=False
)
```

## Usage in Advanced Analytics (advanced_analytics.py)

### Method 1: Using the analyze_hs_code_data function

```python
from advanced_analytics import analyze_hs_code_data

# Analyze HS code data from CSV
df = analyze_hs_code_data('data/harmonized-system.csv')
```

### Method 2: Direct integration

```python
from complete_hs_system import load_hs_code_data
from advanced_analytics import TradeAnalytics

# Load HS code data
hs_codes_df = load_hs_code_data('data/harmonized-system.csv')

# Use for analysis
print(f"Total HS codes: {len(hs_codes_df)}")
print(f"Average duty rate: {hs_codes_df['duty_rate'].mean():.2f}%")

# If you have declarations data, you can merge with HS codes
# declarations_df = ...  # Your declarations data
# merged = declarations_df.merge(hs_codes_df, on='hs_code', how='left')
# analytics = TradeAnalytics(merged)
```

### Command Line Usage

```bash
# Analyze HS code data from CSV
python advanced_analytics.py --hs-codes
```

## Features

- **Automatic column detection**: Missing optional columns are auto-generated
- **Data validation**: Validates required columns and data types
- **Duplicate removal**: Automatically removes duplicate HS codes
- **Chapter generation**: If chapter column is missing, generates from first 2 digits of HS code
- **Keyword generation**: If keywords column is missing, generates from description
- **Error handling**: Comprehensive error messages and logging

## Error Handling

The function will raise exceptions for:
- File not found errors
- Missing required columns
- Invalid data types
- Database connection errors (if importing to database)

## Logging

All operations are logged to `hs_code_system.log`:
- File loading status
- Number of records loaded
- Duplicate removals
- Database import status

## Example Workflow

1. **Prepare your CSV file** with HS code data
2. **Place it in** `data/harmonized-system.csv`
3. **Load in your code:**
   ```python
   from complete_hs_system import load_hs_code_data
   df = load_hs_code_data()
   ```
4. **Use in GUI:** Open Import Data tab and load
5. **Use in Analytics:** Call `analyze_hs_code_data()` function

## Notes

- The CSV file path is relative to the project root by default
- If file not found in current directory, it looks in `data/` subdirectory
- Database import is optional - you can work with DataFrames directly
- The function handles missing optional columns gracefully
