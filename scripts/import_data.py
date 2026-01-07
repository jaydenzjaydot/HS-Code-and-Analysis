"""
Utility script to import HS codes from various sources
"""
import pandas as pd
import sys

def import_from_csv(file_path, output='hs_codes.db'):
    """Import HS codes from CSV file"""
    try:
        df = pd.read_csv(file_path)
        print(f"Loaded {len(df)} records from {file_path}")
        
        # Validate required columns
        required = ['hs_code', 'description', 'duty_rate']
        missing = [col for col in required if col not in df.columns]
        
        if missing:
            print(f"Error: Missing columns: {missing}")
            return False
        
        # Save to database
        # Add your database saving logic here
        print(f"Successfully imported data to {output}")
        return True
        
    except Exception as e:
        print(f"Error importing data: {e}")
        return False

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python import_data.py <csv_file>")
        sys.exit(1)
    
    import_from_csv(sys.argv[1])