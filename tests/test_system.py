"""
Minimal test to verify setup
"""
import pandas as pd
import numpy as np
import sqlite3
from datetime import datetime

print("="*60)
print("TESTING HS CODE SYSTEM SETUP")
print("="*60)
print()

# Test 1: Check imports
print("✓ Pandas imported successfully")
print("✓ NumPy imported successfully")
print("✓ SQLite3 imported successfully")
print()

# Test 2: Create sample dataframe
df = pd.DataFrame({
    'hs_code': ['8471.30', '0901.21', '8703.24'],
    'description': ['Laptop', 'Coffee', 'Car'],
    'duty_rate': [0, 7.5, 25]
})
print("✓ Created sample DataFrame:")
print(df)
print()

# Test 3: Simple calculation
df['duty_on_1000'] = df['duty_rate'] * 10
print("✓ Performed calculations:")
print(df[['hs_code', 'duty_rate', 'duty_on_1000']])
print()

print("="*60)
print("ALL TESTS PASSED! Your setup is working correctly.")
print("="*60)