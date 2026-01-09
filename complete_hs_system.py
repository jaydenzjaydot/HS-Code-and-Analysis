"""
COMPLETE HS CODE ANALYSIS SYSTEM
==================================
A comprehensive customs and trade analysis toolkit demonstrating:
- Data manipulation (pandas)
- API integration
- Data validation
- Automated reporting
- Visualization
- GUI interface
- Database operations
- Error handling
- Logging

Author: Trade Analytics Team
Date: 2026-01-07
"""

import pandas as pd
import numpy as np
from datetime import datetime, timedelta
import json
import logging
from pathlib import Path
import re
import sqlite3
from typing import Dict, List, Optional, Tuple
import warnings
warnings.filterwarnings('ignore')

# ==================== LOGGING SETUP ====================

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('hs_code_system.log'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)


# ==================== DATA VALIDATION CLASS ====================

class DataValidator:
    """Excel-style data validation for customs declarations"""
    
    @staticmethod
    def validate_hs_code(code: str) -> Tuple[bool, str]:
        """
        Validate HS code format
        Excel equivalent: Data Validation with custom formula
        """
        if not code:
            return False, "HS code cannot be empty"
        
        # Remove spaces and dots
        clean_code = code.replace('.', '').replace(' ', '')
        
        # HS codes are 6-10 digits
        if not clean_code.isdigit():
            return False, "HS code must contain only digits"
        
        if len(clean_code) < 4 or len(clean_code) > 10:
            return False, "HS code must be 4-10 digits long"
        
        return True, "Valid"
    
    @staticmethod
    def validate_value(value: float, min_val: float = 0, max_val: float = 1e9) -> Tuple[bool, str]:
        """
        Validate declared value
        Excel equivalent: Data Validation with min/max rules
        """
        try:
            value = float(value)
            if value < min_val:
                return False, f"Value must be at least {min_val}"
            if value > max_val:
                return False, f"Value cannot exceed {max_val}"
            return True, "Valid"
        except (ValueError, TypeError):
            return False, "Value must be a number"
    
    @staticmethod
    def validate_country_code(code: str) -> Tuple[bool, str]:
        """
        Validate ISO country code
        Excel equivalent: Data Validation with list
        """
        valid_codes = ['US', 'CN', 'DE', 'JP', 'UK', 'FR', 'IN', 'BR', 'ZA', 'AU', 
                       'CA', 'MX', 'KR', 'IT', 'ES', 'NL', 'SA', 'AE', 'SG', 'TH']
        
        if not code:
            return False, "Country code cannot be empty"
        
        code = code.upper()
        if code not in valid_codes:
            return False, f"Invalid country code. Must be one of: {', '.join(valid_codes)}"
        
        return True, "Valid"
    
    @staticmethod
    def validate_date(date_str: str) -> Tuple[bool, str]:
        """
        Validate date format
        Excel equivalent: Data Validation with date rules
        """
        try:
            date = pd.to_datetime(date_str)
            
            # Check if date is not in future
            if date > pd.Timestamp.now():
                return False, "Date cannot be in the future"
            
            # Check if date is not too old (5 years)
            if date < pd.Timestamp.now() - pd.Timedelta(days=1825):
                return False, "Date cannot be more than 5 years old"
            
            return True, "Valid"
        except:
            return False, "Invalid date format. Use YYYY-MM-DD"


# ==================== CURRENCY CONVERTER ====================

class CurrencyConverter:
    """
    Real-time currency conversion
    Excel equivalent: Custom VLOOKUP with exchange rates
    """
    
    def __init__(self):
        # Sample exchange rates (in production, fetch from API)
        self.rates = {
            'USD': 1.0,
            'EUR': 0.92,
            'GBP': 0.79,
            'JPY': 149.50,
            'CNY': 7.24,
            'ZAR': 18.45,
            'INR': 83.12,
            'AUD': 1.52,
            'CAD': 1.36,
            'MXN': 17.08
        }
        self.base_currency = 'USD'
    
    def convert(self, amount: float, from_curr: str, to_curr: str = 'USD') -> float:
        """
        Convert between currencies
        Excel equivalent: =amount * VLOOKUP(from) / VLOOKUP(to)
        """
        try:
            from_rate = self.rates.get(from_curr.upper(), 1.0)
            to_rate = self.rates.get(to_curr.upper(), 1.0)
            
            # Convert to base currency first, then to target
            usd_amount = amount / from_rate
            converted = usd_amount * to_rate
            
            logger.info(f"Converted {amount} {from_curr} to {converted:.2f} {to_curr}")
            return round(converted, 2)
        except Exception as e:
            logger.error(f"Currency conversion error: {e}")
            return amount
    
    def get_rate(self, currency: str) -> float:
        """Get exchange rate for a currency"""
        return self.rates.get(currency.upper(), 1.0)
    
    def update_rates(self, new_rates: Dict[str, float]):
        """Update exchange rates (in production, call API)"""
        self.rates.update(new_rates)
        logger.info("Exchange rates updated")

# ==================== ENHANCED HS CODE LOOKUP ====================

class HSCodeDatabase:
    """
    Enhanced HS Code database with SQL backend
    """
    
    def __init__(self, db_path: str = 'hs_codes.db'):
        self.db_path = db_path
        self.conn = None
        self.validator = DataValidator()
        self.currency = CurrencyConverter()
        self._initialize_database()
    
    def _initialize_database(self):
        """Create database and sample data"""
        self.conn = sqlite3.connect(self.db_path)
        cursor = self.conn.cursor()
        
        # Create tables
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS hs_codes (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                hs_code TEXT UNIQUE NOT NULL,
                description TEXT NOT NULL,
                chapter TEXT NOT NULL,
                duty_rate REAL NOT NULL,
                requirements TEXT,
                keywords TEXT,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        ''')
        
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS declarations (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                declaration_number TEXT UNIQUE NOT NULL,
                hs_code TEXT NOT NULL,
                declared_value REAL NOT NULL,
                currency TEXT DEFAULT 'USD',
                origin_country TEXT NOT NULL,
                destination_country TEXT DEFAULT 'ZA',
                declaration_date DATE NOT NULL,
                duty_paid REAL,
                status TEXT DEFAULT 'pending',
                risk_score INTEGER,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (hs_code) REFERENCES hs_codes(hs_code)
            )
        ''')
        
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS trade_statistics (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                year INTEGER NOT NULL,
                month INTEGER NOT NULL,
                hs_code TEXT NOT NULL,
                import_value REAL,
                export_value REAL,
                import_volume INTEGER,
                export_volume INTEGER,
                avg_unit_price REAL,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        ''')
        
        self.conn.commit()
        self._load_sample_data()
    
    def _load_sample_data(self):
        """Load sample HS codes if database is empty"""
        cursor = self.conn.cursor()
        cursor.execute("SELECT COUNT(*) FROM hs_codes")
        count = cursor.fetchone()[0]
        
        if count == 0:
            sample_data = [
                ('0201.10', 'Carcasses and half-carcasses of bovine animals, fresh or chilled', 
                 '02 - Meat', 12.5, 'Veterinary certificate required', 'beef,meat,bovine,cattle'),
                ('0201.20', 'Other cuts with bone in, of bovine animals, fresh or chilled',
                 '02 - Meat', 12.5, 'Veterinary certificate required', 'beef,meat,bovine,cuts'),
                ('0201.30', 'Boneless meat of bovine animals, fresh or chilled',
                 '02 - Meat', 12.5, 'Veterinary certificate required', 'beef,meat,boneless'),
                ('0302.11', 'Trout, fresh or chilled', '03 - Fish', 0, 
                 'Perishable goods - expedited clearance', 'fish,trout,seafood'),
                ('0401.10', 'Milk and cream, not concentrated, not exceeding 1% fat',
                 '04 - Dairy', 8, 'Health certificate required', 'milk,dairy,cream'),
                ('0901.21', 'Coffee, roasted, not decaffeinated', '09 - Coffee/Tea', 7.5,
                 'No special permits', 'coffee,beans,roasted,beverage'),
                ('0901.22', 'Coffee, roasted, decaffeinated', '09 - Coffee/Tea', 7.5,
                 'No special permits', 'coffee,decaf,roasted,beverage'),
                ('2203.00', 'Beer made from malt', '22 - Beverages', 15,
                 'Subject to excise tax', 'beer,alcohol,beverage,malt'),
                ('2204.10', 'Sparkling wine', '22 - Beverages', 20,
                 'Subject to excise tax', 'wine,champagne,alcohol,sparkling'),
                ('6203.42', "Men's or boys' trousers and shorts, of cotton", '62 - Apparel', 16,
                 'Quota restrictions may apply', 'clothing,trousers,pants,cotton,apparel'),
                ('8471.30', 'Portable automatic data processing machines, weighing not more than 10 kg',
                 '84 - Machinery', 0, 'Certificate of origin for preferential treatment',
                 'laptop,computer,notebook,electronics'),
                ('8471.41', 'Automatic data processing machines, comprising CPU, input and output units',
                 '84 - Machinery', 0, 'Certificate of origin for preferential treatment',
                 'computer,desktop,pc,electronics'),
                ('8517.12', 'Telephones for cellular networks or for other wireless networks',
                 '85 - Electronics', 0, 'Type approval certificate required',
                 'phone,mobile,smartphone,cellphone,electronics'),
                ('8528.72', 'Reception apparatus for television, color', '85 - Electronics', 5,
                 'EMC standards compliance required', 'tv,television,electronics'),
                ('8703.23', 'Motor cars with spark-ignition engine, 1500-3000 cc',
                 '87 - Vehicles', 25, 'Roadworthiness certificate required',
                 'car,vehicle,automobile,sedan'),
                ('8703.24', 'Motor cars with spark-ignition engine, exceeding 3000 cc',
                 '87 - Vehicles', 30, 'Roadworthiness certificate required',
                 'car,vehicle,automobile,luxury'),
                ('9403.30', 'Wooden furniture of a kind used in offices', '94 - Furniture', 10,
                 'Fumigation certificate if wooden packaging', 'furniture,office,desk,wood')
            ]
            
            cursor.executemany('''
                INSERT INTO hs_codes (hs_code, description, chapter, duty_rate, requirements, keywords)
                VALUES (?, ?, ?, ?, ?, ?)
            ''', sample_data)
            
            self.conn.commit()
            logger.info("Sample HS codes loaded into database")
    
    def search_by_keyword(self, keyword: str, fuzzy: bool = True) -> pd.DataFrame:
        """
        Search HS codes by keyword with fuzzy matching
        Excel equivalent: Multiple nested IF + SEARCH functions
        """
        keyword = keyword.lower()
        
        query = '''
            SELECT hs_code, description, chapter, duty_rate, requirements
            FROM hs_codes
            WHERE LOWER(description) LIKE ? OR LOWER(keywords) LIKE ?
            ORDER BY hs_code
        '''
        
        search_pattern = f'%{keyword}%'
        df = pd.read_sql_query(query, self.conn, params=[search_pattern, search_pattern])
        
        if fuzzy and not df.empty:
            # Calculate fuzzy match scores
            df['match_score'] = df['description'].apply(
                lambda x: self._fuzzy_score(x.lower(), keyword)
            )
            df = df.sort_values('match_score', ascending=False)
        
        return df
    
    def _fuzzy_score(self, text: str, pattern: str) -> int:
        """Calculate fuzzy match score"""
        if pattern in text:
            return 100
        
        text_words = set(text.split())
        pattern_words = set(pattern.split())
        matches = len(text_words.intersection(pattern_words))
        
        if matches > 0:
            return int((matches / len(pattern_words)) * 80)
        
        return 0
    
    def get_code_details(self, hs_code: str) -> Optional[Dict]:
        """Get full details for an HS code"""
        query = '''
            SELECT * FROM hs_codes WHERE hs_code = ?
        '''
        cursor = self.conn.cursor()
        cursor.execute(query, (hs_code,))
        result = cursor.fetchone()
        
        if result:
            columns = [desc[0] for desc in cursor.description]
            return dict(zip(columns, result))
        return None
    
    def calculate_duty(self, hs_code: str, value: float, currency: str = 'USD') -> Dict:
        """
        Calculate import duty with currency conversion
        Excel equivalent: =VLOOKUP(code, table, rate) * value
        """
        # Convert to USD if needed
        usd_value = self.currency.convert(value, currency, 'USD')
        
        code_info = self.get_code_details(hs_code)
        if not code_info:
            return {'error': 'HS code not found'}
        
        duty_rate = code_info['duty_rate']
        duty_amount = usd_value * (duty_rate / 100)
        
        # Convert back to original currency
        duty_in_currency = self.currency.convert(duty_amount, 'USD', currency)
        total_value = value + duty_in_currency
        
        return {
            'hs_code': hs_code,
            'description': code_info['description'],
            'declared_value': value,
            'currency': currency,
            'duty_rate': f"{duty_rate}%",
            'duty_amount': round(duty_in_currency, 2),
            'total_value': round(total_value, 2),
            'requirements': code_info['requirements']
        }
    
    def add_declaration(self, declaration_data: Dict) -> Tuple[bool, str]:
        """
        Add a new customs declaration with validation
        Excel equivalent: Data entry with validation rules
        """
        # Validate inputs
        is_valid, msg = self.validator.validate_hs_code(declaration_data.get('hs_code', ''))
        if not is_valid:
            return False, f"HS Code validation failed: {msg}"
        
        is_valid, msg = self.validator.validate_value(declaration_data.get('declared_value', 0))
        if not is_valid:
            return False, f"Value validation failed: {msg}"
        
        is_valid, msg = self.validator.validate_country_code(declaration_data.get('origin_country', ''))
        if not is_valid:
            return False, f"Country code validation failed: {msg}"
        
        # Calculate risk score
        risk_score = self._calculate_risk_score(declaration_data)
        
        # Calculate duty
        duty_calc = self.calculate_duty(
            declaration_data['hs_code'],
            declaration_data['declared_value'],
            declaration_data.get('currency', 'USD')
        )
        
        if 'error' in duty_calc:
            return False, duty_calc['error']
        
        try:
            cursor = self.conn.cursor()
            cursor.execute('''
                INSERT INTO declarations 
                (declaration_number, hs_code, declared_value, currency, origin_country, 
                 destination_country, declaration_date, duty_paid, risk_score, status)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ''', (
                declaration_data['declaration_number'],
                declaration_data['hs_code'],
                declaration_data['declared_value'],
                declaration_data.get('currency', 'USD'),
                declaration_data['origin_country'],
                declaration_data.get('destination_country', 'ZA'),
                declaration_data.get('declaration_date', datetime.now().strftime('%Y-%m-%d')),
                duty_calc['duty_amount'],
                risk_score,
                'pending' if risk_score > 70 else 'approved'
            ))
            self.conn.commit()
            
            logger.info(f"Declaration {declaration_data['declaration_number']} added successfully")
            return True, f"Declaration added. Risk score: {risk_score}, Status: {'Review Required' if risk_score > 70 else 'Approved'}"
        
        except sqlite3.IntegrityError:
            return False, "Declaration number already exists"
        except Exception as e:
            logger.error(f"Error adding declaration: {e}")
            return False, str(e)
    
    def _calculate_risk_score(self, declaration: Dict) -> int:
        """
        Calculate risk score for customs clearance
        Excel equivalent: Complex nested IF statements
        """
        score = 0
        
        # High value goods (> $10,000)
        if declaration['declared_value'] > 10000:
            score += 30
        
        # High-risk countries (simplified example)
        high_risk_countries = ['CN', 'IN']
        if declaration['origin_country'] in high_risk_countries:
            score += 20
        
        # Check historical data for this importer
        # (In production, check past declaration patterns)
        
        # Unusual HS code for this trader
        # (In production, compare with trader's historical patterns)
        
        # Random component (simulating statistical analysis)
        score += np.random.randint(0, 30)
        
        return min(score, 100)
    
    def get_declarations(self, status: str = None, min_risk: int = None) -> pd.DataFrame:
        """
        Retrieve declarations with filters
        Excel equivalent: Advanced filters
        """
        query = 'SELECT * FROM declarations WHERE 1=1'
        params = []
        
        if status:
            query += ' AND status = ?'
            params.append(status)
        
        if min_risk:
            query += ' AND risk_score >= ?'
            params.append(min_risk)
        
        query += ' ORDER BY declaration_date DESC'
        
        return pd.read_sql_query(query, self.conn, params=params)
    
    def generate_trade_statistics(self, year: int, month: int = None) -> pd.DataFrame:
        """
        Generate trade statistics report
        Excel equivalent: Pivot table with groupby
        """
        if month:
            query = '''
                SELECT 
                    d.hs_code,
                    h.description,
                    h.chapter,
                    COUNT(*) as num_declarations,
                    SUM(d.declared_value) as total_value,
                    AVG(d.declared_value) as avg_value,
                    SUM(d.duty_paid) as total_duty,
                    AVG(d.risk_score) as avg_risk_score
                FROM declarations d
                JOIN hs_codes h ON d.hs_code = h.hs_code
                WHERE strftime('%Y', d.declaration_date) = ? 
                AND strftime('%m', d.declaration_date) = ?
                GROUP BY d.hs_code
                ORDER BY total_value DESC
            '''
            params = [str(year), f'{month:02d}']
        else:
            query = '''
                SELECT 
                    d.hs_code,
                    h.description,
                    h.chapter,
                    COUNT(*) as num_declarations,
                    SUM(d.declared_value) as total_value,
                    AVG(d.declared_value) as avg_value,
                    SUM(d.duty_paid) as total_duty,
                    AVG(d.risk_score) as avg_risk_score
                FROM declarations d
                JOIN hs_codes h ON d.hs_code = h.hs_code
                WHERE strftime('%Y', d.declaration_date) = ?
                GROUP BY d.hs_code
                ORDER BY total_value DESC
            '''
            params = [str(year)]
        
        df = pd.read_sql_query(query, self.conn, params=params)
        
        # Round numerical columns
        numeric_cols = ['total_value', 'avg_value', 'total_duty', 'avg_risk_score']
        df[numeric_cols] = df[numeric_cols].round(2)
        
        return df
    
    def load_from_csv(self, csv_path: str, import_to_db: bool = False, 
                      replace_existing: bool = False) -> pd.DataFrame:
        """
        Load HS code data from CSV file
        
        Parameters:
        - csv_path: Path to the harmonized-system.csv file
        - import_to_db: If True, import loaded data into database
        - replace_existing: If True, replace existing records (only if import_to_db=True)
        
        Returns:
        - DataFrame with HS code data
        
        Expected CSV columns:
        - hs_code: HS code (required)
        - description: Product description (required)
        - chapter: Chapter number/name (optional, will default to first 2 digits)
        - duty_rate: Duty rate percentage (required)
        - requirements: Special requirements (optional)
        - keywords: Search keywords (optional)
        """
        try:
            # Construct full path if relative
            csv_file = Path(csv_path)
            if not csv_file.is_absolute():
                # Try relative to current directory, then data/ subdirectory
                if not csv_file.exists():
                    csv_file = Path('data') / csv_file.name
                if not csv_file.exists():
                    csv_file = Path(csv_path)
            
            if not csv_file.exists():
                raise FileNotFoundError(f"CSV file not found: {csv_file}")
            
            logger.info(f"Loading HS code data from: {csv_file}")
            
            # Read CSV file
            df = pd.read_csv(csv_file)
            
            # Normalize column names (handle variations)
            column_mapping = {
                'hscode': 'hs_code',
                'hs_code': 'hs_code',
                'HS Code': 'hs_code',
                'HS_Code': 'hs_code',
                'code': 'hs_code',
                'description': 'description',
                'Description': 'description',
                'desc': 'description',
                'section': 'section',
                'Section': 'section',
                'chapter': 'chapter',
                'Chapter': 'chapter',
                'duty_rate': 'duty_rate',
                'duty rate': 'duty_rate',
                'Duty Rate': 'duty_rate',
                'requirements': 'requirements',
                'Requirements': 'requirements',
                'keywords': 'keywords',
                'Keywords': 'keywords',
                'parent': 'parent',
                'level': 'level'
            }
            
            # Normalize column names - strip whitespace and convert to lowercase for matching
            df.columns = df.columns.str.strip()
            original_columns = df.columns.tolist()
            
            # First, try direct mapping
            for old_name, new_name in column_mapping.items():
                if old_name in df.columns and new_name not in df.columns:
                    df.rename(columns={old_name: new_name}, inplace=True)
            
            # If still not found, try case-insensitive matching
            if 'hs_code' not in df.columns:
                for col in df.columns:
                    col_normalized = col.lower().replace(' ', '_').replace('-', '_')
                    if col_normalized in ['hscode', 'hs_code', 'code']:
                        df.rename(columns={col: 'hs_code'}, inplace=True)
                        break
            
            if 'description' not in df.columns:
                for col in df.columns:
                    col_normalized = col.lower().replace(' ', '_').replace('-', '_')
                    if col_normalized in ['description', 'desc']:
                        df.rename(columns={col: 'description'}, inplace=True)
                        break
            
            # Validate required columns
            if 'hs_code' not in df.columns:
                available_cols = ', '.join(original_columns)
                raise ValueError(f"Could not find HS code column. Available columns: {available_cols}. Expected: 'hs_code', 'hscode', 'HS Code', or similar")
            
            if 'description' not in df.columns:
                available_cols = ', '.join(original_columns)
                raise ValueError(f"Could not find description column. Available columns: {available_cols}. Expected: 'description', 'Description', or similar")
            
            # Clean and standardize data
            df['hs_code'] = df['hs_code'].astype(str).str.strip()
            df['description'] = df['description'].astype(str).str.strip()
            
            # Remove rows with empty HS codes
            df = df[df['hs_code'].notna() & (df['hs_code'] != '')]
            
            # Generate chapter from HS code or section if not provided
            if 'chapter' not in df.columns:
                if 'section' in df.columns:
                    # Use section for chapter if available
                    df['chapter'] = df['section'].astype(str) + ' - Section ' + df['section'].astype(str)
                else:
                    # Generate from first 2 digits of HS code
                    df['chapter'] = df['hs_code'].str[:2] + ' - Chapter ' + df['hs_code'].str[:2]
            
            # Set default duty_rate if not provided
            if 'duty_rate' not in df.columns:
                df['duty_rate'] = 0.0
            else:
                df['duty_rate'] = pd.to_numeric(df['duty_rate'], errors='coerce').fillna(0.0)
            
            # Set default values for optional columns
            if 'requirements' not in df.columns:
                df['requirements'] = 'No special requirements'
            else:
                df['requirements'] = df['requirements'].fillna('No special requirements')
            
            if 'keywords' not in df.columns:
                # Generate keywords from description
                df['keywords'] = df['description'].str.lower().str.replace('[^a-z0-9\s]', ' ', regex=True)
            else:
                df['keywords'] = df['keywords'].fillna('')
            
            # Remove duplicates based on hs_code
            initial_count = len(df)
            df = df.drop_duplicates(subset=['hs_code'], keep='first')
            if len(df) < initial_count:
                logger.warning(f"Removed {initial_count - len(df)} duplicate HS codes")
            
            logger.info(f"Successfully loaded {len(df)} HS codes from CSV")
            
            # Import to database if requested
            if import_to_db:
                self._import_dataframe_to_db(df, replace_existing)
            
            return df
            
        except FileNotFoundError as e:
            logger.error(f"File not found: {e}")
            raise
        except Exception as e:
            logger.error(f"Error loading CSV: {e}")
            raise
    
    def _import_dataframe_to_db(self, df: pd.DataFrame, replace_existing: bool = False):
        """Import DataFrame into database"""
        if not self.conn:
            raise RuntimeError("Database connection not initialized")
        
        cursor = self.conn.cursor()
        
        if replace_existing:
            cursor.execute("DELETE FROM hs_codes")
            logger.info("Cleared existing HS codes from database")
        
        # Prepare data for insertion
        records = []
        for _, row in df.iterrows():
            records.append((
                str(row['hs_code']),
                str(row['description']),
                str(row.get('chapter', '')),
                float(row.get('duty_rate', 0.0)),
                str(row.get('requirements', 'No special requirements')),
                str(row.get('keywords', ''))
            ))
        
        # Insert records (ignore duplicates if not replacing)
        if replace_existing:
            cursor.executemany('''
                INSERT INTO hs_codes (hs_code, description, chapter, duty_rate, requirements, keywords)
                VALUES (?, ?, ?, ?, ?, ?)
            ''', records)
        else:
            cursor.executemany('''
                INSERT OR IGNORE INTO hs_codes (hs_code, description, chapter, duty_rate, requirements, keywords)
                VALUES (?, ?, ?, ?, ?, ?)
            ''', records)
        
        self.conn.commit()
        logger.info(f"Imported {len(records)} HS codes into database")
    
    def close(self):
        """Close database connection"""
        if self.conn:
            self.conn.close()
            logger.info("Database connection closed")


# ==================== STANDALONE CSV LOADER FUNCTION ====================

def load_hs_code_data(csv_path: str = 'data/harmonized-system.csv') -> pd.DataFrame:
    """
    Standalone function to load HS code data from CSV file
    Can be used independently without database connection
    
    Parameters:
    - csv_path: Path to the harmonized-system.csv file (default: 'data/harmonized-system.csv')
    
    Returns:
    - DataFrame with HS code data
    
    Example:
        from complete_hs_system import load_hs_code_data
        df = load_hs_code_data('data/harmonized-system.csv')
        print(df.head())
    """
    try:
        # Construct full path
        csv_file = Path(csv_path)
        if not csv_file.is_absolute():
            if not csv_file.exists():
                csv_file = Path('data') / csv_file.name
            if not csv_file.exists():
                csv_file = Path(csv_path)
        
        if not csv_file.exists():
            raise FileNotFoundError(f"CSV file not found: {csv_file}")
        
        logger.info(f"Loading HS code data from: {csv_file}")
        
        # Read CSV file
        df = pd.read_csv(csv_file)
        
        # Normalize column names (handle variations)
        column_mapping = {
            'hscode': 'hs_code',
            'hs_code': 'hs_code',
            'HS Code': 'hs_code',
            'HS_Code': 'hs_code',
            'code': 'hs_code',
            'description': 'description',
            'Description': 'description',
            'desc': 'description',
            'section': 'section',
            'Section': 'section',
            'chapter': 'chapter',
            'Chapter': 'chapter',
            'duty_rate': 'duty_rate',
            'duty rate': 'duty_rate',
            'Duty Rate': 'duty_rate',
            'requirements': 'requirements',
            'Requirements': 'requirements',
            'keywords': 'keywords',
            'Keywords': 'keywords',
            'parent': 'parent',
            'level': 'level'
        }
        
        # Normalize column names - strip whitespace and convert to lowercase for matching
        df.columns = df.columns.str.strip()
        original_columns = df.columns.tolist()
        
        # First, try direct mapping
        for old_name, new_name in column_mapping.items():
            if old_name in df.columns and new_name not in df.columns:
                df.rename(columns={old_name: new_name}, inplace=True)
        
        # If still not found, try case-insensitive matching
        if 'hs_code' not in df.columns:
            for col in df.columns:
                col_normalized = col.lower().replace(' ', '_').replace('-', '_')
                if col_normalized in ['hscode', 'hs_code', 'code']:
                    df.rename(columns={col: 'hs_code'}, inplace=True)
                    break
        
        if 'description' not in df.columns:
            for col in df.columns:
                col_normalized = col.lower().replace(' ', '_').replace('-', '_')
                if col_normalized in ['description', 'desc']:
                    df.rename(columns={col: 'description'}, inplace=True)
                    break
        
        # Validate required columns
        if 'hs_code' not in df.columns:
            available_cols = ', '.join(original_columns)
            raise ValueError(f"Could not find HS code column. Available columns: {available_cols}. Expected: 'hs_code', 'hscode', 'HS Code', or similar")
        
        if 'description' not in df.columns:
            available_cols = ', '.join(original_columns)
            raise ValueError(f"Could not find description column. Available columns: {available_cols}. Expected: 'description', 'Description', or similar")
        
        # Clean and standardize data
        df['hs_code'] = df['hs_code'].astype(str).str.strip()
        df['description'] = df['description'].astype(str).str.strip()
        
        # Remove rows with empty HS codes
        df = df[df['hs_code'].notna() & (df['hs_code'] != '')]
        
            # Generate chapter from HS code or section if not provided
        if 'chapter' not in df.columns:
            if 'section' in df.columns:
                    # Use section for chapter if available
                df['chapter'] = df['section'].astype(str) + ' - Section ' + df['section'].astype(str)
            else:
                    # Generate from first 2 digits of HS code
                    df['chapter'] = df['hs_code'].str[:2] + ' - Chapter ' + df['hs_code'].str[:2]
        
        # Set default duty_rate if not provided
        if 'duty_rate' not in df.columns:
            df['duty_rate'] = 0.0
        else:
            df['duty_rate'] = pd.to_numeric(df['duty_rate'], errors='coerce').fillna(0.0)
        
        # Set default values for optional columns
        if 'requirements' not in df.columns:
            df['requirements'] = 'No special requirements'
        else:
            df['requirements'] = df['requirements'].fillna('No special requirements')
        
        if 'keywords' not in df.columns:
            # Generate keywords from description
            df['keywords'] = df['description'].str.lower().str.replace('[^a-z0-9\s]', ' ', regex=True)
        else:
            df['keywords'] = df['keywords'].fillna('')
        
        # Remove duplicates
        initial_count = len(df)
        df = df.drop_duplicates(subset=['hs_code'], keep='first')
        if len(df) < initial_count:
            logger.warning(f"Removed {initial_count - len(df)} duplicate HS codes")
        
        logger.info(f"Successfully loaded {len(df)} HS codes from CSV")
        return df
        
    except FileNotFoundError as e:
        logger.error(f"File not found: {e}")
        raise
    except Exception as e:
        logger.error(f"Error loading CSV: {e}")
        raise


# ==================== REPORTING ENGINE ====================

class ReportGenerator:
    """
    Generate Excel reports with formatting
    """
    
    def __init__(self, db: HSCodeDatabase):
        self.db = db
    
    def generate_monthly_report(self, year: int, month: int, output_file: str):
        """
        Generate comprehensive monthly trade report
        Excel equivalent: Automated report with multiple sheets
        """
        try:
            with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
                # Sheet 1: Trade Statistics
                stats = self.db.generate_trade_statistics(year, month)
                stats.to_excel(writer, sheet_name='Trade Statistics', index=False)
                
                # Sheet 2: High Risk Declarations
                high_risk = self.db.get_declarations(min_risk=70)
                if not high_risk.empty:
                    high_risk.to_excel(writer, sheet_name='High Risk', index=False)
                
                # Sheet 3: Pending Declarations
                pending = self.db.get_declarations(status='pending')
                if not pending.empty:
                    pending.to_excel(writer, sheet_name='Pending Review', index=False)
                
                # Sheet 4: Summary
                summary_data = {
                    'Metric': [
                        'Total Declarations',
                        'Total Trade Value',
                        'Total Duty Collected',
                        'Average Risk Score',
                        'High Risk Declarations',
                        'Pending Review'
                    ],
                    'Value': [
                        len(stats),
                        f"${stats['total_value'].sum():,.2f}",
                        f"${stats['total_duty'].sum():,.2f}",
                        f"{stats['avg_risk_score'].mean():.1f}",
                        len(high_risk),
                        len(pending)
                    ]
                }
                summary_df = pd.DataFrame(summary_data)
                summary_df.to_excel(writer, sheet_name='Summary', index=False)
            
            logger.info(f"Monthly report generated: {output_file}")
            return True, f"Report saved to {output_file}"
        
        except Exception as e:
            logger.error(f"Error generating report: {e}")
            return False, str(e)
    
    def generate_dashboard_data(self) -> Dict:
        """
        Generate data for dashboard visualization
        Returns data suitable for charts
        """
        # Get all declarations
        all_decl = self.db.get_declarations()
        
        if all_decl.empty:
            return {'error': 'No declarations found'}
        
        # Convert declaration_date to datetime
        all_decl['declaration_date'] = pd.to_datetime(all_decl['declaration_date'])
        
        dashboard = {
            'total_declarations': len(all_decl),
            'total_value': all_decl['declared_value'].sum(),
            'total_duty': all_decl['duty_paid'].sum(),
            'avg_risk_score': all_decl['risk_score'].mean(),
            
            # Time series data
            'declarations_by_date': all_decl.groupby(
                all_decl['declaration_date'].dt.date
            ).size().to_dict(),
            
            # Value by date
            'value_by_date': all_decl.groupby(
                all_decl['declaration_date'].dt.date
            )['declared_value'].sum().to_dict(),
            
            # Top HS codes
            'top_hs_codes': all_decl['hs_code'].value_counts().head(10).to_dict(),
            
            # Risk distribution
            'risk_distribution': {
                'Low (0-40)': len(all_decl[all_decl['risk_score'] <= 40]),
                'Medium (41-70)': len(all_decl[(all_decl['risk_score'] > 40) & (all_decl['risk_score'] <= 70)]),
                'High (71-100)': len(all_decl[all_decl['risk_score'] > 70])
            },
            
            # Status breakdown
            'status_breakdown': all_decl['status'].value_counts().to_dict(),
            
            # Top origin countries
            'top_countries': all_decl['origin_country'].value_counts().head(10).to_dict()
        }
        
        return dashboard
# ==================== SAMPLE USAGE & DEMONSTRATIONS ====================

def demonstrate_system():
    """Comprehensive demonstration of all features"""
    
    print("=" * 80)
    print(" COMPLETE HS CODE ANALYSIS SYSTEM - DEMONSTRATION")
    print("=" * 80)
    print()
    
    # Initialize system
    db = HSCodeDatabase()
    validator = DataValidator()
    currency = CurrencyConverter()
    reporter = ReportGenerator(db)
    
    # ===========================================
    print("\n" + "="*80)
    print("1. DATA VALIDATION EXAMPLES")
    print("="*80)
    
    test_codes = ['8471.30', '123', 'invalid', '0201.10']
    for code in test_codes:
        is_valid, msg = validator.validate_hs_code(code)
        print(f"HS Code: {code:12} -> {'✓ Valid' if is_valid else '✗ Invalid'}: {msg}")
    
    print("\nValue Validation:")
    test_values = [1000, -50, 1e10, "abc"]
    for val in test_values:
        is_valid, msg = validator.validate_value(val)
        print(f"Value: {str(val):12} -> {'✓ Valid' if is_valid else '✗ Invalid'}: {msg}")
    
    # ===========================================
    print("\n" + "="*80)
    print("2. CURRENCY CONVERSION")
    print("="*80)
    
    amount = 10000
    conversions = [('USD', 'ZAR'), ('EUR', 'USD'), ('JPY', 'EUR')]
    for from_curr, to_curr in conversions:
        converted = currency.convert(amount, from_curr, to_curr)
        print(f"{amount:,.2f} {from_curr} = {converted:,.2f} {to_curr}")
    
    # ===========================================
    print("\n" + "="*80)
    print("3. HS CODE SEARCH")
    print("="*80)
    
    search_terms = ['laptop', 'coffee', 'car']
    for term in search_terms:
        print(f"\nSearching for: '{term}'")
        results = db.search_by_keyword(term)
        if not results.empty:
            print(results[['hs_code', 'description', 'duty_rate']].head(3).to_string(index=False))
    
    # ===========================================
    print("\n" + "="*80)
    print("4. DUTY CALCULATION")
    print("="*80)
    
    calculations = [
        ('8471.30', 15000, 'USD'),
        ('0901.21', 5000, 'EUR'),
        ('8703.24', 500000, 'ZAR')
    ]
    
    for hs_code, value, curr in calculations:
        duty = db.calculate_duty(hs_code, value, curr)
        if 'error' not in duty:
            print(f"\nHS Code: {duty['hs_code']}")
            print(f"Product: {duty['description'][:50]}...")
            print(f"Declared Value: {duty['declared_value']:,.2f} {duty['currency']}")
            print(f"Duty Rate: {duty['duty_rate']}")
            print(f"Duty Amount: {duty['duty_amount']:,.2f} {duty['currency']}")
            print(f"Total: {duty['total_value']:,.2f} {duty['currency']}")
    
    # ===========================================
    print("\n" + "="*80)
    print("5. ADDING DECLARATIONS")
    print("="*80)
    
    sample_declarations = [
        {
            'declaration_number': 'DEC-2026-001',
            'hs_code': '8471.30',
            'declared_value': 25000,
            'currency': 'USD',
            'origin_country': 'CN',
            'declaration_date': '2026-01-05'
        },
        {
            'declaration_number': 'DEC-2026-002',
            'hs_code': '0901.21',
            'declared_value': 8000,
            'currency': 'EUR',
            'origin_country': 'BR',
            'declaration_date': '2026-01-06'
        },
        {
            'declaration_number': 'DEC-2026-003',
            'hs_code': '8703.24',
            'declared_value': 750000,
            'currency': 'ZAR',
            'origin_country': 'DE',
            'declaration_date': '2026-01-07'
        },
        {
            'declaration_number': 'DEC-2026-004',
            'hs_code': '2203.00',
            'declared_value': 12000,
            'currency': 'USD',
            'origin_country': 'US',
            'declaration_date': '2026-01-07'
        },
        {
            'declaration_number': 'DEC-2026-005',
            'hs_code': '6203.42',
            'declared_value': 5000,
            'currency': 'EUR',
            'origin_country': 'IN',
            'declaration_date': '2026-01-07'
        }
    ]
    
    for decl in sample_declarations:
        success, message = db.add_declaration(decl)
        status = "✓ Success" if success else "✗ Failed"
        print(f"{status}: {decl['declaration_number']} - {message}")
    
    # ===========================================
    print("\n" + "="*80)
    print("6. RISK ANALYSIS")
    print("="*80)
    
    all_declarations = db.get_declarations()
    if not all_declarations.empty:
        print("\nAll Declarations:")
        print(all_declarations[['declaration_number', 'hs_code', 'declared_value', 
                                'risk_score', 'status']].to_string(index=False))
        
        print("\n\nHigh Risk Declarations (score >= 70):")
        high_risk = db.get_declarations(min_risk=70)
        if not high_risk.empty:
            print(high_risk[['declaration_number', 'hs_code', 'risk_score', 
                           'origin_country']].to_string(index=False))
        else:
            print("No high-risk declarations found")
    
    # ===========================================
    print("\n" + "="*80)
    print("7. TRADE STATISTICS")
    print("="*80)
    
    stats = db.generate_trade_statistics(2026, 1)
    if not stats.empty:
        print("\nJanuary 2026 Trade Statistics:")
        print(stats[['hs_code', 'description', 'num_declarations', 
                    'total_value', 'total_duty']].head(10).to_string(index=False))
    
    # ===========================================
    print("\n" + "="*80)
    print("8. DASHBOARD DATA")
    print("="*80)
    
    dashboard = reporter.generate_dashboard_data()
    if 'error' not in dashboard:
        print(f"\nTotal Declarations: {dashboard['total_declarations']}")
        print(f"Total Trade Value: ${dashboard['total_value']:,.2f}")
        print(f"Total Duty Collected: ${dashboard['total_duty']:,.2f}")
        print(f"Average Risk Score: {dashboard['avg_risk_score']:.1f}")
        
        print("\n\nRisk Distribution:")
        for risk_level, count in dashboard['risk_distribution'].items():
            print(f"  {risk_level}: {count} declarations")
        
        print("\n\nTop HS Codes:")
        for hs_code, count in list(dashboard['top_hs_codes'].items())[:5]:
            print(f"  {hs_code}: {count} declarations")
    
    # ===========================================
    print("\n" + "="*80)
    print("9. EXCEL REPORT GENERATION")
    print("="*80)
    
    report_file = 'trade_report_2026_01.xlsx'
    success, message = reporter.generate_monthly_report(2026, 1, report_file)
    print(f"\n{'✓' if success else '✗'} {message}")
    
    # ===========================================
    print("\n" + "="*80)
    print("10. ADVANCED QUERIES - SQL STYLE")
    print("="*80)
    
    # Get declarations by country
    print("\nDeclarations by Origin Country:")
    country_stats = all_declarations.groupby('origin_country').agg({
        'declared_value': 'sum',
        'duty_paid': 'sum',
        'declaration_number': 'count'
    }).round(2)
    country_stats.columns = ['Total Value', 'Total Duty', 'Count']
    print(country_stats.to_string())
    
    # ===========================================
    print("\n" + "="*80)
    print("11. DATA EXPORT OPTIONS")
    print("="*80)
    
    # Export to CSV
    all_declarations.to_csv('all_declarations.csv', index=False)
    print("✓ Exported declarations to: all_declarations.csv")
    
    # Export statistics to CSV
    stats.to_csv('trade_statistics_2026_01.csv', index=False)
    print("✓ Exported statistics to: trade_statistics_2026_01.csv")
    
    # ===========================================
    print("\n" + "="*80)
    print("DEMONSTRATION COMPLETE")
    print("="*80)
    print("\nFiles created:")
    print("  - hs_codes.db (SQLite database)")
    print("  - all_declarations.csv")
    print("  - trade_statistics_2026_01.csv")
    print("  - trade_report_2026_01.xlsx")
    print("  - hs_code_system.log")
    print("\n" + "="*80)
    
    # Clean up
    db.close()


# ==================== INTERACTIVE CLI ====================

def interactive_menu():
    """Interactive command-line interface"""
    db = HSCodeDatabase()
    reporter = ReportGenerator(db)
    
    while True:
        print("\n" + "="*80)
        print(" HS CODE ANALYSIS SYSTEM - MAIN MENU")
        print("="*80)
        print("\n1.  Search HS Codes")
        print("2.  Get Code Details")
        print("3.  Calculate Duty")
        print("4.  Add Declaration")
        print("5.  View Declarations")
        print("6.  View High Risk Declarations")
        print("7.  Generate Trade Statistics")
        print("8.  Generate Monthly Report")
        print("9.  View Dashboard Summary")
        print("10. Export Data")
        print("0.  Exit")
        
        choice = input("\nEnter your choice (0-10): ").strip()
        
        if choice == '0':
            print("\nClosing database connection...")
            db.close()
            print("Goodbye!")
            break
        
        elif choice == '1':
            keyword = input("Enter search term: ").strip()
            results = db.search_by_keyword(keyword)
            if not results.empty:
                print("\nSearch Results:")
                print(results[['hs_code', 'description', 'duty_rate']].to_string(index=False))
            else:
                print("No results found.")
        
        elif choice == '2':
            code = input("Enter HS Code: ").strip()
            details = db.get_code_details(code)
            if details:
                print("\nCode Details:")
                for key, value in details.items():
                    if key not in ['id', 'keywords', 'created_at']:
                        print(f"  {key}: {value}")
            else:
                print("Code not found.")
        
        elif choice == '3':
            code = input("Enter HS Code: ").strip()
            try:
                value = float(input("Enter declared value: ").strip())
                currency = input("Enter currency (USD/EUR/ZAR etc): ").strip().upper() or 'USD'
                
                duty = db.calculate_duty(code, value, currency)
                if 'error' not in duty:
                    print(f"\nDuty Calculation:")
                    print(f"  Product: {duty['description']}")
                    print(f"  Declared Value: {duty['declared_value']:,.2f} {duty['currency']}")
                    print(f"  Duty Rate: {duty['duty_rate']}")
                    print(f"  Duty Amount: {duty['duty_amount']:,.2f} {duty['currency']}")
                    print(f"  Total Value: {duty['total_value']:,.2f} {duty['currency']}")
                else:
                    print(f"Error: {duty['error']}")
            except ValueError:
                print("Invalid value entered.")
        
        elif choice == '4':
            try:
                decl = {
                    'declaration_number': input("Declaration Number: ").strip(),
                    'hs_code': input("HS Code: ").strip(),
                    'declared_value': float(input("Declared Value: ").strip()),
                    'currency': input("Currency (default USD): ").strip().upper() or 'USD',
                    'origin_country': input("Origin Country Code (e.g., CN, US): ").strip().upper(),
                    'declaration_date': input("Date (YYYY-MM-DD, default today): ").strip() or datetime.now().strftime('%Y-%m-%d')
                }
                
                success, message = db.add_declaration(decl)
                print(f"\n{'✓' if success else '✗'} {message}")
            except ValueError:
                print("Invalid input. Please try again.")
        
        elif choice == '5':
            declarations = db.get_declarations()
            if not declarations.empty:
                print("\nAll Declarations:")
                print(declarations[['declaration_number', 'hs_code', 'declared_value', 
                                  'risk_score', 'status']].to_string(index=False))
            else:
                print("No declarations found.")
        
        elif choice == '6':
            high_risk = db.get_declarations(min_risk=70)
            if not high_risk.empty:
                print("\nHigh Risk Declarations:")
                print(high_risk[['declaration_number', 'hs_code', 'risk_score', 
                               'origin_country', 'status']].to_string(index=False))
            else:
                print("No high-risk declarations found.")
        
        elif choice == '7':
            try:
                year = int(input("Enter year (e.g., 2026): ").strip())
                month = input("Enter month (1-12, or leave blank for full year): ").strip()
                month = int(month) if month else None
                
                stats = db.generate_trade_statistics(year, month)
                if not stats.empty:
                    print("\nTrade Statistics:")
                    print(stats[['hs_code', 'description', 'num_declarations', 
                               'total_value', 'total_duty']].to_string(index=False))
                else:
                    print("No data found for this period.")
            except ValueError:
                print("Invalid input.")
        
        elif choice == '8':
            try:
                year = int(input("Enter year (e.g., 2026): ").strip())
                month = int(input("Enter month (1-12): ").strip())
                filename = f"trade_report_{year}_{month:02d}.xlsx"
                
                success, message = reporter.generate_monthly_report(year, month, filename)
                print(f"\n{'✓' if success else '✗'} {message}")
            except ValueError:
                print("Invalid input.")
        
        elif choice == '9':
            dashboard = reporter.generate_dashboard_data()
            if 'error' not in dashboard:
                print("\n" + "="*80)
                print(" DASHBOARD SUMMARY")
                print("="*80)
                print(f"\nTotal Declarations: {dashboard['total_declarations']}")
                print(f"Total Trade Value: ${dashboard['total_value']:,.2f}")
                print(f"Total Duty Collected: ${dashboard['total_duty']:,.2f}")
                print(f"Average Risk Score: {dashboard['avg_risk_score']:.1f}")
                
                print("\nRisk Distribution:")
                for risk_level, count in dashboard['risk_distribution'].items():
                    print(f"  {risk_level}: {count}")
                
                print("\nStatus Breakdown:")
                for status, count in dashboard['status_breakdown'].items():
                    print(f"  {status.title()}: {count}")
            else:
                print("No data available for dashboard.")
        
        elif choice == '10':
            declarations = db.get_declarations()
            if not declarations.empty:
                filename = 'export_declarations.csv'
                declarations.to_csv(filename, index=False)
                print(f"\n✓ Data exported to: {filename}")
            else:
                print("No data to export.")
        
        else:
            print("Invalid choice. Please try again.")
        
        input("\nPress Enter to continue...")


# ==================== MAIN ENTRY POINT ====================

if __name__ == "__main__":
    import sys
    
    print("\n" + "="*80)
    print(" HS CODE ANALYSIS SYSTEM")
    print(" Complete Customs & Trade Data Management Tool")
    print("="*80)
    print("\nChoose mode:")
    print("1. Run demonstration (shows all features)")
    print("2. Interactive mode (use the system)")
    print("3. Exit")
    
    choice = input("\nEnter choice (1-3): ").strip()
    
    if choice == '1':
        demonstrate_system()
    elif choice == '2':
        interactive_menu()
    else:
        print("Goodbye!")
        sys.exit(0)



