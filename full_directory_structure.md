hs_code_project/
│
├── 📄 pyproject.toml              # Modern Python project config (UV/pip)
├── 📄 requirements.txt            # Dependencies list
├── 📄 README.md                   # Main documentation
├── 📄 UV_SETUP_GUIDE.md          # UV installation & usage guide
│
├── 🔧 setup.sh                    # Quick setup script (Mac/Linux)
├── 🔧 setup.bat                   # Quick setup script (Windows)
│
├── 📝 .gitignore                  # Git ignore file
├── 📝 LICENSE                     # Your license file
│
├── 🐍 complete_hs_system.py      # Main system (database, validation, calculations)
├── 🐍 gui_interface.py           # Desktop GUI application
├── 🐍 advanced_analytics.py      # Analytics & visualization suite
│
├── 📂 data/                       # Data files directory
│   ├── hs_codes.csv              # HS code database (your data)
│   ├── declarations.csv          # Import/export declarations
│   ├── exchange_rates.csv        # Currency exchange rates
│   └── sample_data.csv           # Sample data for testing
│
├── 📂 output/                     # Generated output directory
│   ├── reports/                  # Excel reports
│   │   ├── trade_report_2026_01.xlsx
│   │   └── monthly_summary.xlsx
│   ├── charts/                   # Visualization outputs
│   │   ├── time_series.png
│   │   ├── country_analysis.png
│   │   └── risk_distribution.png
│   └── exports/                  # CSV exports
│       ├── declarations_export.csv
│       └── statistics_export.csv
│
├── 📂 config/                     # Configuration files (optional)
│   ├── settings.json             # Application settings
│   └── database_config.json      # Database configuration
│
├── 📂 logs/                       # Log files
│   └── hs_code_system.log        # System logs
│
├── 📂 tests/                      # Unit tests (optional)
│   ├── __init__.py
│   ├── test_validation.py
│   ├── test_calculations.py
│   └── test_database.py
│
├── 📂 docs/                       # Additional documentation (optional)
│   ├── API_REFERENCE.md
│   ├── USER_GUIDE.md
│   └── EXAMPLES.md
│
├── 📂 scripts/                    # Utility scripts (optional)
│   ├── import_data.py            # Import data from various sources
│   ├── export_reports.py        # Batch report generation
│   └── backup_database.py       # Database backup utility
│
├── 🗄️ hs_codes.db                # SQLite database (auto-generated)
│
└── 📂 .venv/                      # Virtual environment (auto-generated)
    ├── bin/  (or Scripts/ on Windows)
    ├── lib/
    └── ...