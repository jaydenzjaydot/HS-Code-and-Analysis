"""
ADVANCED ANALYTICS & VISUALIZATION
===================================
Advanced data analysis techniques for trade data
Includes: Time series, forecasting, clustering, visualization
"""

import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns
from datetime import datetime, timedelta
from pathlib import Path
import warnings
warnings.filterwarnings('ignore')

# Import CSV loader function from main system
# Uncomment when running with main system:
# from complete_hs_system import load_hs_code_data

# Set style
sns.set_style("whitegrid")
plt.rcParams['figure.figsize'] = (12, 6)


class TradeAnalytics:
    """
    Advanced analytics for trade data
    Excel equivalent: Complex pivot tables, charts, trendlines
    """
    
    def __init__(self, declarations_df):
        """Initialize with declarations dataframe"""
        self.df = declarations_df.copy()
        
        # Ensure date column is datetime
        if 'declaration_date' in self.df.columns:
            self.df['declaration_date'] = pd.to_datetime(self.df['declaration_date'])
            
            # Extract time components (like Excel's YEAR, MONTH, DAY functions)
            self.df['year'] = self.df['declaration_date'].dt.year
            self.df['month'] = self.df['declaration_date'].dt.month
            self.df['quarter'] = self.df['declaration_date'].dt.quarter
            self.df['day_of_week'] = self.df['declaration_date'].dt.day_name()
            self.df['week_of_year'] = self.df['declaration_date'].dt.isocalendar().week
    
    def time_series_analysis(self, metric='declared_value', period='D'):
        """
        Time series analysis
        Excel equivalent: Line charts with date axis
        
        Parameters:
        - metric: column to analyze ('declared_value', 'duty_paid')
        - period: 'D' (daily), 'W' (weekly), 'M' (monthly)
        """
        if 'declaration_date' not in self.df.columns:
            print("Error: No date column found")
            return None
        
        # Resample by period (like Excel's groupby with date ranges)
        resampled = self.df.set_index('declaration_date')[metric].resample(period)
        
        ts_data = pd.DataFrame({
            'total': resampled.sum(),
            'count': resampled.count(),
            'average': resampled.mean()
        })
        
        # Calculate moving averages (like Excel's AVERAGE with dynamic ranges)
        ts_data['ma_7'] = ts_data['total'].rolling(window=7, min_periods=1).mean()
        ts_data['ma_30'] = ts_data['total'].rolling(window=30, min_periods=1).mean()
        
        return ts_data
    
    def plot_time_series(self, metric='declared_value', period='D', save_path=None):
        """
        Visualize time series data
        Excel equivalent: Insert > Chart > Line Chart
        """
        ts_data = self.time_series_analysis(metric, period)
        
        if ts_data is None or ts_data.empty:
            print("No data to plot")
            return
        
        fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(14, 10))
        
        # Plot 1: Total value over time with moving averages
        ax1.plot(ts_data.index, ts_data['total'], label='Daily Total', 
                alpha=0.6, linewidth=1)
        ax1.plot(ts_data.index, ts_data['ma_7'], label='7-Day MA', 
                linewidth=2, color='orange')
        ax1.plot(ts_data.index, ts_data['ma_30'], label='30-Day MA', 
                linewidth=2, color='red')
        
        ax1.set_title(f'{metric.replace("_", " ").title()} Over Time', 
                     fontsize=14, fontweight='bold')
        ax1.set_xlabel('Date')
        ax1.set_ylabel(metric.replace('_', ' ').title())
        ax1.legend()
        ax1.grid(True, alpha=0.3)
        
        # Plot 2: Number of declarations
        ax2.bar(ts_data.index, ts_data['count'], alpha=0.6, color='steelblue')
        ax2.set_title('Number of Declarations', fontsize=14, fontweight='bold')
        ax2.set_xlabel('Date')
        ax2.set_ylabel('Count')
        ax2.grid(True, alpha=0.3)
        
        plt.tight_layout()
        
        if save_path:
            plt.savefig(save_path, dpi=300, bbox_inches='tight')
            print(f"Chart saved to {save_path}")
        else:
            plt.show()
    
    def monthly_comparison(self, metric='declared_value'):
        """
        Compare metrics across months
        Excel equivalent: Pivot table with months in columns
        """
        if 'month' not in self.df.columns:
            return None
        
        # Group by year and month
        monthly = self.df.groupby(['year', 'month']).agg({
            metric: ['sum', 'mean', 'count'],
            'risk_score': 'mean'
        }).round(2)
        
        return monthly
    
    def plot_monthly_comparison(self, save_path=None):
        """
        Visualize monthly comparison
        Excel equivalent: Column chart with months
        """
        monthly = self.monthly_comparison()
        
        if monthly is None or monthly.empty:
            print("No data to plot")
            return
        
        fig, axes = plt.subplots(2, 2, figsize=(15, 10))
        
        # Total value by month
        monthly[('declared_value', 'sum')].plot(kind='bar', ax=axes[0, 0], 
                                                color='steelblue')
        axes[0, 0].set_title('Total Declared Value by Month', fontweight='bold')
        axes[0, 0].set_ylabel('Total Value')
        axes[0, 0].tick_params(axis='x', rotation=45)
        
        # Average value by month
        monthly[('declared_value', 'mean')].plot(kind='bar', ax=axes[0, 1], 
                                                 color='coral')
        axes[0, 1].set_title('Average Declared Value by Month', fontweight='bold')
        axes[0, 1].set_ylabel('Average Value')
        axes[0, 1].tick_params(axis='x', rotation=45)
        
        # Number of declarations by month
        monthly[('declared_value', 'count')].plot(kind='bar', ax=axes[1, 0], 
                                                  color='green')
        axes[1, 0].set_title('Number of Declarations by Month', fontweight='bold')
        axes[1, 0].set_ylabel('Count')
        axes[1, 0].tick_params(axis='x', rotation=45)
        
        # Average risk score by month
        monthly[('risk_score', 'mean')].plot(kind='line', ax=axes[1, 1], 
                                            marker='o', color='red')
        axes[1, 1].set_title('Average Risk Score by Month', fontweight='bold')
        axes[1, 1].set_ylabel('Risk Score')
        axes[1, 1].tick_params(axis='x', rotation=45)
        
        plt.tight_layout()
        
        if save_path:
            plt.savefig(save_path, dpi=300, bbox_inches='tight')
            print(f"Chart saved to {save_path}")
        else:
            plt.show()
    
    def top_hs_codes_analysis(self, top_n=10):
        """
        Analyze top HS codes by value and volume
        Excel equivalent: Pivot table with top N filter
        """
        # Group by HS code
        hs_analysis = self.df.groupby('hs_code').agg({
            'declared_value': ['sum', 'mean', 'count'],
            'duty_paid': 'sum',
            'risk_score': 'mean'
        }).round(2)
        
        # Get top N by total value
        hs_analysis = hs_analysis.sort_values(('declared_value', 'sum'), 
                                              ascending=False).head(top_n)
        
        return hs_analysis
    
    def plot_top_hs_codes(self, top_n=10, save_path=None):
        """
        Visualize top HS codes
        Excel equivalent: Bar chart of top values
        """
        top_codes = self.top_hs_codes_analysis(top_n)
        
        fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(15, 6))
        
        # Plot 1: Top codes by value
        top_codes[('declared_value', 'sum')].plot(kind='barh', ax=ax1, color='steelblue')
        ax1.set_title(f'Top {top_n} HS Codes by Total Value', fontweight='bold')
        ax1.set_xlabel('Total Declared Value')
        ax1.set_ylabel('HS Code')
        
        # Plot 2: Top codes by frequency
        top_codes[('declared_value', 'count')].plot(kind='barh', ax=ax2, color='coral')
        ax2.set_title(f'Top {top_n} HS Codes by Frequency', fontweight='bold')
        ax2.set_xlabel('Number of Declarations')
        ax2.set_ylabel('HS Code')
        
        plt.tight_layout()
        
        if save_path:
            plt.savefig(save_path, dpi=300, bbox_inches='tight')
            print(f"Chart saved to {save_path}")
        else:
            plt.show()
    
    def country_analysis(self):
        """
        Analyze trade by country
        Excel equivalent: Pivot table with country breakdown
        """
        if 'origin_country' not in self.df.columns:
            return None
        
        country_stats = self.df.groupby('origin_country').agg({
            'declared_value': ['sum', 'mean', 'count'],
            'duty_paid': 'sum',
            'risk_score': 'mean'
        }).round(2)
        
        country_stats = country_stats.sort_values(('declared_value', 'sum'), 
                                                  ascending=False)
        
        return country_stats
    
    def plot_country_analysis(self, save_path=None):
        """
        Visualize country analysis
        Excel equivalent: Pie chart and bar chart
        """
        country_stats = self.country_analysis()
        
        if country_stats is None or country_stats.empty:
            print("No country data to plot")
            return
        
        fig, ((ax1, ax2), (ax3, ax4)) = plt.subplots(2, 2, figsize=(15, 12))
        
        # Pie chart: Distribution by value
        top_countries_value = country_stats[('declared_value', 'sum')].head(10)
        ax1.pie(top_countries_value, labels=top_countries_value.index, autopct='%1.1f%%')
        ax1.set_title('Trade Value Distribution by Country', fontweight='bold')
        
        # Bar chart: Top countries by value
        country_stats[('declared_value', 'sum')].head(10).plot(kind='barh', 
                                                               ax=ax2, color='steelblue')
        ax2.set_title('Top 10 Countries by Trade Value', fontweight='bold')
        ax2.set_xlabel('Total Value')
        
        # Bar chart: Number of declarations by country
        country_stats[('declared_value', 'count')].head(10).plot(kind='barh', 
                                                                 ax=ax3, color='coral')
        ax3.set_title('Top 10 Countries by Number of Declarations', fontweight='bold')
        ax3.set_xlabel('Count')
        
        # Scatter: Risk score vs value
        ax4.scatter(country_stats[('declared_value', 'sum')], 
                   country_stats[('risk_score', 'mean')], 
                   s=country_stats[('declared_value', 'count')]*20, 
                   alpha=0.6, color='green')
        ax4.set_xlabel('Total Trade Value')
        ax4.set_ylabel('Average Risk Score')
        ax4.set_title('Risk Score vs Trade Value by Country', fontweight='bold')
        ax4.grid(True, alpha=0.3)
        
        # Add country labels for top countries
        for idx in country_stats.head(5).index:
            ax4.annotate(idx, 
                        (country_stats.loc[idx, ('declared_value', 'sum')],
                         country_stats.loc[idx, ('risk_score', 'mean')]),
                        fontsize=9)
        
        plt.tight_layout()
        
        if save_path:
            plt.savefig(save_path, dpi=300, bbox_inches='tight')
            print(f"Chart saved to {save_path}")
        else:
            plt.show()
    
    def risk_analysis(self):
        """
        Analyze risk distribution
        Excel equivalent: COUNTIFS with risk ranges
        """
        # Create risk categories
        self.df['risk_category'] = pd.cut(
            self.df['risk_score'],
            bins=[0, 40, 70, 100],
            labels=['Low', 'Medium', 'High']
        )
        
        risk_summary = self.df.groupby('risk_category').agg({
            'declaration_number': 'count',
            'declared_value': ['sum', 'mean'],
            'duty_paid': 'sum'
        }).round(2)
        
        return risk_summary
    
    def plot_risk_distribution(self, save_path=None):
        """
        Visualize risk distribution
        Excel equivalent: Histogram and pie chart
        """
        fig, ((ax1, ax2), (ax3, ax4)) = plt.subplots(2, 2, figsize=(15, 12))
        
        # Histogram of risk scores
        self.df['risk_score'].hist(bins=20, ax=ax1, color='steelblue', edgecolor='black')
        ax1.set_title('Risk Score Distribution', fontweight='bold')
        ax1.set_xlabel('Risk Score')
        ax1.set_ylabel('Frequency')
        ax1.axvline(70, color='red', linestyle='--', label='High Risk Threshold')
        ax1.legend()
        
        # Pie chart: Risk categories
        risk_counts = self.df['risk_category'].value_counts()
        colors = ['green', 'orange', 'red']
        ax2.pie(risk_counts, labels=risk_counts.index, autopct='%1.1f%%', 
               colors=colors)
        ax2.set_title('Risk Category Distribution', fontweight='bold')
        
        # Box plot: Risk score by status
        if 'status' in self.df.columns:
            self.df.boxplot(column='risk_score', by='status', ax=ax3)
            ax3.set_title('Risk Score by Status', fontweight='bold')
            ax3.set_xlabel('Status')
            ax3.set_ylabel('Risk Score')
            plt.sca(ax3)
            plt.xticks(rotation=45)
        
        # Scatter: Risk score vs declared value
        scatter = ax4.scatter(self.df['declared_value'], self.df['risk_score'],
                             c=self.df['risk_score'], cmap='RdYlGn_r',
                             alpha=0.6, s=50)
        ax4.set_xlabel('Declared Value')
        ax4.set_ylabel('Risk Score')
        ax4.set_title('Risk Score vs Declared Value', fontweight='bold')
        ax4.axhline(70, color='red', linestyle='--', alpha=0.5)
        ax4.grid(True, alpha=0.3)
        plt.colorbar(scatter, ax=ax4, label='Risk Score')
        
        plt.tight_layout()
        
        if save_path:
            plt.savefig(save_path, dpi=300, bbox_inches='tight')
            print(f"Chart saved to {save_path}")
        else:
            plt.show()
    
    def correlation_analysis(self):
        """
        Correlation analysis between numerical variables
        Excel equivalent: CORREL function for multiple pairs
        """
        # Select numerical columns
        numerical_cols = ['declared_value', 'duty_paid', 'risk_score']
        
        # Calculate correlation matrix
        corr_matrix = self.df[numerical_cols].corr()
        
        return corr_matrix
    
    def plot_correlation_matrix(self, save_path=None):
        """
        Visualize correlation matrix
        Excel equivalent: Conditional formatting heatmap
        """
        corr_matrix = self.correlation_analysis()
        
        plt.figure(figsize=(10, 8))
        sns.heatmap(corr_matrix, annot=True, fmt='.2f', cmap='coolwarm',
                   center=0, square=True, linewidths=1)
        plt.title('Correlation Matrix', fontsize=14, fontweight='bold')
        
        if save_path:
            plt.savefig(save_path, dpi=300, bbox_inches='tight')
            print(f"Chart saved to {save_path}")
        else:
            plt.show()
    
    def seasonal_analysis(self):
        """
        Analyze seasonal patterns
        Excel equivalent: Pivot table with months in rows
        """
        if 'month' not in self.df.columns:
            return None
        
        seasonal = self.df.groupby('month').agg({
            'declared_value': ['sum', 'mean', 'count'],
            'risk_score': 'mean'
        }).round(2)
        
        # Add month names
        month_names = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun',
                      'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']
        seasonal.index = [month_names[i-1] for i in seasonal.index]
        
        return seasonal
    
    def growth_rate_analysis(self, period='M'):
        """
        Calculate period-over-period growth rates
        Excel equivalent: (Current - Previous) / Previous * 100
        """
        ts_data = self.time_series_analysis(period=period)
        
        if ts_data is None:
            return None
        
        # Calculate growth rates
        ts_data['growth_rate'] = ts_data['total'].pct_change() * 100
        ts_data['growth_rate_ma'] = ts_data['growth_rate'].rolling(window=3).mean()
        
        return ts_data[['total', 'growth_rate', 'growth_rate_ma']]
    
    def generate_comprehensive_report(self, output_dir='analytics_output'):
        """
        Generate all charts and save to directory
        Excel equivalent: Multiple chart sheets in workbook
        """
        import os
        
        # Create output directory
        os.makedirs(output_dir, exist_ok=True)
        
        print("Generating comprehensive analytics report...")
        print("=" * 60)
        
        # Time series
        print("1. Generating time series charts...")
        self.plot_time_series(save_path=f'{output_dir}/01_time_series.png')
        plt.close()
        
        # Monthly comparison
        print("2. Generating monthly comparison...")
        self.plot_monthly_comparison(save_path=f'{output_dir}/02_monthly_comparison.png')
        plt.close()
        
        # Top HS codes
        print("3. Generating top HS codes analysis...")
        self.plot_top_hs_codes(save_path=f'{output_dir}/03_top_hs_codes.png')
        plt.close()
        
        # Country analysis
        print("4. Generating country analysis...")
        self.plot_country_analysis(save_path=f'{output_dir}/04_country_analysis.png')
        plt.close()
        
        # Risk distribution
        print("5. Generating risk distribution...")
        self.plot_risk_distribution(save_path=f'{output_dir}/05_risk_distribution.png')
        plt.close()
        
        # Correlation matrix
        print("6. Generating correlation matrix...")
        self.plot_correlation_matrix(save_path=f'{output_dir}/06_correlation_matrix.png')
        plt.close()
        
        print("=" * 60)
        print(f"✓ All charts saved to {output_dir}/")
        print("=" * 60)


# ==================== HS CODE DATA ANALYTICS ====================

def analyze_hs_code_data(csv_path: str = 'data/harmonized-system.csv'):
    """
    Load and analyze HS code data from CSV file
    
    Parameters:
    - csv_path: Path to harmonized-system.csv file
    
    Example:
        from advanced_analytics import analyze_hs_code_data
        analyze_hs_code_data('data/harmonized-system.csv')
    """
    try:
        print("=" * 80)
        print(" HS CODE DATA ANALYSIS")
        print("=" * 80)
        print()
        
        # Load HS code data
        # Option 1: Using standalone function (recommended)
        # from complete_hs_system import load_hs_code_data
        # df = load_hs_code_data(csv_path)
        
        # Option 2: Direct pandas read (if CSV structure is known)
        csv_file = Path(csv_path)
        if not csv_file.exists():
            csv_file = Path('data') / csv_file.name
        
        if not csv_file.exists():
            print(f"Error: CSV file not found: {csv_path}")
            print("Please ensure the file exists at data/harmonized-system.csv")
            return None
        
        print(f"Loading HS code data from: {csv_file}")
        df = pd.read_csv(csv_file)
        
        # Basic statistics
        print(f"\n✓ Loaded {len(df)} HS codes")
        print(f"✓ Columns: {', '.join(df.columns.tolist())}")
        print()
        
        # Display summary
        print("DATA SUMMARY")
        print("-" * 80)
        print(df.head(10))
        print()
        
        # Analyze duty rates if available
        if 'duty_rate' in df.columns:
            print("DUTY RATE ANALYSIS")
            print("-" * 80)
            print(f"Average Duty Rate: {df['duty_rate'].mean():.2f}%")
            print(f"Min Duty Rate: {df['duty_rate'].min():.2f}%")
            print(f"Max Duty Rate: {df['duty_rate'].max():.2f}%")
            print(f"Zero Duty Items: {(df['duty_rate'] == 0).sum()} ({(df['duty_rate'] == 0).sum()/len(df)*100:.1f}%)")
            print()
        
        # Analyze by chapter if available
        if 'chapter' in df.columns:
            print("CHAPTER DISTRIBUTION")
            print("-" * 80)
            chapter_counts = df['chapter'].value_counts().head(10)
            print(chapter_counts)
            print()
        
        # Create analytics instance for visualization
        if len(df) > 0:
            print("Generating visualizations...")
            # Note: TradeAnalytics expects declaration data, but we can adapt it
            # For HS code data analysis, you might want to create separate visualizations
            
            # Example: Plot duty rate distribution
            if 'duty_rate' in df.columns:
                plt.figure(figsize=(12, 6))
                df['duty_rate'].hist(bins=30, edgecolor='black')
                plt.title('Duty Rate Distribution', fontsize=14, fontweight='bold')
                plt.xlabel('Duty Rate (%)')
                plt.ylabel('Frequency')
                plt.grid(True, alpha=0.3)
                plt.tight_layout()
                plt.savefig('analytics_output/hs_code_duty_distribution.png', dpi=300, bbox_inches='tight')
                print("✓ Saved duty rate distribution chart")
                plt.close()
        
        print("\n" + "=" * 80)
        print(" ANALYSIS COMPLETE")
        print("=" * 80)
        
        return df
        
    except Exception as e:
        print(f"Error analyzing HS code data: {e}")
        import traceback
        traceback.print_exc()
        return None


# ==================== USAGE EXAMPLE ====================

def demonstrate_analytics():
    """Demonstrate analytics capabilities"""
    
    print("=" * 80)
    print(" ADVANCED ANALYTICS DEMONSTRATION")
    print("=" * 80)
    print()
    
    # Create sample data
    np.random.seed(42)
    n_records = 200
    
    dates = pd.date_range(start='2025-01-01', periods=n_records, freq='D')
    
    sample_data = pd.DataFrame({
        'declaration_number': [f'DEC-2025-{i:04d}' for i in range(1, n_records+1)],
        'declaration_date': dates,
        'hs_code': np.random.choice(['8471.30', '0901.21', '8703.24', '2203.00', 
                                    '6203.42'], n_records),
        'declared_value': np.random.lognormal(9, 1, n_records),
        'duty_paid': np.random.lognormal(7, 1, n_records),
        'risk_score': np.random.normal(50, 20, n_records).clip(0, 100),
        'origin_country': np.random.choice(['CN', 'US', 'DE', 'BR', 'IN'], n_records),
        'status': np.random.choice(['approved', 'pending', 'review'], n_records,
                                  p=[0.7, 0.2, 0.1])
    })
    
    # Initialize analytics
    analytics = TradeAnalytics(sample_data)
    
    print("Sample data created with", len(sample_data), "declarations")
    print()
    
    # Time series analysis
    print("1. TIME SERIES ANALYSIS")
    print("-" * 80)
    ts_data = analytics.time_series_analysis(period='W')
    print(ts_data.head(10))
    print()
    
    # Monthly comparison
    print("2. MONTHLY COMPARISON")
    print("-" * 80)
    monthly = analytics.monthly_comparison()
    print(monthly)
    print()
    
    # Top HS codes
    print("3. TOP HS CODES")
    print("-" * 80)
    top_codes = analytics.top_hs_codes_analysis(top_n=5)
    print(top_codes)
    print()
    
    # Country analysis
    print("4. COUNTRY ANALYSIS")
    print("-" * 80)
    country_stats = analytics.country_analysis()
    print(country_stats.head())
    print()
    
    # Risk analysis
    print("5. RISK ANALYSIS")
    print("-" * 80)
    risk_summary = analytics.risk_analysis()
    print(risk_summary)
    print()
    
    # Correlation
    print("6. CORRELATION ANALYSIS")
    print("-" * 80)
    corr = analytics.correlation_analysis()
    print(corr)
    print()
    
    # Generate all charts
    print("7. GENERATING COMPREHENSIVE REPORT")
    print("-" * 80)
    analytics.generate_comprehensive_report()
    
    print()
    print("=" * 80)
    print(" DEMONSTRATION COMPLETE")
    print("=" * 80)


if __name__ == "__main__":
    import sys
    
    if len(sys.argv) > 1 and sys.argv[1] == '--hs-codes':
        # Analyze HS code data from CSV
        analyze_hs_code_data('data/harmonized-system.csv')
    else:
        # Run standard analytics demonstration
        demonstrate_analytics()