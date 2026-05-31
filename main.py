"""
Excel & CSV Data Cleaner
========================
A professional data cleaning tool for Excel and CSV files.
Features: duplicate removal, null handling, format standardization,
outlier detection, and automated reporting.

Author: Yasin Guler
License: MIT
"""

import pandas as pd
import numpy as np
from datetime import datetime
import re
import argparse
import json
import os
from typing import Dict, List, Tuple, Optional


class DataCleaner:
    """
    Professional data cleaning engine for Excel and CSV files.
    """
    
    def __init__(self, file_path: str):
        self.file_path = file_path
        self.df = None
        self.original_shape = None
        self.cleaning_log = []
        self.report = {
            "file_name": os.path.basename(file_path),
            "processing_date": datetime.now().isoformat(),
            "operations": []
        }
        
    def load_data(self) -> bool:
        """
        Load Excel or CSV file into DataFrame.
        Supports: .xlsx, .xls, .csv, .csv.gz
        """
        try:
            ext = os.path.splitext(self.file_path)[1].lower()
            
            if ext in ['.xlsx', '.xls']:
                self.df = pd.read_excel(self.file_path)
            elif ext == '.csv':
                self.df = pd.read_csv(self.file_path)
            elif ext == '.gz' and self.file_path.endswith('.csv.gz'):
                self.df = pd.read_csv(self.file_path, compression='gzip')
            else:
                raise ValueError(f"Unsupported file format: {ext}")
            
            self.original_shape = self.df.shape
            self.report["original_rows"] = self.original_shape[0]
            self.report["original_columns"] = self.original_shape[1]
            self.report["columns"] = list(self.df.columns)
            
            return True
            
        except Exception as e:
            print(f"Error loading file: {e}")
            return False
    
    def remove_empty_rows(self) -> 'DataCleaner':
        """Remove completely empty rows."""
        before = len(self.df)
        self.df = self.df.dropna(how='all')
        after = len(self.df)
        removed = before - after
        
        if removed > 0:
            self.cleaning_log.append(f"Removed {removed} empty rows")
            self.report["operations"].append({
                "operation": "remove_empty_rows",
                "removed_count": removed
            })
        
        return self
    
    def remove_empty_columns(self) -> 'DataCleaner':
        """Remove completely empty columns."""
        before = len(self.df.columns)
        self.df = self.df.dropna(axis=1, how='all')
        after = len(self.df.columns)
        removed = before - after
        
        if removed > 0:
            self.cleaning_log.append(f"Removed {removed} empty columns")
            self.report["operations"].append({
                "operation": "remove_empty_columns",
                "removed_count": removed
            })
        
        return self
    
    def remove_duplicates(self, subset: Optional[List[str]] = None) -> 'DataCleaner':
        """
        Remove duplicate rows.
        
        Args:
            subset: Specific columns to check for duplicates.
                   If None, checks all columns.
        """
        before = len(self.df)
        self.df = self.df.drop_duplicates(subset=subset, keep='first')
        after = len(self.df)
        removed = before - after
        
        if removed > 0:
            self.cleaning_log.append(f"Removed {removed} duplicate rows")
            self.report["operations"].append({
                "operation": "remove_duplicates",
                "removed_count": removed,
                "subset": subset
            })
        
        return self
    
    def handle_nulls(self, strategy: str = 'auto', fill_value: str = 'Unknown') -> 'DataCleaner':
        """
        Handle null/missing values with various strategies.
        
        Strategies:
            - 'drop': Remove rows with any null values
            - 'fill': Fill with specified fill_value
            - 'mean': Fill numeric columns with mean
            - 'median': Fill numeric columns with median
            - 'mode': Fill with most frequent value
            - 'auto': Smart auto-detection based on column type
        """
        null_count_before = self.df.isnull().sum().sum()
        
        if strategy == 'drop':
            self.df = self.df.dropna()
            
        elif strategy == 'fill':
            self.df = self.df.fillna(fill_value)
            
        elif strategy == 'mean':
            numeric_cols = self.df.select_dtypes(include=[np.number]).columns
            for col in numeric_cols:
                self.df[col] = self.df[col].fillna(self.df[col].mean())
            # Non-numeric columns
            self.df = self.df.fillna(fill_value)
            
        elif strategy == 'median':
            numeric_cols = self.df.select_dtypes(include=[np.number]).columns
            for col in numeric_cols:
                self.df[col] = self.df[col].fillna(self.df[col].median())
            self.df = self.df.fillna(fill_value)
            
        elif strategy == 'mode':
            for col in self.df.columns:
                if not self.df[col].mode().empty:
                    self.df[col] = self.df[col].fillna(self.df[col].mode()[0])
                    
        elif strategy == 'auto':
            for col in self.df.columns:
                if self.df[col].dtype in ['int64', 'float64']:
                    # Numeric: fill with median (robust to outliers)
                    self.df[col] = self.df[col].fillna(self.df[col].median())
                elif self.df[col].dtype == 'datetime64[ns]':
                    # Dates: fill with most frequent or placeholder
                    self.df[col] = self.df[col].fillna(pd.NaT)
                else:
                    # Text/Categorical: fill with mode or 'Unknown'
                    if not self.df[col].mode().empty:
                        self.df[col] = self.df[col].fillna(self.df[col].mode()[0])
                    else:
                        self.df[col] = self.df[col].fillna('Unknown')
        
        null_count_after = self.df.isnull().sum().sum()
        filled = null_count_before - null_count_after
        
        if filled > 0:
            self.cleaning_log.append(f"Handled {filled} null values using '{strategy}' strategy")
            self.report["operations"].append({
                "operation": "handle_nulls",
                "strategy": strategy,
                "filled_count": filled
            })
        
        return self
    
    def standardize_dates(self, date_columns: Optional[List[str]] = None) -> 'DataCleaner':
        """
        Detect and standardize date columns to ISO format.
        Auto-detects date columns if not specified.
        """
        if date_columns is None:
            # Auto-detect potential date columns by name
            date_keywords = ['date', 'tarih', 'time', 'zaman', 'dt', 'created', 'updated']
            date_columns = [
                col for col in self.df.columns 
                if any(keyword in col.lower() for keyword in date_keywords)
            ]
        
        standardized_count = 0
        
        for col in date_columns:
            if col not in self.df.columns:
                continue
                
            try:
                # Try to convert to datetime
                self.df[col] = pd.to_datetime(self.df[col], errors='coerce')
                
                # Format to ISO
                self.df[col] = self.df[col].dt.strftime('%Y-%m-%d %H:%M:%S')
                standardized_count += 1
                
            except Exception:
                continue
        
        if standardized_count > 0:
            self.cleaning_log.append(f"Standardized {standardized_count} date columns")
            self.report["operations"].append({
                "operation": "standardize_dates",
                "columns": date_columns,
                "standardized_count": standardized_count
            })
        
        return self
    
    def clean_text_columns(self, columns: Optional[List[str]] = None) -> 'DataCleaner':
        """
        Clean text data: strip whitespace, normalize case, remove special characters.
        """
        if columns is None:
            columns = self.df.select_dtypes(include=['object']).columns.tolist()
        
        cleaned_count = 0
        
        for col in columns:
            if col not in self.df.columns:
                continue
                
            # Strip whitespace
            self.df[col] = self.df[col].astype(str).str.strip()
            
            # Remove extra spaces
            self.df[col] = self.df[col].str.replace(r'\s+', ' ', regex=True)
            
            # Replace empty strings with NaN
            self.df[col] = self.df[col].replace(['nan', 'NaN', 'null', 'NULL', ''], np.nan)
            
            cleaned_count += 1
        
        if cleaned_count > 0:
            self.cleaning_log.append(f"Cleaned {cleaned_count} text columns")
            self.report["operations"].append({
                "operation": "clean_text_columns",
                "columns": columns
            })
        
        return self
    
    def detect_outliers(self, columns: Optional[List[str]] = None, 
                       method: str = 'iqr',
                       action: str = 'flag') -> 'DataCleaner':
        """
        Detect and handle outliers in numeric columns.
        
        Methods:
            - 'iqr': Interquartile Range method
            - 'zscore': Z-Score method (|z| > 3)
            
        Actions:
            - 'flag': Add '_outlier' column marking outliers
            - 'remove': Remove outlier rows
            - 'cap': Cap values at bounds (winsorize)
        """
        if columns is None:
            columns = self.df.select_dtypes(include=[np.number]).columns.tolist()
        
        outlier_count = 0
        
        for col in columns:
            if col not in self.df.columns:
                continue
            
            data = self.df[col].dropna()
            
            if method == 'iqr':
                Q1 = data.quantile(0.25)
                Q3 = data.quantile(0.75)
                IQR = Q3 - Q1
                lower_bound = Q1 - 1.5 * IQR
                upper_bound = Q3 + 1.5 * IQR
                
                mask = (self.df[col] < lower_bound) | (self.df[col] > upper_bound)
                
            elif method == 'zscore':
                mean = data.mean()
                std = data.std()
                z_scores = abs((self.df[col] - mean) / std)
                mask = z_scores > 3
            
            col_outliers = mask.sum()
            outlier_count += col_outliers
            
            if action == 'flag':
                self.df[f'{col}_outlier'] = mask
            elif action == 'remove':
                self.df = self.df[~mask]
            elif action == 'cap':
                self.df.loc[self.df[col] < lower_bound, col] = lower_bound
                self.df.loc[self.df[col] > upper_bound, col] = upper_bound
        
        if outlier_count > 0:
            self.cleaning_log.append(f"Detected {outlier_count} outliers using '{method}'")
            self.report["operations"].append({
                "operation": "detect_outliers",
                "method": method,
                "action": action,
                "outlier_count": outlier_count
            })
        
        return self
    
    def rename_columns(self, mapping: Optional[Dict[str, str]] = None,
                      case: str = 'snake') -> 'DataCleaner':
        """
        Standardize column names.
        
        Cases:
            - 'snake': snake_case
            - 'camel': camelCase
            - 'pascal': PascalCase
            - 'lower': lowercase
            - 'upper': UPPERCASE
        """
        if mapping:
            self.df = self.df.rename(columns=mapping)
            self.cleaning_log.append(f"Renamed columns using custom mapping")
        else:
            original_cols = list(self.df.columns)
            
            if case == 'snake':
                new_cols = [re.sub(r'(?<!^)(?=[A-Z])', '_', col).lower()
                           .replace(' ', '_').replace('-', '_')
                           for col in original_cols]
            elif case == 'camel':
                new_cols = [col.split()[0].lower() + ''.join(word.capitalize() 
                           for word in col.split()[1:]).replace(' ', '')
                           for col in original_cols]
            elif case == 'lower':
                new_cols = [col.lower().replace(' ', '_') for col in original_cols]
            elif case == 'upper':
                new_cols = [col.upper().replace(' ', '_') for col in original_cols]
            else:
                new_cols = original_cols
            
            self.df.columns = new_cols
            self.cleaning_log.append(f"Standardized column names to {case} case")
        
        self.report["operations"].append({
            "operation": "rename_columns",
            "new_columns": list(self.df.columns)
        })
        
        return self
    
    def save(self, output_path: Optional[str] = None,
             format: str = 'auto') -> str:
        """
        Save cleaned data to file.
        
        Formats:
            - 'auto': Infer from output_path extension
            - 'excel': Force Excel format
            - 'csv': Force CSV format
        """
        if output_path is None:
            base = os.path.splitext(self.file_path)[0]
            output_path = f"{base}_CLEANED.xlsx"
        
        try:
            ext = os.path.splitext(output_path)[1].lower()
            
            if format == 'excel' or ext in ['.xlsx', '.xls']:
                self.df.to_excel(output_path, index=False, engine='openpyxl')
            elif format == 'csv' or ext == '.csv':
                self.df.to_csv(output_path, index=False)
            
            self.report["output_file"] = output_path
            self.report["final_rows"] = len(self.df)
            self.report["final_columns"] = len(self.df.columns)
            self.report["rows_removed"] = self.original_shape[0] - len(self.df)
            
            return output_path
            
        except Exception as e:
            print(f"Error saving file: {e}")
            return ""
    
    def generate_report(self, report_path: Optional[str] = None) -> str:
        """Generate JSON cleaning report."""
        if report_path is None:
            base = os.path.splitext(self.file_path)[0]
            report_path = f"{base}_REPORT.json"
        
        with open(report_path, 'w', encoding='utf-8') as f:
            json.dump(self.report, f, indent=2, ensure_ascii=False)
        
        return report_path
    
    def print_summary(self):
        """Print cleaning summary to console."""
        print("\n" + "="*60)
        print("DATA CLEANING SUMMARY")
        print("="*60)
        print(f"File: {self.report['file_name']}")
        print(f"Original: {self.original_shape[0]} rows × {self.original_shape[1]} cols")
        print(f"Final:    {len(self.df)} rows × {len(self.df.columns)} cols")
        print(f"Removed:  {self.original_shape[0] - len(self.df)} rows")
        print("-"*60)
        print("Operations performed:")
        for log in self.cleaning_log:
            print(f"  ✓ {log}")
        print("="*60)


def main():
    """Command-line interface for the data cleaner."""
    parser = argparse.ArgumentParser(
        description='Professional Excel/CSV Data Cleaner',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python cleaner.py data.xlsx
  python cleaner.py data.csv --null-strategy mean --remove-duplicates
  python cleaner.py data.xlsx --standardize-dates --detect-outliers
        """
    )
    
    parser.add_argument('file', help='Input file path (.xlsx, .xls, .csv)')
    parser.add_argument('-o', '--output', help='Output file path')
    parser.add_argument('--null-strategy', default='auto',
                       choices=['drop', 'fill', 'mean', 'median', 'mode', 'auto'],
                       help='Null handling strategy')
    parser.add_argument('--remove-duplicates', action='store_true',
                       help='Remove duplicate rows')
    parser.add_argument('--standardize-dates', action='store_true',
                       help='Auto-detect and standardize date columns')
    parser.add_argument('--clean-text', action='store_true',
                       help='Clean whitespace and normalize text')
    parser.add_argument('--detect-outliers', action='store_true',
                       help='Detect outliers in numeric columns')
    parser.add_argument('--rename-columns', default=None,
                       choices=['snake', 'camel', 'lower', 'upper'],
                       help='Standardize column names')
    
    args = parser.parse_args()
    
    # Initialize and run cleaner
    cleaner = DataCleaner(args.file)
    
    if not cleaner.load_data():
        return 1
    
    # Build cleaning pipeline
    cleaner.remove_empty_rows().remove_empty_columns()
    
    if args.remove_duplicates:
        cleaner.remove_duplicates()
    
    cleaner.handle_nulls(strategy=args.null_strategy)
    
    if args.standardize_dates:
        cleaner.standardize_dates()
    
    if args.clean_text:
        cleaner.clean_text_columns()
    
    if args.detect_outliers:
        cleaner.detect_outliers()
    
    if args.rename_columns:
        cleaner.rename_columns(case=args.rename_columns)
    
    # Save results
    output = cleaner.save(args.output)
    report = cleaner.generate_report()
    
    cleaner.print_summary()
    print(f"\nCleaned file: {output}")
    print(f"Report: {report}")
    
    return 0


if __name__ == '__main__':
    exit(main())