import os
import pandas as pd
import numpy as np
import streamlit as st
from config import SAMPLE_SALES_PATH, SAMPLE_ECOMMERCE_PATH

class DataLoader:
    @staticmethod
    def get_sample_datasets():
        return {
            "🏆 Sales_Data.xlsx (Sample Excel)": SAMPLE_SALES_PATH,
            "🛒 Ecommerce_Orders.csv (Sample CSV)": SAMPLE_ECOMMERCE_PATH
        }

    @staticmethod
    @st.cache_data(show_spinner=False)
    def load_file(file_obj_or_path, sheet_name=0):
        """Loads CSV or Excel file into pandas DataFrame."""
        try:
            if isinstance(file_obj_or_path, str):
                if file_obj_or_path.endswith('.csv'):
                    df = pd.read_csv(file_obj_or_path)
                elif file_obj_or_path.endswith(('.xlsx', '.xls')):
                    df = pd.read_excel(file_obj_or_path, sheet_name=sheet_name)
                else:
                    st.error("Unsupported file format!")
                    return None
            else:
                filename = file_obj_or_path.name
                if filename.endswith('.csv'):
                    df = pd.read_csv(file_obj_or_path)
                elif filename.endswith(('.xlsx', '.xls')):
                    df = pd.read_excel(file_obj_or_path, sheet_name=sheet_name)
                else:
                    st.error("Unsupported file format!")
                    return None
            return df
        except Exception as e:
            st.error(f"Error loading data: {str(e)}")
            return None

    @staticmethod
    def get_excel_sheets(file_obj_or_path):
        """Returns list of sheet names if Excel file."""
        try:
            excel_file = pd.ExcelFile(file_obj_or_path)
            return excel_file.sheet_names
        except Exception:
            return []

    @staticmethod
    @st.cache_data(show_spinner=False)
    def get_data_quality_metrics(df):
        """Generates detailed data quality metrics."""
        if df is None or df.empty:
            return {}
        
        total_rows = len(df)
        total_cols = len(df.columns)
        total_cells = total_rows * total_cols
        missing_cells = df.isnull().sum().sum()
        missing_pct = round((missing_cells / total_cells) * 100, 2) if total_cells > 0 else 0
        duplicate_rows = df.duplicated().sum()
        memory_mb = round(df.memory_usage(deep=True).sum() / (1024 * 1024), 2)
        
        num_cols = list(df.select_dtypes(include=[np.number]).columns)
        cat_cols = list(df.select_dtypes(include=['object', 'category', 'string']).columns)
        date_cols = list(df.select_dtypes(include=['datetime', 'datetime64']).columns)
        
        # Check potential date columns in object dtypes
        for c in cat_cols:
            if 'date' in c.lower() or 'time' in c.lower():
                try:
                    pd.to_datetime(df[c].dropna().head(5), errors='coerce')
                    if c not in date_cols:
                        date_cols.append(c)
                except Exception:
                    pass
                    
        quality_score = max(0, min(100, int(100 - (missing_pct * 1.5) - (duplicate_rows / total_rows * 30))))
        
        return {
            'total_rows': total_rows,
            'total_cols': total_cols,
            'missing_cells': missing_cells,
            'missing_pct': missing_pct,
            'duplicate_rows': duplicate_rows,
            'memory_mb': memory_mb,
            'numeric_columns': num_cols,
            'categorical_columns': cat_cols,
            'date_columns': date_cols,
            'quality_score': quality_score
        }
