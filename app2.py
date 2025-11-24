"""
Excel Link Duplicate Checker
A Streamlit app to find duplicate links in Excel files across multiple sheets.
"""

import streamlit as st
import pandas as pd
import io
from typing import List, Dict, Tuple, Optional
import re


# ============================================================================
# HELPER FUNCTIONS
# ============================================================================

def load_excel(file) -> pd.ExcelFile:
    """
    Load an Excel file and return ExcelFile object.
    
    Args:
        file: Uploaded file object from Streamlit
        
    Returns:
        pandas.ExcelFile object
    """
    try:
        excel_file = pd.ExcelFile(file, engine='openpyxl')
        return excel_file
    except Exception as e:
        st.error(f"Error loading Excel file: {str(e)}")
        return None


def get_sheets(excel_file: pd.ExcelFile) -> List[str]:
    """
    Get list of sheet names from Excel file.
    
    Args:
        excel_file: pandas.ExcelFile object
        
    Returns:
        List of sheet names
    """
    if excel_file is None:
        return []
    return excel_file.sheet_names


def read_sheets_to_dfs(excel_file: pd.ExcelFile, selected_sheets: List[str]) -> Dict[str, pd.DataFrame]:
    """
    Read selected sheets from Excel file into DataFrames.
    
    Args:
        excel_file: pandas.ExcelFile object
        selected_sheets: List of sheet names to read
        
    Returns:
        Dictionary mapping sheet names to DataFrames
    """
    dfs_dict = {}
    for sheet_name in selected_sheets:
        try:
            df = pd.read_excel(excel_file, sheet_name=sheet_name, engine='openpyxl')
            dfs_dict[sheet_name] = df
        except Exception as e:
            st.warning(f"Error reading sheet '{sheet_name}': {str(e)}")
    return dfs_dict


def detect_default_link_columns(dfs_dict: Dict[str, pd.DataFrame]) -> List[str]:
    """
    Detect columns that likely contain links based on column names.
    
    Args:
        dfs_dict: Dictionary of sheet_name -> DataFrame
        
    Returns:
        List of column names that likely contain links
    """
    link_columns = set()
    
    for sheet_name, df in dfs_dict.items():
        for col in df.columns:
            col_lower = str(col).lower()
            # Check if column name contains "link"
            if 'link' in col_lower:
                link_columns.add(col)
    
    return sorted(list(link_columns))


def normalize_link(url: str) -> str:
    """
    Normalize a URL for comparison:
    - Convert to string
    - Strip whitespace
    - Convert to lowercase
    - Remove trailing slashes
    
    Args:
        url: Original URL string
        
    Returns:
        Normalized URL string
    """
    if pd.isna(url) or url is None:
        return ""
    
    # Convert to string and strip
    normalized = str(url).strip()
    
    # Return empty if blank
    if not normalized:
        return ""
    
    # Convert to lowercase
    normalized = normalized.lower()
    
    # Remove trailing slashes (but keep single slash for root URLs)
    normalized = normalized.rstrip('/')
    
    return normalized


def build_links_dataframe(dfs_dict: Dict[str, pd.DataFrame], selected_columns: List[str]) -> pd.DataFrame:
    """
    Build a combined DataFrame with all link occurrences from selected sheets and columns.
    
    Args:
        dfs_dict: Dictionary of sheet_name -> DataFrame
        selected_columns: List of column names to extract links from
        
    Returns:
        DataFrame with columns: sheet_name, row_index, excel_row, column_name, 
        original_link, normalized_link, and all original row data
    """
    all_links = []
    
    for sheet_name, df in dfs_dict.items():
        for col in selected_columns:
            if col not in df.columns:
                continue
            
            # Iterate through rows
            for idx, row in df.iterrows():
                value = row[col]
                
                # Check if value is a valid link
                if pd.notna(value) and isinstance(value, str):
                    original_link = str(value).strip()
                    if original_link:  # Non-empty string
                        normalized = normalize_link(original_link)
                        if normalized:  # Valid normalized link
                            # Create row data
                            link_row = {
                                'sheet_name': sheet_name,
                                'row_index': idx,
                                'excel_row': idx + 2,  # Excel row (assuming header is row 1)
                                'column_name': col,
                                'original_link': original_link,
                                'normalized_link': normalized
                            }
                            
                            # Add all other columns from the original row
                            for other_col in df.columns:
                                if other_col != col:  # Don't duplicate the link column
                                    link_row[other_col] = row[other_col]
                            
                            all_links.append(link_row)
    
    if all_links:
        return pd.DataFrame(all_links)
    else:
        return pd.DataFrame()


def find_duplicate_links(links_df: pd.DataFrame) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """
    Find duplicate links in the links DataFrame.
    
    Args:
        links_df: DataFrame with link occurrences (must have 'normalized_link' column)
        
    Returns:
        Tuple of (summary_df, details_df)
        - summary_df: One row per duplicate link with count and sheet info
        - details_df: All occurrences of duplicate links with full row data
    """
    if links_df.empty:
        return pd.DataFrame(), pd.DataFrame()
    
    # Group by normalized_link and count
    link_counts = links_df.groupby('normalized_link').agg({
        'normalized_link': 'count',
        'sheet_name': lambda x: ', '.join(sorted(set(x))),
        'original_link': 'first'  # Get first original link as representative
    }).rename(columns={'normalized_link': 'total_count'})
    
    # Filter to only duplicates (count >= 2)
    duplicate_links = link_counts[link_counts['total_count'] >= 2].copy()
    
    if duplicate_links.empty:
        return pd.DataFrame(), pd.DataFrame()
    
    # Create summary DataFrame
    summary_df = duplicate_links.reset_index()
    summary_df = summary_df[['normalized_link', 'original_link', 'total_count', 'sheet_name']].copy()
    summary_df.columns = ['normalized_link', 'original_link', 'total_count', 'sheets_involved']
    summary_df = summary_df.sort_values('total_count', ascending=False)
    
    # Create details DataFrame (all occurrences of duplicate links)
    duplicate_normalized_links = set(duplicate_links.index)
    details_df = links_df[links_df['normalized_link'].isin(duplicate_normalized_links)].copy()
    details_df = details_df.sort_values(['normalized_link', 'sheet_name', 'row_index'])
    
    return summary_df, details_df


# ============================================================================
# STREAMLIT UI
# ============================================================================

def main():
    st.set_page_config(
        page_title="Excel Link Duplicate Checker",
        page_icon="🔗",
        layout="wide"
    )
    
    # Title and Description
    st.title("🔗 Excel Link Duplicate Checker")
    st.markdown("""
    Upload an Excel file, choose sheets and link columns, and the app will find links that repeat across the data.
    """)
    
    st.divider()
    
    # Excel File Upload
    excel_file = st.file_uploader(
        "Upload Excel file",
        type=['xlsx', 'xls'],
        help="Upload an Excel file (.xlsx or .xls)"
    )
    
    if excel_file is None:
        st.info("Please upload an Excel file to begin.")
        return
    
    # Load Excel file
    excel_file_obj = load_excel(excel_file)
    if excel_file_obj is None:
        return
    
    # Sheet Selection
    st.subheader("📊 Sheet Selection")
    sheet_names = get_sheets(excel_file_obj)
    
    if not sheet_names:
        st.error("No sheets found in the Excel file.")
        return
    
    selected_sheets = st.multiselect(
        "Select sheet(s) to include",
        options=sheet_names,
        default=sheet_names,  # Select all by default
        help="Choose which sheets to analyze for duplicate links"
    )
    
    if not selected_sheets:
        st.warning("Please select at least one sheet.")
        return
    
    # Read selected sheets
    dfs_dict = read_sheets_to_dfs(excel_file_obj, selected_sheets)
    
    if not dfs_dict:
        st.error("Failed to read any sheets.")
        return
    
    # Show sheet info
    st.success(f"✅ Loaded {len(dfs_dict)} sheet(s): {', '.join(dfs_dict.keys())}")
    
    # Column Selection (Link Columns)
    st.subheader("🔗 Column Selection")
    
    # Get all unique column names across selected sheets
    all_columns = set()
    for df in dfs_dict.values():
        all_columns.update(df.columns)
    all_columns = sorted(list(all_columns))
    
    # Detect default link columns
    default_link_columns = detect_default_link_columns(dfs_dict)
    
    # Also check for columns with URL-like values
    url_like_columns = []
    for col in all_columns:
        if col in default_link_columns:
            continue
        # Check a sample of values to see if they look like URLs
        for sheet_name, df in dfs_dict.items():
            if col in df.columns:
                sample_values = df[col].dropna().head(10)
                for val in sample_values:
                    val_str = str(val).strip().lower()
                    if val_str.startswith('http://') or val_str.startswith('https://') or val_str.startswith('www.'):
                        if col not in url_like_columns:
                            url_like_columns.append(col)
                        break
    
    # Combine default and detected columns
    pre_selected = default_link_columns + url_like_columns
    
    selected_columns = st.multiselect(
        "Select column(s) that contain links",
        options=all_columns,
        default=pre_selected if pre_selected else None,
        help="Select one or more columns that contain URLs/links. Columns with 'link' in the name are pre-selected."
    )
    
    if not selected_columns:
        st.warning("Please select at least one column that contains links.")
        return
    
    # Build links DataFrame
    st.subheader("🔍 Analysis")
    
    with st.spinner("Extracting links from selected sheets and columns..."):
        links_df = build_links_dataframe(dfs_dict, selected_columns)
    
    if links_df.empty:
        st.warning("⚠️ No valid links found in the selected columns.")
        return
    
    total_links = len(links_df)
    unique_links = links_df['normalized_link'].nunique()
    
    st.info(f"📊 Found {total_links} link occurrence(s) ({unique_links} unique links).")
    
    # Find duplicates
    with st.spinner("Finding duplicate links..."):
        summary_df, details_df = find_duplicate_links(links_df)
    
    # Results Display
    st.divider()
    st.subheader("📈 Results")
    
    if summary_df.empty:
        st.success("✅ **No duplicate links found in the selected sheets and columns.**")
        return
    
    # Summary Metrics
    duplicate_link_count = len(summary_df)
    total_duplicate_occurrences = summary_df['total_count'].sum()
    
    metric_col1, metric_col2, metric_col3, metric_col4 = st.columns(4)
    
    with metric_col1:
        st.metric("Total Link Occurrences", total_links)
    
    with metric_col2:
        st.metric("Unique Links", unique_links)
    
    with metric_col3:
        st.metric("Duplicate Links", duplicate_link_count)
    
    with metric_col4:
        st.metric("Total Duplicate Occurrences", total_duplicate_occurrences)
    
    # Duplicate Links Summary Table
    st.markdown("### 📋 Duplicate Links Summary")
    st.dataframe(
        summary_df,
        use_container_width=True,
        height=300
    )
    st.caption(f"Showing {len(summary_df)} duplicate link(s). Links that appear 2 or more times.")
    
    # Detailed Duplicate Occurrences Table
    st.markdown("### 📝 Detailed Duplicate Occurrences")
    
    # Prepare display columns for details
    detail_display_cols = ['normalized_link', 'original_link', 'sheet_name', 'excel_row', 'row_index', 'column_name']
    
    # Add other columns from the original data (exclude internal columns)
    exclude_cols = ['normalized_link', 'row_index', 'excel_row', 'column_name', 'original_link', 'sheet_name']
    for col in details_df.columns:
        if col not in detail_display_cols and col not in exclude_cols:
            detail_display_cols.append(col)
    
    # Ensure all columns exist
    detail_display_cols = [col for col in detail_display_cols if col in details_df.columns]
    details_display = details_df[detail_display_cols].copy()
    
    st.dataframe(
        details_display,
        use_container_width=True,
        height=400
    )
    st.caption(f"Showing {len(details_display)} occurrence(s) of duplicate links with full row data.")
    
    # Downloadable Reports
    st.divider()
    st.subheader("💾 Download Results")
    
    download_col1, download_col2 = st.columns(2)
    
    with download_col1:
        # Download summary
        summary_csv = summary_df.to_csv(index=False)
        st.download_button(
            label="📥 Download Summary (CSV)",
            data=summary_csv,
            file_name="duplicate_links_summary.csv",
            mime="text/csv"
        )
        
        # Also provide Excel version
        summary_excel = io.BytesIO()
        with pd.ExcelWriter(summary_excel, engine='openpyxl') as writer:
            summary_df.to_excel(writer, index=False, sheet_name='Summary')
        summary_excel.seek(0)
        st.download_button(
            label="📥 Download Summary (Excel)",
            data=summary_excel,
            file_name="duplicate_links_summary.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    
    with download_col2:
        # Download details
        details_csv = details_display.to_csv(index=False)
        st.download_button(
            label="📥 Download Details (CSV)",
            data=details_csv,
            file_name="duplicate_links_details.csv",
            mime="text/csv"
        )
        
        # Also provide Excel version
        details_excel = io.BytesIO()
        with pd.ExcelWriter(details_excel, engine='openpyxl') as writer:
            details_display.to_excel(writer, index=False, sheet_name='Details')
        details_excel.seek(0)
        st.download_button(
            label="📥 Download Details (Excel)",
            data=details_excel,
            file_name="duplicate_links_details.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )


if __name__ == "__main__":
    main()

