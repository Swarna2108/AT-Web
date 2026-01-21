import streamlit as st
import pandas as pd
import numpy as np
import re
from datetime import datetime
import io
from io import BytesIO
import base64

# Set page configuration
st.set_page_config(
    page_title="ETS Sim Bench Asset Tool",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS for better styling
st.markdown("""
    <style>
    .stApp {
        max-width: 1600px;
        margin: 0 auto;
    }
    .main-header {
        text-align: center;
        padding: 1rem;
        background-color: #2c3e50;
        color: white;
        border-radius: 10px;
        margin-bottom: 2rem;
    }
    .success-box {
        background-color: #d4edda;
        border: 1px solid #c3e6cb;
        border-radius: 5px;
        padding: 10px;
        margin: 10px 0;
        color: #155724;
    }
    .warning-box {
        background-color: #fff3cd;
        border: 1px solid #ffeaa7;
        border-radius: 5px;
        padding: 10px;
        margin: 10px 0;
        color: #856404;
    }
    .error-box {
        background-color: #f8d7da;
        border: 1px solid #f5c6cb;
        border-radius: 5px;
        padding: 10px;
        margin: 10px 0;
        color: #721c24;
    }
    .info-box {
        background-color: #d1ecf1;
        border: 1px solid #bee5eb;
        border-radius: 5px;
        padding: 10px;
        margin: 10px 0;
        color: #0c5460;
    }
    .status-new { background-color: #f8d7da; }
    .status-exists { background-color: #d4edda; }
    .status-different { background-color: #fff3cd; }
    </style>
""", unsafe_allow_html=True)

# Initialize session state variables
if 'base_df' not in st.session_state:
    st.session_state.base_df = None
if 'uploaded_df' not in st.session_state:
    st.session_state.uploaded_df = None
if 'comparison_df' not in st.session_state:
    st.session_state.comparison_df = None
if 'sorted_df' not in st.session_state:
    st.session_state.sorted_df = None
if 'transferred_assets_df' not in st.session_state:
    st.session_state.transferred_assets_df = None
if 'old_df' not in st.session_state:
    st.session_state.old_df = None
if 'new_df' not in st.session_state:
    st.session_state.new_df = None
if 'base_asset_details' not in st.session_state:
    st.session_state.base_asset_details = {}
if 'next_sl_no' not in st.session_state:
    st.session_state.next_sl_no = 1

# Column mapping
COLUMN_MAPPING = {
    'ASSETDESC': 'Asset Description',
    'AssetDesc': 'Asset Description',
    'ASSET DESCRIPTION': 'Asset Description',
    'BENCH LOCATION': 'Bench Location',
    'BenchLocation': 'Bench Location',
    'Bench Location': 'Bench Location',
    'AssetID': 'Asset ID',
    'ASSETID': 'Asset ID',
    'ASSET ID': 'Asset ID',
    'Asset Owner': 'Asset Owner',
    'ASSETOWNER': 'Asset Owner',
    'Project': 'Bench Name',
    'PROJECT': 'Bench Name',
    'Bench Name': 'Bench Name',
    'DATE': 'Date',
    'Last Update Date': 'Date',
    'UPDATED_DATE': 'Date'
}

def standardize_column_names(df):
    """Standardize column names using mapping"""
    df_columns = df.columns.tolist()
    standardized_columns = []
    
    for col in df_columns:
        if str(col).strip().lower() in ['sl no', 'slno', 'sl']:
            standardized_columns.append('Sl No')
            continue
            
        found = False
        for alt_name, standard_name in COLUMN_MAPPING.items():
            if alt_name.lower() == col.lower():
                standardized_columns.append(standard_name)
                found = True
                break
        if not found:
            standardized_columns.append(col)
    
    df.columns = standardized_columns
    return df

def clean_asset_id(asset_id):
    """Clean asset ID by removing special characters"""
    if pd.isna(asset_id):
        return ''
    
    asset_str = str(asset_id)
    cleaned = re.sub(r'[^A-Za-z0-9]', '', asset_str)
    return cleaned.upper()

def extract_base_asset_details(df):
    """Extract asset details from base file for comparison"""
    if df is not None and 'Asset ID' in df.columns:
        asset_details = {}
        for idx, row in df.iterrows():
            if pd.notna(row['Asset ID']):
                cleaned_id = clean_asset_id(row['Asset ID'])
                if cleaned_id:
                    # Store all relevant details from base file
                    details = {}
                    for col in df.columns:
                        if col != 'Sl No' and col in row:
                            details[col] = row[col] if pd.notna(row[col]) else ''
                    
                    asset_details[cleaned_id] = details
        return asset_details
    return {}

def create_download_link(df, filename, file_type='excel'):
    """Create download link for DataFrame"""
    if df is None or df.empty:
        return None
    
    if file_type == 'excel':
        output = BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df.to_excel(writer, index=False)
        b64 = base64.b64encode(output.getvalue()).decode()
        return f'<a href="data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,{b64}" download="{filename}.xlsx">Download {filename}</a>'
    else:
        csv = df.to_csv(index=False)
        b64 = base64.b64encode(csv.encode()).decode()
        return f'<a href="data:file/csv;base64,{b64}" download="{filename}.csv">Download {filename}</a>'

def main():
    # Header
    st.markdown('<h1 class="main-header">Simbench Asset Tracking Tool</h1>', unsafe_allow_html=True)
    
    # Create tabs
    tab1, tab2, tab3, tab4 = st.tabs(["Main", "Base File", "Sort & Search", "Asset Transfer"])
    
    # Tab 1: Main
    with tab1:
        st.header("File Comparison")
        
        col1, col2 = st.columns(2)
        
        with col1:
            st.subheader("1. Load Base File")
            base_file = st.file_uploader("Base File (CSV/Excel)", type=['csv', 'xlsx', 'xls'], key="base_upload")
            
            if base_file is not None:
                try:
                    if base_file.name.endswith('.csv'):
                        base_df = pd.read_csv(base_file)
                    else:
                        base_df = pd.read_excel(base_file)
                    
                    base_df = standardize_column_names(base_df)
                    
                    # Initialize SL No if not exists
                    if 'Sl No' not in base_df.columns:
                        base_df.insert(0, 'Sl No', range(1, len(base_df) + 1))
                        st.session_state.next_sl_no = len(base_df) + 1
                    else:
                        if not base_df['Sl No'].empty:
                            st.session_state.next_sl_no = int(base_df['Sl No'].max()) + 1
                        else:
                            st.session_state.next_sl_no = 1
                    
                    st.session_state.base_df = base_df
                    st.session_state.base_asset_details = extract_base_asset_details(base_df)
                    
                    st.success(f"Base file loaded successfully! ({len(base_df)} rows)")
                    st.dataframe(base_df.head())
                    
                except Exception as e:
                    st.error(f"Error loading base file: {str(e)}")
        
        with col2:
            st.subheader("2. Upload File for Comparison")
            upload_file = st.file_uploader("File to Compare (CSV/Excel)", type=['csv', 'xlsx', 'xls'], key="upload_file")
            
            if upload_file is not None and st.session_state.base_df is not None:
                try:
                    if upload_file.name.endswith('.csv'):
                        uploaded_df = pd.read_csv(upload_file)
                    else:
                        uploaded_df = pd.read_excel(upload_file)
                    
                    uploaded_df = standardize_column_names(uploaded_df)
                    
                    # Perform comparison
                    base_columns = [col for col in st.session_state.base_df.columns.tolist() if col != 'Sl No']
                    comparison_df = pd.DataFrame()
                    
                    for col in base_columns:
                        if col in uploaded_df.columns:
                            comparison_df[col] = uploaded_df[col]
                        else:
                            comparison_df[col] = np.nan
                    
                    # Initialize status columns
                    comparison_df['Comparison Status'] = 'New'
                    comparison_df['Status Tag'] = 'new'
                    
                    # Compare with base file
                    if 'Asset ID' in comparison_df.columns:
                        for idx, row in comparison_df.iterrows():
                            if 'Asset ID' in row and pd.notna(row['Asset ID']):
                                cleaned_id = clean_asset_id(row['Asset ID'])
                                
                                if cleaned_id and cleaned_id in st.session_state.base_asset_details:
                                    base_details = st.session_state.base_asset_details[cleaned_id]
                                    
                                    # Get owner values
                                    upload_owner = row['Asset Owner'] if 'Asset Owner' in row and pd.notna(row['Asset Owner']) else ''
                                    base_owner = base_details.get('Asset Owner', '')
                                    
                                    # Populate missing Asset Owner from base file if not in upload
                                    if 'Asset Owner' not in row or pd.isna(row['Asset Owner']):
                                        if 'Asset Owner' in comparison_df.columns:
                                            comparison_df.at[idx, 'Asset Owner'] = base_owner
                                    
                                    # Determine status
                                    if str(upload_owner).strip() and str(base_owner).strip() and str(upload_owner).strip() != str(base_owner).strip():
                                        comparison_df.at[idx, 'Comparison Status'] = f'Exists in Base (Different Owner: {base_owner} → {upload_owner})'
                                        comparison_df.at[idx, 'Status Tag'] = 'different_owner'
                                    else:
                                        comparison_df.at[idx, 'Comparison Status'] = 'Exists in Base'
                                        comparison_df.at[idx, 'Status Tag'] = 'exists'
                    
                    st.session_state.comparison_df = comparison_df
                    st.session_state.uploaded_df = uploaded_df
                    
                    st.success(f"Comparison completed! ({len(comparison_df)} rows)")
                    
                    # Show statistics
                    new_rows = (comparison_df['Status Tag'] == 'new').sum()
                    existing_rows = (comparison_df['Status Tag'] == 'exists').sum()
                    different_owner_rows = (comparison_df['Status Tag'] == 'different_owner').sum()
                    
                    col_a, col_b, col_c = st.columns(3)
                    with col_a:
                        st.metric("New Rows", new_rows)
                    with col_b:
                        st.metric("Existing Rows", existing_rows)
                    with col_c:
                        st.metric("Different Owner", different_owner_rows)
                    
                except Exception as e:
                    st.error(f"Error comparing files: {str(e)}")
            elif upload_file is not None and st.session_state.base_df is None:
                st.warning("Please load a base file first!")
        
        # Display comparison results
        if st.session_state.comparison_df is not None:
            st.subheader("Comparison Results")
            
            # Filters
            col1, col2, col3 = st.columns(3)
            
            with col1:
                asset_owner_filter = st.text_input("Filter by Asset Owner")
            
            with col2:
                status_filter = st.selectbox("Filter by Status", 
                                           ["All", "New", "Exists", "Different Owner"])
            
            # Apply filters
            filtered_df = st.session_state.comparison_df.copy()
            
            if asset_owner_filter:
                if 'Asset Owner' in filtered_df.columns:
                    filtered_df = filtered_df[filtered_df['Asset Owner'].astype(str).str.contains(asset_owner_filter, case=False, na=False)]
            
            if status_filter != "All":
                status_map = {"New": "new", "Exists": "exists", "Different Owner": "different_owner"}
                filtered_df = filtered_df[filtered_df['Status Tag'] == status_map[status_filter]]
            
            # Display filtered results
            st.dataframe(filtered_df, use_container_width=True)
            
            # Actions
            st.subheader("Actions")
            
            col1, col2, col3 = st.columns(3)
            
            with col1:
                if st.button("Update Selected to Base", type="primary"):
                    # This is a simplified version - in production you'd need selection logic
                    st.info("In the web version, implement row selection and update logic here")
            
            with col2:
                owner_value = st.text_input("Set Owner for Selected", key="owner_input")
                if st.button("Apply Owner"):
                    st.info("Owner assignment logic would go here")
            
            with col3:
                if st.button("Download Comparison"):
                    if st.session_state.comparison_df is not None:
                        # Create download link
                        download_link = create_download_link(st.session_state.comparison_df, "comparison_results")
                        if download_link:
                            st.markdown(download_link, unsafe_allow_html=True)
    
    # Tab 2: Base File
    with tab2:
        st.header("Base File Management")
        
        if st.session_state.base_df is not None:
            st.subheader(f"Base File: {len(st.session_state.base_df)} assets")
            
            # Display base file
            st.dataframe(st.session_state.base_df, use_container_width=True)
            
            # Actions
            col1, col2 = st.columns(2)
            
            with col1:
                if st.button("Download Base File"):
                    download_link = create_download_link(st.session_state.base_df, "base_file")
                    if download_link:
                        st.markdown(download_link, unsafe_allow_html=True)
            
            with col2:
                if st.button("Delete Selected Rows", type="secondary"):
                    st.info("Row deletion logic would be implemented here")
        else:
            st.info("No base file loaded yet. Please load a base file in the Main tab.")
    
    # Tab 3: Sort & Search
    with tab3:
        st.header("Search & Filter Assets")
        
        if st.session_state.base_df is not None:
            # Search controls
            col1, col2 = st.columns(2)
            
            with col1:
                search_by = st.selectbox("Search by", 
                                       ["Asset ID", "Asset Owner", "Bench Location", 
                                        "Asset Description", "Bench Name"])
            
            with col2:
                search_value = st.text_input("Search value")
            
            # Bench Name filter
            if 'Bench Name' in st.session_state.base_df.columns:
                bench_names = ['All'] + sorted(st.session_state.base_df['Bench Name'].dropna().unique().tolist())
                selected_bench = st.selectbox("Filter by Bench Name", bench_names)
            
            # Apply search
            if st.button("Search", type="primary"):
                search_df = st.session_state.base_df.copy()
                
                # Apply Bench Name filter
                if 'selected_bench' in locals() and selected_bench != 'All':
                    search_df = search_df[search_df['Bench Name'] == selected_bench]
                
                # Apply search filter
                if search_value:
                    if search_by == "Asset ID":
                        search_df['Cleaned_ID'] = search_df['Asset ID'].apply(clean_asset_id)
                        search_df = search_df[search_df['Cleaned_ID'].str.contains(clean_asset_id(search_value), case=False, na=False)]
                        search_df = search_df.drop('Cleaned_ID', axis=1)
                    elif search_by in search_df.columns:
                        search_df = search_df[search_df[search_by].astype(str).str.contains(search_value, case=False, na=False)]
                
                st.session_state.sorted_df = search_df
                st.success(f"Found {len(search_df)} matching records")
            
            # Display results
            if st.session_state.sorted_df is not None:
                st.subheader("Search Results")
                st.dataframe(st.session_state.sorted_df, use_container_width=True)
                
                # Download results
                if st.button("Download Search Results"):
                    download_link = create_download_link(st.session_state.sorted_df, "search_results")
                    if download_link:
                        st.markdown(download_link, unsafe_allow_html=True)
        else:
            st.info("Please load a base file first in the Main tab.")
    
    # Tab 4: Asset Transfer
    with tab4:
        st.header("Asset Transfer Management")
        
        transfer_tab1, transfer_tab2 = st.tabs(["Manual Transfer", "Transfer Detection"])
        
        with transfer_tab1:
            st.subheader("Manual Asset Transfer")
            
            if st.session_state.base_df is not None:
                # Display base file for manual selection
                st.dataframe(st.session_state.base_df, use_container_width=True)
                
                # Transfer controls
                new_owner = st.text_input("New Asset Owner", placeholder="Enter new owner name")
                
                col1, col2 = st.columns(2)
                with col1:
                    asset_id_search = st.text_input("Search Asset ID", placeholder="Enter Asset ID to search")
                with col2:
                    if st.button("Search Asset"):
                        if asset_id_search:
                            # Search logic would go here
                            st.info(f"Searching for Asset ID: {asset_id_search}")
                
                if st.button("Transfer Selected Assets", type="primary"):
                    if new_owner:
                        st.success(f"Transfer to {new_owner} would be processed here")
                    else:
                        st.warning("Please enter a new asset owner")
            else:
                st.info("Please load a base file first.")
        
        with transfer_tab2:
            st.subheader("Automatic Transfer Detection")
            
            col1, col2 = st.columns(2)
            
            with col1:
                st.markdown("#### Old File (e.g., November)")
                old_file = st.file_uploader("Upload old file", type=['csv', 'xlsx', 'xls'], key="old_file")
            
            with col2:
                st.markdown("#### New File (e.g., December)")
                new_file = st.file_uploader("Upload new file", type=['csv', 'xlsx', 'xls'], key="new_file")
            
            if old_file and new_file:
                try:
                    # Load files
                    if old_file.name.endswith('.csv'):
                        old_df = pd.read_csv(old_file)
                    else:
                        old_df = pd.read_excel(old_file)
                    
                    if new_file.name.endswith('.csv'):
                        new_df = pd.read_csv(new_file)
                    else:
                        new_df = pd.read_excel(new_file)
                    
                    old_df = standardize_column_names(old_df)
                    new_df = standardize_column_names(new_df)
                    
                    st.session_state.old_df = old_df
                    st.session_state.new_df = new_df
                    
                    st.success(f"Files loaded: Old({len(old_df)}), New({len(new_df)})")
                    
                    if st.button("Compare Files for Transfers", type="primary"):
                        # Clean asset IDs
                        old_clean_ids = {}
                        for idx, row in old_df.iterrows():
                            if 'Asset ID' in row and pd.notna(row['Asset ID']):
                                cleaned_id = clean_asset_id(row['Asset ID'])
                                if cleaned_id:
                                    old_clean_ids[cleaned_id] = idx
                        
                        new_clean_ids = set()
                        for idx, row in new_df.iterrows():
                            if 'Asset ID' in row and pd.notna(row['Asset ID']):
                                cleaned_id = clean_asset_id(row['Asset ID'])
                                if cleaned_id:
                                    new_clean_ids.add(cleaned_id)
                        
                        # Find transferred assets
                        transferred_indices = []
                        for cleaned_id, old_idx in old_clean_ids.items():
                            if cleaned_id not in new_clean_ids:
                                transferred_indices.append(old_idx)
                        
                        # Create transferred assets dataframe
                        if transferred_indices:
                            transferred_df = old_df.iloc[transferred_indices].copy()
                            transferred_df['Status'] = 'Transferred (Missing in new file)'
                            st.session_state.transferred_assets_df = transferred_df
                            
                            st.success(f"Found {len(transferred_indices)} transferred assets!")
                            
                            # Display results
                            st.dataframe(transferred_df, use_container_width=True)
                            
                            # Download link
                            if st.button("Export Transfer Results"):
                                download_link = create_download_link(transferred_df, "transferred_assets")
                                if download_link:
                                    st.markdown(download_link, unsafe_allow_html=True)
                        else:
                            st.info("No transferred assets detected.")
                
                except Exception as e:
                    st.error(f"Error processing files: {str(e)}")

if __name__ == "__main__":
    main()