"""
Toast to QuickBooks Converter - Streamlit Web App
Simple drag-and-drop interface for converting Toast data to QuickBooks format
"""

import streamlit as st
import pandas as pd
import numpy as np
from datetime import datetime
import io
import os
import tempfile
import subprocess

# Page config
st.set_page_config(
    page_title="Toast → QuickBooks Converter",
    page_icon="☕",
    layout="centered"
)

# Custom CSS
st.markdown("""
    <style>
    .main-header {
        font-size: 2.5rem;
        font-weight: bold;
        color: #0066CC;
        text-align: center;
        margin-bottom: 0.5rem;
    }
    .sub-header {
        font-size: 1.2rem;
        color: #666;
        text-align: center;
        margin-bottom: 2rem;
    }
    .success-box {
        padding: 1rem;
        background-color: #d4edda;
        border: 1px solid #c3e6cb;
        border-radius: 0.25rem;
        color: #155724;
    }
    .warning-box {
        padding: 1rem;
        background-color: #fff3cd;
        border: 1px solid #ffeaa7;
        border-radius: 0.25rem;
        color: #856404;
    }
    </style>
""", unsafe_allow_html=True)


def parse_date(date_str, year_hint=None):
    """Parse dates in various formats to a standard format"""
    if pd.isna(date_str):
        return None
    
    date_str = str(date_str).strip()
    
    formats = [
        '%m/%d/%Y',
        '%m/%d/%y',
        '%m/%d/%Y %H:%M:%S',
        '%m/%d/%y %H:%M:%S',
    ]
    
    for fmt in formats:
        try:
            parsed = pd.to_datetime(date_str, format=fmt)
            return parsed
        except:
            continue
    
    try:
        return pd.to_datetime(date_str)
    except:
        return None


def load_toast_payout_data(file_content):
    """Load and process Toast payout CSV file"""
    df = pd.read_csv(io.StringIO(file_content.decode('utf-8')))
    
    # Parse dates
    df['Settled date'] = df['Settled date'].apply(parse_date)
    df['Sales period end'] = df['Sales period end'].apply(parse_date)
    
    # Extract just the date from sales period end
    df['Sales Date'] = df['Sales period end'].dt.date
    
    # Keep only necessary columns
    df = df[['Settled date', 'Sales Date', 'Payments', 'Fees', 'Payout']].copy()
    
    return df


def load_accounting_report(file_content, file_name):
    """Load and process the Toast accounting report (XLS/XLSX)"""
    
    # Save to temp file for processing
    with tempfile.NamedTemporaryFile(delete=False, suffix='.xls') as tmp:
        tmp.write(file_content)
        tmp_path = tmp.name
    
    try:
        # Try to read as XLSX first
        try:
            df = pd.read_excel(tmp_path, header=3)
        except:
            # Convert XLS to XLSX using LibreOffice
            output_file = tmp_path.replace('.xls', '.xlsx')
            subprocess.run([
                'libreoffice', '--headless', '--convert-to', 'xlsx',
                tmp_path, '--outdir', tempfile.gettempdir()
            ], capture_output=True, timeout=30)
            df = pd.read_excel(output_file, header=3)
            os.unlink(output_file)
        
        # Parse dates
        df['From'] = df['From'].apply(parse_date)
        df['Sales Date'] = df['From'].dt.date
        
        # Filter for Sales Tax and Tips only
        df = df[df['Description'].isin(['Sales Tax', 'Tips'])].copy()
        
        # Pivot to get Sales Tax and Tips as columns
        df_pivot = df.pivot_table(
            index='Sales Date',
            columns='Description',
            values='Amount',
            aggfunc='sum'
        ).reset_index()
        
        # Make sure we have both columns
        if 'Sales Tax' not in df_pivot.columns:
            df_pivot['Sales Tax'] = 0
        if 'Tips' not in df_pivot.columns:
            df_pivot['Tips'] = 0
        
        return df_pivot
    
    finally:
        # Clean up temp file
        if os.path.exists(tmp_path):
            os.unlink(tmp_path)


def merge_data(toast_df, accounting_df):
    """Merge Toast payout data with accounting report by sales date"""
    
    # Merge on Sales Date
    merged = pd.merge(
        toast_df,
        accounting_df,
        on='Sales Date',
        how='left'
    )
    
    # Fill missing values with 0
    merged['Sales Tax'] = merged['Sales Tax'].fillna(0)
    merged['Tips'] = merged['Tips'].fillna(0)
    
    # Calculate Sales amount: Payments - Sales Tax - Tips
    merged['Sales'] = merged['Payments'] + merged['Sales Tax'] + merged['Tips']
    
    # Convert Sales Tax and Tips to positive for display
    merged['Sales Tax Abs'] = abs(merged['Sales Tax'])
    merged['Tips Abs'] = abs(merged['Tips'])
    
    return merged


def create_quickbooks_journal_entries(merged_df, starting_journal_no, bank_account_name, description_suffix):
    """Create QuickBooks journal entry format from merged data"""
    
    journal_entries = []
    journal_no = starting_journal_no
    
    for idx, row in merged_df.iterrows():
        settled_date = row['Settled date']
        payments = row['Payments']
        sales = row['Sales']
        sales_tax = row['Sales Tax Abs']
        tips = row['Tips Abs']
        
        # Format date as M/D/YYYY
        date_str = settled_date.strftime('%m/%d/%Y') if pd.notna(settled_date) else ''
        
        # Description
        description = f"Sales Deposit Journal Upload {description_suffix}"
        
        # Create 4 lines for this journal entry
        journal_entries.append({
            '*JournalNo': journal_no,
            '*JournalDate': date_str,
            '*AccountName': bank_account_name,
            '*Debits': f"{payments:,.2f}",
            '*Credits': '',
            'Description': description,
            'Name': '',
            'Currency': 'USD',
            'Location': 'Twisted Grounds 1',
            'Class': ''
        })
        
        journal_entries.append({
            '*JournalNo': journal_no,
            '*JournalDate': date_str,
            '*AccountName': 'Sales',
            '*Debits': '',
            '*Credits': f"{sales:,.2f}",
            'Description': description,
            'Name': '',
            'Currency': 'USD',
            'Location': 'Twisted Grounds 1',
            'Class': ''
        })
        
        journal_entries.append({
            '*JournalNo': journal_no,
            '*JournalDate': date_str,
            '*AccountName': 'Sales tax to pay',
            '*Debits': '',
            '*Credits': f"{sales_tax:,.2f}",
            'Description': description,
            'Name': '',
            'Currency': 'USD',
            'Location': 'Twisted Grounds 1',
            'Class': ''
        })
        
        journal_entries.append({
            '*JournalNo': journal_no,
            '*JournalDate': date_str,
            '*AccountName': 'Tips Payable',
            '*Debits': '',
            '*Credits': f"{tips:,.2f}",
            'Description': description,
            'Name': '',
            'Currency': 'USD',
            'Location': 'Twisted Grounds 1',
            'Class': ''
        })
        
        journal_no += 1
    
    return pd.DataFrame(journal_entries)


# ========== STREAMLIT UI ==========

# Header
st.markdown('<div class="main-header">☕ Toast → QuickBooks Converter</div>', unsafe_allow_html=True)
st.markdown('<div class="sub-header">Convert your Toast POS data into QuickBooks journal entries</div>', unsafe_allow_html=True)

# Instructions
with st.expander("📖 How to Use", expanded=False):
    st.markdown("""
    ### Step-by-Step Instructions:
    
    1. **Download your Toast data:**
       - Payout CSV: Reports → Payout Reports → Export as "Payout overview (By payout)"
       - Accounting XLS: Reports → Accounting Reports → Export accounting summary
    
    2. **Upload both files** using the file uploaders below
    
    3. **Configure your settings** (journal number and bank account name)
    
    4. **Click "Convert to QuickBooks"**
    
    5. **Download the generated CSV** and upload it to QuickBooks!
    
    ### What This Tool Does:
    - Matches Toast payout data with accounting reports by date
    - Calculates sales amounts automatically (Payments - Tax - Tips)
    - Creates balanced journal entries (Debits = Credits)
    - Generates QuickBooks-ready CSV format
    """)

st.markdown("---")

# File uploads
st.subheader("📁 Step 1: Upload Your Toast Files")

col1, col2 = st.columns(2)

with col1:
    payout_file = st.file_uploader(
        "Toast Payout CSV",
        type=['csv'],
        help="Download from Toast: Reports → Payout Reports"
    )

with col2:
    accounting_file = st.file_uploader(
        "Toast Accounting XLS",
        type=['xls', 'xlsx'],
        help="Download from Toast: Reports → Accounting Reports"
    )

st.markdown("---")

# Configuration
st.subheader("⚙️ Step 2: Configure Settings")

col1, col2 = st.columns(2)

with col1:
    starting_journal_no = st.number_input(
        "Starting Journal Entry Number",
        min_value=1,
        value=500,
        step=1,
        help="The first journal entry number (will increment for each entry)"
    )

with col2:
    bank_account_name = st.text_input(
        "Bank Account Name",
        value="BlueVine Checking (9599) - 1",
        help="Your bank account name in QuickBooks"
    )

st.markdown("---")

# Convert button
st.subheader("🔄 Step 3: Convert")

if st.button("Convert to QuickBooks", type="primary", use_container_width=True):
    if payout_file is None or accounting_file is None:
        st.error("⚠️ Please upload both files before converting!")
    else:
        try:
            with st.spinner("Converting your files..."):
                # Load data
                toast_df = load_toast_payout_data(payout_file.read())
                payout_file.seek(0)  # Reset file pointer
                
                accounting_df = load_accounting_report(
                    accounting_file.read(),
                    accounting_file.name
                )
                
                # Merge data
                merged_df = merge_data(toast_df, accounting_df)
                
                # Create journal entries
                today = datetime.now().strftime('%m/%d/%Y')
                journal_df = create_quickbooks_journal_entries(
                    merged_df,
                    starting_journal_no,
                    bank_account_name,
                    today
                )
                
                # Store in session state
                st.session_state['journal_df'] = journal_df
                st.session_state['merged_df'] = merged_df
                st.session_state['conversion_complete'] = True
            
            st.success("✅ Conversion complete!")
            
        except Exception as e:
            st.error(f"❌ Error during conversion: {str(e)}")
            st.exception(e)

# Download section
if 'conversion_complete' in st.session_state and st.session_state['conversion_complete']:
    st.markdown("---")
    st.subheader("📥 Step 4: Download & Upload to QuickBooks")
    
    journal_df = st.session_state['journal_df']
    merged_df = st.session_state['merged_df']
    
    # Summary stats
    col1, col2, col3 = st.columns(3)
    with col1:
        st.metric("Journal Entries", len(merged_df))
    with col2:
        st.metric("Total Lines", len(journal_df))
    with col3:
        matched = (merged_df['Sales Tax'] != 0).sum()
        st.metric("Matched w/ Tax/Tips", matched)
    
    # Download button
    csv = journal_df.to_csv(index=False)
    st.download_button(
        label="📥 Download QuickBooks CSV",
        data=csv,
        file_name=f"QuickBooks_Journal_Entries_{datetime.now().strftime('%Y%m%d')}.csv",
        mime="text/csv",
        type="primary",
        use_container_width=True
    )
    
    # Preview
    with st.expander("👀 Preview First 10 Lines"):
        st.dataframe(journal_df.head(10), use_container_width=True)
    
    # Warning about unmatched dates
    if (merged_df['Sales Tax'] == 0).sum() > 0:
        st.markdown(f"""
        <div class="warning-box">
        ⚠️ <strong>Note:</strong> {(merged_df['Sales Tax'] == 0).sum()} entries had no matching tax/tip data. 
        These entries will have $0.00 for sales tax and tips. Please verify your accounting report covers all dates.
        </div>
        """, unsafe_allow_html=True)

st.markdown("---")

# Footer
st.markdown("""
<div style="text-align: center; color: #666; padding: 2rem 0;">
    <small>Built with ❤️ for small business owners • No data is stored or transmitted</small>
</div>
""", unsafe_allow_html=True)
