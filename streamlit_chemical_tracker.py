import streamlit as st
import pandas as pd
import re
from datetime import datetime
import json
import io

# Page configuration
st.set_page_config(
    page_title="Chemical Request Tracker",
    page_icon="🧪",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS
st.markdown("""
    <style>
    .main-header {
        font-size: 2.5rem;
        font-weight: bold;
        color: #1f77b4;
        margin-bottom: 0.5rem;
    }
    .metric-card {
        background-color: #f0f2f6;
        padding: 1rem;
        border-radius: 0.5rem;
        border-left: 4px solid #1f77b4;
    }
    .status-pending { color: #ff9800; font-weight: bold; }
    .status-approved { color: #2196f3; font-weight: bold; }
    .status-ordered { color: #9c27b0; font-weight: bold; }
    .status-received { color: #4caf50; font-weight: bold; }
    .status-cancelled { color: #f44336; font-weight: bold; }
    </style>
""", unsafe_allow_html=True)

# Initialize session state
if 'requests_df' not in st.session_state:
    st.session_state.requests_df = pd.DataFrame(columns=[
        'Request_ID', 'Timestamp', 'Requester', 'Email', 'Department', 
        'Request_Date', 'Chemical_Name', 'Quantity', 'CAS_Number', 
        'Status', 'Assigned_To', 'Notes', 'Last_Updated'
    ])

if 'request_counter' not in st.session_state:
    st.session_state.request_counter = 1000

# Functions
def parse_email(email_text):
    """Parse email content and extract chemical request information"""
    requests = []
    
    # Extract requester info
    requester_match = re.search(r'From:\s*(.+?)(?:\n|<|$)', email_text, re.I)
    requester = requester_match.group(1).strip() if requester_match else "Unknown"
    
    # Extract email
    email_match = re.search(r'<(.+?@.+?)>|([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})', email_text)
    email = email_match.group(1) or email_match.group(2) if email_match else ""
    
    # Extract department
    dept_match = re.search(r'Department:\s*(.+)', email_text, re.I)
    department = dept_match.group(1).strip() if dept_match else ""
    
    # Extract date
    date_match = re.search(r'(?:Request )?Date:\s*(.+)', email_text, re.I)
    request_date = date_match.group(1).strip() if date_match else datetime.now().strftime('%Y-%m-%d')
    
    # Extract chemicals - multiple patterns
    chemical_section = None
    patterns = [
        r'Chemical(?:s)?:\s*(.+?)(?=\n\n|\Z)',
        r'Item(?:s)?:\s*(.+?)(?=\n\n|\Z)',
        r'Request(?:ing)?:\s*(.+?)(?=\n\n|\Z)',
        r'Materials?:\s*(.+?)(?=\n\n|\Z)'
    ]
    
    for pattern in patterns:
        match = re.search(pattern, email_text, re.I | re.DOTALL)
        if match:
            chemical_section = match.group(1)
            break
    
    if chemical_section:
        lines = chemical_section.split('\n')
        for line in lines:
            line = line.strip()
            if not line or re.match(r'^(from|to|date|department|subject):', line, re.I):
                continue
            
            # Extract CAS number
            cas_match = re.search(r'\b(\d{2,7}-\d{2}-\d)\b', line)
            cas = cas_match.group(1) if cas_match else "N/A"
            
            # Extract quantity
            qty_match = re.search(r'(\d+(?:\.\d+)?)\s*(ml|l|g|kg|mg|µl|µg|mol|mL|L|M)\b', line, re.I)
            quantity = qty_match.group(0) if qty_match else "Not specified"
            
            # Extract chemical name (what's left after removing CAS and quantity)
            name = line
            if cas_match:
                name = name.replace(cas_match.group(0), '')
            if qty_match:
                name = name.replace(qty_match.group(0), '')
            
            # Clean up name
            name = re.sub(r'^[-•*\d.)\s]+', '', name).strip()
            name = re.sub(r'[,;]\s*$', '', name).strip()
            
            if name:
                st.session_state.request_counter += 1
                requests.append({
                    'Request_ID': f'REQ-{st.session_state.request_counter}',
                    'Timestamp': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                    'Requester': requester,
                    'Email': email,
                    'Department': department,
                    'Request_Date': request_date,
                    'Chemical_Name': name,
                    'Quantity': quantity,
                    'CAS_Number': cas,
                    'Status': 'Pending',
                    'Assigned_To': '',
                    'Notes': '',
                    'Last_Updated': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                })
    
    return requests

def update_request_status(request_id, new_status, assigned_to=None, notes=None):
    """Update the status of a request"""
    mask = st.session_state.requests_df['Request_ID'] == request_id
    st.session_state.requests_df.loc[mask, 'Status'] = new_status
    st.session_state.requests_df.loc[mask, 'Last_Updated'] = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    
    if assigned_to:
        st.session_state.requests_df.loc[mask, 'Assigned_To'] = assigned_to
    if notes:
        st.session_state.requests_df.loc[mask, 'Notes'] = notes

def export_to_excel(df):
    """Export dataframe to Excel with formatting"""
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Chemical Requests')
        
        # Get the worksheet
        worksheet = writer.sheets['Chemical Requests']
        
        # Auto-adjust column widths
        for column in worksheet.columns:
            max_length = 0
            column = [cell for cell in column]
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(cell.value)
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            worksheet.column_dimensions[column[0].column_letter].width = adjusted_width
    
    return output.getvalue()

# Main App
st.markdown('<p class="main-header">🧪 Chemical Request Tracker</p>', unsafe_allow_html=True)
st.markdown("**Procurement Management System** | Track chemical requests from email to delivery")

# Sidebar
with st.sidebar:
    st.header("📊 Dashboard")
    
    if not st.session_state.requests_df.empty:
        total_requests = len(st.session_state.requests_df)
        total_chemicals = st.session_state.requests_df['Request_ID'].nunique()
        
        status_counts = st.session_state.requests_df['Status'].value_counts()
        
        st.metric("Total Requests", total_requests)
        st.metric("Unique Request IDs", total_chemicals)
        
        st.divider()
        st.subheader("Status Breakdown")
        for status in ['Pending', 'Approved', 'Ordered', 'Received', 'Cancelled']:
            count = status_counts.get(status, 0)
            st.metric(status, count)
    else:
        st.info("No requests yet. Add your first request!")
    
    st.divider()
    
    # Data management
    st.subheader("💾 Data Management")
    
    if st.button("🔄 Reset All Data", type="secondary"):
        if st.checkbox("Confirm reset?"):
            st.session_state.requests_df = pd.DataFrame(columns=[
                'Request_ID', 'Timestamp', 'Requester', 'Email', 'Department', 
                'Request_Date', 'Chemical_Name', 'Quantity', 'CAS_Number', 
                'Status', 'Assigned_To', 'Notes', 'Last_Updated'
            ])
            st.session_state.request_counter = 1000
            st.rerun()
    
    # Import/Export
    st.divider()
    uploaded_file = st.file_uploader("📤 Import CSV", type=['csv'])
    if uploaded_file:
        try:
            imported_df = pd.read_csv(uploaded_file)
            st.session_state.requests_df = imported_df
            st.success("Data imported successfully!")
            st.rerun()
        except Exception as e:
            st.error(f"Import failed: {str(e)}")

# Main content tabs
tab1, tab2, tab3, tab4 = st.tabs(["📧 Add Request", "📋 All Requests", "🔍 Search & Filter", "📊 Analytics"])

with tab1:
    st.header("Add New Chemical Request")
    
    col1, col2 = st.columns([2, 1])
    
    with col1:
        st.subheader("Parse Email")
        email_input = st.text_area(
            "Paste email content here:",
            height=300,
            placeholder="""From: John Smith <john.smith@company.com>
Department: Research Lab
Date: 2024-02-09

Chemicals:
- Sodium Chloride, 500g, 7647-14-5
- Ethanol 99%, 1L, 64-17-5
- Acetone, 2L, 67-64-1"""
        )
        
        if st.button("🔍 Parse Email and Add Requests", type="primary"):
            if email_input.strip():
                parsed_requests = parse_email(email_input)
                if parsed_requests:
                    new_df = pd.DataFrame(parsed_requests)
                    st.session_state.requests_df = pd.concat(
                        [st.session_state.requests_df, new_df], 
                        ignore_index=True
                    )
                    st.success(f"✅ Successfully added {len(parsed_requests)} chemical request(s)!")
                    st.rerun()
                else:
                    st.warning("⚠️ No chemicals found in the email. Please check the format.")
            else:
                st.error("Please paste email content first.")
    
    with col2:
        st.subheader("Email Format Guide")
        st.info("""
        **Required fields:**
        - From: Name <email>
        - Department: Dept name
        - Date: YYYY-MM-DD
        
        **Chemicals section:**
        - Chemical name, quantity, CAS
        - One per line
        - Use bullets (-) or numbers
        
        **Example:**
        ```
        From: Jane Doe
        Department: QC Lab
        Date: 2024-02-09
        
        Chemicals:
        - HCl 37%, 500ml, 7647-01-0
        - NaOH pellets, 1kg, 1310-73-2
        ```
        """)

with tab2:
    st.header("All Chemical Requests")
    
    if not st.session_state.requests_df.empty:
        # Action buttons
        col1, col2, col3 = st.columns([1, 1, 2])
        with col1:
            if st.button("📥 Export to Excel"):
                excel_data = export_to_excel(st.session_state.requests_df)
                st.download_button(
                    label="⬇️ Download Excel",
                    data=excel_data,
                    file_name=f"chemical_requests_{datetime.now().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
        
        with col2:
            csv = st.session_state.requests_df.to_csv(index=False).encode('utf-8')
            st.download_button(
                label="📥 Export to CSV",
                data=csv,
                file_name=f"chemical_requests_{datetime.now().strftime('%Y%m%d')}.csv",
                mime="text/csv"
            )
        
        st.divider()
        
        # Display and edit requests
        df_display = st.session_state.requests_df.copy()
        
        # Group by Request ID for better display
        st.subheader(f"📦 Total Requests: {len(df_display)}")
        
        for idx, row in df_display.iterrows():
            with st.expander(f"🧪 {row['Chemical_Name']} - {row['Request_ID']} ({row['Status']})"):
                col1, col2, col3 = st.columns(3)
                
                with col1:
                    st.write("**Requester Info:**")
                    st.write(f"👤 {row['Requester']}")
                    st.write(f"📧 {row['Email']}")
                    st.write(f"🏢 {row['Department']}")
                    st.write(f"📅 Requested: {row['Request_Date']}")
                
                with col2:
                    st.write("**Chemical Details:**")
                    st.write(f"🧪 {row['Chemical_Name']}")
                    st.write(f"📊 Quantity: {row['Quantity']}")
                    st.write(f"🔢 CAS: {row['CAS_Number']}")
                
                with col3:
                    st.write("**Status & Assignment:**")
                    
                    new_status = st.selectbox(
                        "Status",
                        ['Pending', 'Approved', 'Ordered', 'Received', 'Cancelled'],
                        index=['Pending', 'Approved', 'Ordered', 'Received', 'Cancelled'].index(row['Status']),
                        key=f"status_{idx}"
                    )
                    
                    assigned = st.text_input("Assigned to:", value=row['Assigned_To'], key=f"assigned_{idx}")
                    notes = st.text_area("Notes:", value=row['Notes'], key=f"notes_{idx}", height=100)
                    
                    if st.button("💾 Update", key=f"update_{idx}"):
                        update_request_status(row['Request_ID'], new_status, assigned, notes)
                        st.success("Updated!")
                        st.rerun()
                
                st.caption(f"Last updated: {row['Last_Updated']}")
    else:
        st.info("No requests yet. Go to 'Add Request' tab to get started!")

with tab3:
    st.header("Search & Filter Requests")
    
    if not st.session_state.requests_df.empty:
        col1, col2, col3 = st.columns(3)
        
        with col1:
            search_term = st.text_input("🔍 Search (Name, Department, Chemical)", "")
        
        with col2:
            status_filter = st.multiselect(
                "Filter by Status",
                ['Pending', 'Approved', 'Ordered', 'Received', 'Cancelled'],
                default=[]
            )
        
        with col3:
            department_filter = st.multiselect(
                "Filter by Department",
                st.session_state.requests_df['Department'].unique().tolist(),
                default=[]
            )
        
        # Apply filters
        filtered_df = st.session_state.requests_df.copy()
        
        if search_term:
            mask = (
                filtered_df['Requester'].str.contains(search_term, case=False, na=False) |
                filtered_df['Department'].str.contains(search_term, case=False, na=False) |
                filtered_df['Chemical_Name'].str.contains(search_term, case=False, na=False)
            )
            filtered_df = filtered_df[mask]
        
        if status_filter:
            filtered_df = filtered_df[filtered_df['Status'].isin(status_filter)]
        
        if department_filter:
            filtered_df = filtered_df[filtered_df['Department'].isin(department_filter)]
        
        st.subheader(f"Results: {len(filtered_df)} requests")
        
        if not filtered_df.empty:
            st.dataframe(
                filtered_df,
                use_container_width=True,
                hide_index=True,
                column_config={
                    "Status": st.column_config.SelectboxColumn(
                        "Status",
                        options=['Pending', 'Approved', 'Ordered', 'Received', 'Cancelled']
                    )
                }
            )
        else:
            st.info("No results found matching your filters.")
    else:
        st.info("No requests to search. Add some requests first!")

with tab4:
    st.header("Analytics & Reports")
    
    if not st.session_state.requests_df.empty:
        col1, col2 = st.columns(2)
        
        with col1:
            st.subheader("📊 Requests by Status")
            status_data = st.session_state.requests_df['Status'].value_counts()
            st.bar_chart(status_data)
        
        with col2:
            st.subheader("🏢 Requests by Department")
            dept_data = st.session_state.requests_df['Department'].value_counts()
            st.bar_chart(dept_data)
        
        st.divider()
        
        col1, col2 = st.columns(2)
        
        with col1:
            st.subheader("👥 Top Requesters")
            requester_data = st.session_state.requests_df['Requester'].value_counts().head(10)
            st.dataframe(requester_data, use_container_width=True)
        
        with col2:
            st.subheader("🧪 Most Requested Chemicals")
            chem_data = st.session_state.requests_df['Chemical_Name'].value_counts().head(10)
            st.dataframe(chem_data, use_container_width=True)
        
        st.divider()
        
        st.subheader("📅 Recent Activity")
        recent = st.session_state.requests_df.sort_values('Timestamp', ascending=False).head(10)
        st.dataframe(
            recent[['Timestamp', 'Requester', 'Chemical_Name', 'Status']], 
            use_container_width=True,
            hide_index=True
        )
    else:
        st.info("No data available for analytics yet.")

# Footer
st.divider()
st.caption("Chemical Request Tracker v1.0 | Built with Streamlit")
