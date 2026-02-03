import streamlit as st
import pandas as pd
import plotly.express as px
import io
import zipfile
from datetime import datetime

# --- PAGE CONFIGURATION ---
st.set_page_config(page_title="Westbound Intelligence Hub", layout="wide", page_icon="✈️", initial_sidebar_state="collapsed")

# --- MODERN MINIMAL CSS STYLING ---
st.markdown("""
<style>
    /* Dark Background */
    .stApp {
        background-color: #0f172a;
    }
    
    .main .block-container {
        padding-top: 2rem;
        padding-bottom: 2rem;
        background-color: #0f172a;
    }
    
    /* Main Header */
    .main-header {
        font-size: 36px; 
        color: #60a5fa; 
        font-weight: 600;
        margin-bottom: 8px;
    }
    
    .sub-header {
        font-size: 14px; 
        color: #94a3b8;
        margin-bottom: 24px;
        font-weight: 400;
    }
    
    /* Section Header */
    .section-header {
        font-size: 20px;
        color: #e2e8f0;
        font-weight: 600;
        margin: 20px 0 12px 0;
        padding-bottom: 8px;
        border-bottom: 1px solid #334155;
    }
    
    /* Text colors for dark theme */
    h1, h2, h3, h4, h5, h6, p, label, div, span {
        color: #e2e8f0;
    }
    
    /* Button */
    .stButton > button {
        background: #1a5490;
        color: white;
        border: none;
        border-radius: 6px;
        padding: 0.5rem 1.5rem;
        font-weight: 500;
    }
    
    .stButton > button:hover {
        background: #2d7fc4;
    }
    
    /* Tab Styling */
    .stTabs [data-baseweb="tab-list"] {
        gap: 4px;
    }
    
    .stTabs [data-baseweb="tab"] {
        background: #1e293b;
        border-radius: 6px 6px 0 0;
        padding: 10px 20px;
        font-weight: 500;
        color: #94a3b8;
    }
    
    .stTabs [aria-selected="true"] {
        background: #1a5490;
        color: white;
    }
    
    /* File uploader */
    .uploadedFile {
        background: #1e293b;
        border: 1px dashed #475569;
        border-radius: 6px;
    }
    
    /* Metric cards */
    [data-testid="stMetricValue"] {
        color: #e2e8f0;
    }
    
    [data-testid="stMetricLabel"] {
        color: #94a3b8;
    }
    
    /* Dividers */
    hr {
        border-color: #334155;
        margin: 1.5rem 0;
    }
    
    /* Dataframes and tables */
    .dataframe {
        background-color: #1e293b;
    }
    
    /* Selectbox and inputs */
    .stSelectbox label, .stTextInput label, .stFileUploader label {
        color: #e2e8f0;
    }
    
    /* Hide Streamlit Branding */
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    header {visibility: hidden;}
</style>
""", unsafe_allow_html=True)

# --- CLEAN HEADER ---
st.markdown('<p class="main-header">Westbound Intelligence Hub</p>', unsafe_allow_html=True)
st.markdown('<p class="sub-header">Data & Marketing Operations Platform</p>', unsafe_allow_html=True)
st.divider()

# --- HELPER FUNCTIONS ---
def to_excel(df):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Sheet1')
    return output.getvalue()

def create_zip(files_dict):
    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, "a", zipfile.ZIP_DEFLATED, False) as zip_file:
        for file_name, data in files_dict.items():
            zip_file.writestr(file_name, data)
    return zip_buffer.getvalue()

# --- TABS LAYOUT ---
tab1, tab2, tab3, tab4 = st.tabs([
    "Data Laundry", 
    "File Splitter", 
    "Campaign Builder", 
    "Visual Insights"
])

# ==========================================
# TAB 1: DATA LAUNDRY
# ==========================================
with tab1:
    st.markdown('<p class="section-header">Data Laundry</p>', unsafe_allow_html=True)
    st.caption("Clean and format your data: fix capitalization, remove duplicates, and prepare files for Mailchimp or TravelNote.")
    
    clean_file = st.file_uploader("Upload Excel file", type=["xlsx", "xls"], key="clean")
    
    if clean_file:
        try:
            with st.spinner("Loading..."):
                df = pd.read_excel(clean_file)
            
            st.success(f"Loaded: {len(df)} rows, {len(df.columns)} columns")
            
            col1, col2 = st.columns(2)
            with col1:
                fix_caps = st.checkbox("Fix Capitalization", value=True)
                remove_dupes = st.checkbox("Remove Duplicates", value=True)
            with col2:
                calc_lead = st.checkbox("Calculate Lead Times", value=False)
                mailchimp_fmt = st.checkbox("Mailchimp Format", value=False)

            df_original = df.copy()
            
            if fix_caps:
                obj_cols = df.select_dtypes(include=['object']).columns
                for col in obj_cols:
                    try:
                        df[col] = df[col].str.title()
                    except:
                        pass
            
            if remove_dupes:
                email_cols = [c for c in df.columns if 'mail' in c.lower()]
                if email_cols:
                    df = df.drop_duplicates(subset=email_cols[0])
                else:
                    st.warning("Could not auto-detect Email column")

            if calc_lead:
                date_cols = df.select_dtypes(include=['datetime']).columns
                if len(date_cols) > 0:
                    st.info(f"Date columns: {', '.join(list(date_cols))}")

            st.markdown("---")
            st.dataframe(df.head(20), use_container_width=True, height=400)
            
            st.download_button(
                "Download Cleaned File",
                to_excel(df),
                "Cleaned_Data.xlsx",
                type="primary",
                use_container_width=True
            )
        
        except Exception as e:
            st.error(f"Error: {str(e)}")

# ==========================================
# TAB 2: FILE SPLITTER
# ==========================================
with tab2:
    st.markdown('<p class="section-header">File Splitter</p>', unsafe_allow_html=True)
    st.caption("Split one large file into multiple files based on any column (e.g., by Agent or Destination). Downloads as a ZIP file.")
    
    split_file = st.file_uploader("Upload Excel file", type=["xlsx", "xls"], key="split")
    
    if split_file:
        try:
            with st.spinner("Loading..."):
                df_split = pd.read_excel(split_file)
            
            st.success(f"Loaded: {len(df_split)} rows, {len(df_split.columns)} columns")
            
            split_col = st.selectbox("Split by column", df_split.columns)
            
            unique_values = df_split[split_col].dropna().unique()
            col1, col2, col3 = st.columns(3)
            col1.metric("Unique Values", len(unique_values))
            col2.metric("Total Rows", len(df_split))
            col3.metric("Files to Create", len(unique_values))
            
            if st.button("Generate Split Files", type="primary", use_container_width=True):
                files_to_zip = {}
                progress_bar = st.progress(0)
                
                for i, val in enumerate(unique_values):
                    sub_df = df_split[df_split[split_col] == val]
                    excel_bytes = to_excel(sub_df)
                    safe_name = str(val).replace("/", "_").replace("\\", "_").replace(":", "_")
                    files_to_zip[f"{safe_name}_List.xlsx"] = excel_bytes
                    progress_bar.progress((i + 1) / len(unique_values))
                
                zip_data = create_zip(files_to_zip)
                progress_bar.empty()
                
                st.success(f"Created {len(unique_values)} files")
                st.download_button(
                    "Download ZIP",
                    zip_data,
                    f"Split_Files_{datetime.now().strftime('%Y%m%d')}.zip",
                    mime="application/zip",
                    type="primary",
                    use_container_width=True
                )
        
        except Exception as e:
            st.error(f"Error: {str(e)}")

# ==========================================
# TAB 3: CAMPAIGN BUILDER
# ==========================================
with tab3:
    st.markdown('<p class="section-header">Campaign Builder</p>', unsafe_allow_html=True)
    st.caption("Create targeted marketing lists: win-back, niche targeting, high value customers, destination focus, and recent bookers.")
    
    campaign_type = st.radio(
        "Campaign Type",
        ["Win-Back", "Niche Targeting", "High Value Customers", "Destination Focus", "Recent Bookers"],
        horizontal=True
    )
    
    # --- Win-Back: clients who booked before, but not recently ---
    if campaign_type == "Win-Back":
        col1, col2 = st.columns(2)
        old_f = col1.file_uploader("Historical Data", type=["xlsx", "xls"], key="wb_old")
        new_f = col2.file_uploader("Recent Data", type=["xlsx", "xls"], key="wb_new")
        
        if old_f and new_f:
            try:
                with st.spinner("Analyzing..."):
                    df_old = pd.read_excel(old_f)
                    df_new = pd.read_excel(new_f)
                
                cols = [c for c in df_old.columns if 'mail' in c.lower()]
                email_col = st.selectbox("Email Column", df_old.columns, index=df_old.columns.get_loc(cols[0]) if cols else 0)
                
                if st.button("Find Lost Clients", type="primary", use_container_width=True):
                    active = df_new[email_col].unique()
                    lost = df_old[~df_old[email_col].isin(active)].copy()
                    lost = lost.drop_duplicates(subset=[email_col])
                    
                    col1, col2, col3 = st.columns(3)
                    col1.metric("Historical", len(df_old))
                    col2.metric("Recent", len(df_new))
                    col3.metric("Lost Clients", len(lost))
                    
                    if len(lost) > 0:
                        st.dataframe(lost.head(10), use_container_width=True)
                        st.download_button(
                            "Download Win-Back List",
                            to_excel(lost),
                            f"WinBack_{datetime.now().strftime('%Y%m%d')}.xlsx",
                            type="primary",
                            use_container_width=True
                        )
                    else:
                        st.info("No lost clients found")
            
            except Exception as e:
                st.error(f"Error: {str(e)}")
    
    # --- Niche Targeting: based on trip type / category ---
    elif campaign_type == "Niche Targeting":
        niche_file = st.file_uploader("Upload Booking History", type=["xlsx", "xls"], key="niche")
        
        if niche_file:
            try:
                with st.spinner("Loading..."):
                    df_n = pd.read_excel(niche_file)
                
                type_cols = [c for c in df_n.columns if 'type' in c.lower() or 'soort' in c.lower()]
                target_col = st.selectbox("Filter Column", df_n.columns, index=df_n.columns.get_loc(type_cols[0]) if type_cols else 0)
                
                unique_types = df_n[target_col].dropna().unique()
                chosen_niche = st.multiselect("Select Types", unique_types)
                
                if chosen_niche:
                    filtered = df_n[df_n[target_col].isin(chosen_niche)].copy()
                    
                    col1, col2, col3 = st.columns(3)
                    col1.metric("Total", len(df_n))
                    col2.metric("Selected", len(chosen_niche))
                    col3.metric("Target Clients", len(filtered))
                    
                    st.dataframe(filtered.head(10), use_container_width=True)
                    st.download_button(
                        "Download Campaign List",
                        to_excel(filtered),
                        f"Niche_{datetime.now().strftime('%Y%m%d')}.xlsx",
                        type="primary",
                        use_container_width=True
                    )
            
            except Exception as e:
                st.error(f"Error: {str(e)}")

    # --- High Value Customers: based on total spend and number of bookings ---
    elif campaign_type == "High Value Customers":
        hv_file = st.file_uploader("Upload Booking History", type=["xlsx", "xls"], key="hv")

        if hv_file:
            try:
                with st.spinner("Loading..."):
                    df_hv = pd.read_excel(hv_file)

                email_cols = [c for c in df_hv.columns if "mail" in c.lower()]
                price_cols = [c for c in df_hv.columns if "prijs" in c.lower() or "price" in c.lower() or "total" in c.lower() or "revenue" in c.lower()]

                if not email_cols or not price_cols:
                    st.warning("Could not auto-detect email or price columns.")
                else:
                    email_col = st.selectbox(
                        "Email Column",
                        df_hv.columns,
                        index=df_hv.columns.get_loc(email_cols[0]),
                        key="hv_email",
                    )
                    price_col = st.selectbox(
                        "Amount Column",
                        df_hv.columns,
                        index=df_hv.columns.get_loc(price_cols[0]),
                        key="hv_price",
                    )

                    col1, col2 = st.columns(2)
                    with col1:
                        min_total = st.number_input("Minimum total spend", min_value=0.0, value=2000.0, step=100.0)
                    with col2:
                        min_bookings = st.number_input("Minimum bookings", min_value=1, value=2, step=1)

                    if st.button("Build High Value Segment", type="primary", use_container_width=True):
                        agg = df_hv.groupby(email_col)[price_col].agg(["sum", "count"]).reset_index()
                        agg.columns = [email_col, "TotalSpend", "Bookings"]
                        seg = agg[(agg["TotalSpend"] >= min_total) & (agg["Bookings"] >= min_bookings)]

                        col1, col2, col3 = st.columns(3)
                        col1.metric("Total Clients", agg.shape[0])
                        col2.metric("High Value Clients", seg.shape[0])
                        col3.metric("Min Spend", f"€{min_total:,.0f}")

                        if len(seg) > 0:
                            st.dataframe(seg.head(50), use_container_width=True)
                            st.download_button(
                                "Download High Value List",
                                to_excel(seg),
                                f"HighValue_{datetime.now().strftime('%Y%m%d')}.xlsx",
                                type="primary",
                                use_container_width=True,
                            )
                        else:
                            st.info("No clients match the selected thresholds.")

            except Exception as e:
                st.error(f"Error: {str(e)}")

    # --- Destination Focus: based on destination column ---
    elif campaign_type == "Destination Focus":
        dest_file = st.file_uploader("Upload Booking History", type=["xlsx", "xls"], key="dest")

        if dest_file:
            try:
                with st.spinner("Loading..."):
                    df_d = pd.read_excel(dest_file)

                dest_cols = [c for c in df_d.columns if "bestemming" in c.lower() or "dest" in c.lower()]
                email_cols = [c for c in df_d.columns if "mail" in c.lower()]

                if not dest_cols or not email_cols:
                    st.warning("Could not auto-detect destination or email columns.")
                else:
                    dest_col = st.selectbox(
                        "Destination Column",
                        df_d.columns,
                        index=df_d.columns.get_loc(dest_cols[0]),
                        key="dest_col",
                    )
                    email_col = st.selectbox(
                        "Email Column",
                        df_d.columns,
                        index=df_d.columns.get_loc(email_cols[0]),
                        key="dest_email",
                    )

                    destinations = df_d[dest_col].dropna().unique()
                    selected_dest = st.multiselect("Select Destinations", destinations)

                    if selected_dest:
                        seg_df = df_d[df_d[dest_col].isin(selected_dest)].copy()
                        seg = seg_df[email_col].dropna().drop_duplicates().to_frame().reset_index(drop=True)
                        seg.columns = [email_col]

                        col1, col2, col3 = st.columns(3)
                        col1.metric("Total Rows", len(df_d))
                        col2.metric("Unique Destinations", len(destinations))
                        col3.metric("Target Clients", len(seg))

                        st.dataframe(seg.head(50), use_container_width=True)
                        st.download_button(
                            "Download Destination List",
                            to_excel(seg),
                            f"Destination_{datetime.now().strftime('%Y%m%d')}.xlsx",
                            type="primary",
                            use_container_width=True,
                        )

            except Exception as e:
                st.error(f"Error: {str(e)}")

    # --- Recent Bookers: clients who booked in the last N months ---
    elif campaign_type == "Recent Bookers":
        recent_file = st.file_uploader("Upload Booking History", type=["xlsx", "xls"], key="recent")

        if recent_file:
            try:
                with st.spinner("Loading..."):
                    df_r = pd.read_excel(recent_file)

                email_cols = [c for c in df_r.columns if "mail" in c.lower()]
                date_cols = [c for c in df_r.columns if "date" in c.lower() or "datum" in c.lower() or "booking" in c.lower()]

                if not email_cols or not date_cols:
                    st.warning("Could not auto-detect email or date columns.")
                else:
                    email_col = st.selectbox(
                        "Email Column",
                        df_r.columns,
                        index=df_r.columns.get_loc(email_cols[0]),
                        key="recent_email",
                    )
                    date_col = st.selectbox(
                        "Date Column",
                        df_r.columns,
                        index=df_r.columns.get_loc(date_cols[0]),
                        key="recent_date",
                    )

                    months_back = st.slider("Look back (months)", 1, 24, 6)

                    if st.button("Build Recent Bookers Segment", type="primary", use_container_width=True):
                        df_r["_date_parsed"] = pd.to_datetime(df_r[date_col], errors="coerce")
                        df_clean = df_r.dropna(subset=["_date_parsed"])

                        if len(df_clean) == 0:
                            st.warning("No valid dates found in selected column.")
                        else:
                            cutoff = pd.Timestamp(datetime.now()) - pd.DateOffset(months=months_back)
                            recent_df = df_clean[df_clean["_date_parsed"] >= cutoff]
                            seg = recent_df[email_col].dropna().drop_duplicates().to_frame().reset_index(drop=True)
                            seg.columns = [email_col]

                            col1, col2 = st.columns(2)
                            col1.metric("Total Clients", df_r[email_col].dropna().drop_duplicates().shape[0])
                            col2.metric("Recent Bookers", seg.shape[0])

                            st.dataframe(seg.head(50), use_container_width=True)
                            st.download_button(
                                "Download Recent Bookers List",
                                to_excel(seg),
                                f"Recent_{datetime.now().strftime('%Y%m%d')}.xlsx",
                                type="primary",
                                use_container_width=True,
                            )

            except Exception as e:
                st.error(f"Error: {str(e)}")

# ==========================================
# TAB 4: VISUAL INSIGHTS
# ==========================================
with tab4:
    st.markdown('<p class="section-header">Visual Insights</p>', unsafe_allow_html=True)
    st.caption("Analyze your booking data with interactive charts: revenue trends, destination performance, agent metrics, and booking patterns.")
    
    viz_file = st.file_uploader("Upload Excel file", type=["xlsx", "xls"], key="viz")
    
    if viz_file:
        try:
            with st.spinner("Loading..."):
                df_viz = pd.read_excel(viz_file)
            
            st.success(f"Loaded: {len(df_viz)} records")
            
            # Auto-detect common columns
            dest_cols = [c for c in df_viz.columns if 'bestemming' in c.lower() or 'dest' in c.lower()]
            price_cols = [c for c in df_viz.columns if 'prijs' in c.lower() or 'price' in c.lower() or 'total' in c.lower() or 'revenue' in c.lower()]
            date_cols = [c for c in df_viz.columns if 'date' in c.lower() or 'datum' in c.lower() or 'booking' in c.lower() or 'departure' in c.lower() or 'vertrek' in c.lower()]
            agent_cols = [c for c in df_viz.columns if 'agent' in c.lower() or 'advisor' in c.lower() or 'medewerker' in c.lower()]
            type_cols = [c for c in df_viz.columns if 'type' in c.lower() or 'soort' in c.lower() or 'category' in c.lower()]
            
            col1, col2, col3, col4 = st.columns(4)
            col1.metric("Records", len(df_viz))
            col2.metric("Columns", len(df_viz.columns))
            
            if price_cols:
                try:
                    price_col = price_cols[0]
                    total_revenue = df_viz[price_col].sum()
                    avg_booking = df_viz[price_col].mean()
                    col3.metric("Total Revenue", f"€{total_revenue:,.0f}" if total_revenue < 1000000 else f"€{total_revenue/1000000:.1f}M")
                    col4.metric("Avg Booking", f"€{avg_booking:,.0f}")
                except:
                    pass
            
        except Exception as e:
            st.error(f"Error: {str(e)}")
            df_viz = None
        
        if 'df_viz' in locals() and df_viz is not None:
            st.divider()
        
        viz_options = [
            "Overview",
            "Time Series",
            "Top Performers",
            "Revenue Analysis",
            "Geographic",
            "Booking Patterns",
            "Agent Performance"
        ]
        selected_viz = st.selectbox("Analysis View", viz_options)
        
        if selected_viz == "Overview":
            
            # Row 1: Top Destinations & Revenue Distribution
            col1, col2 = st.columns(2)
            
            with col1:
                if dest_cols:
                    dest_col = dest_cols[0]
                    top_dests = df_viz[dest_col].value_counts().head(10).reset_index()
                    top_dests.columns = ['Destination', 'Count']
                    fig = px.bar(top_dests, x='Count', y='Destination', orientation='h', 
                               title="Top 10 Destinations", color='Count',
                               color_continuous_scale='Blues')
                    fig.update_layout(yaxis={'categoryorder':'total ascending'})
                    st.plotly_chart(fig, use_container_width=True)
                else:
                    st.info("No destination column detected")
            
            with col2:
                if price_cols and dest_cols:
                    price_col = price_cols[0]
                    dest_col = dest_cols[0]
                    rev_by_dest = df_viz.groupby(dest_col)[price_col].sum().sort_values(ascending=False).head(10).reset_index()
                    rev_by_dest.columns = ['Destination', 'Revenue']
                    fig = px.pie(rev_by_dest, values='Revenue', names='Destination', 
                               title="Revenue Share by Destination (Top 10)")
                    st.plotly_chart(fig, use_container_width=True)
                elif price_cols:
                    price_col = price_cols[0]
                    st.info("Upload data with destination column for revenue breakdown")
            
            # Row 2: Trip Type Analysis
            if type_cols:
                col1, col2 = st.columns(2)
                with col1:
                    type_col = type_cols[0]
                    type_counts = df_viz[type_col].value_counts().reset_index()
                    type_counts.columns = ['Trip Type', 'Count']
                    fig = px.bar(type_counts, x='Trip Type', y='Count', 
                               title="Bookings by Trip Type", color='Count',
                               color_continuous_scale='Viridis')
                    st.plotly_chart(fig, use_container_width=True)
                
                with col2:
                    if price_cols:
                        price_col = price_cols[0]
                        rev_by_type = df_viz.groupby(type_col)[price_col].sum().reset_index()
                        rev_by_type.columns = ['Trip Type', 'Revenue']
                        fig = px.pie(rev_by_type, values='Revenue', names='Trip Type',
                                   title="Revenue by Trip Type")
                        st.plotly_chart(fig, use_container_width=True)
        
        elif selected_viz == "Time Series":
            
            if date_cols:
                date_col = st.selectbox("Select Date Column", date_cols, key="ts_date")
                
                try:
                    # Convert to datetime
                    df_viz['_date_parsed'] = pd.to_datetime(df_viz[date_col], errors='coerce')
                    df_viz_clean = df_viz.dropna(subset=['_date_parsed'])
                    
                    if len(df_viz_clean) > 0:
                        # Group by time period
                        period = st.radio("Time Period", ["Daily", "Weekly", "Monthly", "Quarterly"], horizontal=True, key="ts_period")
                        
                        if period == "Daily":
                            df_viz_clean['_period'] = df_viz_clean['_date_parsed'].dt.date
                        elif period == "Weekly":
                            df_viz_clean['_period'] = df_viz_clean['_date_parsed'].dt.to_period('W').astype(str)
                        elif period == "Monthly":
                            df_viz_clean['_period'] = df_viz_clean['_date_parsed'].dt.to_period('M').astype(str)
                        else:
                            df_viz_clean['_period'] = df_viz_clean['_date_parsed'].dt.to_period('Q').astype(str)
                        
                        col1, col2 = st.columns(2)
                        
                        with col1:
                            # Bookings over time
                            bookings_ts = df_viz_clean.groupby('_period').size().reset_index()
                            bookings_ts.columns = ['Period', 'Bookings']
                            fig = px.line(bookings_ts, x='Period', y='Bookings', 
                                        title=f"Bookings Over Time ({period})", markers=True)
                            fig.update_traces(line_color='#004d99', line_width=3)
                            st.plotly_chart(fig, use_container_width=True)
                        
                        with col2:
                            # Revenue over time (if available)
                            if price_cols:
                                price_col = price_cols[0]
                                revenue_ts = df_viz_clean.groupby('_period')[price_col].sum().reset_index()
                                revenue_ts.columns = ['Period', 'Revenue']
                                fig = px.area(revenue_ts, x='Period', y='Revenue',
                                            title=f"Revenue Over Time ({period})")
                                fig.update_traces(fill='tonexty', line_color='#0066cc')
                                st.plotly_chart(fig, use_container_width=True)
                            else:
                                st.info("No price column detected for revenue analysis")
                        
                        # Combined view
                        if price_cols:
                            price_col = price_cols[0]
                            combined = df_viz_clean.groupby('_period').agg({
                                price_col: 'sum',
                                '_date_parsed': 'count'
                            }).reset_index()
                            combined.columns = ['Period', 'Revenue', 'Bookings']
                            combined['Avg Booking Value'] = combined['Revenue'] / combined['Bookings']
                            
                            fig = px.scatter(combined, x='Bookings', y='Revenue', size='Avg Booking Value',
                                           hover_data=['Period'], title="Revenue vs Bookings Relationship",
                                           color='Avg Booking Value', color_continuous_scale='Viridis')
                            st.plotly_chart(fig, use_container_width=True)
                    else:
                        st.warning("Could not parse dates from selected column")
                except Exception as e:
                    st.error(f"Error processing dates: {str(e)}")
            else:
                st.warning("No date columns detected. Upload data with date information for time series analysis.")
        
        elif selected_viz == "Top Performers":
            
            group_by_col = st.selectbox("Analyze Top Performers By:", df_viz.columns, key="top_perf")
            top_n = st.slider("Show Top N", 5, 20, 10, key="top_n")
            
            col1, col2 = st.columns(2)
            
            with col1:
                # Top by count
                top_by_count = df_viz[group_by_col].value_counts().head(top_n).reset_index()
                top_by_count.columns = [group_by_col, 'Count']
                fig = px.bar(top_by_count, x='Count', y=group_by_col, orientation='h',
                           title=f"Top {top_n} by Booking Count", color='Count',
                           color_continuous_scale='Blues')
                fig.update_layout(yaxis={'categoryorder':'total ascending'})
                st.plotly_chart(fig, use_container_width=True)
            
            with col2:
                # Top by revenue (if available)
                if price_cols:
                    price_col = price_cols[0]
                    top_by_rev = df_viz.groupby(group_by_col)[price_col].sum().sort_values(ascending=False).head(top_n).reset_index()
                    top_by_rev.columns = [group_by_col, 'Revenue']
                    fig = px.bar(top_by_rev, x='Revenue', y=group_by_col, orientation='h',
                               title=f"Top {top_n} by Revenue", color='Revenue',
                               color_continuous_scale='Greens')
                    fig.update_layout(yaxis={'categoryorder':'total ascending'})
                    st.plotly_chart(fig, use_container_width=True)
                else:
                    st.info("No price column for revenue analysis")
        
        elif selected_viz == "Revenue Analysis":
            
            if price_cols:
                price_col = price_cols[0]
                
                col1, col2, col3 = st.columns(3)
                total_rev = df_viz[price_col].sum()
                avg_rev = df_viz[price_col].mean()
                median_rev = df_viz[price_col].median()
                col1.metric("Total Revenue", f"€{total_rev:,.0f}")
                col2.metric("Average Booking", f"€{avg_rev:,.0f}")
                col3.metric("Median Booking", f"€{median_rev:,.0f}")
                
                # Revenue distribution
                col1, col2 = st.columns(2)
                
                with col1:
                    fig = px.histogram(df_viz, x=price_col, nbins=50, 
                                     title="Revenue Distribution", 
                                     labels={price_col: 'Booking Value (€)'})
                    st.plotly_chart(fig, use_container_width=True)
                
                with col2:
                    # Box plot
                    fig = px.box(df_viz, y=price_col, title="Revenue Distribution (Box Plot)")
                    st.plotly_chart(fig, use_container_width=True)
                
                # Revenue by different dimensions
                group_dimension = st.selectbox("Group Revenue By:", df_viz.columns, key="rev_group")
                rev_by_dim = df_viz.groupby(group_dimension)[price_col].agg(['sum', 'mean', 'count']).reset_index()
                rev_by_dim.columns = [group_dimension, 'Total Revenue', 'Avg Revenue', 'Count']
                rev_by_dim = rev_by_dim.sort_values('Total Revenue', ascending=False).head(15)
                
                fig = px.bar(rev_by_dim, x=group_dimension, y='Total Revenue',
                           title=f"Revenue by {group_dimension}", color='Avg Revenue',
                           color_continuous_scale='Viridis',
                           hover_data=['Count', 'Avg Revenue'])
                fig.update_xaxes(tickangle=45)
                st.plotly_chart(fig, use_container_width=True)
            else:
                st.warning("No price/revenue column detected")
        
        elif selected_viz == "Geographic":
            
            if dest_cols:
                dest_col = dest_cols[0]
                
                col1, col2 = st.columns(2)
                
                with col1:
                    # Destination heatmap by count
                    dest_counts = df_viz[dest_col].value_counts().reset_index()
                    dest_counts.columns = ['Destination', 'Count']
                    fig = px.treemap(dest_counts, path=['Destination'], values='Count',
                                   title="Destination Popularity (Treemap)",
                                   color='Count', color_continuous_scale='Blues')
                    st.plotly_chart(fig, use_container_width=True)
                
                with col2:
                    if price_cols:
                        price_col = price_cols[0]
                        dest_rev = df_viz.groupby(dest_col)[price_col].sum().reset_index()
                        dest_rev.columns = ['Destination', 'Revenue']
                        dest_rev = dest_rev.sort_values('Revenue', ascending=False).head(15)
                        fig = px.sunburst(dest_rev, path=['Destination'], values='Revenue',
                                        title="Revenue by Destination (Sunburst)")
                        st.plotly_chart(fig, use_container_width=True)
                
                # Detailed destination table
                if price_cols:
                    price_col = price_cols[0]
                    dest_analysis = df_viz.groupby(dest_col).agg({
                        price_col: ['sum', 'mean', 'count']
                    }).reset_index()
                    dest_analysis.columns = ['Destination', 'Total Revenue', 'Avg Booking', 'Bookings']
                    dest_analysis = dest_analysis.sort_values('Total Revenue', ascending=False)
                    st.dataframe(dest_analysis, use_container_width=True)
            else:
                st.warning("No destination column detected")
        
        elif selected_viz == "Booking Patterns":
            
            if date_cols:
                date_col = st.selectbox("Select Date Column", date_cols, key="pattern_date")
                
                try:
                    df_viz['_date_parsed'] = pd.to_datetime(df_viz[date_col], errors='coerce')
                    df_viz_clean = df_viz.dropna(subset=['_date_parsed'])
                    
                    if len(df_viz_clean) > 0:
                        col1, col2 = st.columns(2)
                        
                        with col1:
                            # Bookings by day of week
                            df_viz_clean['_day_of_week'] = df_viz_clean['_date_parsed'].dt.day_name()
                            day_order = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday']
                            bookings_by_day = df_viz_clean['_day_of_week'].value_counts().reindex(day_order, fill_value=0).reset_index()
                            bookings_by_day.columns = ['Day of Week', 'Bookings']
                            fig = px.bar(bookings_by_day, x='Day of Week', y='Bookings',
                                       title="Bookings by Day of Week", color='Bookings',
                                       color_continuous_scale='Blues')
                            st.plotly_chart(fig, use_container_width=True)
                        
                        with col2:
                            # Bookings by month
                            df_viz_clean['_month'] = df_viz_clean['_date_parsed'].dt.month_name()
                            month_order = ['January', 'February', 'March', 'April', 'May', 'June',
                                         'July', 'August', 'September', 'October', 'November', 'December']
                            bookings_by_month = df_viz_clean['_month'].value_counts().reindex(month_order, fill_value=0).reset_index()
                            bookings_by_month.columns = ['Month', 'Bookings']
                            fig = px.bar(bookings_by_month, x='Month', y='Bookings',
                                       title="Bookings by Month", color='Bookings',
                                       color_continuous_scale='Viridis')
                            fig.update_xaxes(tickangle=45)
                            st.plotly_chart(fig, use_container_width=True)
                    else:
                        st.warning("Could not parse dates")
                except Exception as e:
                    st.error(f"Error: {str(e)}")
            else:
                st.warning("No date columns detected")
        
        elif selected_viz == "Agent Performance":
            
            if agent_cols:
                agent_col = agent_cols[0]
                
                if price_cols:
                    price_col = price_cols[0]
                    agent_perf = df_viz.groupby(agent_col).agg({
                        price_col: ['sum', 'mean', 'count']
                    }).reset_index()
                    agent_perf.columns = [agent_col, 'Total Revenue', 'Avg Booking', 'Bookings']
                    agent_perf = agent_perf.sort_values('Total Revenue', ascending=False)
                    
                    col1, col2 = st.columns(2)
                    
                    with col1:
                        fig = px.bar(agent_perf.head(15), x='Total Revenue', y=agent_col, orientation='h',
                                   title="Top Agents by Revenue", color='Avg Booking',
                                   color_continuous_scale='Greens',
                                   hover_data=['Bookings'])
                        fig.update_layout(yaxis={'categoryorder':'total ascending'})
                        st.plotly_chart(fig, use_container_width=True)
                    
                    with col2:
                        # Scatter: Bookings vs Revenue
                        fig = px.scatter(agent_perf, x='Bookings', y='Total Revenue', size='Avg Booking',
                                       hover_name=agent_col, title="Agent Performance: Bookings vs Revenue",
                                       color='Avg Booking', color_continuous_scale='Viridis')
                        st.plotly_chart(fig, use_container_width=True)
                    
                    st.dataframe(agent_perf, use_container_width=True)
                else:
                    # Just count analysis
                    agent_counts = df_viz[agent_col].value_counts().reset_index()
                    agent_counts.columns = [agent_col, 'Bookings']
                    fig = px.bar(agent_counts.head(15), x='Bookings', y=agent_col, orientation='h',
                               title="Top Agents by Booking Count", color='Bookings',
                               color_continuous_scale='Blues')
                    fig.update_layout(yaxis={'categoryorder':'total ascending'})
                    st.plotly_chart(fig, use_container_width=True)
            else:
                st.warning("No agent/advisor column detected")