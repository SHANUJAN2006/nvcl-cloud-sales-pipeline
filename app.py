import streamlit as st
import pandas as pd
import glob
import re

st.set_page_config(
    page_title="Vavuniya Stock & 12-Month Sales Report",
    page_icon="📊",
    layout="wide"
)

# Sidebar Navigation with Button
with st.sidebar:
    st.title("☁️ NVCL Cloud Menu")
    st.markdown("---")
    
    # Navigation State
    if "page" not in st.session_state:
        st.session_state.page = "Sales Report"
        
    if st.button("📊 Sales Report (12-Month Analysis)", use_container_width=True, type="primary" if st.session_state.page == "Sales Report" else "secondary"):
        st.session_state.page = "Sales Report"
        st.rerun()
        
    if st.button("🔍 Live Stock Search", use_container_width=True, type="primary" if st.session_state.page == "Stock Search" else "secondary"):
        st.session_state.page = "Stock Search"
        st.rerun()

    st.markdown("---")
    st.info(
        "**How to add monthly data:**\n"
        "Upload Excel files to GitHub with month & year in the filename (e.g., `30.11.2026.xls`, `31.12.2026.xls`)."
    )
    st.markdown("👨‍💻 **Developer:** SHANUJAN")

# Find all Excel files in GitHub
excel_files = sorted(glob.glob("*.xls*"))

@st.cache_data
def load_clean_stock(file_path):
    engine = "xlrd" if file_path.endswith(".xls") else "openpyxl"
    df = pd.read_excel(file_path, skiprows=2, engine=engine)
    df = df.dropna(axis=1, how="all").dropna(how="all")
    
    clean_cols = [
        "S.No", "Item Code", "Item Description", "Physical Stock", 
        "Remarks", "Extra", "Ref Code", "Description Repeat", 
        "System Stock", "Variance"
    ]
    df.columns = clean_cols[:len(df.columns)]
    df = df[~df["Item Code"].astype(str).str.contains("Table", na=False)]
    
    for col in ["Physical Stock", "System Stock", "Variance"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)
            
    keep_cols = [c for c in ["Item Code", "Item Description", "Physical Stock", "System Stock", "Variance"] if c in df.columns]
    return df[keep_cols]

# Helper function to detect Year and Month from filename (e.g. 30.11.2026)
def parse_file_date(filename):
    match = re.search(r'(\d{2})[.\-_](\d{2})[.\-_](20\d{2})', filename)
    if match:
        return int(match.group(3)), int(match.group(2)) # (Year, Month)
    year_match = re.search(r'(20\d{2})', filename)
    year = int(year_match.group(1)) if year_match else 2026
    return year, 11 # Default fallback

# ==========================================
# PAGE 1: SALES REPORT (12-MONTH ANALYSIS)
# ==========================================
if st.session_state.page == "Sales Report":
    st.title("📊 Annual & 12-Month Sales Analysis Report")
    st.markdown("Select a year below to view all 12 months' data status and analyze fast-moving products.")

    # Year Selector
    selected_year = st.selectbox("📅 Select Year (வருடத்தைத் தேர்ந்தெடுக்கவும்):", [2026, 2027, 2028], index=0)

    months_list = [
        (1, "January"), (2, "February"), (3, "March"), (4, "April"),
        (5, "May"), (6, "June"), (7, "July"), (8, "August"),
        (9, "September"), (10, "October"), (11, "November"), (12, "December")
    ]

    # Map uploaded files to the 12 months of the selected year
    year_files = {}
    for f in excel_files:
        yr, mn = parse_file_date(f)
        if yr == selected_year:
            year_files[mn] = f

    st.markdown(f"### 🗓️ {selected_year} - 12 Months Data Overview")
    
    # Display 12 Months in 2 rows of 6 columns
    row1 = st.columns(6)
    row2 = st.columns(6)
    
    for idx, (m_num, m_name) in enumerate(months_list):
        col = row1[idx] if idx < 6 else row2[idx - 6]
        if m_num in year_files:
            col.success(f"**{m_name}**\n\n🟢 Uploaded")
        else:
            col.info(f"**{m_name}**\n\n⚪ No File")

    st.markdown("---")
    st.subheader(f"🔥 {selected_year} Full Analysis: Fast-Moving Products List (எது கூடுதலாகப் போகிறது)")

    if len(year_files) == 0:
        st.warning(f"No Excel files found for the year {selected_year}. Please upload monthly files to GitHub.")
    else:
        sorted_months = sorted(year_files.keys())
        
        if len(sorted_months) >= 2:
            # Compare earliest month vs latest month in that year for cumulative movement
            first_m = sorted_months[0]
            last_m = sorted_months[-1]
            
            df_start = load_clean_stock(year_files[first_m])
            df_end = load_clean_stock(year_files[last_m])
            
            merged = pd.merge(
                df_start[["Item Code", "Item Description", "System Stock"]],
                df_end[["Item Code", "System Stock"]],
                on="Item Code",
                suffixes=(f" ({months_list[first_m-1][1]})", f" ({months_list[last_m-1][1]})")
            )
            
            col_start = f"System Stock ({months_list[first_m-1][1]})"
            col_end = f"System Stock ({months_list[last_m-1][1]})"
            
            merged["Total Sold / Moved Qty"] = merged[col_start] - merged[col_end]
            ranked_df = merged.sort_values(by="Total Sold / Moved Qty", ascending=False).reset_index(drop=True)
            ranked_df.index += 1 # Rank starting from 1
            
            st.success(f"Analyzed **{len(sorted_months)} months** of data ({months_list[first_m-1][1]} to {months_list[last_m-1][1]} {selected_year}).")
            
            # Bar Chart for Top 10 Fast-Moving Items
            st.bar_chart(ranked_df.head(10).set_index("Item Description")["Total Sold / Moved Qty"])
            
            # Full Ranked List Table
            st.markdown("#### 📋 Complete Fast-Moving Items Ranking (Highest to Lowest)")
            st.dataframe(ranked_df, use_container_width=True, height=500)
            
            # Download Button
            csv = ranked_df.to_csv(index=True).encode('utf-8')
            st.download_button(
                label="📥 Download Full Analysis Report (CSV)",
                data=csv,
                file_name=f"Vavuniya_Sales_Analysis_{selected_year}.csv",
                mime="text/csv"
            )
        else:
            # Only 1 month uploaded so far
            only_m = sorted_months[0]
            m_name = months_list[only_m-1][1]
            st.info(f"Showing data for **{m_name} {selected_year}** (`{year_files[only_m]}`). Once you upload next month's Excel file, it will automatically calculate the exact monthly sales difference!")
            
            df_single = load_clean_stock(year_files[only_m])
            # Rank by highest activity / stock volume
            df_single["Abs Variance"] = df_single["Variance"].abs()
            ranked_single = df_single.sort_values(by=["Abs Variance", "System Stock"], ascending=False).drop(columns=["Abs Variance"]).reset_index(drop=True)
            ranked_single.index += 1
            
            st.bar_chart(ranked_single.head(10).set_index("Item Description")["System Stock"])
            st.markdown(f"#### 📋 {m_name} {selected_year} - Ranked Stock Activity List")
            st.dataframe(ranked_single, use_container_width=True, height=500)

# ==========================================
# PAGE 2: LIVE STOCK SEARCH
# ==========================================
elif st.session_state.page == "Stock Search":
    st.title("🔍 Vavuniya Live Stock Search")
    
    if not excel_files:
        st.warning("No Excel files found.")
    else:
        selected_file = st.selectbox("Select Stock File:", excel_files, index=len(excel_files)-1)
        df = load_clean_stock(selected_file)
        
        search = st.text_input("Search by Item Name or Code:", "")
        if search:
            mask = df.astype(str).apply(lambda row: row.str.contains(search, case=False).any(), axis=1)
            filtered_df = df[mask]
        else:
            filtered_df = df
            
        c1, c2 = st.columns(2)
        c1.metric("Total Items", len(df))
        c2.metric("Matching Items", len(filtered_df))
        
        st.dataframe(filtered_df.astype(str), use_container_width=True, height=500)
