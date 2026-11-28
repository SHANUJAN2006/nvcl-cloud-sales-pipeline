import streamlit as st
import pandas as pd
import plotly.express as px
import glob

st.set_page_config(
    page_title="Vavuniya Daily & Monthly Sales Analytics",
    page_icon="📊",
    layout="wide"
)

# Sidebar Menu
with st.sidebar:
    st.title("☁️ NVCL Cloud Menu")
    st.markdown("---")
    
    if "page" not in st.session_state:
        st.session_state.page = "Sales Report"
        
    if st.button("📊 Sales Report (12-Month Analysis)", use_container_width=True, type="primary" if st.session_state.page == "Sales Report" else "secondary"):
        st.session_state.page = "Sales Report"
        st.rerun()
        
    if st.button("🔍 Stock & Order Point Check", use_container_width=True, type="primary" if st.session_state.page == "Stock Search" else "secondary"):
        st.session_state.page = "Stock Search"
        st.rerun()

    st.markdown("---")
    st.info("Reads the **'Stock'** sheet at the top and analyzes **Stock, Colo Roofing, Cladding, & STOCK ITEM** with Color Pie Charts below.")
    st.markdown("👨‍💻 **Developer:** SHANUJAN")

excel_files = sorted(glob.glob("*.xls*"))

@st.cache_data
def parse_stock_sheet(file_path):
    engine = "xlrd" if file_path.endswith(".xls") else "openpyxl"
    df_raw = pd.read_excel(file_path, sheet_name="Stock", header=None, engine=engine)
    
    order_status_row = df_raw.iloc[1]  # Row 2: Order Point / OK
    current_stock_row = df_raw.iloc[2] # Row 3: Current Stock
    
    # Forward-fill merged category headers in Row 4 & Row 5
    name_r4 = df_raw.iloc[3].ffill().fillna("").astype(str)
    name_r5 = df_raw.iloc[4].ffill().fillna("").astype(str)
    name_r6 = df_raw.iloc[5].fillna("").astype(str)
    
    daily_df = df_raw.iloc[6:].copy()
    daily_df.rename(columns={0: "Date"}, inplace=True)
    daily_df["Date"] = pd.to_datetime(daily_df["Date"], errors="coerce")
    daily_df = daily_df.dropna(subset=["Date"])
    
    items_summary = []
    
    for col_idx in range(1, df_raw.shape[1]):
        p4 = name_r4.iloc[col_idx].strip()
        p5 = name_r5.iloc[col_idx].strip()
        p6 = name_r6.iloc[col_idx].strip()
        
        parts = []
        for p in [p4, p5, p6]:
            if p and p.lower() != "nan" and p not in parts:
                parts.append(p)
        item_name = " - ".join(parts)
        
        if not item_name:
            continue
            
        order_status = str(order_status_row.iloc[col_idx]).strip()
        if order_status.lower() == "nan":
            order_status = "-"
            
        curr_stock = pd.to_numeric(current_stock_row.iloc[col_idx], errors="coerce")
        curr_stock = 0 if pd.isna(curr_stock) else curr_stock
        
        col_vals = pd.to_numeric(daily_df[col_idx], errors="coerce").fillna(0)
        
        temp_df = pd.DataFrame({
            "Year": daily_df["Date"].dt.year,
            "Month": daily_df["Date"].dt.month,
            "Sold": col_vals.apply(lambda x: abs(x) if x < 0 else 0)
        })
        monthly_grouped = temp_df.groupby(["Year", "Month"])["Sold"].sum().reset_index()
        
        for _, m_row in monthly_grouped.iterrows():
            items_summary.append({
                "Year": int(m_row["Year"]),
                "Month": int(m_row["Month"]),
                "Item Name": item_name,
                "Order Status": order_status,
                "Current Stock": curr_stock,
                "Sold Qty": m_row["Sold"]
            })
            
    return pd.DataFrame(items_summary)

if not excel_files:
    st.warning("No Excel files found in GitHub.")
else:
    latest_file = excel_files[-1]
    
    try:
        full_df = parse_stock_sheet(latest_file)
        
        if st.session_state.page == "Sales Report":
            st.title("📊 Annual & 12-Month Sales Analysis Report")
            st.markdown(f"Analyzing daily minus (`-`) sales entries from **`{latest_file}`** (`Stock` Sheet).")

            available_years = sorted(full_df["Year"].unique(), reverse=True)
            selected_year = st.selectbox("📅 Select Year (வருடத்தைத் தேர்ந்தெடுக்கவும்):", available_years)

            year_df = full_df[full_df["Year"] == selected_year]
            
            months_list = [
                (1, "January"), (2, "February"), (3, "March"), (4, "April"),
                (5, "May"), (6, "June"), (7, "July"), (8, "August"),
                (9, "September"), (10, "October"), (11, "November"), (12, "December")
            ]

            active_months = year_df[year_df["Sold Qty"] > 0]["Month"].unique().tolist()

            st.markdown(f"### 🗓️ {selected_year} - 12 Months Sales Activity Overview")
            row1 = st.columns(6)
            row2 = st.columns(6)
            
            for idx, (m_num, m_name) in enumerate(months_list):
                col = row1[idx] if idx < 6 else row2[idx - 6]
                if m_num in active_months:
                    col.success(f"**{m_name}**\n\n🟢 Sales Recorded")
                else:
                    col.info(f"**{m_name}**\n\n⚪ No Sales")

            st.markdown("---")
            
            month_options = ["All 12 Months (Full Year)"] + [m_name for _, m_name in months_list]
            selected_month_filter = st.selectbox("Filter Analysis by Month:", month_options)
            
            if selected_month_filter == "All 12 Months (Full Year)":
                filtered_sales = year_df.groupby(["Item Name", "Order Status", "Current Stock"], as_index=False)["Sold Qty"].sum()
            else:
                m_idx = [m_num for m_num, m_name in months_list if m_name == selected_month_filter][0]
                filtered_sales = year_df[year_df["Month"] == m_idx][["Item Name", "Order Status", "Current Stock", "Sold Qty"]]

            ranked_df = filtered_sales.sort_values(by="Sold Qty", ascending=False).reset_index(drop=True)
            ranked_df.index += 1

            st.subheader(f"🔥 Fast-Moving Products Ranking ({selected_month_filter} - {selected_year})")
            
            top_sold = ranked_df[ranked_df["Sold Qty"] > 0]
            if not top_sold.empty:
                st.bar_chart(top_sold.head(10).set_index("Item Name")["Sold Qty"])
            
            st.dataframe(ranked_df, use_container_width=True, height=450)
            
            csv = ranked_df.to_csv(index=True).encode('utf-8')
            st.download_button(
                label="📥 Download Sales Report (CSV)",
                data=csv,
                file_name=f"Sales_Report_{selected_year}_{selected_month_filter}.csv",
                mime="text/csv"
            )

        elif st.session_state.page == "Stock Search":
            st.title("🔍 Live Stock & Order Point Status")
            
            stock_summary = full_df.groupby(["Item Name", "Order Status", "Current Stock"], as_index=False)["Sold Qty"].sum()
            stock_summary.rename(columns={"Sold Qty": "Total Deducted (-)"}, inplace=True)
            
            status_filter = st.radio("Filter by Order Status:", ["All Items", "⚠️ Order Point Only", "✅ OK Only"], horizontal=True)
            if status_filter == "⚠️ Order Point Only":
                stock_summary = stock_summary[stock_summary["Order Status"].str.contains("Order", case=False, na=False)]
            elif status_filter == "✅ OK Only":
                stock_summary = stock_summary[stock_summary["Order Status"].str.contains("OK", case=False, na=False)]
                
            search = st.text_input("🔍 Search Item Name (e.g., Barbed Wire, GI Wire, Stapples):", "")
            if search:
                stock_summary = stock_summary[stock_summary["Item Name"].str.contains(search, case=False, na=False)]
                
            c1, c2, c3 = st.columns(3)
            c1.metric("Total Items Shown", len(stock_summary))
            c2.metric("Items at 'Order Point'", len(stock_summary[stock_summary["Order Status"].str.contains("Order", case=False, na=False)]))
            c3.metric("Items 'OK'", len(stock_summary[stock_summary["Order Status"].str.contains("OK", case=False, na=False)]))
            
            st.dataframe(stock_summary, use_container_width=True, height=450)

    except Exception as e:
        st.error(f"Error reading 'Stock' sheet: {e}")

    # ==============================================================================
    # BOTTOM SECTION: STOCK, COLO ROOFING, CLADDING, STOCK ITEM + COLOR PIE CHARTS
    # ==============================================================================
    st.markdown("---")
    st.header("📊 Category-Wise Full Sales & Color Pie Chart Analytics")
    st.markdown("Select **Stock**, **Colo Roofing**, **Cladding**, or **STOCK ITEM** below to analyze by Year, Month, and Full Color Pie Chart.")

    target_file = excel_files[-1]
    xl_obj = pd.ExcelFile(target_file, engine="xlrd" if target_file.endswith(".xls") else "openpyxl")
    available_tabs = xl_obj.sheet_names
    
    wanted_tabs = ["Stock", "Colo Roofing", "Cladding", "STOCK ITEM"]
    display_tabs = [t for t in wanted_tabs if t in available_tabs] + [t for t in available_tabs if t not in wanted_tabs]
    
    if "bottom_selected_sheet" not in st.session_state:
        st.session_state.bottom_selected_sheet = display_tabs[0]

    btn_cols = st.columns(len(display_tabs))
    for idx, tab_name in enumerate(display_tabs):
        is_active = (st.session_state.bottom_selected_sheet == tab_name)
        if btn_cols[idx].button(
            f"📂 {tab_name}", 
            key=f"bottom_tab_{idx}", 
            use_container_width=True, 
            type="primary" if is_active else "secondary"
        ):
            st.session_state.bottom_selected_sheet = tab_name
            st.rerun()

    sel_tab = st.session_state.bottom_selected_sheet
    st.subheader(f"📌 Selected Section: {sel_tab}")

    try:
        raw_df = pd.read_excel(target_file, sheet_name=sel_tab, header=None, engine="xlrd" if target_file.endswith(".xls") else "openpyxl")
        
