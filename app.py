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
    st.info("Reads the **'Stock'** sheet directly: extracts Order Point, Current Stock (Row 3), and sums all daily minus (`-`) sales by date.")
    st.markdown("👨‍💻 **Developer:** SHANUJAN")

excel_files = sorted(glob.glob("*.xls*"))

@st.cache_data
def parse_stock_sheet(file_path, sheet_name="Stock"):
    engine = "xlrd" if file_path.endswith(".xls") else "openpyxl"
    df_raw = pd.read_excel(file_path, sheet_name=sheet_name, header=None, engine=engine)
    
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
    
    # Sheet Selector Buttons for Stock, Colo Roofing, Cladding, STOCK ITEM
    engine = "xlrd" if latest_file.endswith(".xls") else "openpyxl"
    all_sheets = pd.ExcelFile(latest_file, engine=engine).sheet_names
    priority_sheets = ["Stock", "Colo Roofing", "Cladding", "STOCK ITEM"]
    ordered_sheets = [s for s in priority_sheets if s in all_sheets] + [s for s in all_sheets if s not in priority_sheets]
    
    if "active_sheet" not in st.session_state:
        st.session_state.active_sheet = "Stock" if "Stock" in ordered_sheets else ordered_sheets[0]

    st.markdown("### 📑 Select Sheet (பிரிவைத் தேர்ந்தெடுக்கவும்):")
    s_cols = st.columns(len(ordered_sheets))
    for i, s_name in enumerate(ordered_sheets):
        if s_cols[i].button(f"📂 {s_name}", key=f"sh_btn_{i}", use_container_width=True, type="primary" if st.session_state.active_sheet == s_name else "secondary"):
            st.session_state.active_sheet = s_name
            st.rerun()
            
    st.markdown("---")
    selected_sheet = st.session_state.active_sheet

    try:
        # Check if selected sheet is a daily transaction sheet or a table sheet (like STOCK ITEM)
        raw_check = pd.read_excel(latest_file, sheet_name=selected_sheet, header=None, engine=engine)
        dates_valid = pd.to_datetime(raw_check.iloc[6:25, 0], errors="coerce").notna().sum() >= 3

        if dates_valid:
            full_df = parse_stock_sheet(latest_file, selected_sheet)
            
            if st.session_state.page == "Sales Report":
                st.title(f"📊 {selected_sheet} — Annual & 12-Month Sales Analysis")
                st.markdown(f"Analyzing daily minus (`-`) sales entries from **`{latest_file}`** (`{selected_sheet}` Sheet).")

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
                    # Full Color Pie Chart & Bar Chart side-by-side
                    c_pie, c_bar = st.columns(2)
                    with c_pie:
                        fig_pie = px.pie(
                            top_sold.head(15),
                            values="Sold Qty",
                            names="Item Name",
                            title=f"🥧 {selected_sheet} ({selected_month_filter}) Color Pie Chart",
                            color_discrete_sequence=px.colors.qualitative.Bold,
                            hole=0.3
                        )
                        fig_pie.update_traces(textposition="inside", textinfo="percent+label")
                        st.plotly_chart(fig_pie, use_container_width=True)
                    with c_bar:
                        st.bar_chart(top_sold.head(10).set_index("Item Name")["Sold Qty"])
                
                st.dataframe(ranked_df, use_container_width=True, height=500)
                
                csv = ranked_df.to_csv(index=True).encode('utf-8')
                st.download_button(
                    label="📥 Download Sales Report (CSV)",
                    data=csv,
                    file_name=f"{selected_sheet}_Report_{selected_year}_{selected_month_filter}.csv",
                    mime="text/csv"
                )

            elif st.session_state.page == "Stock Search":
                st.title(f"🔍 {selected_sheet} — Live Stock & Order Point Status")
                
                stock_summary = full_df.groupby(["Item Name", "Order Status", "Current Stock"], as_index=False)["Sold Qty"].sum()
                stock_summary.rename(columns={"Sold Qty": "Total Deducted (-)"}, inplace=True)
                
                status_filter = st.radio("Filter by Order Status:", ["All Items", "⚠️ Order Point Only", "✅ OK Only"], horizontal=True)
                if status_filter == "⚠️ Order Point Only":
                    stock_summary = stock_summary[stock_summary["Order Status"].str.contains("Order", case=False, na=False)]
                elif status_filter == "✅ OK Only":
                    stock_summary = stock_summary[stock_summary["Order Status"].str.contains("OK", case=False, na=False)]
                    

        
