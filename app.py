import streamlit as st
import pandas as pd
import glob

st.set_page_config(
    page_title="Vavuniya Multi-Sheet Sales & Stock Analytics",
    page_icon="📊",
    layout="wide"
)

# Sidebar Menu
with st.sidebar:
    st.title("☁️ NVCL Cloud Menu")
    st.markdown("---")
    
    if "page" not in st.session_state:
        st.session_state.page = "Sales Report"
        
    if st.button("📊 Multi-Sheet Sales Report", use_container_width=True, type="primary" if st.session_state.page == "Sales Report" else "secondary"):
        st.session_state.page = "Sales Report"
        st.rerun()
        
    if st.button("🔍 Stock & Order Point Check", use_container_width=True, type="primary" if st.session_state.page == "Stock Search" else "secondary"):
        st.session_state.page = "Stock Search"
        st.rerun()

    st.markdown("---")
    st.info("Click any Excel Sheet button at the top (e.g., **Stock**, **Colo Roofing**, **Cladding**, **Net**, **GI Wire**) to analyze that specific sheet.")
    st.markdown("👨‍💻 **Developer:** SHANUJAN")

excel_files = sorted(glob.glob("*.xls*"))

@st.cache_data
def get_all_sheet_names(file_path):
    engine = "xlrd" if file_path.endswith(".xls") else "openpyxl"
    xl = pd.ExcelFile(file_path, engine=engine)
    return xl.sheet_names

@st.cache_data
def parse_any_sheet(file_path, sheet_name):
    engine = "xlrd" if file_path.endswith(".xls") else "openpyxl"
    df_raw = pd.read_excel(file_path, sheet_name=sheet_name, header=None, engine=engine)
    
    # Check if this sheet follows the daily transaction layout (Dates in Col A starting around row 7)
    test_dates = pd.to_datetime(df_raw.iloc[6:25, 0], errors="coerce")
    is_daily_sheet = test_dates.notna().sum() >= 3
    
    if is_daily_sheet:
        order_status_row = df_raw.iloc[1]
        current_stock_row = df_raw.iloc[2]
        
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
        return "daily", pd.DataFrame(items_summary)
    else:
        df_clean = df_raw.dropna(axis=1, how="all").dropna(how="all")
        df_clean.columns = [f"Column_{i+1}" for i in range(len(df_clean.columns))]
        return "table", df_clean.astype(str)

if not excel_files:
    st.warning("No Excel files found in GitHub.")
else:
    latest_file = excel_files[-1]
    sheet_names = get_all_sheet_names(latest_file)
    
    if "selected_sheet" not in st.session_state:
        st.session_state.selected_sheet = "Stock" if "Stock" in sheet_names else sheet_names[0]

    # TOP BAR: CLICKABLE EXCEL SHEET TABS
    st.markdown("### 📑 Select Excel Sheet (தாளைத் தேர்ந்தெடுக்கவும்):")
    sheet_cols = st.columns(len(sheet_names))
    for idx, s_name in enumerate(sheet_names):
        is_active = (st.session_state.selected_sheet == s_name)
        if sheet_cols[idx].button(
            f"📄 {s_name}",
            key=f"sheet_btn_{idx}",
            use_container_width=True,
            type="primary" if is_active else "secondary"
        ):
            st.session_state.selected_sheet = s_name
            st.rerun()

    st.markdown("---")
    active_sheet = st.session_state.selected_sheet

    try:
        sheet_type, parsed_data = parse_any_sheet(latest_file, active_sheet)

        if sheet_type == "daily":
            if st.session_state.page == "Sales Report":
                st.title(f"📊 {active_sheet} - Monthly & Annual Sales Analysis")

                available_years = sorted(parsed_data["Year"].unique(), reverse=True)
                selected_year = st.selectbox("📅 Select Year (வருடத்தைத் தேர்ந்தெடுக்கவும்):", available_years)

                year_df = parsed_data[parsed_data["Year"] == selected_year]
                
                months_list = [
                    (1, "January"), (2, "February"), (3, "March"), (4, "April"),
                    (5, "May"), (6, "June"), (7, "July"), (8, "August"),
                    (9, "September"), (10, "October"), (11, "November"), (12, "December")
                ]

                active_months = year_df[year_df["Sold Qty"] > 0]["Month"].unique().tolist()

                if "selected_month" not in st.session_state:
                    st.session_state.selected_month = active_months[-1] if active_months else 11

                st.subheader(f"1️⃣ Select a Month ({active_sheet} - {selected_year})")
                row1 = st.columns(6)
                row2 = st.columns(6)
                
                for idx, (m_num, m_name) in enumerate(months_list):
                    col = row1[idx] if idx < 6 else row2[idx - 6]
                    has_data = m_num in active_months
                    badge = "🟢" if has_data else "⚪"
                    is_selected = (st.session_state.selected_month == m_num)
                    
                    if col.button(
                        f"{badge} {m_name}", 
                        key=f"btn_m_{active_sheet}_{m_num}", 
                        use_container_width=True,
                        type="primary" if is_selected else "secondary"
                    ):
                        st.session_state.selected_month = m_num
                        st.rerun()

                sel_m_num = st.session_state.selected_month
                sel_m_name = [name for num, name in months_list if num == sel_m_num][0]
                
                st.markdown(f"#### 📌 {active_sheet} | {sel_m_name} {selected_year} - Monthly Sales List")
                month_df = year_df[year_df["Month"] == sel_m_num][["Item Name", "Order Status", "Current Stock", "Sold Qty"]]
                month_ranked = month_df.sort_values(by="Sold Qty", ascending=False).reset_index(drop=True)
                month_ranked.index += 1

                month_top = month_ranked[month_ranked["Sold Qty"] > 0]
                if not month_top.empty:
                    st.bar_chart(month_top.head(10).set_index("Item Name")["Sold Qty"])
                    st.dataframe(month_ranked, use_container_width=True, height=350)
                else:
                    st.info(f"No sales data recorded yet for **{sel_m_name} {selected_year}** in **{active_sheet}**.")

                st.markdown("---")

                st.subheader(f"2️⃣ {active_sheet} - {selected_year} Full Year Total Sales List")
                annual_df = year_df.groupby(["Item Name", "Order Status", "Current Stock"], as_index=False)["Sold Qty"].sum()
                annual_ranked = annual_df.sort_values(by="Sold Qty", ascending=False).reset_index(drop=True)
                annual_ranked.index += 1

                c1, c2, c3 = st.columns(3)
                c1.metric(f"Total Sold ({active_sheet})", f"{int(annual_ranked['Sold Qty'].sum()):,}")
                top_item_name = annual_ranked.iloc[0]["Item Name"] if not annual_ranked.empty else "-"
                c2.metric("No.1 Fast-Moving Item", top_item_name[:28])
                c3.metric("Active Months", f"{len(active_months)} / 12 Months")

                st.dataframe(annual_ranked, use_container_width=True, height=450)
                
                csv = annual_ranked.to_csv(index=True).encode('utf-8')
                st.download_button(
                    label=f"📥 Download {active_sheet} ({selected_year}) Report (CSV)",
                    data=csv,
                    file_name=f"{active_sheet}_Sales_{selected_year}.csv",
                    mime="text/csv"
                )

            elif st.session_state.page == "Stock Search":
                st.title(f"🔍 {active_sheet} - Live Stock & Order Point")
                stock_summary = parsed_data.groupby(["Item Name", "Order Status", "Current Stock"], as_index=False)["Sold Qty"].sum()
                stock_summary.rename(columns={"Sold Qty": "Total Deducted (-)"}, inplace=True)
                
                status_filter = st.radio("Filter by Order Status:", ["All Items", "⚠️ Order Point Only", "✅ OK Only"], horizontal=True)
                if status_filter == "⚠️ Order Point Only":

               
