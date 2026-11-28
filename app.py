import streamlit as st
import pandas as pd
import glob

st.set_page_config(
    page_title="Vavuniya Monthly & Annual Sales Analytics",
    page_icon="📊",
    layout="wide"
)

# Sidebar Menu
with st.sidebar:
    st.title("☁️ NVCL Cloud Menu")
    st.markdown("---")
    
    if "page" not in st.session_state:
        st.session_state.page = "Sales Report"
        
    if st.button("📊 Sales Report (Monthly & Annual)", use_container_width=True, type="primary" if st.session_state.page == "Sales Report" else "secondary"):
        st.session_state.page = "Sales Report"
        st.rerun()
        
    if st.button("🔍 Stock & Order Point Check", use_container_width=True, type="primary" if st.session_state.page == "Stock Search" else "secondary"):
        st.session_state.page = "Stock Search"
        st.rerun()

    st.markdown("---")
    st.info("Click any month button at the top to view individual monthly sales, and scroll down to see the full annual list.")
    st.markdown("👨‍💻 **Developer:** SHANUJAN")

excel_files = sorted(glob.glob("*.xls*"))

@st.cache_data
def parse_stock_sheet(file_path):
    engine = "xlrd" if file_path.endswith(".xls") else "openpyxl"
    df_raw = pd.read_excel(file_path, sheet_name="Stock", header=None, engine=engine)
    
    order_status_row = df_raw.iloc  # Row 2: Order Point / OK
    current_stock_row = df_raw.iloc # Row 3: Current Stock
    
    # Forward-fill merged headers in Row 4 & 5
    name_r4 = df_raw.iloc.ffill().fillna("").astype(str)
    name_r5 = df_raw.iloc.fillna("").astype(str)
    name_r6 = df_raw.iloc.fillna("").astype(str)
    
    daily_df = df_raw.iloc[6:].copy()
    daily_df.rename(columns={0: "Date"}, inplace=True)
    daily_df["Date"] = pd.to_datetime(daily_df["Date"], errors="coerce")
    daily_df = daily_df.dropna(subset=["Date"])
    
    items_summary = []
    
    for col_idx in range(1, df_raw.shape):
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
        
        # ==========================================
        # PAGE 1: SALES REPORT (MONTHLY + FULL YEAR)
        # ==========================================
        if st.session_state.page == "Sales Report":
            st.title("📊 Monthly & Annual Sales Analysis")

            available_years = sorted(full_df["Year"].unique(), reverse=True)
            selected_year = st.selectbox("📅 Select Year (வருடத்தைத் தேர்ந்தெடுக்கவும்):", available_years)

            year_df = full_df[full_df["Year"] == selected_year]
            
            months_list = [
                (1, "January"), (2, "February"), (3, "March"), (4, "April"),
                (5, "May"), (6, "June"), (7, "July"), (8, "August"),
                (9, "September"), (10, "October"), (11, "November"), (12, "December")
            ]

            active_months = year_df[year_df["Sold Qty"] > 0]["Month"].unique().tolist()

            # Initialize default selected month (latest active month or November)
            if "selected_month" not in st.session_state:
                st.session_state.selected_month = active_months[-1] if active_months else 11

            # ------------------------------------------
            # SECTION 1: INDIVIDUAL MONTH VIEW (BUTTONS)
            # ------------------------------------------
            st.subheader(f"1️⃣ Select a Month to View Individual Sales ({selected_year})")
            
            row1 = st.columns(6)
            row2 = st.columns(6)
            
            for idx, (m_num, m_name) in enumerate(months_list):
                col = row1[idx] if idx < 6 else row2[idx - 6]
                has_data = m_num in active_months
                badge = "🟢" if has_data else "⚪"
                is_selected = (st.session_state.selected_month == m_num)
                
                if col.button(
                    f"{badge} {m_name}", 
                    key=f"btn_m_{m_num}", 
                    use_container_width=True,
                    type="primary" if is_selected else "secondary"
                ):
                    st.session_state.selected_month = m_num
                    st.rerun()

            sel_m_num = st.session_state.selected_month
            sel_m_name = [name for num, name in months_list if num == sel_m_num]
            
            st.markdown(f"#### 📌 {sel_m_name} {selected_year} - Individual Month Sales List")
            month_df = year_df[year_df["Month"] == sel_m_num][["Item Name", "Order Status", "Current Stock", "Sold Qty"]]
            month_ranked = month_df.sort_values(by="Sold Qty", ascending=False).reset_index(drop=True)
            month_ranked.index += 1

            month_top = month_ranked[month_ranked["Sold Qty"] > 0]
            if not month_top.empty:
                st.bar_chart(month_top.head(10).set_index("Item Name")["Sold Qty"])
                st.dataframe(month_ranked, use_container_width=True, height=350)
            else:
                st.info(f"No sales data recorded yet for **{sel_m_name} {selected_year}**.")

            st.markdown("---")

            # ------------------------------------------
            # SECTION 2: FULL YEAR SUMMARY LIST BELOW
            # ------------------------------------------
            st.subheader(f"2️⃣ {selected_year} Full Year Total Sales List (முழு வருடப் பட்டியல்)")
            
            annual_df = year_df.groupby(["Item Name", "Order Status", "Current Stock"], as_index=False)["Sold Qty"].sum()
            annual_ranked = annual_df.sort_values(by="Sold Qty", ascending=False).reset_index(drop=True)
            annual_ranked.index += 1

            c1, c2, c3 = st.columns(3)
            c1.metric(f"Total Units Sold ({selected_year})", f"{int(annual_ranked['Sold Qty'].sum()):,}")
            top_item_name = annual_ranked.iloc["Item Name"] if not annual_ranked.empty else "-"
            c2.metric("No.1 Fast-Moving Item", top_item_name[:28])
            c3.metric("Active Months Recorded", f"{len(active_months)} / 12 Months")

            st.dataframe(annual_ranked, use_container_width=True, height=450)
            
            csv = annual_ranked.to_csv(index=True).encode('utf-8')
            st.download_button(
                label=f"📥 Download {selected_year} Full Annual Report (CSV)",
                data=csv,
                file_name=f"Vavuniya_Full_Year_Sales_{selected_year}.csv",
                mime="text/csv"
            )

        # ==========================================
        # PAGE 2: STOCK & ORDER POINT CHECK
        # ==========================================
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
            
            st.dataframe(stock_summary, use_container_width=True, height=500)

    except Exception as e:
        st.error(f"Error reading 'Stock' sheet: {e}")
