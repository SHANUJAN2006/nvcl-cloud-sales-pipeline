import streamlit as st
import pandas as pd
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
def parse_stock_sheet(file_path):
    engine = "xlrd" if file_path.endswith(".xls") else "openpyxl"
    df_raw = pd.read_excel(file_path, sheet_name="Stock", header=None, engine=engine)
    
    order_status_row = df_raw.iloc[1]  # Row 2: Order Point / OK
    current_stock_row = df_raw.iloc[2] # Row 3: Current Stock
    
    # Forward-fill merged category headers in Row 4 & Row 5
    name_r4 = df_raw.iloc[3].ffill().fillna("").astype(str)
    name_r5 = df_raw.iloc[4].fillna("").astype(str)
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
            
            st.dataframe(ranked_df, use_container_width=True, height=500)
            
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
           # ==============================================================================
# PASTE THIS AT THE VERY BOTTOM OF YOUR EXISTING app.py (NO BRACKET ISSUES)
# ==============================================================================
st.markdown("---")
st.header("📑 Other Sheets Analysis (Colo Roofing, Cladding, STOCK ITEM, etc.)")

if excel_files:
    _file = excel_files.pop() if False else excel_files[-1]
    _eng = "xlrd" if _file.endswith(".xls") else "openpyxl"
    _all_sheets = pd.ExcelFile(_file, engine=_eng).sheet_names
    
    _other_sheets = [s for s in _all_sheets if s != "Stock"]
    if not _other_sheets:
        _other_sheets = _all_sheets

    if "extra_sheet_choice" not in st.session_state:
        st.session_state.extra_sheet_choice = "Colo Roofing" if "Colo Roofing" in _other_sheets else next(iter(_other_sheets))

    st.markdown("#### 👇 கீழே உள்ள தாள்களை (Sheets) கிளிக் செய்து தனித்தனியாகப் பார்க்கவும்:")
    _btn_cols = st.columns(len(_other_sheets))
    for _idx, _sname in enumerate(_other_sheets):
        _is_sel = (st.session_state.extra_sheet_choice == _sname)
        if _btn_cols[_idx].button(
            f"📄 {_sname}",
            key=f"btn_extra_{_idx}",
            use_container_width=True,
            type="primary" if _is_sel else "secondary"
        ):
            st.session_state.extra_sheet_choice = _sname
            st.rerun()

    _chosen_s = st.session_state.extra_sheet_choice
    st.subheader(f"📊 {_chosen_s} — Detailed Analysis")

    try:
        _raw = pd.read_excel(_file, sheet_name=_chosen_s, header=None, engine=_eng)
        _date_col = _raw.get(0)
        _date_check = pd.to_datetime(_date_col.iloc[6:25], errors="coerce") if _date_col is not None else pd.Series(dtype="datetime64[ns]")

        if _date_check.notna().sum() >= 3:
            _r_status = _raw.loc[1]
            _r_stock = _raw.loc[2]
            _r4 = _raw.loc[3].ffill().fillna("").astype(str)
            _r5 = _raw.loc[4].ffill().fillna("").astype(str)
            _r6 = _raw.loc[5].fillna("").astype(str)

            _daily = _raw.iloc[6:].copy()
            _daily["Parsed_Date"] = pd.to_datetime(_daily.get(0), errors="coerce")
            _daily = _daily.dropna(subset=["Parsed_Date"])

            _rows_list = []
            for _c in range(1, len(_raw.columns)):
                _parts = []
                for _p in [_r4.get(_c, "").strip(), _r5.get(_c, "").strip(), _r6.get(_c, "").strip()]:
                    if _p and _p.lower() != "nan" and _p not in _parts:
                        _parts.append(_p)
                _item_title = " - ".join(_parts)
                if not _item_title:
                    continue

                _st_val = str(_r_status.get(_c, "-")).strip()
                _st_val = "-" if _st_val.lower() == "nan" else _st_val
                _stk_val = pd.to_numeric(_r_stock.get(_c, 0), errors="coerce")
                _stk_val = 0 if pd.isna(_stk_val) else _stk_val

                _col_nums = pd.to_numeric(_daily.get(_c), errors="coerce").fillna(0)
                _tmp_df = pd.DataFrame({
                    "Year": _daily["Parsed_Date"].dt.year,
                    "Month": _daily["Parsed_Date"].dt.month,
                    "Sold": _col_nums.apply(lambda x: abs(x) if x < 0 else 0)
                })
                for _, _grp in _tmp_df.groupby(["Year", "Month"])["Sold"].sum().reset_index().iterrows():
                    _rows_list.append({
                        "Year": int(_grp.get("Year")),
                        "Month": int(_grp.get("Month")),
                        "Item Name": _item_title,
                        "Order Status": _st_val,
                        "Current Stock": _stk_val,
                        "Sold Qty": _grp.get("Sold")
                    })

            _sheet_df = pd.DataFrame(_rows_list)
            _yrs = sorted(_sheet_df.get("Year").unique(), reverse=True)
            _sel_y = st.selectbox(f"📅 Select Year ({_chosen_s}):", _yrs, key=f"sel_y_{_chosen_s}")
            _y_df = _sheet_df[_sheet_df.get("Year") == _sel_y]

            _m_names = [
                "All 12 Months (Full Year)", "January", "February", "March", "April",
                "May", "June", "July", "August", "September", "October", "November", "December"
            ]
            _sel_m = st.selectbox(f"🗓️ Select Month ({_chosen_s}):", _m_names, key=f"sel_m_{_chosen_s}")

            if _sel_m == "All 12 Months (Full Year)":
                _res_df = _y_df.groupby(["Item Name", "Order Status", "Current Stock"], as_index=False)["Sold Qty"].sum()
            else:
                _m_num = _m_names.index(_sel_m)
                _res_df = _y_df[_y_df.get("Month") == _m_num][["Item Name", "Order Status", "Current Stock", "Sold Qty"]]

            _res_df = _res_df.sort_values(by="Sold Qty", ascending=False).reset_index(drop=True)
            _res_df.index += 1

            _top_items = _res_df[_res_df.get("Sold Qty") > 0]
            if not _top_items.empty:
                st.bar_chart(_top_items.head(10).set_index("Item Name")["Sold Qty"])
            else:
                st.info(f"No sales recorded for {_sel_m} {_sel_y} in {_chosen_s}.")

            st.dataframe(_res_df, use_container_width=True, height=450)
            st.download_button(
                label=f"📥 Download {_chosen_s} ({_sel_y}) CSV",
                data=_res_df.to_csv(index=True).encode("utf-8"),
                file_name=f"{_chosen_s}_{_sel_y}.csv",
                mime="text/csv",
                key=f"dl_{_chosen_s}"
            )
        else:
            _clean_tbl = _raw.dropna(axis=1, how="all").dropna(how="all").astype(str)
            _q_tbl = st.text_input(f"🔍 Search inside {_chosen_s}:", "", key=f"q_{_chosen_s}")
            if _q_tbl:
                _mask = _clean_tbl.apply(lambda r: r.str.contains(_q_tbl, case=False).any(), axis=1)
                _clean_tbl = _clean_tbl[_mask]
            st.metric(f"Total Rows in {_chosen_s}", len(_clean_tbl))
            st.dataframe(_clean_tbl, use_container_width=True, height=450)

    except Exception as _ex:
        st.error(f"Error analyzing {_chosen_s}: {_ex}")

    except Exception as _ex:
        st.error(f"Error analyzing {_chosen_s}: {_ex}")
