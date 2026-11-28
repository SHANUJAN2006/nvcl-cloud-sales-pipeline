import streamlit as st
import pandas as pd
import glob

st.set_page_config(page_title="Vavuniya Multi-Sheet Sales Analytics", page_icon="📊", layout="wide")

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
    st.info("Click any Excel Sheet button at the top (Colo Roofing, Stock, Cladding, Net, GI Wire) to analyze.")
    st.markdown("👨‍💻 **Developer:** SHANUJAN")

excel_files = sorted(glob.glob("*.xls*"))

@st.cache_data
def get_sheets(file_path):
    engine = "xlrd" if file_path.endswith(".xls") else "openpyxl"
    return pd.ExcelFile(file_path, engine=engine).sheet_names

@st.cache_data
def parse_sheet(file_path, sheet_name):
    engine = "xlrd" if file_path.endswith(".xls") else "openpyxl"
    df_raw = pd.read_excel(file_path, sheet_name=sheet_name, header=None, engine=engine)
    test_dates = pd.to_datetime(df_raw.iloc[6:25, 0], errors="coerce")
    if test_dates.notna().sum() >= 3:
        status_r = df_raw.iloc
        stock_r = df_raw.iloc
        r4 = df_raw.iloc.ffill().fillna("").astype(str)
        r5 = df_raw.iloc.ffill().fillna("").astype(str)
        r6 = df_raw.iloc.fillna("").astype(str)
        daily = df_raw.iloc[6:].copy()
        daily.rename(columns={0: "Date"}, inplace=True)
        daily["Date"] = pd.to_datetime(daily["Date"], errors="coerce")
        daily = daily.dropna(subset=["Date"])
        rows = []
        for c in range(1, df_raw.shape):
            parts = []
            for p in [r4.iloc[c].strip(), r5.iloc[c].strip(), r6.iloc[c].strip()]:
                if p and p.lower() != "nan" and p not in parts:
                    parts.append(p)
            name = " - ".join(parts)
            if not name:
                continue
            st_val = str(status_r.iloc[c]).strip()
            st_val = "-" if st_val.lower() == "nan" else st_val
            stk = pd.to_numeric(stock_r.iloc[c], errors="coerce")
            stk = 0 if pd.isna(stk) else stk
            vals = pd.to_numeric(daily[c], errors="coerce").fillna(0)
            tmp = pd.DataFrame({"Year": daily["Date"].dt.year, "Month": daily["Date"].dt.month, "Sold": vals.apply(lambda x: abs(x) if x < 0 else 0)})
            for _, m in tmp.groupby(["Year", "Month"])["Sold"].sum().reset_index().iterrows():
                rows.append({"Year": int(m["Year"]), "Month": int(m["Month"]), "Item Name": name, "Order Status": st_val, "Current Stock": stk, "Sold Qty": m["Sold"]})
        return "daily", pd.DataFrame(rows)
    df_clean = df_raw.dropna(axis=1, how="all").dropna(how="all")
    df_clean.columns = [f"Col_{i+1}" for i in range(len(df_clean.columns))]
    return "table", df_clean.astype(str)

latest_file = excel_files[-1]
sheets = get_sheets(latest_file)
if "sel_sheet" not in st.session_state:
    st.session_state.sel_sheet = "Stock" if "Stock" in sheets else sheets

st.markdown("### 📑 Select Excel Sheet (தாளைத் தேர்ந்தெடுக்கவும்):")
cols = st.columns(len(sheets))
for i, s in enumerate(sheets):
    if cols[i].button(f"📄 {s}", key=f"s_{i}", use_container_width=True, type="primary" if st.session_state.sel_sheet == s else "secondary"):
        st.session_state.sel_sheet = s
        st.rerun()

st.markdown("---")
active_sheet = st.session_state.sel_sheet
stype, data = parse_sheet(latest_file, active_sheet)

if stype == "daily":
    if st.session_state.page == "Sales Report":
        st.title(f"📊 {active_sheet} - Monthly & Annual Sales Analysis")
        years = sorted(data["Year"].unique(), reverse=True)
        sel_yr = st.selectbox("📅 Select Year:", years)
        yr_df = data[data["Year"] == sel_yr]
        months = [(1,"January"),(2,"February"),(3,"March"),(4,"April"),(5,"May"),(6,"June"),(7,"July"),(8,"August"),(9,"September"),(10,"October"),(11,"November"),(12,"December")]
        act_m = yr_df[yr_df["Sold Qty"] > 0]["Month"].unique().tolist()
        if "sel_m" not in st.session_state:
            st.session_state.sel_m = act_m[-1] if act_m else 11
        st.subheader(f"1️⃣ Select a Month ({active_sheet} - {sel_yr})")
        r1, r2 = st.columns(6), st.columns(6)
        for i, (m_num, m_name) in enumerate(months):
            c = r1[i] if i < 6 else r2[i - 6]
            badge = "🟢" if m_num in act_m else "⚪"
            if c.button(f"{badge} {m_name}", key=f"m_{active_sheet}_{m_num}", use_container_width=True, type="primary" if st.session_state.sel_m == m_num else "secondary"):
                st.session_state.sel_m = m_num
                st.rerun()
        m_name = [n for num, n in months if num == st.session_state.sel_m]
        st.markdown(f"#### 📌 {active_sheet} | {m_name} {sel_yr} - Monthly Sales List")
        m_df = yr_df[yr_df["Month"] == st.session_state.sel_m][["Item Name", "Order Status", "Current Stock", "Sold Qty"]].sort_values(by="Sold Qty", ascending=False).reset_index(drop=True)
        m_df.index += 1
        if not m_df[m_df["Sold Qty"] > 0].empty:
            st.bar_chart(m_df[m_df["Sold Qty"] > 0].head(10).set_index("Item Name")["Sold Qty"])
            st.dataframe(m_df, use_container_width=True, height=350)
        else:
            st.info(f"No sales recorded for {m_name} {sel_yr} in {active_sheet}.")
        st.markdown("---")
        st.subheader(f"2️⃣ {active_sheet} - {sel_yr} Full Year Total Sales List")
        ann_df = yr_df.groupby(["Item Name", "Order Status", "Current Stock"], as_index=False)["Sold Qty"].sum().sort_values(by="Sold Qty", ascending=False).reset_index(drop=True)
        ann_df.index += 1
        st.dataframe(ann_df, use_container_width=True, height=450)
        st.download_button(f"📥 Download {active_sheet} ({sel_yr}) CSV", ann_df.to_csv(index=True).encode("utf-8"), f"{active_sheet}_{sel_yr}.csv", "text/csv")
    else:
        st.title(f"🔍 {active_sheet} - Live Stock & Order Point")
        stk_df = data.groupby(["Item Name", "Order Status", "Current Stock"], as_index=False)["Sold Qty"].sum()
        q = st.text_input("🔍 Search Item Name:", "")
        if q:
            stk_df = stk_df[stk_df["Item Name"].str.contains(q, case=False, na=False)]
        st.dataframe(stk_df, use_container_width=True, height=500)
else:
    st.title(f"📋 {active_sheet} - Data View")
    q = st.text_input(f"🔍 Search {active_sheet}:", "")
    show_df = data[data.apply(lambda r: r.str.contains(q, case=False).any(), axis=1)] if q else data
    st.dataframe(show_df, use_container_width=True, height=550)
# ==============================================================================
# ADDED AT THE BOTTOM: STOCK, COLO ROOFING, CLADDING, STOCK ITEM + PIE CHART
# ==============================================================================
import plotly.express as px

st.markdown("---")
st.header("📊 Category-Wise Full Sales & Color Pie Chart Analytics")
st.markdown("Select **Stock**, **Colo Roofing**, **Cladding**, or **STOCK ITEM** below to analyze by Year, Month, and Color Pie Chart.")

if excel_files:
    target_file = excel_files[-1]
    xl_obj = pd.ExcelFile(target_file, engine="xlrd" if target_file.endswith(".xls") else "openpyxl")
    available_tabs = xl_obj.sheet_names
    
    # Show your 4 specific requested tabs first
    wanted_tabs = ["Stock", "Colo Roofing", "Cladding", "STOCK ITEM"]
    display_tabs = [t for t in wanted_tabs if t in available_tabs] + [t for t in available_tabs if t not in wanted_tabs]
    
    if "bottom_selected_sheet" not in st.session_state:
        st.session_state.bottom_selected_sheet = display_tabs

    # Clickable Sheet Buttons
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
        
        # Check if daily date entries exist (Stock, Colo Roofing, Cladding)
        date_check = pd.to_datetime(raw_df.iloc[6:25, 0], errors="coerce")
        if date_check.notna().sum() >= 3:
            st_row = raw_df.iloc
            stk_row = raw_df.iloc
            r4 = raw_df.iloc.ffill().fillna("").astype(str)
            r5 = raw_df.iloc.ffill().fillna("").astype(str)
            r6 = raw_df.iloc.fillna("").astype(str)
            
            daily_rows = raw_df.iloc[6:].copy()
            daily_rows.rename(columns={0: "Date"}, inplace=True)
            daily_rows["Date"] = pd.to_datetime(daily_rows["Date"], errors="coerce")
            daily_rows = daily_rows.dropna(subset=["Date"])
            
            records = []
            for c_idx in range(1, raw_df.shape):
                parts = []
                for p in [r4.iloc[c_idx].strip(), r5.iloc[c_idx].strip(), r6.iloc[c_idx].strip()]:
                    if p and p.lower() != "nan" and p not in parts:
                        parts.append(p)
                item_title = " - ".join(parts)
                if not item_title:
                    continue
                
                o_status = str(st_row.iloc[c_idx]).strip()
                o_status = "-" if o_status.lower() == "nan" else o_status
                c_stock = pd.to_numeric(stk_row.iloc[c_idx], errors="coerce")
                c_stock = 0 if pd.isna(c_stock) else c_stock
                
                col_nums = pd.to_numeric(daily_rows[c_idx], errors="coerce").fillna(0)
                temp_g = pd.DataFrame({
                    "Year": daily_rows["Date"].dt.year,
                    "Month": daily_rows["Date"].dt.month,
                    "Sold": col_nums.apply(lambda x: abs(x) if x < 0 else 0)
                })
                for _, grp in temp_g.groupby(["Year", "Month"])["Sold"].sum().reset_index().iterrows():
                    records.append({
                        "Year": int(grp["Year"]),
                        "Month": int(grp["Month"]),
                        "Item Name": item_title,
                        "Order Status": o_status,
                        "Current Stock": c_stock,
                        "Sold Qty": grp["Sold"]
                    })
                    
            tab_df = pd.DataFrame(records)
            
            # Year & Month Filters
            yrs = sorted(tab_df["Year"].unique(), reverse=True)
            chosen_yr = st.selectbox(f"📅 Select Year for {sel_tab}:", yrs, key=f"yr_{sel_tab}")
            yr_filtered = tab_df[tab_df["Year"] == chosen_yr]
            
            m_list = [
                (1,"January"), (2,"February"), (3,"March"), (4,"April"),
                (5,"May"), (6,"June"), (7,"July"), (8,"August"),
                (9,"September"), (10,"October"), (11,"November"), (12,"December")
            ]
            m_names = ["All 12 Months (Full Year)"] + [m for _, m in m_list]
            chosen_m = st.selectbox(f"🗓️ Select Month for {sel_tab}:", m_names, key=f"mn_{sel_tab}")
            
            if chosen_m == "All 12 Months (Full Year)":
                final_df = yr_filtered.groupby(["Item Name", "Order Status", "Current Stock"], as_index=False)["Sold Qty"].sum()
            else:
                m_num = [num for num, name in m_list if name == chosen_m]
                final_df = yr_filtered[yr_filtered["Month"] == m_num][["Item Name", "Order Status", "Current Stock", "Sold Qty"]]
                
            final_df = final_df.sort_values(by="Sold Qty", ascending=False).reset_index(drop=True)
            final_df.index += 1
            
            sold_only = final_df[final_df["Sold Qty"] > 0]
            if not sold_only.empty:
                # Full Color Pie Chart
                fig_pie = px.pie(
                    sold_only.head(15),
                    values="Sold Qty",
                    names="Item Name",
                    title=f"🥧 {sel_tab} ({chosen_m} - {chosen_yr}) Full Color Sales Pie Chart",
                    color_discrete_sequence=px.colors.qualitative.Bold,
                    hole=0.3
                )
                fig_pie.update_traces(textposition="inside", textinfo="percent+label")
                st.plotly_chart(fig_pie, use_container_width=True)
            else:
                st.info(f"No minus (-) sales entries found for {chosen_m} {chosen_yr} in {sel_tab}.")
                
            st.dataframe(final_df, use_container_width=True, height=450)
            
        else:
            # STOCK ITEM / Table View + Full Color Pie Chart
            clean_table = raw_df.dropna(axis=1, how="all").dropna(how="all")
            clean_table.columns = [f"Col_{i+1}" for i in range(len(clean_table.columns))]
            
            # Find numeric column for Pie Chart
            num_candidates = []
            for c in clean_table.columns:
                nums = pd.to_numeric(clean_table[c], errors="coerce")
                if nums.notna().sum() > 5:
                    num_candidates.append((c, nums))
                    
            if num_candidates and len(clean_table.columns) >= 3:
                val_col, val_ser = num_candidates[-1]
                pie_df = clean_table.copy()
                pie_df["Qty_Val"] = val_ser.fillna(0)
                pie_df = pie_df[pie_df["Qty_Val"] > 0].sort_values(by="Qty_Val", ascending=False).head(15)
                name_col = clean_table.columns if len(clean_table.columns) > 2 else clean_table.columns
                
                if not pie_df.empty:
                    fig_stk_pie = px.pie(
                        pie_df,
                        values="Qty_Val",
                        names=name_col,
                        title=f"🥧 {sel_tab} — Top 15 Items Full Color Pie Chart",
                        color_discrete_sequence=px.colors.qualitative.Vivid,
                        hole=0.3
                    )
                    fig_stk_pie.update_traces(textposition="inside", textinfo="percent+label")
                    st.plotly_chart(fig_stk_pie, use_container_width=True)
                    
            st.dataframe(clean_table.astype(str), use_container_width=True, height=450)
            
    except Exception as bottom_err:
        st.error(f"Error analyzing {sel_tab}: {bottom_err}")
