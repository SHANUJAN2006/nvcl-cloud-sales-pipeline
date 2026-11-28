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
# ============================================================
# ADDED BELOW: MULTI-SHEET CLICKABLE BUTTONS & ANALYSIS
# ============================================================
st.markdown("---")
st.header("📑 Multi-Sheet Excel Explorer & Sales Analyzer")

if excel_files:
    all_sheets = pd.ExcelFile(latest_file, engine="xlrd" if latest_file.endswith(".xls") else "openpyxl").sheet_names
    
    if "active_tab_sheet" not in st.session_state:
        st.session_state.active_tab_sheet = "Colo Roofing" if "Colo Roofing" in all_sheets else all_sheets[0]

    # Clickable buttons for every sheet in Excel
    s_cols = st.columns(len(all_sheets))
    for i, s_name in enumerate(all_sheets):
        is_sel = (st.session_state.active_tab_sheet == s_name)
        if s_cols[i].button(f"📄 {s_name}", key=f"extra_sheet_{i}", use_container_width=True, type="primary" if is_sel else "secondary"):
            st.session_state.active_tab_sheet = s_name
            st.rerun()

    chosen_sheet = st.session_state.active_tab_sheet
    st.subheader(f"📊 Selected Sheet Analysis: {chosen_sheet}")

    try:
        raw_s = pd.read_excel(latest_file, sheet_name=chosen_sheet, header=None, engine="xlrd" if latest_file.endswith(".xls") else "openpyxl")
        
        # Check if daily date columns exist (like Colo Roofing, Cladding, Net, GI Wire)
        dates_check = pd.to_datetime(raw_s.iloc[6:25, 0], errors="coerce")
        if dates_check.notna().sum() >= 3:
            st_row = raw_s.iloc[1]
            stk_row = raw_s.iloc[2]
            r4 = raw_s.iloc[3].ffill().fillna("").astype(str)
            r5 = raw_s.iloc[4].ffill().fillna("").astype(str)
            r6 = raw_s.iloc[5].fillna("").astype(str)
            
            d_part = raw_s.iloc[6:].copy()
            d_part.rename(columns={0: "Date"}, inplace=True)
            d_part["Date"] = pd.to_datetime(d_part["Date"], errors="coerce")
            d_part = d_part.dropna(subset=["Date"])
            
            sheet_items = []
            for c_i in range(1, raw_s.shape[1]):
                parts = []
                for p in [r4.iloc[c_i].strip(), r5.iloc[c_i].strip(), r6.iloc[c_i].strip()]:
                    if p and p.lower() != "nan" and p not in parts:
                        parts.append(p)
                i_name = " - ".join(parts)
                if not i_name:
                    continue
                
                o_stat = str(st_row.iloc[c_i]).strip()
                o_stat = "-" if o_stat.lower() == "nan" else o_stat
                c_stk = pd.to_numeric(stk_row.iloc[c_i], errors="coerce")
                c_stk = 0 if pd.isna(c_stk) else c_stk
                
                vals = pd.to_numeric(d_part[c_i], errors="coerce").fillna(0)
                sold_total = vals[vals < 0].abs().sum()
                
                sheet_items.append({
                    "Item Name": i_name,
                    "Order Status": o_stat,
                    "Current Stock": c_stk,
                    "Total Sold (-)": sold_total
                })
                
            res_df = pd.DataFrame(sheet_items).sort_values(by="Total Sold (-)", ascending=False).reset_index(drop=True)
            res_df.index += 1
            
            top_items = res_df[res_df["Total Sold (-)"] > 0]
            if not top_items.empty:
                st.bar_chart(top_items.head(10).set_index("Item Name")["Total Sold (-)"])
            st.dataframe(res_df, use_container_width=True, height=450)
        else:
            # Show clean table for non-daily sheets (NORMAL ITEMS, ORDER ITEMS, etc.)
            clean_tbl = raw_s.dropna(axis=1, how="all").dropna(how="all").astype(str)
            st.dataframe(clean_tbl, use_container_width=True, height=450)
            
    except Exception as err:
        st.error(f"Could not analyze {chosen_sheet}: {err}")
