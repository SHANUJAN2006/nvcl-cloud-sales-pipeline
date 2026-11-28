import streamlit as st
import pandas as pd

st.set_page_config(page_title="Vavuniya Stock Dashboard", layout="wide")
st.title("📦 Vavuniya Stock - Live Search")

@st.cache_data
def load_data():
    df = pd.read_excel("01 - VAVUNIYA STOCK ON - 30.11.2026.xls", skiprows=2, engine="xlrd")
    df = df.dropna(axis=1, how="all").dropna(how="all")
    df.columns = [f"Col_{i}" for i in range(len(df.columns))]
    df = df[~df["Col_1"].astype(str).str.contains("Table", na=False)]
    return df.astype(str)

try:
    df = load_data()
    search = st.text_input("🔍 Search Item Name or Code:", "")
    if search:
        mask = df.apply(lambda row: row.str.contains(search, case=False).any(), axis=1)
        st.dataframe(df[mask], use_container_width=True)
    else:
        st.dataframe(df, use_container_width=True)
except Exception as e:
    st.error(f"Error details: {e}")
