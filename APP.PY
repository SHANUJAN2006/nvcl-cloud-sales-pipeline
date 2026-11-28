import streamlit as st
import pandas as pd

st.set_page_config(page_title="Vavuniya Stock Dashboard", layout="wide")
st.title("📦 Vavuniya Stock - Live Search")

@st.cache_data
def load_data():
    df = pd.read_excel("01 - VAVUNIYA STOCK ON - 30.11.2026.xls", skiprows=2)
    df = df.dropna(axis=1, how="all").dropna(how="all")
    df = df[~df.iloc[:, 1].astype(str).str.contains("Table", na=False)]
    return df

df = load_data()

search = st.text_input(" (Search Item Name or Code):", "")

if search:
    mask = df.apply(lambda row: row.astype(str).str.contains(search, case=False).any(), axis=1)
    st.dataframe(df[mask], use_container_width=True)
else:
    st.dataframe(df, use_container_width=True)
