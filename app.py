import streamlit as st
import pandas as pd

st.set_page_config(
    page_title="Vavuniya Stock - Cloud Dashboard",
    page_icon="📦",
    layout="wide"
)

# Sidebar Information
with st.sidebar:
    st.header("☁️ Cloud Pipeline Info")
    st.info(
        "**Architecture:**\n"
        "- **Storage:** GitHub Cloud\n"
        "- **Processing:** Python & Pandas\n"
        "- **Hosting:** Streamlit Cloud"
    )
    st.markdown("---")
    st.markdown("👨‍💻 **Developed by:** SHANUJAN")
    st.markdown("🔗 [View GitHub Repository](https://github.com)")

# Main Header
st.title("📦 Vavuniya Stock - Live Cloud Dashboard")
st.markdown("Real-time inventory tracking and automated stock search pipeline.")

@st.cache_data
def load_data():
    df = pd.read_excel("01 - VAVUNIYA STOCK ON - 30.11.2026.xls", skiprows=2, engine="xlrd")
    df = df.dropna(axis=1, how="all").dropna(how="all")
    
    # Assign clean column names based on detected structure
    clean_cols = [
        "S.No", "Item Code", "Item Description", "Physical Stock", 
        "Remarks", "Extra", "Ref Code", "Description Repeat", 
        "System Stock", "Variance / Balance"
    ]
    df.columns = clean_cols[:len(df.columns)]
    
    # Remove sub-header rows like 'Table 01', 'Table 02'
    df = df[~df["Item Code"].astype(str).str.contains("Table", na=False)]
    
    # Keep only the primary useful columns
    useful_cols = [col for col in ["S.No", "Item Code", "Item Description", "Physical Stock", "System Stock", "Variance / Balance", "Remarks"] if col in df.columns]
    return df[useful_cols].astype(str)

try:
    df = load_data()
    
    # Search Box
    search = st.text_input("🔍 Search by Item Name or Item Code (e.g., GI PLAIN, 30600007):", "")
    
    if search:
        mask = df.apply(lambda row: row.str.contains(search, case=False).any(), axis=1)
        filtered_df = df[mask]
    else:
        filtered_df = df

    # Top Metrics Cards
    col1, col2, col3 = st.columns(3)
    col1.metric("Total Stock Items", len(df))
    col2.metric("Matching Results", len(filtered_df))
    col3.metric("Cloud Status", "Live & Synced 🟢")

    st.markdown("### 📋 Inventory Stock List")
    st.dataframe(filtered_df, use_container_width=True, height=500)

except Exception as e:
    st.error(f"Error loading data: {e}")

