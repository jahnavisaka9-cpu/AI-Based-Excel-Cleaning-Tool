import streamlit as st
import pandas as pd
from rapidfuzz import process, fuzz
import io

st.title("AI-Based Excel Data Cleaning Tool")

uploaded_file = st.file_uploader("Upload Excel File", type=["xlsx"])

def standardize_name(name):
    if pd.isna(name):
        return name
    return name.strip().title()

def clean_data(df):
    
    # Remove exact duplicates
    df = df.drop_duplicates()
    
    # Trim spaces
    df = df.applymap(lambda x: x.strip() if isinstance(x, str) else x)
    
    # Standardize name column (if exists)
    if 'Name' in df.columns:
        df['Name'] = df['Name'].apply(standardize_name)
    
    # Convert email to lowercase
    if 'Email' in df.columns:
        df['Email'] = df['Email'].str.lower()
    
    # Format date column
    if 'Date' in df.columns:
        df['Date'] = pd.to_datetime(df['Date'], errors='coerce')
    
    return df

def fuzzy_duplicate_removal(df, column):
    unique_names = []
    rows_to_drop = []
    
    for index, value in df[column].items():
        if not unique_names:
            unique_names.append(value)
        else:
            match = process.extractOne(value, unique_names, scorer=fuzz.ratio)
            if match[1] > 85:  # similarity threshold
                rows_to_drop.append(index)
            else:
                unique_names.append(value)
    
    df = df.drop(rows_to_drop)
    return df

if uploaded_file:
    df = pd.read_excel(uploaded_file)
    
    st.write("Original Data")
    st.dataframe(df)
    
    df = clean_data(df)
    
    if 'Name' in df.columns:
        df = fuzzy_duplicate_removal(df, 'Name')
    
    st.write("Cleaned Data")
    st.dataframe(df)
    
    # Download button
    output = io.BytesIO()
    df.to_excel(output, index=False, engine='openpyxl')
    output.seek(0)
    
    st.download_button(
        label="Download Cleaned Excel",
        data=output,
        file_name="cleaned_data.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )