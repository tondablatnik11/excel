import streamlit as st
import pandas as pd
import io

# Nastavení stránky
st.set_page_config(page_title="Spojovač Reportů", page_icon="🔗", layout="wide")

st.title("🔗 Spojení logistických reportů")
st.markdown("""
Tato aplikace spojí dva reporty do jednoho velkého Excel souboru.
- **Report 1:** Data o časech (obsahuje `DN NUMBER (SAP)`)
- **Report 2:** Data o materiálu (obsahuje `Zakázka (Delivery)`)
""")

# Funkce pro načtení souboru (podpora xlsx i csv)
def load_data(uploaded_file):
    if uploaded_file.name.endswith('.csv'):
        return pd.read_csv(uploaded_file)
    else:
        return pd.read_excel(uploaded_file)

# Sloupce pro upload
col1, col2 = st.columns(2)

with col1:
    st.subheader("1. Soubor s časy")
    file1 = st.file_uploader("Nahrajte Report final (List1)", type=['xlsx', 'csv'], key="f1")

with col2:
    st.subheader("2. Soubor s detaily")
    file2 = st.file_uploader("Nahrajte Report details", type=['xlsx', 'csv'], key="f2")

# Tlačítko pro zpracování
if file1 and file2:
    if st.button("Analyzovat a Spojit"):
        try:
            with st.spinner('Zpracovávám soubory...'):
                # 1. Načtení dat
                df_times = load_data(file1)
                df_details = load_data(file2)

                # 2. Očištění názvů sloupců (odstranění mezer)
                df_times.columns = df_times.columns.str.strip()
                df_details.columns = df_details.columns.str.strip()

                # Definice klíčových sloupců
                key_col_1 = 'DN NUMBER (SAP)'
                key_col_2 = 'Zakázka (Delivery)'

                # Kontrola, zda sloupce existují
                if key_col_1 not in df_times.columns:
                    st.error(f"Chyba: V prvním souboru chybí sloupec '{key_col_1}'")
                    st.stop()
                if key_col_2 not in df_details.columns:
                    st.error(f"Chyba: Ve druhém souboru chybí sloupec '{key_col_2}'")
                    st.stop()

                # 3. Standardizace klíčů na string (aby sedělo propojování)
                # Odstraníme .0 na konci, pokud tam je (častý problém Excelu při importu čísel)
                df_times[key_col_1] = df_times[key_col_1].astype(str).str.replace(r'\.0$', '', regex=True)
                df_details[key_col_2] = df_details[key_col_2].astype(str).str.replace(r'\.0$', '', regex=True)

                # 4. Spojení (Merge) - Outer join pro zachování všech dat
                merged_df = pd.merge(
                    df_times,
                    df_details,
                    left_on=key_col_1,
                    right_on=key_col_2,
                    how='outer'
                )

                st.success("Spojení proběhlo úspěšně!")

                # Zobrazení statistik
                st.metric(label="Celkový počet řádků", value=len(merged_df))
                
                # Zobrazení náhledu dat
                st.subheader("Náhled výsledné tabulky")
                st.dataframe(merged_df.head(50), use_container_width=True)

                # 5. Export do Excelu
                output = io.BytesIO()
                with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                    merged_df.to_excel(writer, index=False, sheet_name='Combined_Report')
                    
                    # Auto-adjust sloupců (volitelné vylepšení)
                    worksheet = writer.sheets['Combined_Report']
                    for i, col in enumerate(merged_df.columns):
                        width = max(merged_df[col].astype(str).map(len).max(), len(col)) + 2
                        worksheet.set_column(i, i, width)

                output.seek(0)

                # Tlačítko pro stažení
                st.download_button(
                    label="📥 Stáhnout sloučený soubor (.xlsx)",
                    data=output,
                    file_name="spojeny_report.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

        except Exception as e:
            st.error(f"Nastala chyba při zpracování: {e}")

else:
    st.info("👆 Pro pokračování nahrajte oba soubory.")
