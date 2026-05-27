import streamlit as st
import pandas as pd
from openpyxl import load_workbook
import io
import csv
from copy import copy

st.set_page_config(page_title="Moulinette CRV v25", layout="wide")
st.title("🎫 Générateur de CRV - EasyVista PRO")

data_file = st.file_uploader("1. Charger le CSV EasyVista", type=["csv"])
template_file = st.file_uploader("2. Charger le modèle Excel", type=["xlsx"])

# ✅ LECTURE CSV ROBUSTE
def read_csv_safe(file):
    file.seek(0)
    decoded = io.StringIO(file.read().decode("latin-1"))

    reader = csv.reader(decoded, delimiter=';', quotechar='"')
    rows = list(reader)

    header = rows[0]
    expected_len = len(header)

    data = []
    for r in rows[1:]:
        if len(r) > expected_len:
            r = r[:expected_len]
        elif len(r) < expected_len:
            r = r + [""] * (expected_len - len(r))
        data.append(r)

    return pd.DataFrame(data, columns=header)

# ✅ COPIE STYLE LIGNE
def copy_row_style(ws, source_row, target_row):
    for col in range(1, ws.max_column + 1):
        source_cell = ws.cell(row=source_row, column=col)
        target_cell = ws.cell(row=target_row, column=col)

        if source_cell.has_style:
            target_cell.font = copy(source_cell.font)
            target_cell.border = copy(source_cell.border)
            target_cell.fill = copy(source_cell.fill)
            target_cell.number_format = copy(source_cell.number_format)
            target_cell.protection = copy(source_cell.protection)
            target_cell.alignment = copy(source_cell.alignment)

# ✅ TRAITEMENT CRV
def process_crv(df, template_bytes):
    wb = load_workbook(io.BytesIO(template_bytes))
    ws = wb.active

    start_row = 10
    template_last_row = 69

    total_rows = len(df)
    end_row = start_row + total_rows - 1

    # ✅ insertion + copie style ligne 10
    if end_row > template_last_row:
        rows_to_insert = end_row - template_last_row
        ws.insert_rows(template_last_row + 1, rows_to_insert)

        for i in range(rows_to_insert):
            new_row = template_last_row + 1 + i
            copy_row_style(ws, 10, new_row)

    # ✅ écriture
    for i in range(len(df)):
        row = df.iloc[i]
        curr_row = start_row + i

        val_date_alerte = row.iloc[0]
        val_date_ev = row.iloc[1]
        val_num_ev = row.iloc[2]
        val_titre = row.iloc[3]
        val_statut = row.iloc[9]
        val_pilote = row.iloc[11]

        # ✅ SCA
        sca = ""
        if isinstance(val_titre, str):
            if val_titre.startswith("ASF"):
                sca = "ASF"
            elif val_titre.startswith("ESCOTA"):
                sca = "ESCOTA"
            elif val_titre.startswith("COFIROUTE"):
                sca = "COFIROUTE"

        # ✅ NORMALISATION STATUT (corrige encodage)
        val_statut_clean = str(val_statut)

        # correction encodage type RÃ©solu
        val_statut_clean = val_statut_clean.replace("Ã©", "é")

        val_statut_clean = val_statut_clean.strip().lower()

        if "résolu" in val_statut_clean or "resolu" in val_statut_clean:
            status_final = "Cloturé"
            groupe_final = "VA_DOII_GDS_C2C_HNO"
        elif "en cours" in val_statut_clean:
            status_final = "Transféré"
            groupe_final = ""
        else:
            status_final = val_statut
            groupe_final = ""

        remarque = val_titre

        # ✅ ECRITURE
        ws.cell(row=curr_row, column=1).value = sca
        ws.cell(row=curr_row, column=2).value = val_date_alerte
        ws.cell(row=curr_row, column=3).value = val_date_ev
        ws.cell(row=curr_row, column=4).value = val_num_ev
        ws.cell(row=curr_row, column=5).value = val_titre
        ws.cell(row=curr_row, column=6).value = "Centreon"
        ws.cell(row=curr_row, column=7).value = groupe_final
        ws.cell(row=curr_row, column=8).value = status_final
        ws.cell(row=curr_row, column=9).value = "NON"
        ws.cell(row=curr_row, column=10).value = 1
        ws.cell(row=curr_row, column=11).value = remarque
        ws.cell(row=curr_row, column=12).value = val_pilote

    # ✅ export
    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()

# ✅ EXECUTION
if data_file and template_file:
    if st.button("🚀 Générer le CRV"):
        try:
            df_input = read_csv_safe(data_file)

            if df_input.empty:
                st.error("❌ Aucune donnée détectée")
            else:
                st.success(f"✅ {len(df_input)} lignes chargées")
                st.dataframe(df_input.head(5))

                result = process_crv(df_input, template_file.read())

                st.download_button(
                    "📥 Télécharger le CRV",
                    result,
                    file_name="CRV_Final.xlsx"
                )

        except Exception as e:
            st.error(f"❌ Erreur : {e}")
