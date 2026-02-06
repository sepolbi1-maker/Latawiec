# -*- coding: utf-8 -*-
"""
Created on Tue Feb  3 10:19:54 2026

@author: sepol_lsfadmin
"""
from __future__ import annotations

import sqlalchemy
import pyodbc

import html as htmlmod
import shutil
import glob
import os
from pathlib import Path
from datetime import datetime

import pandas as pd
import streamlit as st
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

PAGE_ICON = "📊"
TITLE_PREFIX = 'ELTP CE'


default_filename = f"export_ELTP_CE.xlsx"
default_dir = r'Y:\codes\latawiec\Service\ELTP_CE\data'  #str(Path.home() / "Desktop")  # zmień jeśli wolisz


list_of_files = glob.glob(os.path.join(default_dir) + r'\*.xlsx')
   
for f in list_of_files:
    print(f)
    os.remove(f)


# =========================
# EXCEL EXPORT (bez fajerwerków)
# =========================
def export_df_to_xlsx(
    df: pd.DataFrame,
    out_path: str | Path,
    sheet_name: str = "DATA",
    freeze_header: bool = True,
    enable_filter: bool = True,
    autosize_cols: bool = True,
) -> Path:
    out_path = Path(out_path)

    # zapis pandas -> xlsx
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name)

    # dopieszczenie openpyxl
    wb = load_workbook(out_path)
    ws = wb[sheet_name]

    # zamrożenie nagłówka
    if freeze_header:
        ws.freeze_panes = "A2"

    # filtrowanie po nagłówkach
    if enable_filter and ws.max_row >= 1 and ws.max_column >= 1:
        ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"

    # autoszerokość kolumn (na bazie max długości tekstu)
    if autosize_cols:
        for col_idx in range(1, ws.max_column + 1):
            col_letter = get_column_letter(col_idx)
            max_len = 0
            for row_idx in range(1, ws.max_row + 1):
                v = ws.cell(row=row_idx, column=col_idx).value
                if v is None:
                    continue
                s = str(v)
                if len(s) > max_len:
                    max_len = len(s)
            # sensowne ograniczenia, żeby nie robić absurdalnie szeroko
            ws.column_dimensions[col_letter].width = max(10, min(max_len + 2, 60))

    wb.save(out_path)
    return out_path


# =========================
# STREAMLIT VIEW
# =========================
def render_tables(df: pd.DataFrame) -> None:
    # 1) check czy są dane
    if df is None or df.empty:
        st.warning("Brak danych do wyświetlenia (df jest pusty).")
        return

    # st.success(f"Wczytano {len(df):,} wierszy, {df.shape[1]} kolumn.".replace(",", " "))

    # 2) czytelna tabela w streamlit (najlepszy UX)
    # st.subheader("Tabela (czytelna w Streamlit)")
    # st.dataframe(
    #     df,
    #     width='stretch',
    #     hide_index=True,
    #     height=520,
    # )



def app(df: pd.DataFrame) -> None:
    # st.set_page_config(page_title="Tabela + Export XLSX", layout="wide")
    # st.title("Tabela + eksport do XLSX")

    # render_tables(df)
    render_html_table(df)

    if df is None or df.empty:
        return

    # st.divider()
    # st.subheader("Eksport do XLSX na dysk")

    # default_filename = f"export_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    # default_dir = r'Y:\codes\latawiec\Service\ELTP_CE\data'  #str(Path.home() / "Desktop")  # zmień jeśli wolisz
    # out_dir = st.text_input("Folder docelowy (na serwerze gdzie działa Streamlit)", value=default_dir)
    # out_name = st.text_input("Nazwa pliku", value=default_filename)
    
    out_dir =default_dir
    out_name = default_filename

    # col1, col2 = st.columns([1, 2])


    out_path = Path(out_dir) / out_name

    try:
        saved_path = export_df_to_xlsx(
            df=df,
            out_path=out_path,
            sheet_name="DATA",
            freeze_header=True,
            enable_filter=True,
            autosize_cols=True,
        )
        print(f"Zapisano: {saved_path}")
    except Exception as e:
        print(f"Nie udało się zapisać pliku: {e}")


def render_html_table(df: pd.DataFrame) -> None:
    if df is None or df.empty:
        st.warning("Brak danych do wyświetlenia (df jest pusty).")
        return

    total_rows = len(df)
    # st.success(f"Wczytano {total_rows} wierszy, {df.shape[1]} kolumn.")

    css = """
    <style>
      div[data-testid="stMarkdownContainer"], .stMarkdown { width: 100% !important; }
      .tbl-wrap { width: 100% !important; margin: 0; padding: 0; }

      table.nice {
        width: 100% !important;
        border-collapse: collapse;
        table-layout: auto;
        font-size: 14px;
      }

      table.nice th, table.nice td {
        box-sizing: border-box;
        border: 1px solid #e5e7eb;
        padding: 8px 10px;
        vertical-align: top;
        text-align: left;
        white-space: normal;
        word-break: break-word;
        overflow-wrap: anywhere;
      }

      /* TOTAL row */
      table.nice thead tr.total-row th {
        background: #eef2ff;
        font-weight: 600;
        text-align: left;
      }

      /* Header row */
      table.nice thead tr.header-row th {
        position: sticky;
        top: 0;
        background: #dbeafe;   /* wyróżnij nagłówki kolorem */
        font-weight: 700;
        z-index: 2;
      }

      /* Zebra effect */
      table.nice tbody tr:nth-child(even) { background: #f9fafb; }
      table.nice tbody tr:nth-child(odd)  { background: #ffffff; }

      table.nice tbody tr:hover { background: #f3f4f6; }

      table.nice td.num, table.nice th.num { text-align: right; }
    </style>
    """

    df2 = df.copy()
    numeric_cols = set(df2.select_dtypes(include="number").columns.tolist())

    # Kolumny: zamień "_" na " "
    display_cols = [str(c).replace("_", " ") for c in df2.columns]

    # THEAD: najpierw TOTAL, potem nagłówki
    total_row = (
        f'<tr class="total-row"><th colspan="{len(display_cols)}">'
        f'TOTAL: {total_rows}'
        f"</th></tr>"
    )

    header_row = "<tr class='header-row'>" + "".join(
        f'<th class="{"num" if orig in numeric_cols else ""}">{htmlmod.escape(col)}</th>'
        for orig, col in zip(df2.columns, display_cols)
    ) + "</tr>"

    thead = f"<thead>{total_row}{header_row}</thead>"

    # TBODY
    rows = []
    for _, row in df2.iterrows():
        tds = []
        for c in df2.columns:
            v = "" if pd.isna(row[c]) else str(row[c])
            cls = "num" if c in numeric_cols else ""
            tds.append(f'<td class="{cls}">{htmlmod.escape(v)}</td>')
        rows.append("<tr>" + "".join(tds) + "</tr>")
    tbody = "<tbody>" + "".join(rows) + "</tbody>"

    table_html = f'<div class="tbl-wrap"><table class="nice">{thead}{tbody}</table></div>'
    st.markdown(css + table_html, unsafe_allow_html=True)




# def render_html_table(df: pd.DataFrame) -> None:
#     if df is None or df.empty:
#         st.warning("Brak danych do wyświetlenia (df jest pusty).")
#         return

#     # st.success(f"Wczytano {len(df)} wierszy, {df.shape[1]} kolumn.")

#     css = """
#     <style>
#       /* Streamlit potrafi ograniczać szerokość markdowna — wymuś 100% */
#       div[data-testid="stMarkdownContainer"], .stMarkdown { width: 100% !important; }
#       .tbl-wrap { width: 100% !important; margin: 0; padding: 0; }

#       table.nice {
#         width: 100% !important;
#         border-collapse: collapse;
#         table-layout: auto;            /* kluczowe: dopasuj do nagłówków/treści */
#         font-size: 14px;
#       }

#       table.nice th, table.nice td {
#         box-sizing: border-box;
#         border: 1px solid #e5e7eb;
#         padding: 8px 10px;
#         vertical-align: top;
#         text-align: left;

#         /* ładne zawijanie długich wartości, bez rozwalania szerokości */
#         white-space: normal;
#         word-break: break-word;
#         overflow-wrap: anywhere;
#       }

#       table.nice thead th {
#         position: sticky;
#         top: 0;
#         background: #f9fafb;
#         z-index: 1;
#       }

#       table.nice tbody tr:nth-child(even) { background: #fcfcfd; }
#       table.nice tbody tr:hover { background: #f3f4f6; }

#       table.nice td.num, table.nice th.num { text-align: right; }
#     </style>
#     """

#     # Przygotuj kopię do HTML i oznacz komórki liczbowe klasą "num" (dla wyrównania)
#     df2 = df.copy()

#     # Zbuduj HTML ręcznie, żeby móc dodać klasy do kolumn liczbowych
#     numeric_cols = set(df2.select_dtypes(include="number").columns.tolist())

#     # Header
#     thead = "<thead><tr>" + "".join(
#         f'<th class="{"num" if c in numeric_cols else ""}">{htmlmod.escape(str(c))}</th>'
#         for c in df2.columns
#     ) + "</tr></thead>"

#     # Body
#     rows = []
#     for _, row in df2.iterrows():
#         tds = []
#         for c in df2.columns:
#             v = "" if pd.isna(row[c]) else str(row[c])
#             cls = "num" if c in numeric_cols else ""
#             tds.append(f'<td class="{cls}">{htmlmod.escape(v)}</td>')
#         rows.append("<tr>" + "".join(tds) + "</tr>")
#     tbody = "<tbody>" + "".join(rows) + "</tbody>"

#     table_html = f'<div class="tbl-wrap"><table class="nice">{thead}{tbody}</table></div>'

#     st.markdown(css + table_html, unsafe_allow_html=True)
    
    

# =========================
# PRZYKŁADOWE UŻYCIE
# =========================
if __name__ == "__main__":
    # TU u Ciebie df będzie już gotowy z SQL.
    # Poniżej tylko przykład jakbyś chciał szybko przetestować:
    # df = pd.read_sql(query, conn)

    SERVER = 'database02.sepol.samsung.pl'
    DATABASE = 'service'
    CONNECTION_STRING = f'mssql://database02.sepol.samsung.pl/service?trusted_connection=yes&driver=SQL+Server'
    CONNECTION_STRING2 = 'DSN=mssql4'
    engine = sqlalchemy.create_engine(CONNECTION_STRING)
    
    
    
          # ----------  ELTP_CE ------- 
    sql = r'SELECT * FROM [service].[CORP\k.szewczak].[vvv_ELTP_CE] order by PENDING_DAYS desc;'
    df = pd.read_sql(sql, engine)
    cols = ["Service_order", "PENDING_DAYS", "ASC_code"]
    for col in cols:
        df[col] = pd.to_numeric(df[col], errors='coerce').astype('Int64').astype('string')
    st.set_page_config(page_title=TITLE_PREFIX, page_icon=PAGE_ICON, layout="wide")
    app(df)









    
    
=