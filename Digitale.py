import math
from pathlib import Path

import pandas as pd
import streamlit as st


st.set_page_config(page_title="Aktionsbericht", layout="wide")
st.title("Aktionsbericht je Artikel und Woche")

DEMO_FILE = Path("Demo/KW22-export_20250128120914.xlsx")


# ---------------------------------------------------
# Hilfsfunktionen
# ---------------------------------------------------
def load_excel(file_source):
    raw = pd.read_excel(file_source, sheet_name="Kreuztabelle", header=None)

    # Kopfzeilen aus den ersten 2 Zeilen zusammensetzen
    top = raw.iloc[0].fillna("")
    bottom = raw.iloc[1].fillna("")

    columns = []
    for a, b in zip(top, bottom):
        a = str(a).strip()
        b = str(b).strip()

        if a and b:
            columns.append(b)
        elif a:
            columns.append(a)
        elif b:
            columns.append(b)
        else:
            columns.append("")

    df = raw.iloc[2:].copy()
    df.columns = columns

    # Leere Spaltennamen bereinigen
    cleaned = []
    fallback_names = [
        "Artikel",
        "Name",
        "Abteilung",
        "Jahr",
        "Woche",
    ]
    fallback_idx = 0

    for col in df.columns:
        col = str(col).strip()
        if col == "" or col.lower() == "nan":
            if fallback_idx < len(fallback_names):
                cleaned.append(fallback_names[fallback_idx])
                fallback_idx += 1
            else:
                cleaned.append(f"Spalte_{len(cleaned)+1}")
        else:
            cleaned.append(col)

    df.columns = cleaned

    # Nur relevante Spalten behalten, falls vorhanden
    wanted = [
        "Artikel",
        "Name",
        "Abteilung",
        "Jahr",
        "Woche",
        "Kennzahlen_Aktionsbericht",
        "Menge Aktion",
        "MO",
        "DI",
        "MI",
        "DO",
        "FR",
        "SA",
        "ø-Aktionspreis",
        "Bestand in\nBasis-ME (Gestern)",
        "Vorverkaufsvorschlagsmenge",
    ]

    existing = [c for c in wanted if c in df.columns]
    df = df[existing].copy()

    # Werte bereinigen
    for col in df.columns:
        df[col] = df[col].replace("nan", pd.NA)

    # Numerische Felder
    for col in [
        "Artikel",
        "Jahr",
        "Woche",
        "Menge Aktion",
        "MO",
        "DI",
        "MI",
        "DO",
        "FR",
        "SA",
        "ø-Aktionspreis",
        "Bestand in\nBasis-ME (Gestern)",
        "Vorverkaufsvorschlagsmenge",
    ]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")

    # Strings säubern
    for col in ["Name", "Abteilung", "Kennzahlen_Aktionsbericht"]:
        if col in df.columns:
            df[col] = df[col].astype("string").str.strip()

    # Nur Zeilen mit Artikel/Woche
    if "Artikel" in df.columns:
        df = df[df["Artikel"].notna()]
    if "Woche" in df.columns:
        df = df[df["Woche"].notna()]

    return df


def fmt_num(x, decimals=0):
    if pd.isna(x):
        return ""
    if decimals == 0:
        return f"{int(round(float(x))):,}".replace(",", ".")
    return f"{float(x):,.{decimals}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def fmt_price(x):
    if pd.isna(x):
        return ""
    return f"{float(x):.2f}".replace(".", ",")


def build_grouped_html_table(df: pd.DataFrame) -> str:
    html = []
    html.append("""
    <style>
    .report-wrap {
        overflow-x: auto;
        border: 1px solid #d9d9d9;
        border-radius: 8px;
        background: white;
    }
    table.report {
        border-collapse: collapse;
        width: 100%;
        min-width: 1600px;
        font-family: Arial, sans-serif;
        font-size: 13px;
    }
    .report th, .report td {
        border: 1px solid #d9d9d9;
        padding: 6px 8px;
        vertical-align: middle;
        white-space: nowrap;
    }
    .report thead th {
        background: #f3f4f6;
        font-weight: 600;
        text-align: left;
    }
    .report tbody tr:nth-child(even) {
        background: #fafafa;
    }
    .article-cell {
        background: #fcfcfc;
        font-weight: 500;
        vertical-align: top !important;
    }
    .sep-top td {
        border-top: 2px solid #8a8a8a;
    }
    .num { text-align: right; }
    .center { text-align: center; }
    </style>
    """)

    html.append('<div class="report-wrap">')
    html.append('<table class="report">')
    html.append("""
        <thead>
            <tr>
                <th>Artikel</th>
                <th>Name</th>
                <th>Abteilung</th>
                <th>Jahr</th>
                <th>Woche</th>
                <th>VerkaufsME</th>
                <th>Menge Aktion</th>
                <th>MO</th>
                <th>DI</th>
                <th>MI</th>
                <th>DO</th>
                <th>FR</th>
                <th>SA</th>
                <th>ø-Aktionspreis</th>
                <th>Bestand gestern</th>
                <th>Vorverkaufsvorschlag</th>
            </tr>
        </thead>
        <tbody>
    """)

    group_cols = ["Artikel", "Name", "Abteilung"]
    sort_cols = [c for c in ["Artikel", "Jahr", "Woche"] if c in df.columns]
    df = df.sort_values(sort_cols, ascending=[True, False, False][:len(sort_cols)]).copy()

    grouped = df.groupby(group_cols, dropna=False, sort=False)

    first_group = True
    for (artikel, name, abteilung), group in grouped:
        group = group.copy()
        rowspan = len(group)

        for i, (_, row) in enumerate(group.iterrows()):
            tr_class = ""
            if not first_group and i == 0:
                tr_class = ' class="sep-top"'

            html.append(f"<tr{tr_class}>")

            if i == 0:
                html.append(f'<td class="article-cell" rowspan="{rowspan}">{"" if pd.isna(artikel) else str(int(artikel)) if pd.notna(artikel) else ""}</td>')
                html.append(f'<td class="article-cell" rowspan="{rowspan}">{"" if pd.isna(name) else str(name)}</td>')
                html.append(f'<td class="article-cell" rowspan="{rowspan}">{"" if pd.isna(abteilung) else str(abteilung)}</td>')

            html.append(f'<td class="center">{fmt_num(row.get("Jahr"), 0)}</td>')
            html.append(f'<td class="center">{fmt_num(row.get("Woche"), 0)}</td>')
            html.append(f'<td>{"" if pd.isna(row.get("Kennzahlen_Aktionsbericht")) else str(row.get("Kennzahlen_Aktionsbericht"))}</td>')
            html.append(f'<td class="num">{fmt_num(row.get("Menge Aktion"), 0)}</td>')
            html.append(f'<td class="num">{fmt_num(row.get("MO"), 0)}</td>')
            html.append(f'<td class="num">{fmt_num(row.get("DI"), 0)}</td>')
            html.append(f'<td class="num">{fmt_num(row.get("MI"), 0)}</td>')
            html.append(f'<td class="num">{fmt_num(row.get("DO"), 0)}</td>')
            html.append(f'<td class="num">{fmt_num(row.get("FR"), 0)}</td>')
            html.append(f'<td class="num">{fmt_num(row.get("SA"), 0)}</td>')
            html.append(f'<td class="num">{fmt_price(row.get("ø-Aktionspreis"))}</td>')
            html.append(f'<td class="num">{fmt_num(row.get("Bestand in\\nBasis-ME (Gestern)"), 0)}</td>')
            html.append(f'<td class="num">{fmt_num(row.get("Vorverkaufsvorschlagsmenge"), 0)}</td>')

            html.append("</tr>")

        first_group = False

    html.append("</tbody></table></div>")
    return "".join(html)


# ---------------------------------------------------
# App
# ---------------------------------------------------
if "use_demo" not in st.session_state:
    st.session_state.use_demo = False

st.info("Zum Testen kannst du die Demodatei laden oder eine eigene Excel-Datei hochladen.")

col1, col2 = st.columns([1, 3])

with col1:
    if st.button("Demodatei laden"):
        st.session_state.use_demo = True

with col2:
    if st.session_state.use_demo:
        st.success("Demodatei ist aktiv.")

uploaded_file = st.file_uploader("Excel-Datei hochladen", type=["xlsx"])

if uploaded_file is not None:
    st.session_state.use_demo = False

file_source = None
if uploaded_file is not None:
    file_source = uploaded_file
elif st.session_state.use_demo:
    file_source = DEMO_FILE

if file_source is not None:
    try:
        df = load_excel(file_source)

        st.sidebar.header("Filter")

        artikel_suche = st.sidebar.text_input("Artikelnummer")
        name_suche = st.sidebar.text_input("Artikelname")
        abteilungen = sorted([x for x in df["Abteilung"].dropna().unique().tolist()]) if "Abteilung" in df.columns else []
        jahre = sorted([int(x) for x in df["Jahr"].dropna().unique().tolist()], reverse=True) if "Jahr" in df.columns else []

        selected_abteilungen = st.sidebar.multiselect("Abteilung", abteilungen)
        selected_jahre = st.sidebar.multiselect("Jahr", jahre, default=jahre)

        if artikel_suche:
            df = df[df["Artikel"].astype("Int64").astype(str).str.contains(artikel_suche, na=False)]

        if name_suche:
            df = df[df["Name"].astype(str).str.contains(name_suche, case=False, na=False)]

        if selected_abteilungen:
            df = df[df["Abteilung"].isin(selected_abteilungen)]

        if selected_jahre:
            df = df[df["Jahr"].isin(selected_jahre)]

        st.caption(f"{len(df):,} Zeilen".replace(",", "."))

        if df.empty:
            st.warning("Keine Daten nach Filterung gefunden.")
        else:
            html_table = build_grouped_html_table(df)
            st.components.v1.html(html_table, height=700, scrolling=True)

    except Exception as e:
        st.error(f"Fehler beim Laden der Datei: {e}")
else:
    st.info("Bitte eine Datei hochladen oder die Demodatei laden.")