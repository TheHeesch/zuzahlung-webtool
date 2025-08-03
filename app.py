import streamlit as st
import pandas as pd
from PyPDF2 import PdfReader, PdfWriter
from PyPDF2.generic import BooleanObject, NameObject, DictionaryObject
from io import BytesIO
from datetime import datetime, timedelta
import zipfile

# Funktion: Sichtbarkeit aktivieren
def set_need_appearances_writer(writer):
    if "/AcroForm" in writer._root_object:
        writer._root_object["/AcroForm"].update(
            {NameObject("/NeedAppearances"): BooleanObject(True)}
        )
    else:
        writer._root_object.update({
            NameObject("/AcroForm"): DictionaryObject({
                NameObject("/NeedAppearances"): BooleanObject(True)
            })
        })

# App
st.title("Zuzahlungsformular-Generator")
st.markdown("Lade eine Excel-Datei hoch, um automatisch Seite 5 als PDF auszufüllen.")

uploaded_excel = st.file_uploader("Excel mit Patientendaten (xlsx)", type=["xlsx"])
uploaded_pdf = st.file_uploader("Leere Original-PDF mit Seite 5", type=["pdf"])

start_nummer = st.number_input("Startnummer für neue Rechnungsnummer (z.B. 96)", min_value=1, value=96)

if uploaded_excel and uploaded_pdf:
    df = pd.read_excel(uploaded_excel)

    # Erwartete Spaltenprüfung
    required_cols = ["Nachname", "Vorname", "Rechnungsnummer", "Betrag", "Rechnungsdatum"]
    if not all(col in df.columns for col in required_cols):
        st.error(f"Die Excel-Datei muss folgende Spalten enthalten: {', '.join(required_cols)}")
    else:
        reader = PdfReader(uploaded_pdf)
        output_zip = BytesIO()

        with zipfile.ZipFile(output_zip, 'w') as zipf:
            for idx, row in df.iterrows():
                last, first = row["Nachname"], row["Vorname"]
                invoice = row["Rechnungsnummer"]
                amount = float(row["Betrag"])
                datum = pd.to_datetime(row["Rechnungsdatum"]).date()

                neue_rzz = f"RZZ2025-{start_nummer + idx}"
                mahn1 = datum.strftime("%d.%m.%Y")
                mahn2 = (datum + timedelta(days=10)).strftime("%d.%m.%Y")
                mahn3 = (datum + timedelta(days=20)).strftime("%d.%m.%Y")

                fields = {
                    "IK": "442100196",
                    "NameBezeichnung": "Praxis für Physiotherapie Michael Reese",
                    "Ansprechpartner": "Tanja Ekersular",
                    "Telefonnummer": "0431 525201",
                    "EMail": "michaelreese@gmx.de",
                    "Name": last,
                    "Vorname": first,
                    "Einzelrechnungsnr": invoice,
                    "neue Rechnungsnr": neue_rzz,
                    "EUR": f"{amount:.2f}",
                    "Datum1": mahn1,
                    "Datum2": mahn2,
                    "Datum3": mahn3,
                    "Bemerkung1": "per Post",
                    "Bemerkung2": "per Post",
                    "Bemerkung3": "per Post",
                    "Raum für Mitteilungen an den Kostenträger": "Trotz Erinnerung und Mahnung keine Zahlung erfolgt",
                    "Datum": ""
                }

                writer = PdfWriter()
                writer.add_page(reader.pages[4])
                writer.update_page_form_field_values(writer.pages[0], fields)
                set_need_appearances_writer(writer)

                buffer = BytesIO()
                writer.write(buffer)
                pdf_filename = f"{last}_{first.replace(' ', '_')}.pdf"
                zipf.writestr(pdf_filename, buffer.getvalue())

        output_zip.seek(0)
        st.download_button("ZIP-Datei herunterladen", output_zip, file_name="Zuzahlungsformulare.zip")