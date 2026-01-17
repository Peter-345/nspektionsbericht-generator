#!/usr/bin/env python3
"""
Streamlit Web-App für Inspektionsbericht (Mängelbericht) Generator
"""

import streamlit as st
import os
import tempfile
import zipfile
import shutil
from create_word_report import create_word_report

# Seitenkonfiguration
st.set_page_config(
    page_title="Inspektionsbericht Generator",
    page_icon="📋",
    layout="wide"
)

# Titel und Beschreibung
st.title("📋 Inspektionsbericht (Mängelbericht) Generator")
st.markdown("""
Diese Web-App erstellt automatisch einen professionellen Mängelbericht aus Ihrer Audit-CSV-Datei.

**Funktionen:**
- Nur Non-compliant und Info-Punkte werden angezeigt
- Automatische Bildrotation (hochkant, 3 pro Zeile)
- Zweisprachig: Deutsch & Chinesisch
- Professional formatiert mit Arial & Microsoft YaHei
""")

st.divider()

# Anleitung
with st.expander("📖 Anleitung", expanded=False):
    st.markdown("""
    ### So funktioniert's:

    1. **ZIP-Datei vorbereiten**:
       - Packe deine CSV-Datei und alle Bilder in einen ZIP-Ordner
       - Die Struktur sollte sein: `audit_xxx/audit_xxx.csv` + alle Bild-Dateien im gleichen Ordner

    2. **ZIP-Datei hochladen**:
       - Klicke auf "Browse files" unten
       - Wähle deine ZIP-Datei aus

    3. **Bericht generieren**:
       - Klicke auf "Bericht erstellen"
       - Warte bis der Bericht generiert wurde

    4. **Bericht herunterladen**:
       - Klicke auf den Download-Button
       - Speichere die Word-Datei auf deinem Computer
    """)

st.divider()

# File Upload
st.subheader("1️⃣ ZIP-Datei hochladen")
uploaded_file = st.file_uploader(
    "Wähle eine ZIP-Datei mit CSV und Bildern",
    type=['zip'],
    help="Die ZIP-Datei sollte die CSV-Datei und alle zugehörigen Bilder enthalten"
)

if uploaded_file is not None:
    st.success(f"✅ Datei hochgeladen: {uploaded_file.name} ({uploaded_file.size / 1024 / 1024:.1f} MB)")

    # Button zum Erstellen des Berichts
    st.divider()
    st.subheader("2️⃣ Bericht erstellen")

    if st.button("🚀 Bericht erstellen", type="primary", use_container_width=True):
        with st.spinner("Bericht wird erstellt... Bitte warten..."):
            try:
                # Temporäres Verzeichnis erstellen
                temp_dir = tempfile.mkdtemp()

                # ZIP-Datei extrahieren
                zip_path = os.path.join(temp_dir, "upload.zip")
                with open(zip_path, "wb") as f:
                    f.write(uploaded_file.getvalue())

                with zipfile.ZipFile(zip_path, 'r') as zip_ref:
                    zip_ref.extractall(temp_dir)

                # Finde die CSV-Datei
                csv_file = None
                for root, dirs, files in os.walk(temp_dir):
                    for file in files:
                        if file.endswith('.csv'):
                            csv_file = os.path.join(root, file)
                            break
                    if csv_file:
                        break

                if not csv_file:
                    st.error("❌ Keine CSV-Datei in der ZIP-Datei gefunden!")
                else:
                    # Erstelle den Bericht
                    output_file = os.path.join(temp_dir, "Inspektionsbericht.docx")

                    # Progress Bar
                    progress_bar = st.progress(0)
                    status_text = st.empty()

                    status_text.text("📄 CSV-Datei wird verarbeitet...")
                    progress_bar.progress(25)

                    status_text.text("🖼️ Bilder werden verarbeitet...")
                    progress_bar.progress(50)

                    # Erstelle den Bericht
                    create_word_report(csv_file, output_file)

                    status_text.text("📋 Bericht wird finalisiert...")
                    progress_bar.progress(75)

                    # Lese die generierte Datei
                    with open(output_file, "rb") as f:
                        docx_data = f.read()

                    progress_bar.progress(100)
                    status_text.text("✅ Bericht erfolgreich erstellt!")

                    # Aufräumen
                    shutil.rmtree(temp_dir)

                    # Download Button
                    st.divider()
                    st.subheader("3️⃣ Bericht herunterladen")
                    st.download_button(
                        label="📥 Inspektionsbericht herunterladen",
                        data=docx_data,
                        file_name="Inspektionsbericht_Maengelbericht.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        type="primary",
                        use_container_width=True
                    )

                    st.success("🎉 Fertig! Du kannst den Bericht jetzt herunterladen.")

            except Exception as e:
                st.error(f"❌ Fehler beim Erstellen des Berichts: {str(e)}")
                import traceback
                st.code(traceback.format_exc())

# Footer
st.divider()
st.markdown("""
<div style='text-align: center; color: gray; padding: 20px;'>
    <small>Inspektionsbericht Generator v1.0 | Erstellt mit Streamlit</small>
</div>
""", unsafe_allow_html=True)
