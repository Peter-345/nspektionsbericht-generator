#!/usr/bin/env python3
"""
Programm zur Erstellung eines Word-Berichts aus einer CSV-Audit-Datei.
"""

import csv
import os
from datetime import datetime
from docx import Document
from docx.shared import Inches, Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from PIL import Image
import tempfile
import re


def detect_csv_encoding(csv_file):
    """Erkennt automatisch das richtige Encoding der CSV-Datei."""
    encodings = ['utf-8-sig', 'utf-8', 'latin-1', 'iso-8859-1', 'windows-1252', 'cp1252']

    for encoding in encodings:
        try:
            with open(csv_file, 'r', encoding=encoding) as f:
                # Versuche die ersten paar Zeilen zu lesen
                for _ in range(10):
                    line = f.readline()
                    if not line:
                        break
                # Wenn wir hier ankommen, hat das Encoding funktioniert
                return encoding
        except (UnicodeDecodeError, UnicodeError):
            continue

    # Fallback: latin-1 kann alle Bytes lesen (auch wenn die Interpretation falsch sein könnte)
    return 'latin-1'


def parse_csv_metadata(csv_file):
    """Parst die Metadaten am Anfang der CSV-Datei."""
    metadata = {}
    encoding = detect_csv_encoding(csv_file)
    with open(csv_file, 'r', encoding=encoding) as f:
        reader = csv.reader(f)
        for row in reader:
            if row and row[0] == 'ID':  # Start der Haupttabelle
                break
            if len(row) >= 2 and row[0] and row[1]:
                metadata[row[0]] = row[1]
    return metadata


def parse_csv_items(csv_file):
    """Parst die Audit-Items aus der CSV-Datei."""
    items = []
    found_header = False
    encoding = detect_csv_encoding(csv_file)

    with open(csv_file, 'r', encoding=encoding) as f:
        reader = csv.reader(f)
        for row in reader:
            if not found_header:
                if row and row[0] == 'ID':
                    found_header = True
                continue

            if len(row) >= 9:
                item = {
                    'id': row[0],
                    'type': row[1],
                    'label': row[2],
                    'options': row[3],
                    'parent': row[4],
                    'primary': row[5],
                    'secondary': row[6],
                    'media': row[7],
                    'note': row[8]
                }
                items.append(item)

    return items


def extract_value_from_primary(primary_text):
    """Extrahiert den Wert aus dem Primary-Feld (z.B. 'OK' aus '6bb1beb4...|OK')."""
    if '|' in primary_text:
        return primary_text.split('|')[1]
    return primary_text


def get_color_from_value(value):
    """Gibt eine Farbe basierend auf dem Wert zurück."""
    if 'OK' in value:
        return RGBColor(19, 133, 95)  # Grün
    elif 'Non-compliant' in value or '不合格' in value:
        return RGBColor(198, 0, 34)  # Rot
    elif 'Info' in value or '说明' in value:
        return RGBColor(255, 176, 0)  # Orange
    elif 'n. a.' in value:
        return RGBColor(112, 112, 112)  # Grau
    return None


def contains_chinese(text):
    """Prüft ob der Text chinesische Zeichen enthält."""
    for char in text:
        if '\u4e00' <= char <= '\u9fff':
            return True
        # Chinesische Satzzeichen
        if '\u3000' <= char <= '\u303f':  # CJK Symbole und Interpunktion
            return True
        if '\uff00' <= char <= '\uffef':  # Halbbreite und Vollbreite Formen
            return True
    return False


def add_text_with_color(paragraph, text, default_size=Pt(10), default_italic=True):
    """
    Fügt Text zum Paragraph hinzu.
    Zeilen die chinesische Zeichen enthalten werden komplett rot gefärbt, größer (15pt) und fett.
    """
    # Teile Text in Zeilen auf
    lines = text.split('\n')

    for i, line in enumerate(lines):
        if i > 0:
            paragraph.add_run('\n')

        if line:
            run = paragraph.add_run(line)

            # Wenn die Zeile chinesische Zeichen enthält
            if contains_chinese(line):
                run.font.color.rgb = RGBColor(198, 0, 34)  # Rot
                run.font.size = Pt(15)  # Größere Schriftgröße für chinesischen Text
                run.bold = True  # Fett für chinesischen Text
                run.italic = False  # Nicht kursiv

                # Verwende Microsoft YaHei oder SimSun für bessere chinesische Darstellung
                run.font.name = 'Microsoft YaHei'
                # Setze auch die ostasiatische Schriftart explizit
                rPr = run._element.get_or_add_rPr()
                rFonts = rPr.find(qn('w:rFonts'))
                if rFonts is None:
                    rFonts = OxmlElement('w:rFonts')
                    rPr.append(rFonts)
                rFonts.set(qn('w:eastAsia'), 'Microsoft YaHei')
                rFonts.set(qn('w:ascii'), 'Arial')
                rFonts.set(qn('w:hAnsi'), 'Arial')
            else:
                # Normale Formatierung für nicht-chinesische Zeilen
                run.font.name = 'Arial'
                run.font.size = default_size
                run.italic = default_italic


def rotate_image_if_needed(img_path):
    """
    Dreht das Bild bei Bedarf, damit die schmale Kante nach oben zeigt (Hochformat).
    Gibt den Pfad zum (eventuell gedrehten) Bild zurück.
    """
    try:
        img = Image.open(img_path)
        width, height = img.size

        # Wenn das Bild breiter als hoch ist (Querformat), um 90 Grad drehen
        if width > height:
            # Drehe um 90 Grad im Uhrzeigersinn für Hochformat
            img_rotated = img.rotate(-90, expand=True)

            # Konvertiere RGBA zu RGB wenn nötig (für PNG mit Transparenz)
            if img_rotated.mode == 'RGBA':
                # Erstelle weißen Hintergrund
                background = Image.new('RGB', img_rotated.size, (255, 255, 255))
                background.paste(img_rotated, mask=img_rotated.split()[3])  # 3 ist der Alpha-Kanal
                img_rotated = background

            # Bestimme Dateiendung basierend auf Original
            file_ext = os.path.splitext(img_path)[1].lower()
            if file_ext == '.png':
                temp_file = tempfile.NamedTemporaryFile(delete=False, suffix='.png')
                img_rotated.save(temp_file.name, 'PNG')
            else:
                temp_file = tempfile.NamedTemporaryFile(delete=False, suffix='.jpg')
                img_rotated.save(temp_file.name, 'JPEG', quality=95)

            temp_file.close()
            return temp_file.name
        else:
            # Bild ist bereits im Hochformat
            return img_path

    except Exception as e:
        print(f"Fehler beim Drehen von Bild {img_path}: {e}")
        return img_path


def add_images_to_document(doc, image_ids, base_path):
    """Fügt Bilder in Tabellenform zum Dokument hinzu (Hochformat, 3 pro Zeile)."""
    if not image_ids:
        return

    # Teile die Bild-IDs auf (durch Semikolon getrennt)
    ids = [id.strip() for id in image_ids.split(';') if id.strip()]

    # Sammle verfügbare Bildpfade
    image_paths = []
    temp_files = []  # Liste für temporäre Dateien

    for img_id in ids:
        img_path = None
        for ext in ['.jpg', '.jpeg', '.png']:
            potential_path = os.path.join(base_path, f"{img_id}{ext}")
            if os.path.exists(potential_path):
                img_path = potential_path
                break
        if img_path:
            # Drehe Bild falls nötig (für Hochformat)
            rotated_path = rotate_image_if_needed(img_path)
            image_paths.append(rotated_path)
            # Merke temporäre Dateien zum späteren Löschen
            if rotated_path != img_path:
                temp_files.append(rotated_path)

    if not image_paths:
        return

    # Erstelle Tabelle für Bilder (3 Spalten für Hochformat-Bilder)
    num_images = len(image_paths)
    num_rows = (num_images + 2) // 3  # Aufrunden für 3 Bilder pro Zeile

    table = doc.add_table(rows=num_rows, cols=3)

    # Entferne alle Rahmen auf Tabellen-Ebene
    tbl = table._element
    tblPr = tbl.tblPr
    if tblPr is None:
        tblPr = OxmlElement('w:tblPr')
        tbl.insert(0, tblPr)

    # Setze Table Borders auf "none"
    tblBorders = OxmlElement('w:tblBorders')
    for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'), 'none')
        border.set(qn('w:sz'), '0')
        border.set(qn('w:space'), '0')
        border.set(qn('w:color'), 'auto')
        tblBorders.append(border)
    tblPr.append(tblBorders)

    # Entferne auch Style (damit kein Style die Borders überschreibt)
    tblStyle = tblPr.find(qn('w:tblStyle'))
    if tblStyle is not None:
        tblPr.remove(tblStyle)

    for i, img_path in enumerate(image_paths):
        row_idx = i // 3
        col_idx = i % 3
        cell = table.rows[row_idx].cells[col_idx]

        try:
            # Füge Bild zur Zelle hinzu - Hochformat (schmale Kante nach oben)
            # Breite von 2.3 Zoll damit 3 Bilder nebeneinander passen
            paragraph = cell.paragraphs[0]
            run = paragraph.add_run()
            run.add_picture(img_path, width=Inches(2.3))
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        except Exception as e:
            print(f"Fehler beim Hinzufügen von Bild {img_path}: {e}")

    # Füge Abstand zwischen Zeilen hinzu, wenn mehr als 3 Bilder vorhanden sind
    if num_images > 3:
        for row_idx in range(num_rows):
            for cell in table.rows[row_idx].cells:
                # Füge unteren Abstand zur Zelle hinzu (ca. 2mm = 0.2cm)
                tc = cell._element
                tcPr = tc.get_or_add_tcPr()
                tcMar = OxmlElement('w:tcMar')
                bottom = OxmlElement('w:bottom')
                bottom.set(qn('w:w'), '113')  # 113 Twips = ca. 2mm
                bottom.set(qn('w:type'), 'dxa')
                tcMar.append(bottom)
                tcPr.append(tcMar)

    doc.add_paragraph()  # Leerzeile nach Tabelle

    # Lösche temporäre Dateien
    for temp_file in temp_files:
        try:
            os.unlink(temp_file)
        except:
            pass


def create_word_report(csv_file, output_file):
    """Erstellt einen Word-Bericht aus der CSV-Datei."""

    # Parse CSV
    metadata = parse_csv_metadata(csv_file)
    items = parse_csv_items(csv_file)

    # Erstelle das Dokument
    doc = Document()

    # Setze Arial als Standard-Schriftart für Normal-Text
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Arial'
    font.size = Pt(11)

    # Setze Arial für alle Überschriften-Stile
    try:
        doc.styles['Title'].font.name = 'Arial'
    except:
        pass
    for i in range(1, 10):
        try:
            heading_style = doc.styles[f'Heading {i}']
            heading_style.font.name = 'Arial'
        except:
            pass

    # Setze reduzierte Seitenränder für mehr Platz (0.5 Zoll = 1.27 cm)
    sections = doc.sections
    for section in sections:
        section.top_margin = Cm(1.27)
        section.bottom_margin = Cm(1.27)
        section.left_margin = Cm(1.27)
        section.right_margin = Cm(1.27)

    # Basis-Pfad für Bilder
    base_path = os.path.dirname(csv_file)

    # Titelseite mit fester Überschrift
    title = doc.add_heading('Inspektionsbericht (Mängelbericht)', 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    # Setze Arial für Titel
    for run in title.runs:
        run.font.name = 'Arial'

    # Informationen zur Titelseite
    info_items = {
        'Factory / 工厂': '',
        'Location / 地点': '',
        'Machine designation / 机器名称': '',
        'Date / 日期': '',
        'Inspector / 检查员': ''
    }

    # Sammle Titelseiten-Informationen
    for item in items:
        if item['type'] == 'section' and 'Title page' in item['label']:
            continue
        if item['label'] in info_items:
            if item['type'] == 'datetime' and item['primary']:
                try:
                    timestamp = int(item['primary'])
                    date = datetime.fromtimestamp(timestamp)
                    info_items[item['label']] = date.strftime('%d.%m.%Y %H:%M')
                except:
                    info_items[item['label']] = item['primary']
            elif item['type'] == 'address' and item['secondary']:
                # Extrahiere Adresse ohne Koordinaten
                addr = item['secondary'].split('(')[0].strip()
                info_items[item['label']] = addr
            else:
                info_items[item['label']] = item['primary']

    # Füge Titelseiten-Informationen hinzu
    doc.add_paragraph()
    for label, value in info_items.items():
        if value:
            p = doc.add_paragraph()
            label_run = p.add_run(f"{label}: ")
            label_run.bold = True
            label_run.font.name = 'Arial'
            value_run = p.add_run(value)
            value_run.font.name = 'Arial'

    # Füge Maschinenfotos hinzu (von der Titelseite)
    for item in items:
        if item['type'] == 'media' and 'Machine photo' in item['label']:
            if item['media']:
                doc.add_paragraph()
                add_images_to_document(doc, item['media'], base_path)

    doc.add_page_break()

    # Verarbeite die restlichen Sections und Items
    current_section = None
    current_category = None

    for item in items:
        # Überspringe Titelseiten-Items
        if item['parent']:
            parent_item = next((i for i in items if i['id'] == item['parent']), None)
            if parent_item and 'Title page' in parent_item.get('label', ''):
                continue

        if item['type'] == 'section':
            # Neue Section
            current_section = item['label']
            if 'Title page' not in current_section:
                heading = doc.add_heading(current_section, 1)
                for run in heading.runs:
                    run.font.name = 'Arial'

        elif item['type'] == 'category':
            # Kategorie (Unter-Überschrift)
            current_category = item['label']
            heading = doc.add_heading(current_category, 2)
            for run in heading.runs:
                run.font.name = 'Arial'

        elif item['type'] == 'list':
            # List-Item (Frage mit Antwort)
            if item['label'] and item['primary']:
                # Extrahiere den Wert
                value = extract_value_from_primary(item['primary'])

                # Nur Non-compliant und Info Punkte in den Bericht aufnehmen
                is_non_compliant = 'Non-compliant' in value or '不合格' in value
                is_info = 'Info' in value or '说明' in value

                if not (is_non_compliant or is_info):
                    continue  # Überspringe alle anderen Punkte

                # Füge die Frage hinzu (fett)
                p = doc.add_paragraph()
                question_run = p.add_run(item['label'])
                question_run.font.size = Pt(11)
                question_run.font.name = 'Arial'
                question_run.bold = True  # Label ist fett

                # Füge die Antwort hinzu (farbig)
                p.add_run("\n")
                answer_run = p.add_run(f"→ {value}")
                answer_run.font.size = Pt(11)
                answer_run.font.name = 'Arial'
                answer_run.bold = True

                # Spezielle Formatierung je nach Typ
                if is_non_compliant:
                    # Roter Hintergrund und weiße Schrift für Non-compliant
                    answer_run.font.color.rgb = RGBColor(255, 255, 255)  # Weiß
                    # Setze roten Hintergrund
                    shading_elm = OxmlElement('w:shd')
                    shading_elm.set(qn('w:fill'), 'C60022')  # Rot (198, 0, 34)
                    answer_run._element.get_or_add_rPr().append(shading_elm)
                elif is_info:
                    # Oranger Hintergrund und weiße Schrift für Info
                    answer_run.font.color.rgb = RGBColor(255, 255, 255)  # Weiß
                    # Setze orangen Hintergrund
                    shading_elm = OxmlElement('w:shd')
                    shading_elm.set(qn('w:fill'), 'FFB000')  # Orange (255, 176, 0)
                    answer_run._element.get_or_add_rPr().append(shading_elm)

                # Füge Notiz hinzu wenn vorhanden (Secondary enthält Notizen/Text)
                if item['secondary']:
                    p.add_run("\n")
                    # Füge Text mit Farbe hinzu (chinesische Zeichen in Rot)
                    add_text_with_color(p, item['secondary'], default_size=Pt(10), default_italic=True)

                # Füge Bilder hinzu wenn vorhanden (Media enthält Bild-IDs)
                if item['media']:
                    add_images_to_document(doc, item['media'], base_path)

                doc.add_paragraph()  # Leerzeile

    # Speichere das Dokument
    doc.save(output_file)
    print(f"Bericht erstellt: {output_file}")


if __name__ == "__main__":
    import sys
    import glob

    if len(sys.argv) > 1:
        csv_file = sys.argv[1]
    else:
        # Automatische Suche nach audit_* Ordner
        audit_folders = glob.glob("audit_*/")

        if not audit_folders:
            print("Fehler: Kein audit_* Ordner gefunden!")
            print("Stelle sicher, dass ein Ordner mit dem Namen 'audit_...' im aktuellen Verzeichnis existiert.")
            sys.exit(1)

        # Nimm den ersten gefundenen Ordner
        audit_folder = audit_folders[0].rstrip('/')

        # Suche nach CSV-Datei im Ordner
        csv_files = glob.glob(f"{audit_folder}/*.csv")

        if not csv_files:
            print(f"Fehler: Keine CSV-Datei im Ordner '{audit_folder}' gefunden!")
            sys.exit(1)

        csv_file = csv_files[0]
        print(f"Verwende CSV-Datei: {csv_file}")

    if not os.path.exists(csv_file):
        print(f"Fehler: CSV-Datei nicht gefunden: {csv_file}")
        sys.exit(1)

    # Erstelle Output-Dateinamen
    base_name = os.path.splitext(os.path.basename(csv_file))[0]
    output_file = f"{base_name}_report.docx"

    create_word_report(csv_file, output_file)
