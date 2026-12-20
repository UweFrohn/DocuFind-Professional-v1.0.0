import os
import zipfile
import xml.etree.ElementTree as ET
import pandas as pd
from pypdf import PdfReader


class ExcelSearchModel:

    def __init__(self):
        self.selected_folder = ""
        self.found_files_paths = {}  # Speichert {item_id: absoluter_pfad}

    def get_all_files(self, file_filter="Alle Dateien"):
        """Findet alle unterstützten Dateien basierend auf dem gewählten Filter."""
        filter_map = {
            "Alle Dateien": (".xlsx", ".xls", ".ods", ".xlsm", ".xlsb", ".csv", ".odt", ".docx", ".pptx", ".txt", ".pdf"),
            "Tabellen (.xlsx, .xls, .ods, .csv)": (".xlsx", ".xls", ".ods", ".xlsm", ".xlsb", ".csv"),
            "Word & ODT (.docx, .odt)": (".docx", ".odt"),
            "Nur ODT (.odt)": (".odt",),
            "Nur Textdateien (.txt)": (".txt",),
            "PDF-Dokumente (.pdf)": (".pdf",),
            "Präsentationen (.pptx)": (".pptx",)
        }

        valid_extensions = filter_map.get(file_filter, filter_map["Alle Dateien"])
        files_to_search = []

        if not self.selected_folder:
            return files_to_search

        for root_dir, _, files in os.walk(self.selected_folder):
            for file in files:
                if file.lower().endswith(valid_extensions):
                    full_path = os.path.join(root_dir, file)
                    files_to_search.append((file, root_dir, full_path))

        return files_to_search

    def search_file(self, file_path, file_name, search_term):
        """Durchsucht Tabellen, Textdokumente, Textdateien, PDFs oder Präsentationen."""
        lower_name = file_name.lower()
        results = []

        try:
            # 1. PDF-Dokumente (.pdf)
            if lower_name.endswith(".pdf"):
                self._search_pdf_file(file_path, search_term, results)

            # 2. OpenOffice / LibreOffice Textdokument (.odt)
            elif lower_name.endswith(".odt"):
                self._search_odt_file(file_path, search_term, results)

            # 3. Einfache Textdateien (.txt)
            elif lower_name.endswith(".txt"):
                self._search_txt_file(file_path, search_term, results)

            # 4. Microsoft Word (.docx)
            elif lower_name.endswith(".docx"):
                self._search_docx_file(file_path, search_term, results)

            # 5. Microsoft PowerPoint (.pptx)
            elif lower_name.endswith(".pptx"):
                self._search_pptx_file(file_path, search_term, results)

            # 6. CSV-Dateien (ohne Tabellenblätter)
            elif lower_name.endswith(".csv"):
                try:
                    df = pd.read_csv(file_path, dtype=str, sep=";", encoding="utf-8-sig")
                except Exception:
                    df = pd.read_csv(file_path, dtype=str, sep=",", encoding="utf-8")
                self._search_dataframe(df, "Standard-CSV", search_term, results)

            # 7. Alle Tabellenformate (Excel: .xlsx, .xlsm, .xlsb, .xls / OpenOffice: .ods)
            else:
                engine = None
                if lower_name.endswith(".ods"):
                    engine = "odf"
                elif lower_name.endswith(".xlsb"):
                    engine = "pyxlsb"

                excel_file = pd.ExcelFile(file_path, engine=engine)
                for sheet_name in excel_file.sheet_names:
                    df = pd.read_excel(file_path, sheet_name=sheet_name, dtype=str, engine=engine)
                    self._search_dataframe(df, sheet_name, search_term, results)

        except Exception as e:
            print(f"Fehler beim Lesen von {file_name}: {e}")

        return results

    def _search_pdf_file(self, file_path, search_term, results):
        """Durchsucht PDF-Dateien seiten- und zeilenweise."""
        reader = PdfReader(file_path)
        if reader.is_encrypted:
            return

        for page_num, page in enumerate(reader.pages, start=1):
            text = page.extract_text()
            if not text:
                continue

            for line in text.splitlines():
                clean_line = line.strip()
                if clean_line and search_term in clean_line.lower():
                    results.append(("PDF-Dokument", f"Seite {page_num}", clean_line))

    def _search_dataframe(self, df, sheet_name, search_term, results):
        """Hilfsmethode für Tabellendaten."""
        for row_idx, row in df.iterrows():
            for col_name in df.columns:
                cell_value = str(row[col_name])

                if search_term in cell_value.lower():
                    excel_row = row_idx + 2
                    cell_coord = f"{col_name} / Zeile {excel_row}"
                    results.append((sheet_name, cell_coord, cell_value))

    def _search_txt_file(self, file_path, search_term, results):
        """Durchsucht reine Textdateien (.txt) zeilenweise."""
        try:
            with open(file_path, "r", encoding="utf-8") as f:
                lines = f.readlines()
        except UnicodeDecodeError:
            with open(file_path, "r", encoding="latin-1") as f:
                lines = f.readlines()

        for line_idx, line in enumerate(lines, start=1):
            clean_line = line.strip()
            if clean_line and search_term in clean_line.lower():
                results.append(("Textdatei", f"Zeile {line_idx}", clean_line))

    def _search_odt_file(self, file_path, search_term, results):
        """Durchsucht .odt Dateien ohne externe Bibliotheken."""
        with zipfile.ZipFile(file_path) as odt_zip:
            with odt_zip.open("content.xml") as content_file:
                tree = ET.parse(content_file)
                root = tree.getroot()

                paragraph_idx = 1
                for paragraph in root.iter("{urn:oasis:names:tc:opendocument:xmlns:text:1.0}p"):
                    paragraph_text = "".join(paragraph.itertext()).strip()
                    if paragraph_text and search_term in paragraph_text.lower():
                        results.append(("Textdokument", f"Absatz {paragraph_idx}", paragraph_text))
                    if paragraph_text:
                        paragraph_idx += 1

    def _search_docx_file(self, file_path, search_term, results):
        """Durchsucht Microsoft Word (.docx) Dateien absatzweise."""
        with zipfile.ZipFile(file_path) as docx_zip:
            with docx_zip.open("word/document.xml") as content_file:
                tree = ET.parse(content_file)
                root = tree.getroot()

                ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}

                paragraph_idx = 1
                for paragraph in root.findall(".//w:p", ns):
                    paragraph_text = "".join(paragraph.itertext()).strip()
                    if paragraph_text and search_term in paragraph_text.lower():
                        results.append(("Word-Dokument", f"Absatz {paragraph_idx}", paragraph_text))
                    if paragraph_text:
                        paragraph_idx += 1

    def _search_pptx_file(self, file_path, search_term, results):
        """Durchsucht Microsoft PowerPoint (.pptx) Dateien folienweise."""
        with zipfile.ZipFile(file_path) as pptx_zip:
            slide_files = [f for f in pptx_zip.namelist() if f.startswith("ppt/slides/slide")]

            ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}

            slide_files.sort(key=lambda x: int("".join(filter(str.isdigit, x)) or 0))

            for slide_file in slide_files:
                slide_num = "".join(filter(str.isdigit, slide_file))

                with pptx_zip.open(slide_file) as content_file:
                    tree = ET.parse(content_file)
                    root = tree.getroot()

                    text_nodes = root.findall(".//a:t", ns)
                    slide_text = " ".join([node.text for node in text_nodes if node.text]).strip()

                    if slide_text and search_term in slide_text.lower():
                        results.append(("Präsentation", f"Folie {slide_num}", slide_text))
