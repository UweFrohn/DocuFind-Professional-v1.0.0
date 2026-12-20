import os
import platform
import subprocess
import threading
from tkinter import filedialog, messagebox
import pandas as pd
import sys

class ExcelSearchController:

    def __init__(self, model, view):
        self.model = model
        self.view = view

        self.is_searching = False
        self.all_results = []
        self.search_history = []

        # Plattformunabhängiger Speicherort im Benutzerverzeichnis (Windows, macOS, Linux)
        user_home = os.path.expanduser("~")
        history_dir = os.path.join(user_home, ".docufind")
        os.makedirs(history_dir, exist_ok=True)
        self.history_file = os.path.join(history_dir, "history.txt")

        # Event-Bindings aus der View verknüpfen
        self.view.btn_open.configure(command=self.open_folder)
        self.view.btn_search.configure(command=self.start_search_thread)
        self.view.search_entry.bind("<Return>", lambda event: self.start_search_thread())
        self.view.tree.bind("<Double-1>", self.open_file_on_double_click)
        self.view.filter_entry.bind("<KeyRelease>", self.filter_results)
        self.view.btn_export.configure(command=self.export_results)
        self.view.help_menu.configure(command=self.handle_help_menu)

        # Historie beim Programmstart automatisch laden
        self.load_history()

    def load_history(self):
        """Lädt die Suchhistorie aus der Textdatei, falls diese existiert."""
        if os.path.exists(self.history_file):
            try:
                with open(self.history_file, "r", encoding="utf-8") as f:
                    self.search_history = [line.strip() for line in f.readlines() if line.strip()]

                if self.search_history:
                    self.view.search_entry.configure(values=self.search_history)
            except Exception as e:
                print(f"Fehler beim Laden der Historie: {e}")

    def save_history(self):
        """Speichert die aktuelle Suchhistorie in die Textdatei."""
        try:
            with open(self.history_file, "w", encoding="utf-8") as f:
                for item in self.search_history:
                    f.write(f"{item}\n")
        except Exception as e:
            print(f"Fehler beim Speichern der Historie: {e}")

    def open_folder(self):
        if self.is_searching:
            return
        folder = filedialog.askdirectory(title="Wähle den Hauptordner aus")
        if folder:
            self.model.selected_folder = folder
            self.view.folder_label.configure(text=f"Ordner: {folder}", text_color="#55ff55")
            self.view.btn_search.configure(state="normal")

    def start_search_thread(self):
        if self.is_searching:
            return

        raw_search_term = self.view.search_entry.get().strip()
        search_term = raw_search_term.lower()

        if not search_term:
            messagebox.showwarning("Fehlende Eingabe", "Bitte gib einen Suchbegriff ein!")
            return

        if raw_search_term in self.search_history:
            self.search_history.remove(raw_search_term)

        self.search_history.insert(0, raw_search_term)

        if len(self.search_history) > 15:
            self.search_history.pop()

        self.view.search_entry.configure(values=self.search_history)
        self.save_history()

        self.is_searching = True
        self.view.btn_search.configure(state="disabled", text="Sucht...")
        self.view.btn_open.configure(state="disabled")
        self.view.btn_export.configure(state="disabled")
        self.view.filetype_menu.configure(state="disabled")
        self.view.filter_entry.delete(0, "end")

        # Aktiviert den Indeterminate-Modus (Endlos-Ladebalken)
        self.view.progress.configure(mode="indeterminate")
        self.view.progress.start()

        for item in self.view.tree.get_children():
            self.view.tree.delete(item)
        self.model.found_files_paths.clear()
        self.all_results.clear()

        selected_filter = self.view.filetype_menu.get()

        search_thread = threading.Thread(
            target=self.async_search_worker, args=(search_term, selected_filter), daemon=True
        )
        search_thread.start()

    def async_search_worker(self, search_term, selected_filter):
        files_to_search = self.model.get_all_files(selected_filter)
        total_files = len(files_to_search)

        if total_files == 0:
            self.view.root.after(0, lambda: messagebox.showinfo("Keine Dateien", "Keine passenden Dateien gefunden."))
            self.view.root.after(0, self.reset_ui_after_search)
            return

        self.view.root.after(0, lambda: self.view.progress_label.configure(text=f"0 / {total_files}"))
        results_found = False

        for index, (file_name, rel_dir, file_path) in enumerate(files_to_search, start=1):
            full_relative_path = os.path.relpath(file_path, self.model.selected_folder)
            file_results = self.model.search_file(file_path, file_name, search_term)

            if file_results:
                results_found = True
                self.view.root.after(0, self.insert_results_into_tree, file_name, full_relative_path, file_path, file_results)

            # Aktualisiert nur die Textanzeige (Zahlen), da der Balken eigenständig läuft
            self.view.root.after(0, lambda i=index: (
                self.view.progress_label.configure(text=f"{i} / {total_files}")
            ))

        self.view.root.after(0, self.reset_ui_after_search)
        if not results_found:
            self.view.root.after(0, lambda: messagebox.showinfo("Suche beendet", "Keine Übereinstimmungen gefunden."))

    def insert_results_into_tree(self, file_name, full_relative_path, file_path, results):
        for sheet_name, cell_coord, cell_value in results:
            values = (file_name, full_relative_path, sheet_name, cell_coord, cell_value)
            item_id = self.view.tree.insert("", "end", values=values)
            self.model.found_files_paths[item_id] = file_path
            self.all_results.append((item_id, values, file_path))

    def reset_ui_after_search(self):
        self.is_searching = False
        self.view.btn_search.configure(state="normal", text="Suchen")
        self.view.btn_open.configure(state="normal")
        self.view.filetype_menu.configure(state="normal")

        # Beendet den Indeterminate-Modus und setzt den Balken zurück
        self.view.progress.stop()
        self.view.progress.configure(mode="determinate")
        self.view.progress.set(0)

        if self.all_results:
            self.view.btn_export.configure(state="normal")

    def filter_results(self, event):
        filter_term = self.view.filter_entry.get().strip().lower()
        for item in self.view.tree.get_children():
            self.view.tree.delete(item)

        for old_id, values, file_path in self.all_results:
            if any(filter_term in str(val).lower() for val in values):
                new_id = self.view.tree.insert("", "end", values=values)
                self.model.found_files_paths[new_id] = file_path

    def export_results(self):
        visible_items = self.view.tree.get_children()
        if not visible_items:
            messagebox.showwarning("Export fehlgeschlagen", "Keine Daten zum Exportieren vorhanden.")
            return

        file_path = filedialog.asksaveasfilename(
            title="Ergebnisse speichern unter...",
            defaultextension=".xlsx",
            filetypes=[("Excel-Arbeitsmappe", "*.xlsx"), ("CSV-Datei (Kommagetrennt)", "*.csv")]
        )
        if not file_path:
            return

        export_data = []
        for item_id in visible_items:
            export_data.append(self.view.tree.item(item_id, "values"))

        columns = ["Dateiname", "Pfad ab Hauptordner", "Tabellenblatt / Typ", "Zelle / Koordinate", "Gefundener Wert"]
        df = pd.DataFrame(export_data, columns=columns)

        try:
            if file_path.lower().endswith(".csv"):
                df.to_csv(file_path, index=False, encoding="utf-8-sig", sep=";")
            else:
                df.to_excel(file_path, index=False)
            messagebox.showinfo("Erfolg", f"Ergebnisse erfolgreich exportiert:\n{os.path.basename(file_path)}")
        except Exception as e:
            messagebox.showerror("Fehler beim Export", f"Die Datei konnte nicht gespeichert werden:\n{e}")

    def open_file_on_double_click(self, event):
        if self.is_searching:
            return

        selected_items = self.view.tree.selection()
        if not selected_items:
            return

        selected_item = selected_items[0]
        full_path = self.model.found_files_paths.get(selected_item)

        if full_path and os.path.exists(full_path):
            try:
                if platform.system() == "Windows":
                    os.startfile(full_path)
                elif platform.system() == "Darwin":
                    subprocess.run(["open", full_path], check=True)
                else:
                    subprocess.run(["xdg-open", full_path], check=True)
            except Exception as e:
                messagebox.showerror("Fehler beim Öffnen", f"Die Datei konnte nicht geöffnet werden:\n{e}")
        else:
            messagebox.showerror("Datei nicht gefunden", "Der Pfad zu dieser Datei ist invalid.")

    def handle_help_menu(self, choice):
        # Menü-Anzeige sofort wieder auf "Hilfe" zurücksetzen
        self.view.help_menu.set("Hilfe")

        if choice == "Über dieses Programm":
            # Erkennt automatisch, ob das Programm als normale .py oder als PyInstaller-.exe läuft
            base_path = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
            license_path = os.path.join(base_path, "LICENSE")
            if os.path.exists(license_path):
                try:
                    with open(license_path, "r", encoding="utf-8") as f:
                        license_text = f.read()
                except Exception as e:
                    license_text = f"Fehler beim Lesen der Lizenzdatei: {e}"
            else:
                license_text = (
                "MIT License\n\n"
                "Keine lokale LICENSE-Datei gefunden.\n"
                "Bitte lege die Datei 'LICENSE' im Programmverzeichnis ab."
                )
        self.view.show_about_dialog(license_text)