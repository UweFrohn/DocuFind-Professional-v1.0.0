from tkinter import ttk
import customtkinter as ctk


class ExcelSearchView:

    def __init__(self, root):
        self.root = root
        self.root.title("DocuFind Professional")
        self.root.geometry("1150x650")

        # CustomTkinter Dark Mode erzwingen
        ctk.set_appearance_mode("Dark")
        ctk.set_default_color_theme("blue")

        # --- Oberer Bereich (Ordnerauswahl & Hilfe) ---
        self.top_frame = ctk.CTkFrame(self.root, corner_radius=10)
        self.top_frame.pack(fill="x", padx=15, pady=15)

        self.btn_open = ctk.CTkButton(
            self.top_frame, text="Such-Ordner öffnen..."
        )
        self.btn_open.pack(side="left", padx=10, pady=10)

        self.folder_label = ctk.CTkLabel(
            self.top_frame,
            text="Kein Ordner ausgewählt",
            text_color="#ff5555",
            font=("Arial", 12, "bold"),
        )
        self.folder_label.pack(side="left", padx=10, expand=True, anchor="w")

        # Hilfe-Menü oben rechts
        self.help_menu = ctk.CTkOptionMenu(
            self.top_frame,
            values=["Über dieses Programm"],
            width=110,
            fg_color="#3b3b3b",
            button_color="#4a4a4a",
            button_hover_color="#5a5a5a"
        )
        self.help_menu.set("Hilfe")
        self.help_menu.pack(side="right", padx=10, pady=10)

        # --- Suchleiste & Fortschritt ---
        self.search_frame = ctk.CTkFrame(self.root, corner_radius=10)
        self.search_frame.pack(fill="x", padx=15, pady=(0, 15))

        self.lbl_search = ctk.CTkLabel(self.search_frame, text="Suchbegriff:")
        self.lbl_search.pack(side="left", padx=(15, 5), pady=10)

        # CTkComboBox statt CTkEntry für den Suchverlauf
        self.search_entry = ctk.CTkComboBox(
            self.search_frame, values=[], width=200
        )
        self.search_entry.set("")  # Startet standardmäßig leer
        self.search_entry.pack(side="left", padx=5, pady=10)

        # Dateityp-Auswahlmenü
        self.lbl_filetype = ctk.CTkLabel(self.search_frame, text="Dateityp:")
        self.lbl_filetype.pack(side="left", padx=(10, 5), pady=10)

        self.filetype_menu = ctk.CTkOptionMenu(
            self.search_frame,
            values=[
                "Alle Dateien",
                "Tabellen (.xlsx, .xls, .ods, .csv)",
                "Word & ODT (.docx, .odt)",
                "Nur ODT (.odt)",
                "Nur Textdateien (.txt)",
                "Präsentationen (.pptx)"
            ],
            width=190
        )
        self.filetype_menu.set("Alle Dateien")
        self.filetype_menu.pack(side="left", padx=5, pady=10)

        self.btn_search = ctk.CTkButton(
            self.search_frame, text="Suchen", state="disabled", width=100
        )
        self.btn_search.pack(side="left", padx=10, pady=10)

        # Fortschrittsanzeige (wird im Controller dynamisch gesteuert)
        self.progress = ctk.CTkProgressBar(self.search_frame, width=120)
        self.progress.pack(side="left", padx=10, pady=10, fill="x", expand=True)
        self.progress.set(0)

        self.progress_label = ctk.CTkLabel(self.search_frame, text="0/0", width=60)
        self.progress_label.pack(side="right", padx=15, pady=10)

        # --- Filter- & Exportleiste ---
        self.action_frame = ctk.CTkFrame(self.root, corner_radius=10, fg_color="transparent")
        self.action_frame.pack(fill="x", padx=15, pady=(0, 5))

        self.lbl_filter = ctk.CTkLabel(self.action_frame, text="Ergebnisse filtern:")
        self.lbl_filter.pack(side="left", padx=5, pady=5)

        self.filter_entry = ctk.CTkEntry(
            self.action_frame, placeholder_text="Tabelle live filtern...", width=250
        )
        self.filter_entry.pack(side="left", padx=5, pady=5)

        self.btn_export = ctk.CTkButton(
            self.action_frame, text="Ergebnisse exportieren...", state="disabled", fg_color="#2e7d32", hover_color="#1b5e20"
        )
        self.btn_export.pack(side="right", padx=5, pady=5)

        # Tipp-Label
        self.info_label = ctk.CTkLabel(
            self.root,
            text="💡 Tipp: Doppelklick auf eine Zeile öffnet die Datei aus ihrem Unterordner.",
            text_color="gray",
        )
        self.info_label.pack(anchor="w", padx=20, pady=(5, 5))

        # --- Ergebnistabelle (Treeview) ---
        self.tree_frame = ctk.CTkFrame(self.root, corner_radius=10)
        self.tree_frame.pack(fill="both", expand=True, padx=15, pady=(0, 15))

        self.setup_treeview_styles()

        columns = ("datei", "ordner", "tabelle", "zelle", "wert")
        self.tree = ttk.Treeview(
            self.tree_frame, columns=columns, show="headings", style="Dark.Treeview"
        )

        self.tree.heading("datei", text="Dateiname")
        self.tree.heading("ordner", text="Vollständiger Pfad (ab Hauptordner)")
        self.tree.heading("tabelle", text="Tabellenblatt / Typ")
        self.tree.heading("zelle", text="Spalte / Index")
        self.tree.heading("wert", text="Gefundener Inhalt")

        self.tree.column("datei", width=160)
        self.tree.column("ordner", width=260)
        self.tree.column("tabelle", width=130)
        self.tree.column("zelle", width=120)
        self.tree.column("wert", width=280)

        self.scrollbar = ttk.Scrollbar(
            self.tree_frame, orient="vertical", command=self.tree.yview
        )
        self.tree.configure(yscrollcommand=self.scrollbar.set)

        self.tree.pack(side="left", fill="both", expand=True, padx=(10, 0), pady=10)
        self.scrollbar.pack(side="right", fill="y", padx=(0, 10), pady=10)

    def setup_treeview_styles(self):
        style = ttk.Style()
        style.theme_use("default")

        style.configure(
            "Dark.Treeview",
            background="#2a2a2a",
            foreground="#ffffff",
            fieldbackground="#2a2a2a",
            rowheight=28,
            font=("Arial", 10),
        )
        style.map(
            "Dark.Treeview",
            background=[("selected", "#1f538d")],
            foreground=[("selected", "#ffffff")],
        )

        style.configure(
            "Dark.Treeview.Heading",
            background="#333333",
            foreground="#ffffff",
            relief="flat",
            font=("Arial", 10, "bold"),
        )
        style.map("Dark.Treeview.Heading", background=[("active", "#444444")])

    def show_about_dialog(self, license_text):
        """Öffnet das 'Über dieses Programm'-Fenster inklusive Lizenztext."""
        about_win = ctk.CTkToplevel(self.root)
        about_win.title("Über DocuFind Professional")
        about_win.geometry("540x440")
        about_win.resizable(False, False)

        # Fenster im Vordergrund halten
        about_win.transient(self.root)
        about_win.grab_set()

        lbl_title = ctk.CTkLabel(
            about_win, text="DocuFind Professional", font=("Arial", 18, "bold")
        )
        lbl_title.pack(pady=(20, 2))

        lbl_version = ctk.CTkLabel(
            about_win, text="Version 1.0 • Open-Source Dokumentensuche", text_color="gray"
        )
        lbl_version.pack(pady=(0, 10))

        lbl_desc = ctk.CTkLabel(
            about_win,
            text="Durchsucht lokale Verzeichnisse nach Begriffen in Tabellen-, Text- und Präsentationsdateien.",
            wraplength=480,
            justify="center"
        )
        lbl_desc.pack(pady=(0, 15))

        lbl_lic_header = ctk.CTkLabel(
            about_win, text="Lizenzbedingungen (MIT):", font=("Arial", 12, "bold")
        )
        lbl_lic_header.pack(anchor="w", padx=25, pady=(0, 5))

        # Scrollbares Textfeld für die LICENSE-Datei
        txt_license = ctk.CTkTextbox(about_win, width=490, height=200, font=("Consolas", 11))
        txt_license.pack(padx=25, pady=(0, 15))
        txt_license.insert("1.0", license_text)
        txt_license.configure(state="disabled")  # Nur lesbar machen

        btn_close = ctk.CTkButton(about_win, text="Schließen", command=about_win.destroy, width=120)
        btn_close.pack(pady=(0, 15))
