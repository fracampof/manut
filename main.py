import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import pandas as pd
import os
from datetime import datetime
import customtkinter as ctk
from tkinter import font as tkfont

# NOTE: UI font preference - web equivalent would import Inter via CSS:
# @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600&display=swap');
# We attempt to prefer 'Inter' if available on the system. If not present, system fallback is used.

# Import funzioni di gestione dati
from fornitori_data import load_fornitori
import threading
import time
from machines_manager import MachinesManager
from suppliers_manager import SuppliersManager

# Sistema di Logging Operazioni
LOG_FILE = "log_operazioni.xlsx"

def initialize_log_file():
    """Inizializza il file di log se non esiste"""
    try:
        if not os.path.exists(LOG_FILE):
            # Crea il DataFrame con le colonne richieste
            log_data = {
                'DataOra': [],
                'Tipo Operazione': [],
                'Modulo': [],
                'Macchina': [],
                'Ricambio': [],
                'Quantità': [],
                'Descrizione Operazione': [],
                'Note': []
            }
            df = pd.DataFrame(log_data)
            df.to_excel(LOG_FILE, index=False, engine='openpyxl')
            print(f"[LOG] Creato file di log: {LOG_FILE}")
        else:
            print(f"[LOG] File di log esistente: {LOG_FILE}")
    except Exception as e:
        print(f"[ERROR] Errore creazione file log: {e}")

def log_operazione(tipo_operazione, modulo="", macchina="", ricambio="", quantita="", descrizione="", note=""):
    """Registra un'operazione nel file di log Excel"""
    try:
        # Ottieni data e ora correnti
        now = datetime.now()
        dataora_str = now.strftime("%d/%m/%Y %H:%M:%S")
        
        # Nuova riga di log
        new_row = {
            'DataOra': dataora_str,
            'Tipo Operazione': tipo_operazione,
            'Modulo': modulo,
            'Macchina': macchina,
            'Ricambio': ricambio,
            'Quantità': quantita,
            'Descrizione Operazione': descrizione,
            'Note': note
        }
        
        # Carica dati esistenti e aggiungi nuova riga
        if os.path.exists(LOG_FILE):
            df = pd.read_excel(LOG_FILE, engine='openpyxl')
            df = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)
        else:
            df = pd.DataFrame([new_row])
        
        # Salva il file aggiornato
        df.to_excel(LOG_FILE, index=False, engine='openpyxl')
        print(f"[LOG] Registrato: {tipo_operazione} - {ricambio}")
        
    except Exception as e:
        print(f"[ERROR] Errore logging operazione: {e}")

class WarehouseManager:
    def __init__(self):
        # Inizializza sistema di logging
        initialize_log_file()
        
        # Impostazioni CustomTkinter - Tema Dark Moderno
        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("blue")
        
        # Finestra principale
        self.root = ctk.CTk()
        self.root.title("Gestione Magazzino Ricambi")
        
        # Ottieni dimensioni schermo e imposta finestra
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()
        
        # Calcola dimensioni finestra per schermo intero
        window_width = screen_width
        window_height = screen_height
        
        # Imposta dimensioni massime a schermo intero
        min_width = 1000
        min_height = 600
        max_width = screen_width
        max_height = screen_height
        
        # Applica dimensioni a schermo intero
        self.root.geometry(f"{window_width}x{window_height}+0+0")  # Copre tutto lo schermo
        self.root.minsize(min_width, min_height)
        self.root.maxsize(max_width, max_height)
        
        # Forza finestra a schermo intero (fullscreen mode)
        # self.root.attributes('-fullscreen', True)  # Disabilitato temporaneamente
        self.root.state('zoomed')  # Usa maximize invece di fullscreen
        self.root.lift()
        self.root.focus_force()
        
        # Assicura che il fullscreen sia applicato dopo l'avvio
        self.root.after(100, lambda: self.root.state('zoomed'))
        self.root.after(200, lambda: self.root.lift())
        self.root.after(300, lambda: self.root.focus_force())
        
        # Percorso file Excel
        self.excel_file = "magazzino_ricambi.xlsx"
        self.machines_file = "macchine.xlsx"
        
        # Variabili per gestione pagine
        self.current_page = "Gestione Magazzino"
        self.pages = {}
        
        # Variabili per allarmi
        self.alert_button = None
        self.is_alerting = False
        self.stop_alert = False
        self.alert_thread = None
        
        # Variabili per ordinamento
        self.sort_column = None
        self.sort_reverse = False
        
        # Variabili di stato per sistema filtro centralizzato
        self.filtro_kpi = None  # None, "tutti", "critici", "ordine", "attenzione"
        self.filtro_macchina = "Tutte"
        self.filtro_tipo = "Tutti"
        self.filtro_fornitore = "Tutti"
        self.search_text = ""
        # debounce helper for live search
        self._search_after_id = None
        
        # File movimenti per storico
        self.movements_file = "movimenti.xlsx"
        self.initialize_movements_database()
        
        # Inizializza il database Excel se non esiste
        self.initialize_database()
        self.initialize_machines_database()
        
        # Aggiorna database esistente con nuove colonne
        self.update_existing_database()
        
        # Crea l'interfaccia
        self.create_widgets()
        
        # Forza schermo intero dopo la creazione dei widget
        self.root.state('zoomed')  # Usa maximize invece di fullscreen
        self.root.lift()
        self.root.focus_force()
        
        # Non usare retry mechanism che causa errori
        # self.root.after(100, self.force_fullscreen)
        
        # Carica i dati
        self.load_data()
        
        # Controlla allarmi all'avvio
        self.check_alerts_on_startup()
        
    def force_fullscreen(self):
        """Forza il fullscreen multiple volte per assicurarsi che venga applicato"""
        try:
            # self.root.attributes('-fullscreen', True)  # Disabilitato temporaneamente
            self.root.state('zoomed')  # Usa maximize invece di fullscreen
            self.root.lift()
            self.root.focus_force()
            # Ritenta dopo altri 100ms se necessario
            self.root.after(100, self.force_fullscreen)
        except:
            pass
        
    def update_existing_database(self):
        """Aggiorna file Excel esistenti aggiungendo le colonne mancanti"""
        try:
            if os.path.exists(self.excel_file):
                df = pd.read_excel(self.excel_file, engine='openpyxl')
                
                # Aggiungi colonna LeadTime se mancante
                if 'LeadTime' not in df.columns:
                    df['LeadTime'] = 0
                    df.to_excel(self.excel_file, index=False, engine='openpyxl')
                    print("[LOG] Colonna LeadTime aggiunta al database")
                
                # Aggiungi colonna Ordinato se mancante
                if 'Ordinato' not in df.columns:
                    df['Ordinato'] = False
                    df.to_excel(self.excel_file, index=False, engine='openpyxl')
                    print("[LOG] Colonna Ordinato aggiunta al database")
        except Exception as e:
            print(f"[ERROR] Errore nell'aggiornamento database: {str(e)}")

    def initialize_database(self):
        """Crea il file Excel con la struttura base se non esiste"""
        if not os.path.exists(self.excel_file):
            # Struttura del database
            columns = [
                'ID', 'Codice Ricambio', 'Descrizione', 'Tipo', 
                'Macchina Compatibile', 'Quantità', 'Giacenza Minima', 
                'Livello Criticità', 'Ubicazione', 'Fornitore', 
                'Data Ultimo Aggiornamento', 'Note', 'LeadTime'
            ]
            
            df = pd.DataFrame(columns=columns)
            df.to_excel(self.excel_file, index=False, engine='openpyxl')
    
    def initialize_machines_database(self):
        """Crea il file Excel per le macchine se non esiste"""
        try:
            if not os.path.exists(self.machines_file):
                df_machines = pd.DataFrame(columns=['Nome Macchina', 'Tipo', 'Posizione', 'Note'])
                df_machines.to_excel(self.machines_file, index=False, engine='openpyxl')
                print("[LOG] Database macchine creato")
        except Exception as e:
            print(f"[ERROR] Errore nella creazione del database macchine: {str(e)}")
    
    def initialize_movements_database(self):
        """Crea il file Excel per i movimenti se non esiste"""
        try:
            if not os.path.exists(self.movements_file):
                df_movements = pd.DataFrame(columns=[
                    'ID', 'Data', 'Tipo', 'Codice Ricambio', 'Descrizione', 
                    'Quantità', 'Macchina', 'Fornitore', 'Note'
                ])
                df_movements.to_excel(self.movements_file, index=False, engine='openpyxl')
                print("[LOG] Database movimenti creato")
        except Exception as e:
            print(f"[ERROR] Errore nella creazione del database movimenti: {str(e)}")
    
    def create_widgets(self):
        """Crea l'interfaccia grafica moderna con sidebar e pagine"""
        # Container principale
        main_container = ctk.CTkFrame(self.root, fg_color="transparent")
        main_container.pack(fill="both", expand=True, padx=0, pady=0)
        # Try to prefer Inter font if available on system
        try:
            default_font = tkfont.nametofont("TkDefaultFont")
            default_font.configure(family='Inter')
        except Exception:
            pass
        
        # Sidebar sinistra
        self.create_sidebar(main_container)
        
        # Area contenuto destra
        self.create_content_area(main_container)
        
        # Crea le pagine
        self.create_pages()
        
        # Mostra pagina di default
        self.show_page("Gestione Magazzino")
    
    def create_sidebar(self, parent):
        """Crea la sidebar sinistra con navigazione professionale"""
        # Frame sidebar con colore leggermente più chiaro
        self.sidebar = ctk.CTkFrame(parent, width=220, corner_radius=0, fg_color="#2A2A2A")
        self.sidebar.pack(side="left", fill="y", padx=(0, 2))
        self.sidebar.pack_propagate(False)
        
        # Titolo applicazione
        title_frame = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        title_frame.pack(fill="x", padx=15, pady=(25, 35))
        
        app_title = ctk.CTkLabel(
            title_frame, 
            text="Cor-Filters", 
            font=ctk.CTkFont(size=22, weight="bold"),
            text_color="#1976D2"
        )
        app_title.pack(pady=(0, 5))
        
        subtitle = ctk.CTkLabel(
            title_frame,
            text="Gestionale",
            font=ctk.CTkFont(size=11),
            text_color="#757575"
        )
        subtitle.pack()
        
        # Pulsanti navigazione
        self.nav_buttons = {}
        nav_items = [
            ("Dashboard", "dashboard"),
            ("Gestione Interventi", "interventi"),
            ("Gestione Magazzino", "magazzino"),
            ("Report", "report")
        ]
        
        for display_name, key in nav_items:
            frame_item = ctk.CTkFrame(self.sidebar, fg_color="transparent")
            frame_item.pack(fill="x", padx=0, pady=(0, 8))

            # left accent bar (hidden by default)
            accent = ctk.CTkFrame(frame_item, width=6, fg_color="#2A2A2A", corner_radius=0)
            accent.pack(side="left", fill="y")

            btn = ctk.CTkButton(
                frame_item,
                text=display_name,
                command=lambda page=display_name: self.show_page(page),
                height=42,
                corner_radius=8,
                fg_color="transparent",
                text_color="#9CA3AF",
                hover_color="#353535",
                font=ctk.CTkFont(size=13),
                anchor="w",
                border_width=0
            )
            btn.pack(side="left", fill="x", expand=True, padx=(12, 12))
            self.nav_buttons[display_name] = (btn, accent)
        
        # Spazio finale
        spacer = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        spacer.pack(fill="both", expand=True)
        
        # Footer info
        footer_frame = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        footer_frame.pack(fill="x", padx=15, pady=(0, 20))
        
        version_label = ctk.CTkLabel(
            footer_frame,
            text="v1.0",
            font=ctk.CTkFont(size=10),
            text_color="#555555"
        )
        version_label.pack()
    
    def create_content_area(self, parent):
        """Crea l'area contenuto destra"""
        # Frame contenuto
        self.content_frame = ctk.CTkFrame(parent, corner_radius=0)
        self.content_frame.pack(side="right", fill="both", expand=True)
        # Header utente (fisso in alto nella content area)
        self.header_frame = ctk.CTkFrame(self.content_frame, height=64, corner_radius=0, fg_color="#121212")
        self.header_frame.pack(fill="x", side="top")
        self.header_frame.pack_propagate(False)

        # Breadcrumbs container placed under header
        self.breadcrumbs_frame = ctk.CTkFrame(self.content_frame, height=36, fg_color="transparent")
        self.breadcrumbs_frame.pack(fill="x", side="top", padx=24, pady=(12, 0))
        # Breadcrumbs: Dashboard / Current Page
        bc_left = ctk.CTkButton(self.breadcrumbs_frame, text="Dashboard", fg_color="transparent", hover_color="#121212", corner_radius=0, command=lambda: self.show_page("Dashboard"), text_color="#9CA3AF", font=ctk.CTkFont(size=14))
        bc_left.pack(side="left")
        ctk.CTkLabel(self.breadcrumbs_frame, text="/", text_color="#9CA3AF").pack(side="left", padx=(8, 8))
        self.bc_current = ctk.CTkLabel(self.breadcrumbs_frame, text="Gestione Magazzino", text_color="#9CA3AF")
        self.bc_current.pack(side="left")
        
        # --- Populate header: right-aligned user area with theme toggle and settings ---
        header_right = ctk.CTkFrame(self.header_frame, fg_color="transparent")
        header_right.pack(side="right", padx=24)

        # Theme toggle (sun/moon). Default is dark (as set earlier)
        # Theme toggle switch (dark / light)
        self.theme_var = tk.BooleanVar(value=False)  # False == dark (default)
        self.theme_switch = ctk.CTkSwitch(header_right, text="", variable=self.theme_var, command=self.toggle_theme, width=44)
        self.theme_switch.pack(side="right", padx=(8, 0))

        # Settings menu (gear)
        self.settings_button = ctk.CTkButton(header_right, text="⚙️", width=36, height=36, corner_radius=18, fg_color="#2A2A2A", command=self.open_settings_menu)
        self.settings_button.pack(side="right", padx=(8, 0))

        # User avatar with initials and name
        user_frame = ctk.CTkFrame(header_right, fg_color="transparent")
        user_frame.pack(side="right", padx=(12, 0))
        avatar = ctk.CTkLabel(user_frame, text="MC", width=32, height=32, corner_radius=16, fg_color="#374151", font=ctk.CTkFont(size=12, weight="bold"))
        avatar.pack(side="left")
        user_name = ctk.CTkLabel(user_frame, text="Mario Corigliano", font=ctk.CTkFont(size=12))
        user_name.pack(side="left", padx=(8, 0))

        # Create an actual tk Menu for settings
        self._settings_menu = tk.Menu(self.root, tearoff=0)
        self._settings_menu.add_command(label="Profilo", command=lambda: messagebox.showinfo("Profilo", "Profilo utente"))
        self._settings_menu.add_command(label="Impostazioni", command=lambda: messagebox.showinfo("Impostazioni", "Impostazioni"))
        self._settings_menu.add_separator()
        self._settings_menu.add_command(label="Logout", command=lambda: self.root.quit())
    
    def create_pages(self):
        """Crea le pagine per ogni sezione"""
        # Crea frame per ogni pagina
        self.pages["Dashboard"] = self.create_dashboard_page()
        self.pages["Gestione Interventi"] = self.create_interventi_page()
        self.pages["Gestione Magazzino"] = self.create_magazzino_page()
        self.pages["Report"] = self.create_report_page()
    
    def create_dashboard_page(self):
        """Crea pagina Dashboard (placeholder)"""
        page = ctk.CTkFrame(self.content_frame, fg_color="transparent")
        placeholder = ctk.CTkLabel(
            page,
            text="Dashboard - In costruzione",
            font=ctk.CTkFont(size=24, weight="bold")
        )
        placeholder.pack(expand=True)
        return page
    
    def create_interventi_page(self):
        """Crea pagina Gestione Interventi (placeholder)"""
        page = ctk.CTkFrame(self.content_frame, fg_color="transparent")
        placeholder = ctk.CTkLabel(
            page,
            text="Gestione Interventi - In costruzione",
            font=ctk.CTkFont(size=24, weight="bold")
        )
        placeholder.pack(expand=True)
        return page
    
    def create_magazzino_page(self):
        """Crea pagina Gestione Magazzino con dashboard interattiva professionale"""
        page = ctk.CTkFrame(self.content_frame, fg_color="#1A1A1A")
        
        # Variabile per tracciare il filtro KPI attivo (default: "all")
        self.filtro_kpi = "all"
        
        # ============================================
        # 1. CARD KPI CLICCAVILI (DASHBOARD INTERATTIVA)
        # ============================================
        kpi_card = ctk.CTkFrame(page, corner_radius=12, fg_color="#2A2A2A", border_width=1, border_color="#3A3A3A")
        kpi_card.pack(fill="x", padx=24, pady=(0, 20))
        
        kpi_container = ctk.CTkFrame(kpi_card, fg_color="transparent")
        kpi_container.pack(fill="x", padx=24, pady=24)
        
        # KPI 1: Totale ricambi (attivo di default)
        self.kpi_total_card = ctk.CTkFrame(kpi_container, corner_radius=8, fg_color="#1E1E2A", border_width=2, border_color="#3B82F6", cursor="hand2")
        self.kpi_total_card.pack(side="left", fill="x", expand=True, padx=(0, 10))
        self.kpi_total_card.bind("<Button-1>", lambda e: self.on_kpi_click("all"))
        self.kpi_total_card.bind("<Enter>", lambda e: self.kpi_total_card.configure(fg_color="#353535"))
        self.kpi_total_card.bind("<Leave>", lambda e: self.update_kpi_cards_visual(self.filtro_kpi))
        
        kpi1_icon = ctk.CTkLabel(self.kpi_total_card, text="📦", font=ctk.CTkFont(size=26))
        kpi1_icon.pack(pady=(12, 3))
        self.kpi_total_label = ctk.CTkLabel(self.kpi_total_card, text="0", font=ctk.CTkFont(size=22, weight="bold"), text_color="#3B82F6")
        self.kpi_total_label.pack(pady=(0, 3))
        kpi1_subtitle = ctk.CTkLabel(self.kpi_total_card, text="Tutti", font=ctk.CTkFont(size=12), text_color="#AAAAAA")
        kpi1_subtitle.pack(pady=(0, 12))
        
        # KPI 2: Ricambi critici
        self.kpi_critical_card = ctk.CTkFrame(kpi_container, corner_radius=8, fg_color="#2A2A2A", border_width=1, border_color="#3A3A3A", cursor="hand2")
        self.kpi_critical_card.pack(side="left", fill="x", expand=True, padx=10)
        self.kpi_critical_card.bind("<Button-1>", lambda e: self.on_kpi_click("critical"))
        self.kpi_critical_card.bind("<Enter>", lambda e: self.kpi_critical_card.configure(fg_color="#353535"))
        self.kpi_critical_card.bind("<Leave>", lambda e: self.update_kpi_cards_visual(self.filtro_kpi))
        
        kpi2_icon = ctk.CTkLabel(self.kpi_critical_card, text="⚠️", font=ctk.CTkFont(size=26))
        kpi2_icon.pack(pady=(12, 3))
        self.kpi_critical_label = ctk.CTkLabel(self.kpi_critical_card, text="0", font=ctk.CTkFont(size=22, weight="bold"), text_color="#EF4444")
        self.kpi_critical_label.pack(pady=(0, 3))
        kpi2_subtitle = ctk.CTkLabel(self.kpi_critical_card, text="Critici", font=ctk.CTkFont(size=12), text_color="#888888")
        kpi2_subtitle.pack(pady=(0, 12))
        
        # KPI 3: Ricambi in ordine
        self.kpi_ordered_card = ctk.CTkFrame(kpi_container, corner_radius=8, fg_color="#2A2A2A", border_width=1, border_color="#3A3A3A", cursor="hand2")
        self.kpi_ordered_card.pack(side="left", fill="x", expand=True, padx=10)
        self.kpi_ordered_card.bind("<Button-1>", lambda e: self.on_kpi_click("ordered"))
        self.kpi_ordered_card.bind("<Enter>", lambda e: self.kpi_ordered_card.configure(fg_color="#353535"))
        self.kpi_ordered_card.bind("<Leave>", lambda e: self.update_kpi_cards_visual(self.filtro_kpi))
        
        kpi3_icon = ctk.CTkLabel(self.kpi_ordered_card, text="📋", font=ctk.CTkFont(size=26))
        kpi3_icon.pack(pady=(12, 3))
        self.kpi_ordered_label = ctk.CTkLabel(self.kpi_ordered_card, text="0", font=ctk.CTkFont(size=22, weight="bold"), text_color="#10B981")
        self.kpi_ordered_label.pack(pady=(0, 3))
        kpi3_subtitle = ctk.CTkLabel(self.kpi_ordered_card, text="In Ordine", font=ctk.CTkFont(size=12), text_color="#888888")
        kpi3_subtitle.pack(pady=(0, 12))
        
        # KPI 4: Attenzione
        self.kpi_warning_card = ctk.CTkFrame(kpi_container, corner_radius=8, fg_color="#2A2A2A", border_width=1, border_color="#3A3A3A", cursor="hand2")
        self.kpi_warning_card.pack(side="right", fill="x", expand=True, padx=(10, 0))
        self.kpi_warning_card.bind("<Button-1>", lambda e: self.on_kpi_click("warning"))
        self.kpi_warning_card.bind("<Enter>", lambda e: self.kpi_warning_card.configure(fg_color="#353535"))
        self.kpi_warning_card.bind("<Leave>", lambda e: self.update_kpi_cards_visual(self.filtro_kpi))
        
        kpi4_icon = ctk.CTkLabel(self.kpi_warning_card, text="🔍", font=ctk.CTkFont(size=26))
        kpi4_icon.pack(pady=(12, 3))
        self.kpi_warning_label = ctk.CTkLabel(self.kpi_warning_card, text="0", font=ctk.CTkFont(size=22, weight="bold"), text_color="#F59E0B")
        self.kpi_warning_label.pack(pady=(0, 3))
        kpi4_subtitle = ctk.CTkLabel(self.kpi_warning_card, text="Attenzione", font=ctk.CTkFont(size=12), text_color="#888888")
        kpi4_subtitle.pack(pady=(0, 12))
        
        # ============================================
        # 3. CARD FILTRI
        # ============================================
        filters_card = ctk.CTkFrame(page, corner_radius=12, fg_color="#2A2A2A", border_width=1, border_color="#3A3A3A")
        filters_card.pack(fill="x", padx=24, pady=(0, 20))
        
        filters_container = ctk.CTkFrame(filters_card, fg_color="transparent")
        filters_container.pack(fill="x", padx=24, pady=24)
        
        # Filtro Macchina
        ctk.CTkLabel(filters_container, text="Macchina:", font=ctk.CTkFont(size=12)).pack(side="left", padx=(0, 5))
        self.macchina_filter = ctk.CTkComboBox(filters_container, values=["Tutte"], width=130, height=32, corner_radius=6, fg_color="#353535", border_width=0, command=lambda val: self.filter_data())
        self.macchina_filter.pack(side="left", padx=(0, 15))
        self.macchina_filter.set("Tutte")
        
        # Filtro Tipo
        ctk.CTkLabel(filters_container, text="Tipo:", font=ctk.CTkFont(size=12)).pack(side="left", padx=(0, 5))
        self.tipo_filter = ctk.CTkComboBox(filters_container, values=["Tutti", "Elettrico", "Pneumatico", "Meccanico"], width=130, height=32, corner_radius=6, fg_color="#353535", border_width=0, command=lambda val: self.filter_data())
        self.tipo_filter.pack(side="left", padx=(0, 15))
        self.tipo_filter.set("Tutti")
        
        # Filtro Fornitore
        ctk.CTkLabel(filters_container, text="Fornitore:", font=ctk.CTkFont(size=12)).pack(side="left", padx=(0, 5))
        self.fornitore_filter = ctk.CTkComboBox(filters_container, values=["Tutti"], width=130, height=32, corner_radius=6, fg_color="#353535", border_width=0, command=lambda val: self.filter_data())
        self.fornitore_filter.pack(side="left", padx=(0, 15))
        self.fornitore_filter.set("Tutti")
        
        # Note: filtri applicati in tempo reale, pulsanti rimossi per UX
        
        # ============================================
        # 4. CARD AZIONI (RIDOTTA)
        # ============================================
        actions_card = ctk.CTkFrame(page, corner_radius=12, fg_color="#2A2A2A", border_width=1, border_color="#3A3A3A")
        actions_card.pack(fill="x", padx=24, pady=(0, 20))
        
        actions_container = ctk.CTkFrame(actions_card, fg_color="transparent")
        actions_container.pack(fill="x", padx=24, pady=12)
        
        # Gruppo SINISTRA: Azioni principali
        left_group = ctk.CTkFrame(actions_container, fg_color="transparent")
        left_group.pack(side="left", fill="x", expand=True, padx=(0, 20))
        
        self.add_btn = ctk.CTkButton(left_group, text="➕ Aggiungi", command=self.add_part, height=32, corner_radius=6, fg_color="#3B82F6", hover_color="#2563EB")
        self.add_btn.pack(side="left", padx=(0, 8), fill="x", expand=True)
        
        self.edit_btn = ctk.CTkButton(left_group, text="✏️ Modifica", command=self.edit_part, height=32, corner_radius=6, fg_color="transparent", hover_color="#374151", border_width=1, border_color="#4B5563", text_color="#D1D5DB", state="disabled")
        self.edit_btn.pack(side="left", padx=8, fill="x", expand=True)
        
        self.delete_btn = ctk.CTkButton(left_group, text="🗑️ Elimina", command=self.delete_part, height=32, corner_radius=6, fg_color="transparent", hover_color="#FEE2E2", border_width=1, border_color="#EF4444", text_color="#EF4444", state="disabled")
        self.delete_btn.pack(side="left", padx=8, fill="x", expand=True)
        
        # Gruppo CENTRO: Operazioni magazzino
        center_group = ctk.CTkFrame(actions_container, fg_color="transparent")
        center_group.pack(side="left", fill="x", expand=True, padx=24)
        
        self.withdraw_btn = ctk.CTkButton(center_group, text="➖ Prelievo", command=self.withdraw_part, height=32, corner_radius=6, fg_color="transparent", hover_color="#374151", border_width=1, border_color="#4B5563", text_color="#D1D5DB", state="disabled")
        self.withdraw_btn.pack(side="left", padx=(0, 8), fill="x", expand=True)
        
        self.deposit_btn = ctk.CTkButton(center_group, text="➕ Carico", command=self.deposit_part, height=32, corner_radius=6, fg_color="transparent", hover_color="#374151", border_width=1, border_color="#4B5563", text_color="#D1D5DB", state="disabled")
        self.deposit_btn.pack(side="left", padx=8, fill="x", expand=True)
        
        # Gruppo DESTRA: Strumenti
        right_group = ctk.CTkFrame(actions_container, fg_color="transparent")
        right_group.pack(side="right", fill="x", expand=True, padx=(20, 0))
        
        machines_btn = ctk.CTkButton(right_group, text="⚙️ Macchine", command=self.open_machines_manager, height=32, corner_radius=6, fg_color="transparent", hover_color="#374151", border_width=1, border_color="#4B5563", text_color="#D1D5DB")
        machines_btn.pack(side="left", padx=(0, 8), fill="x", expand=True)
        
        suppliers_btn = ctk.CTkButton(right_group, text="🏭 Fornitori", command=self.open_suppliers_manager, height=32, corner_radius=6, fg_color="transparent", hover_color="#374151", border_width=1, border_color="#4B5563", text_color="#D1D5DB")
        suppliers_btn.pack(side="left", padx=8, fill="x", expand=True)
        
        export_btn = ctk.CTkButton(right_group, text="📤 Esporta", command=self.export_excel, height=32, corner_radius=6, fg_color="transparent", hover_color="#374151", border_width=1, border_color="#4B5563", text_color="#D1D5DB")
        export_btn.pack(side="left", padx=8, fill="x", expand=True)
        
        # ============================================
        # 5. CARD TABELLA MIGLIORATA
        # ============================================
        table_card = ctk.CTkFrame(page, corner_radius=12, fg_color="#2A2A2A", border_width=1, border_color="#3A3A3A")
        table_card.pack(fill="both", expand=True, padx=24, pady=(0, 20))
        
        # search is rendered inside the filters row (right-aligned)

        # Treeview professionale con altezza righe aumentata
        self.tree = ttk.Treeview(table_card, show="headings", height=24)
        
        # Colonne
        columns = ['ID', 'Codice', 'Descrizione', 'Tipo', 'Macchina', 'Fornitore', 'Quantità', 
                  'Giacenza Min', 'Criticità', 'Stato', 'Ordinato', 'LeadTime (giorni)']
        self.tree["columns"] = columns
        
        # Configura colonne
        self.tree.column('ID', width=50)
        self.tree.column('Codice', width=120)
        self.tree.column('Descrizione', width=280)
        self.tree.column('Tipo', width=90)
        self.tree.column('Macchina', width=130)
        self.tree.column('Fornitore', width=140)
        self.tree.column('Quantità', width=80)
        self.tree.column('Giacenza Min', width=90)
        self.tree.column('Criticità', width=80)
        self.tree.column('Stato', width=90)
        self.tree.column('Ordinato', width=60)
        self.tree.column('LeadTime (giorni)', width=100)
        
        # Intestazioni
        for col in columns:
            # default left align
            col_anchor = 'w'
            if col in ['Quantità', 'Giacenza Min', 'LeadTime (giorni)']:
                col_anchor = 'e'
            if col == 'Ordinato':
                col_anchor = 'center'
            # Header text in uppercase and lighter style per spec
            self.tree.heading(col, text=col.upper(), anchor=col_anchor)
            self.tree.column(col, anchor=col_anchor)
            self.tree.heading(col, command=lambda c=col: self.sort_treeview(c))
        
        # Stile Treeview - uso tema 'default' per migliore supporto tag colorati
        style = ttk.Style()
        style.theme_use('default')

        # Configurazione base Treeview (typography & spacing) - rimuove bordi
        style.configure("Treeview",
                   background="#121212",
                   fieldbackground="#121212",
                   borderwidth=0,
                   relief='flat',
                   rowheight=44,
                   font=('Inter', 14))

        # Header più leggero come richiesto
        style.configure("Treeview.Heading",
                   background="#1A1A1A",
                   foreground="#9CA3AF",
                   borderwidth=0,
                   relief='flat',
                   font=('Inter', 13, 'bold'),
                   padding=(12, 6))

        # Rimuove layout predefinito per eliminare eventuali bordi/residui
        style.layout("Treeview", [('Treeview.treearea', {'sticky': 'nswe'})])
        style.map("Treeview", background=[('selected', '#3B82F6'), ('!selected', '#121212')], foreground=[('!selected', ''), ('selected', '#FFFFFF')])

        # Tag per zebra-striping (dispari/pari)
        self.tree.tag_configure('odd', background='#252525')
        self.tree.tag_configure('even', background='#1E1E1E')
        # Tag per icona Ordinato (foreground only)
        self.tree.tag_configure('ordered', foreground='#10B981')
        self.tree.tag_configure('not_ordered', foreground='#6B7280')
        # Hover tag for row hover effect
        self.tree.tag_configure('hover', background='#2D2D2D')
        
        # Scrollbar
        scrollbar = ttk.Scrollbar(table_card, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        
        self.tree.pack(side="left", fill="both", expand=True, padx=(24, 0), pady=(24, 24))
        scrollbar.pack(side="right", fill="y", padx=(0, 24), pady=(24, 24))

        # Keep references for show/hide operations
        self._table_parent = table_card
        self._table_scrollbar = scrollbar
        
        # NOTE: pagination moved outside table card to be rendered under the table
        
        # Bind UX - Button-1 per checkbox prima di altri binding
        self.tree.bind("<Button-1>", self.on_tree_click_ordinato)
        self.tree.bind("<Double-1>", lambda e: self.edit_part())
        self.tree.bind("<<TreeviewSelect>>", self.on_tree_select)
        # Hover behavior: change background on mouse over
        self.tree.bind("<Motion>", self.on_tree_motion)
        self.tree.bind("<Leave>", self.on_tree_leave)
        self.tree.configure(cursor='hand2')
        
        # -----------------------------
        # PAGINAZIONE: posizionata sotto la tabella (allineata a destra)
        # -----------------------------
        pagination_frame = ctk.CTkFrame(page, fg_color="transparent")
        pagination_frame.pack(fill="x", padx=24, pady=(16, 0))
        self.pagination_label = ctk.CTkLabel(pagination_frame, text="Mostrati 0-0 di 0", text_color="#9CA3AF", anchor='e')
        next_btn = ctk.CTkButton(pagination_frame, text=">", width=36, height=28, fg_color="#2A2A2A", command=lambda: None)
        prev_btn = ctk.CTkButton(pagination_frame, text="<", width=36, height=28, fg_color="#2A2A2A", command=lambda: None)
        # pack in order to appear aligned to the right
        self.pagination_label.pack(side="right")
        next_btn.pack(side="right", padx=(8, 0))
        prev_btn.pack(side="right", padx=(8, 0))

        return page
    
    def create_report_page(self):
        """Crea pagina Report professionale con filtri, tabella movimenti e statistiche"""
        page = ctk.CTkFrame(self.content_frame, fg_color="#1A1A1A")
        
        # ============================================
        # 1. HEADER REPORT
        # ============================================
        header_frame = ctk.CTkFrame(page, height=70, corner_radius=12, fg_color="#2A2A2A", border_width=1, border_color="#3A3A3A")
        header_frame.pack(fill="x", padx=24, pady=(20, 20))
        header_frame.pack_propagate(False)
        
        title_label = ctk.CTkLabel(
            header_frame,
            text="Report Movimenti",
            font=ctk.CTkFont(size=26, weight="bold")
        )
        title_label.pack(side="left", padx=25, pady=(15, 5))
        
        subtitle_label = ctk.CTkLabel(
            header_frame,
            text="Storico completo delle operazioni di magazzino",
            font=ctk.CTkFont(size=12, weight="normal"),
            text_color="#888888"
        )
        subtitle_label.pack(side="left", padx=25, pady=(0, 15))
        
        # ============================================
        # 2. CARD FILTRI REPORT
        # ============================================
        filters_card = ctk.CTkFrame(page, corner_radius=12, fg_color="#2A2A2A", border_width=1, border_color="#3A3A3A")
        filters_card.pack(fill="x", padx=24, pady=(0, 20))
        
        filters_container = ctk.CTkFrame(filters_card, fg_color="transparent")
        filters_container.pack(fill="x", padx=24, pady=15)
        # layout: 3 dropdowns on the left, flexible spacer, search + reset on right
        
        # Filtro Data da
        ctk.CTkLabel(filters_container, text="Data da:", font=ctk.CTkFont(size=12)).pack(side="left", padx=(0, 5))
        self.report_date_from = ctk.CTkEntry(filters_container, placeholder_text="DD/MM/YYYY", width=120, height=32, corner_radius=6, fg_color="#353535", border_width=0)
        self.report_date_from.pack(side="left", padx=(0, 15))
        
        # Filtro Data a
        ctk.CTkLabel(filters_container, text="Data a:", font=ctk.CTkFont(size=12)).pack(side="left", padx=(0, 5))
        self.report_date_to = ctk.CTkEntry(filters_container, placeholder_text="DD/MM/YYYY", width=120, height=32, corner_radius=6, fg_color="#353535", border_width=0)
        self.report_date_to.pack(side="left", padx=(0, 15))
        
        # Filtro Tipo movimento
        ctk.CTkLabel(filters_container, text="Tipo:", font=ctk.CTkFont(size=12)).pack(side="left", padx=(0, 5))
        self.report_type_filter = ctk.CTkComboBox(filters_container, values=["Tutti", "CARICO", "PRELIEVO"], width=130, height=32, corner_radius=6, fg_color="#353535", border_width=0)
        self.report_type_filter.pack(side="left", padx=(0, 15))
        self.report_type_filter.set("Tutti")

        # Right-aligned search and reset using pack: spacer expands to push search to the right
        spacer = ctk.CTkFrame(filters_container, fg_color="transparent")
        spacer.pack(side="left", fill="x", expand=True)

        self.search_entry = ctk.CTkEntry(filters_container, placeholder_text="Cerca...", width=300, height=36, corner_radius=8, fg_color="#353535", border_width=0)
        self.search_entry.pack(side="right", padx=(0, 8))
        self.search_entry.bind('<KeyRelease>', self.on_search_key_release)

        reset_btn = ctk.CTkButton(filters_container, text="Reset", width=80, height=36, corner_radius=8, fg_color="transparent", border_width=1, border_color="#6B7280", command=lambda: self.reset_filters())
        reset_btn.pack(side="right")
        
        # Pulsanti filtri
        filter_report_btn = ctk.CTkButton(filters_container, text="Filtra", command=self.filter_report, width=70, height=32, corner_radius=6, fg_color="#1976D2", hover_color="#1565C0")
        filter_report_btn.pack(side="left", padx=(0, 10))
        
        reset_report_btn = ctk.CTkButton(filters_container, text="Reset", command=self.reset_report_filters, width=70, height=32, corner_radius=6, fg_color="#616161", hover_color="#424242")
        reset_report_btn.pack(side="left", padx=(0, 15))
        
        export_report_btn = ctk.CTkButton(filters_container, text="📤 Esporta", command=self.export_report, width=100, height=32, corner_radius=6, fg_color="#2E7D32", hover_color="#1B5E20")
        export_report_btn.pack(side="right")
        
        # ============================================
        # 3. CARD STATISTICHE
        # ============================================
        stats_card = ctk.CTkFrame(page, corner_radius=12, fg_color="#2A2A2A", border_width=1, border_color="#3A3A3A")
        stats_card.pack(fill="x", padx=24, pady=(0, 20))
        
        stats_container = ctk.CTkFrame(stats_card, fg_color="transparent")
        stats_container.pack(fill="x", padx=24, pady=15)
        
        # Statistica 1: Totale Carichi
        stat1_frame = ctk.CTkFrame(stats_container, corner_radius=8, fg_color="#1E3D1A", border_width=1, border_color="#2E7D32")
        stat1_frame.pack(side="left", fill="x", expand=True, padx=(0, 10))
        self.report_total_load_label = ctk.CTkLabel(stat1_frame, text="0", font=ctk.CTkFont(size=22, weight="bold"), text_color="#81C784")
        self.report_total_load_label.pack(pady=(12, 3))
        ctk.CTkLabel(stat1_frame, text="Totale Carichi", font=ctk.CTkFont(size=12), text_color="#AAAAAA").pack(pady=(0, 12))
        
        # Statistica 2: Totale Prelievi
        stat2_frame = ctk.CTkFrame(stats_container, corner_radius=8, fg_color="#3D1A1A", border_width=1, border_color="#D32F2F")
        stat2_frame.pack(side="left", fill="x", expand=True, padx=10)
        self.report_total_withdraw_label = ctk.CTkLabel(stat2_frame, text="0", font=ctk.CTkFont(size=22, weight="bold"), text_color="#FF8A80")
        self.report_total_withdraw_label.pack(pady=(12, 3))
        ctk.CTkLabel(stat2_frame, text="Totale Prelievi", font=ctk.CTkFont(size=12), text_color="#AAAAAA").pack(pady=(0, 12))
        
        # Statistica 3: Saldo
        stat3_frame = ctk.CTkFrame(stats_container, corner_radius=8, fg_color="#1E3A5F", border_width=1, border_color="#1976D2")
        stat3_frame.pack(side="left", fill="x", expand=True, padx=10)
        self.report_balance_label = ctk.CTkLabel(stat3_frame, text="0", font=ctk.CTkFont(size=22, weight="bold"), text_color="#64B5F6")
        self.report_balance_label.pack(pady=(12, 3))
        ctk.CTkLabel(stat3_frame, text="Saldo Netto", font=ctk.CTkFont(size=12), text_color="#AAAAAA").pack(pady=(0, 12))
        
        # Statistica 4: Movimenti Totali
        stat4_frame = ctk.CTkFrame(stats_container, corner_radius=8, fg_color="#2A2A2A", border_width=1, border_color="#3A3A3A")
        stat4_frame.pack(side="right", fill="x", expand=True, padx=(10, 0))
        self.report_total_movements_label = ctk.CTkLabel(stat4_frame, text="0", font=ctk.CTkFont(size=22, weight="bold"))
        self.report_total_movements_label.pack(pady=(12, 3))
        ctk.CTkLabel(stat4_frame, text="Movimenti Totali", font=ctk.CTkFont(size=12), text_color="#888888").pack(pady=(0, 12))
        
        # ============================================
        # 4. CARD TABELLA MOVIMENTI
        # ============================================
        table_card = ctk.CTkFrame(page, corner_radius=12, fg_color="#2A2A2A", border_width=1, border_color="#3A3A3A")
        table_card.pack(fill="both", expand=True, padx=20, pady=(0, 20))
        
        # Treeview movimenti
        self.report_tree = ttk.Treeview(table_card, show="headings", height=24)
        
        columns = ['ID', 'Data', 'Tipo', 'Codice', 'Descrizione', 'Quantità', 'Macchina', 'Fornitore', 'Note']
        self.report_tree["columns"] = columns
        
        # Configura colonne
        self.report_tree.column('ID', width=50)
        self.report_tree.column('Data', width=150)
        self.report_tree.column('Tipo', width=100)
        self.report_tree.column('Codice', width=120)
        self.report_tree.column('Descrizione', width=250)
        self.report_tree.column('Quantità', width=80)
        self.report_tree.column('Macchina', width=130)
        self.report_tree.column('Fornitore', width=140)
        self.report_tree.column('Note', width=200)
        
        # Intestazioni
        for col in columns:
            self.report_tree.heading(col, text=col, anchor='center')
            self.report_tree.column(col, anchor='center')
        
        # Stile Treeview
        style = ttk.Style()
        style.theme_use('clam')
        
        style.configure("Treeview", 
                       background="#1A1A1A",
                       foreground="#FFFFFF",
                       fieldbackground="#1A1A1A",
                       borderwidth=0,
                       rowheight=35,
                       font=('Segoe UI', 9))
        
        style.configure("Treeview.Heading", 
                       background="#252525",
                       foreground="#FFFFFF",
                       font=('Segoe UI', 10, 'bold'))
        
        style.map("Treeview",
                 background=[('selected', '#1976D2'), ('!selected', '#1A1A1A')],
                 foreground=[('selected', '#FFFFFF'), ('!selected', '#FFFFFF')])
        
        # Tag colorati
        self.report_tree.tag_configure('odd', background='#222222')
        self.report_tree.tag_configure('even', background='#1A1A1A')
        self.report_tree.tag_configure('carico', background='#1E3D1A', foreground='#81C784')
        self.report_tree.tag_configure('prelievo', background='#3D1A1A', foreground='#FF8A80')
        
        # Scrollbar
        scrollbar = ttk.Scrollbar(table_card, orient="vertical", command=self.report_tree.yview)
        self.report_tree.configure(yscrollcommand=scrollbar.set)
        
        self.report_tree.pack(side="left", fill="both", expand=True, padx=(20, 0), pady=(20, 20))
        scrollbar.pack(side="right", fill="y", padx=(0, 20), pady=(20, 20))
        
        # Carica dati iniziali
        self.load_report_data()
        
        return page
    
    def show_page(self, page_name):
        """Mostra la pagina selezionata e aggiorna l'aspetto dei pulsanti"""
        # Nascondi tutte le pagine
        for page in self.pages.values():
            page.pack_forget()
        
        # Mostra la pagina richiesta
        if page_name in self.pages:
            self.pages[page_name].pack(fill="both", expand=True)
        
        # Aggiorna stato attivo nella sidebar
        for name, pair in self.nav_buttons.items():
            try:
                btn, accent = pair
                if name == page_name:
                    accent.configure(fg_color="#3B82F6")
                    btn.configure(text_color="#FFFFFF", font=ctk.CTkFont(size=13, weight="bold"))
                else:
                    accent.configure(fg_color="#2A2A2A")
                    btn.configure(text_color="#9CA3AF", font=ctk.CTkFont(size=13, weight="normal"))
            except Exception:
                # backward compatibility if nav_buttons stored single widget
                pass

        # Ricarica dati se necessario
        if page_name == "Report":
            self.load_report_data()
        # Aggiorna breadcrumbs
        try:
            if hasattr(self, 'bc_current'):
                self.bc_current.configure(text=page_name)
        except Exception:
            pass

    def toggle_theme(self):
        """Toggle between dark and light appearance modes using the switch."""
        try:
            if getattr(self, 'theme_var', None) and self.theme_var.get():
                ctk.set_appearance_mode("light")
                self.apply_light_theme()
            else:
                ctk.set_appearance_mode("dark")
                self.apply_dark_theme()
        except Exception:
            pass

    def apply_light_theme(self):
        """Apply light-theme colors to main containers."""
        try:
            self.content_frame.configure(fg_color="#F9FAFB")
            self.header_frame.configure(fg_color="#F9FAFB")
            self.breadcrumbs_frame.configure(fg_color="#F9FAFB")
            # update some labels color if present
            if hasattr(self, 'bc_current'):
                self.bc_current.configure(text_color="#111827")
        except Exception:
            pass

    def apply_dark_theme(self):
        """Revert to dark-theme colors for main containers."""
        try:
            self.content_frame.configure(fg_color="#121212")
            self.header_frame.configure(fg_color="#121212")
            self.breadcrumbs_frame.configure(fg_color="transparent")
            if hasattr(self, 'bc_current'):
                self.bc_current.configure(text_color="#9CA3AF")
        except Exception:
            pass

    def open_settings_menu(self):
        """Show the settings popup menu under the settings button."""
        try:
            x = self.settings_button.winfo_rootx()
            y = self.settings_button.winfo_rooty() + self.settings_button.winfo_height()
            self._settings_menu.tk_popup(x, y)
        finally:
            self._settings_menu.grab_release()

    def clear_search(self):
        """Reset the main search entry and reapply filters."""
        try:
            self.search_entry.delete(0, 'end')
        except Exception:
            pass
        self.search_text = ""
        self.applica_filtri()

    

    def show_toast(self, message, success=True):
        """Display a transient toast notification bottom-right."""
        toast = ctk.CTkFrame(self.root, corner_radius=8, fg_color="#10B981" if success else "#EF4444")
        lbl = ctk.CTkLabel(toast, text=message, text_color="#FFFFFF")
        lbl.pack(padx=12, pady=8)

        # place bottom-right
        toast.update_idletasks()
        w = toast.winfo_reqwidth()
        h = toast.winfo_reqheight()
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        x = sw - w - 24
        y = sh - h - 80
        toast.place(x=x, y=y)

        # auto-dismiss
        self.root.after(3000, toast.destroy)
    
    def load_report_data(self):
        """Carica i dati dei movimenti nella tabella report"""
        try:
            df = pd.read_excel(self.movements_file, engine='openpyxl')
            
            # Pulisci tabella
            for item in self.report_tree.get_children():
                self.report_tree.delete(item)
            
            # Aggiungi dati
            for index, row in df.iterrows():
                # Formatta data
                data_str = row['Data'].strftime('%d/%m/%Y %H:%M') if pd.notna(row['Data']) else "N/D"
                
                values = [
                    row['ID'], data_str, row['Tipo'], row['Codice Ricambio'], row['Descrizione'],
                    row['Quantità'], row.get('Macchina', ''), row.get('Fornitore', ''), row.get('Note', '')
                ]
                
                # Tag colorati
                tag = 'carico' if row['Tipo'] == 'CARICO' else 'prelievo'
                row_tag = f"{'odd' if index % 2 == 0 else 'even'} {tag}"
                
                self.report_tree.insert("", "end", values=values, tags=(row_tag,))
            
            # Aggiorna statistiche
            self.update_report_statistics(df)
            
        except Exception as e:
            print(f"Errore nel caricamento dati report: {str(e)}")
    
    def update_report_statistics(self, df):
        """Aggiorna le statistiche del report"""
        try:
            total_load = df[df['Tipo'] == 'CARICO']['Quantità'].sum() if len(df[df['Tipo'] == 'CARICO']) > 0 else 0
            total_withdraw = df[df['Tipo'] == 'PRELIEVO']['Quantità'].sum() if len(df[df['Tipo'] == 'PRELIEVO']) > 0 else 0
            balance = total_load + total_withdraw  # Prelievi sono negativi
            total_movements = len(df)
            
            if getattr(self, 'report_total_load_label', None) is not None:
                self.report_total_load_label.configure(text=str(abs(total_load)))
            if getattr(self, 'report_total_withdraw_label', None) is not None:
                self.report_total_withdraw_label.configure(text=str(abs(total_withdraw)))
            if getattr(self, 'report_balance_label', None) is not None:
                self.report_balance_label.configure(text=str(balance))
            if getattr(self, 'report_total_movements_label', None) is not None:
                self.report_total_movements_label.configure(text=str(total_movements))
                
        except Exception as e:
            print(f"Errore nell'aggiornamento statistiche: {str(e)}")
    
    def filter_report(self):
        """Filtra i dati del report in base ai criteri selezionati"""
        try:
            df = pd.read_excel(self.movements_file, engine='openpyxl')
            
            # Filtro tipo
            tipo = self.report_type_filter.get()
            if tipo != "Tutti":
                df = df[df['Tipo'] == tipo]
            
            # Filtro data (se implementato)
            date_from = self.report_date_from.get()
            date_to = self.report_date_to.get()
            
            if date_from:
                try:
                    from_date = pd.to_datetime(date_from, format='%d/%m/%Y')
                    df['Data'] = pd.to_datetime(df['Data'])
                    df = df[df['Data'] >= from_date]
                except:
                    pass
            
            if date_to:
                try:
                    to_date = pd.to_datetime(date_to, format='%d/%m/%Y')
                    df['Data'] = pd.to_datetime(df['Data'])
                    df = df[df['Data'] <= to_date]
                except:
                    pass
            
            # Ricarica tabella con dati filtrati
            for item in self.report_tree.get_children():
                self.report_tree.delete(item)
            
            for index, row in df.iterrows():
                data_str = row['Data'].strftime('%d/%m/%Y %H:%M') if pd.notna(row['Data']) else "N/D"
                
                values = [
                    row['ID'], data_str, row['Tipo'], row['Codice Ricambio'], row['Descrizione'],
                    row['Quantità'], row.get('Macchina', ''), row.get('Fornitore', ''), row.get('Note', '')
                ]
                
                tag = 'carico' if row['Tipo'] == 'CARICO' else 'prelievo'
                row_tag = f"{'odd' if index % 2 == 0 else 'even'} {tag}"
                
                self.report_tree.insert("", "end", values=values, tags=(row_tag,))
            
            # Aggiorna statistiche con dati filtrati
            self.update_report_statistics(df)
            
        except Exception as e:
            print(f"Errore nel filtraggio report: {str(e)}")
    
    def reset_report_filters(self):
        """Resetta i filtri del report"""
        self.report_date_from.delete(0, 'end')
        self.report_date_to.delete(0, 'end')
        self.report_type_filter.set("Tutti")
        self.load_report_data()
    
    def export_report(self):
        """Esporta il report filtrato in Excel"""
        try:
            df = pd.read_excel(self.movements_file, engine='openpyxl')
            
            # Applica filtri correnti
            tipo = self.report_type_filter.get()
            if tipo != "Tutti":
                df = df[df['Tipo'] == tipo]
            
            # Genera nome file con data
            filename = f"Report_Movimenti_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            filepath = os.path.join(os.getcwd(), filename)
            
            df.to_excel(filepath, index=False, engine='openpyxl')
            
            messagebox.showinfo("Esportazione Completata", 
                              f"Report esportato con successo:\n{filepath}")
            
        except Exception as e:
            messagebox.showerror("Errore", f"Errore durante l'esportazione:\n{str(e)}")
    
    def on_search_key_release(self, event):
        """Gestisce la ricerca live mentre l'utente digita"""
        # debounce 300ms
        self.search_text = self.search_entry.get()
        if self._search_after_id:
            try:
                self.root.after_cancel(self._search_after_id)
            except Exception:
                pass
        self._search_after_id = self.root.after(300, self.applica_filtri)
    
    def on_kpi_click(self, filter_type):
        """Gestisce il click sulle card KPI - selezione diretta (no toggle)"""
        # Imposta il filtro KPI cliccato (sempre attivo, no toggle)
        self.filtro_kpi = filter_type
        
        # Evidenzia la card KPI attiva
        self.update_kpi_cards_visual(self.filtro_kpi)
        
        # Applica tutti i filtri usando il sistema centralizzato
        self.applica_filtri()
    
    def update_kpi_cards_visual(self, active_filter):
        """Aggiorna l'aspetto visivo delle card KPI per evidenziare quella attiva"""
        # Reset tutte le card
        kpi_cards = [
            (self.kpi_total_card, "all"),
            (self.kpi_critical_card, "critical"),
            (self.kpi_ordered_card, "ordered"),
            (self.kpi_warning_card, "warning")
        ]
        
        for card, card_type in kpi_cards:
            if card_type == active_filter:
                # Card attiva: bordo blu, sfondo leggermente diverso
                card.configure(
                    fg_color="#1E3A5F",
                    border_width=2,
                    border_color="#1976D2"
                )
            else:
                # Card inattiva: bordo grigio, sfondo standard
                card.configure(
                    fg_color="#2A2A2A",
                    border_width=1,
                    border_color="#3A3A3A"
                )
    
    def apply_kpi_filter(self, filter_type):
        """Applica il filtro KPI alla tabella senza refresh completo"""
        try:
            # Carica i dati completi
            df = pd.read_excel(self.excel_file, engine='openpyxl')
            
            # Filtra in base al tipo
            if filter_type == "critical":
                # Mostra solo criticità ALTA o stato CRITICO
                df_filtered = df[
                    (df['Livello Criticità'].str.upper() == 'ALTA') |
                    (df.apply(lambda row: self.calculate_status(row['Quantità'], row['Giacenza Minima']) == 'CRITICO', axis=1))
                ]
            elif filter_type == "ordered":
                # Mostra solo elementi con ordinato attivo
                if 'Ordinato' in df.columns:
                    df_filtered = df[df['Ordinato'] == True]
                else:
                    df_filtered = df  # Se colonna non esiste, mostra tutto
            elif filter_type == "warning":
                # Mostra elementi sotto scorta minima
                df_filtered = df[df.apply(lambda row: self.calculate_status(row['Quantità'], row['Giacenza Minima']) in ['ATTENZIONE', 'WARNING'], axis=1)]
            else:  # "all"
                # Mostra tutto
                df_filtered = df
            
            # Aggiorna la tabella con i dati filtrati
            self.update_table_with_data(df_filtered)
            
        except Exception as e:
            print(f"Errore nel filtraggio KPI: {str(e)}")
    
    def update_table_with_data(self, df):
        """Aggiorna la tabella con i dati forniti senza refresh completo"""
        try:
            # Pulisci la tabella
            for item in self.tree.get_children():
                self.tree.delete(item)

            # Rimuovi eventuale empty-state precedente
            try:
                if hasattr(self, 'empty_state_frame') and self.empty_state_frame:
                    self.empty_state_frame.destroy()
                    self.empty_state_frame = None
            except Exception:
                pass

            # Se non ci sono dati mostra stato vuoto con CTA
            if df is None or df.empty:
                # Nascondi la tabella
                try:
                    self.tree.pack_forget()
                    self._table_scrollbar.pack_forget()
                except Exception:
                    pass
                # Mostra empty-state centered
                try:
                    if hasattr(self, 'empty_state_frame') and self.empty_state_frame:
                        self.empty_state_frame.destroy()
                    self.empty_state_frame = ctk.CTkFrame(self._table_parent, fg_color="transparent")
                    self.empty_state_frame.place(relx=0.5, rely=0.45, anchor='center')
                    icon = ctk.CTkLabel(self.empty_state_frame, text="🔎", font=ctk.CTkFont(size=48), text_color="#6B7280")
                    icon.pack(pady=(0, 8))
                    term = self.search_text if getattr(self, 'search_text', None) else ""
                    ctk.CTkLabel(self.empty_state_frame, text=f"Nessun ricambio trovato per \"{term}\"", font=ctk.CTkFont(size=14, weight="bold")).pack(pady=(0, 6))
                    ctk.CTkLabel(self.empty_state_frame, text="Prova a modificare i filtri o il termine di ricerca", font=ctk.CTkFont(size=12), text_color="#9CA3AF").pack(pady=(0, 6))
                except Exception:
                    pass
                return
            
            # Aggiungi i dati alla tabella con pallini colorati
            # Tag per ordinato / non ordinato (per icone colore)
            self.tree.tag_configure('ordered', foreground='#10B981')
            self.tree.tag_configure('not_ordered', foreground='#6B7280')
            # Assicura che la tabella sia visibile
            try:
                if hasattr(self, 'empty_state_frame') and self.empty_state_frame:
                    self.empty_state_frame.destroy()
                    self.empty_state_frame = None
            except Exception:
                pass
            try:
                # repack table if was hidden
                if not self.tree.winfo_ismapped():
                    self.tree.pack(side="left", fill="both", expand=True, padx=(24, 0), pady=(24, 24))
                    self._table_scrollbar.pack(side="right", fill="y", padx=(0, 24), pady=(24, 24))
            except Exception:
                pass

            for index, row in df.iterrows():
                # Calcola lo stato
                stato = self.calculate_status(row['Quantità'], row['Giacenza Minima'])
                
                # Criticità
                criticita = row['Livello Criticità']
                if pd.isna(criticita):
                    criticita_badge = "N/D"
                elif str(criticita).upper() == 'ALTA':
                    criticita_badge = "ALTA"
                elif str(criticita).upper() == 'MEDIA':
                    criticita_badge = "MEDIA"
                else:
                    criticita_badge = "BASSA"
                
                # Stato -> testo semplice (Tkinter Treeview non supporta badge HTML nativamente)
                if stato == 'CRITICO':
                    stato_badge = "CRITICO"
                elif stato == 'ATTENZIONE' or stato == 'WARNING':
                    stato_badge = "ATTENZIONE"
                else:
                    stato_badge = "OK"
                
                # Ordinato: usa solo icone (Lucide-like). Represent as simple chars now; GUI will render centered.
                is_ordered = row.get('Ordinato', False)
                try:
                    is_ordered_bool = bool(int(is_ordered)) if not isinstance(is_ordered, bool) and not pd.isna(is_ordered) else bool(is_ordered)
                except Exception:
                    is_ordered_bool = bool(is_ordered)
                ordered_display = '✓' if is_ordered_bool else '−'
                
                values = [
                    row['ID'], row['Codice Ricambio'], row['Descrizione'], 
                    row['Tipo'], row['Macchina Compatibile'], row.get('Fornitore', ''), row['Quantità'],
                    row['Giacenza Minima'], criticita_badge, stato_badge, ordered_display,
                    row.get('LeadTime', 0)
                ]
                
                # Applica tag combinato solo per zebra (non coloriamo l'intera riga per lo stato)
                is_odd = index % 2 == 0
                row_tag = 'odd' if is_odd else 'even'
                order_tag = 'ordered' if is_ordered_bool else 'not_ordered'
                self.tree.insert("", "end", values=values, tags=(row_tag, order_tag))
            
        except Exception as e:
            print(f"Errore nell'aggiornamento tabella: {str(e)}")
    
    def on_tree_select(self, event):
        """Gestisce la selezione nella tabella e abilita/disabilita i bottoni"""
        selected_items = self.tree.selection()
        has_selection = len(selected_items) > 0
        
        # Abilita/disabilita bottoni in base alla selezione
        if getattr(self, 'edit_btn', None) is not None:
            self.edit_btn.configure(state="normal" if has_selection else "disabled")
        if getattr(self, 'delete_btn', None) is not None:
            self.delete_btn.configure(state="normal" if has_selection else "disabled")
        if getattr(self, 'withdraw_btn', None) is not None:
            self.withdraw_btn.configure(state="normal" if has_selection else "disabled")
        if getattr(self, 'deposit_btn', None) is not None:
            self.deposit_btn.configure(state="normal" if has_selection else "disabled")

    def on_tree_motion(self, event):
        """Mouse move handler to apply hover tag to the item under cursor."""
        try:
            iid = self.tree.identify_row(event.y)
            if getattr(self, '_hover_prev', None) and self._hover_prev != iid:
                # restore previous tags
                prev = self._hover_prev
                base_tags = getattr(self, '_base_tags', {}).get(prev)
                if base_tags is not None:
                    self.tree.item(prev, tags=base_tags)
                self._hover_prev = None

            if iid and iid != getattr(self, '_hover_prev', None):
                # store base tags
                base = tuple(self.tree.item(iid, 'tags'))
                if not hasattr(self, '_base_tags'):
                    self._base_tags = {}
                self._base_tags[iid] = base
                # add hover tag
                new_tags = list(base) + ['hover']
                self.tree.item(iid, tags=tuple(new_tags))
                self._hover_prev = iid
        except Exception:
            pass

    def on_tree_leave(self, event):
        """Handler when mouse leaves the tree to remove hover tag."""
        try:
            if getattr(self, '_hover_prev', None):
                prev = self._hover_prev
                base_tags = getattr(self, '_base_tags', {}).get(prev)
                if base_tags is not None:
                    self.tree.item(prev, tags=base_tags)
                self._hover_prev = None
        except Exception:
            pass
    
    def on_tree_click_ordinato(self, event):
        """Gestisce il click sulla colonna Ordinato per toggle dello stato"""
        try:
            # Identifica la regione cliccata
            region = self.tree.identify("region", event.x, event.y)
            
            # Deseleziona se click fuori dalle righe
            if region not in ("cell", "tree"):
                self.tree.selection_remove(self.tree.selection())
                return
            
            column = self.tree.identify("column", event.x, event.y)
            item = self.tree.identify("row", event.x, event.y)
            
            if not item or not column:
                return
            
            # Determina il nome della colonna cliccata (sicuro anche se l'ordine cambia)
            col_index = None
            try:
                col_index = int(column.replace('#', '')) - 1
            except Exception:
                col_index = None

            col_name = None
            if col_index is not None and col_index < len(self.tree['columns']):
                col_name = self.tree['columns'][col_index]

            # Verifica se è la colonna 'Ordinato'
            is_ordinato_col = (col_name == 'Ordinato')

            if is_ordinato_col:
                # Ottieni l'ID del ricambio dalla riga selezionata
                values = self.tree.item(item, "values")
                if not values:
                    return
                part_id = values[0]
                
                # Carica il database
                df = pd.read_excel(self.excel_file, engine='openpyxl')

                # Prova a fare il match robusto dell'ID (gestisce int/str mismatch)
                try:
                    mask = df['ID'] == part_id
                except Exception:
                    mask = pd.Series([False] * len(df))

                if not mask.any():
                    # Prova a convertire part_id in int se possibile
                    try:
                        pid_int = int(part_id)
                        mask = df['ID'] == pid_int
                    except Exception:
                        pid_int = None

                if not mask.any():
                    # Come fallback confronta le rappresentazioni stringa
                    mask = df['ID'].astype(str) == str(part_id)

                if not mask.any():
                    return
                
                # Toggle dello stato Ordinato
                if 'Ordinato' in df.columns:
                    current_state = bool(df.loc[mask, 'Ordinato'].iloc[0])
                else:
                    current_state = False
                new_state = not current_state
                
                # Salva nel database
                df.loc[mask, 'Ordinato'] = new_state
                df.to_excel(self.excel_file, index=False, engine='openpyxl')
                
                # Aggiorna la tabella senza perdere i filtri
                self.applica_filtri()
                
                # Ferma propagazione evento per evitare doppio click
                return 'break'
                
        except Exception as e:
            print(f"Errore nel toggle Ordinato: {str(e)}")
    
    def update_kpi(self, df):
        """Aggiorna le card KPI con i dati correnti"""
        try:
            total = len(df)
            critical = 0
            warning = 0
            ordered = 0
            
            for index, row in df.iterrows():
                status = self.calculate_status(row['Quantità'], row['Giacenza Minima'])
                if status == 'CRITICO':
                    critical += 1
                elif status == 'ATTENZIONE' or status == 'WARNING':
                    warning += 1
                
                # Conta ricambi ordinati - gestisce colonna mancante
                if 'Ordinato' in row:
                    if pd.notna(row.get('Ordinato', False)) and row['Ordinato']:
                        ordered += 1
            
            # Aggiorna label KPI
            if getattr(self, 'kpi_total_label', None) is not None:
                self.kpi_total_label.configure(text=str(total))
            if getattr(self, 'kpi_critical_label', None) is not None:
                self.kpi_critical_label.configure(text=str(critical))
            if getattr(self, 'kpi_warning_label', None) is not None:
                self.kpi_warning_label.configure(text=str(warning))
            if getattr(self, 'kpi_ordered_label', None) is not None:
                self.kpi_ordered_label.configure(text=str(ordered))
                
        except Exception as e:
            print(f"Errore nell'aggiornamento KPI: {str(e)}")
    
    def applica_filtri(self):
        """Funzione centralizzata che applica tutti i filtri e aggiorna la tabella"""
        try:
            # Carica dati originali
            df = pd.read_excel(self.excel_file, engine='openpyxl')
            
            # 1. Applica filtro KPI
            if self.filtro_kpi == "critical":
                # Mostra solo ricambi con stato CRITICO
                df = df[df.apply(lambda row: self.calculate_status(row['Quantità'], row['Giacenza Minima']) == 'CRITICO', axis=1)]
            elif self.filtro_kpi == "ordered":
                # Mostra solo ricambi ordinati
                if 'Ordinato' in df.columns:
                    df = df[df['Ordinato'] == True]
            elif self.filtro_kpi == "warning":
                # Mostra solo ricambi con quantità == giacenza_min (esattamente uguale)
                df = df[df.apply(lambda row: row['Quantità'] == row['Giacenza Minima'], axis=1)]
            
            # 2. Applica filtro macchina
            if self.filtro_macchina != "Tutte" and self.filtro_macchina in df['Macchina Compatibile'].values:
                df = df[df['Macchina Compatibile'] == self.filtro_macchina]
            
            # 3. Applica filtro tipo
            if self.filtro_tipo != "Tutti" and self.filtro_tipo in df['Tipo'].values:
                df = df[df['Tipo'] == self.filtro_tipo]
            
            # 4. Applica filtro fornitore
            if self.filtro_fornitore != "Tutti" and 'Fornitore' in df.columns:
                df = df[df['Fornitore'] == self.filtro_fornitore]
            
            # 5. Applica ricerca testuale
            if self.search_text:
                search_lower = self.search_text.lower()
                df = df[
                    df['Codice Ricambio'].str.lower().str.contains(search_lower, na=False) |
                    df['Descrizione'].str.lower().str.contains(search_lower, na=False) |
                    df['Macchina Compatibile'].str.lower().str.contains(search_lower, na=False)
                ]
            
            # Configura solo zebra + hover (non colorare intere righe per lo stato)
            self.tree.tag_configure('odd', background='#252525')
            self.tree.tag_configure('even', background='#1E1E1E')
            self.tree.tag_configure('hover', background='#2D2D2D')
            
            # Aggiorna tabella con dati filtrati
            self.update_table_with_data(df)
            
            # Aggiorna KPI con dati originali (non filtrati)
            df_original = pd.read_excel(self.excel_file, engine='openpyxl')
            self.update_kpi(df_original)
            
        except Exception as e:
            print(f"Errore nell'applicazione filtri: {str(e)}")
    
    def show_notification(self, message, notification_type="success"):
        """Mostra popup notifica non invasiva"""
        try:
            notification_window = ctk.CTkToplevel(self)
            notification_window.title("Notifica")
            notification_window.geometry("400x120")
            notification_window.transient(self)
            notification_window.grab_set()
            
            # Posiziona la finestra in alto a destra
            notification_window.update_idletasks()
            width = notification_window.winfo_width()
            height = notification_window.winfo_height()
            x = self.winfo_x() + self.winfo_width() - width - 20
            y = self.winfo_y() + 20
            notification_window.geometry(f"{width}x{height}+{x}+{y}")
            
            # Frame notifica
            if notification_type == "success":
                bg_color = "#2E7D32"
                icon = "✅"
            elif notification_type == "error":
                bg_color = "#D32F2F"
                icon = "❌"
            elif notification_type == "warning":
                bg_color = "#F57C00"
                icon = "⚠️"
            else:
                bg_color = "#1976D2"
                icon = "ℹ️"
            
            notif_frame = ctk.CTkFrame(notification_window, corner_radius=12, fg_color=bg_color)
            notif_frame.pack(fill="both", expand=True, padx=10, pady=10)
            
            # Icona e messaggio
            content_frame = ctk.CTkFrame(notif_frame, fg_color="transparent")
            content_frame.pack(fill="both", expand=True, padx=24, pady=24)
            
            icon_label = ctk.CTkLabel(content_frame, text=icon, font=ctk.CTkFont(size=24))
            icon_label.pack(side="left", padx=(0, 15))
            
            message_label = ctk.CTkLabel(content_frame, text=message, font=ctk.CTkFont(size=12), wraplength=250)
            message_label.pack(side="left", fill="x", expand=True)
            
            # Auto-close dopo 3 secondi
            notification_window.after(3000, notification_window.destroy)
            
        except Exception as e:
            print(f"Errore nel mostrare notifica: {str(e)}")
        
    def sort_treeview(self, col):
        """Funzione di ordinamento per la treeview"""
        # Se la colonna cliccata è la stessa, inverti l'ordine
        if self.sort_column == col:
            self.sort_reverse = not self.sort_reverse
        else:
            self.sort_column = col
            self.sort_reverse = False
        
        # Mappa tra nome visualizzato e nome colonna nel DataFrame
        column_mapping = {
            'ID': 'ID',
            'Codice': 'Codice Ricambio',
            'Descrizione': 'Descrizione',
            'Tipo': 'Tipo',
            'Macchina': 'Macchina Compatibile',
            'Fornitore': 'Fornitore',
            'Quantità': 'Quantità',
            'Giacenza Min': 'Giacenza Minima', 
            'Criticità': 'Livello Criticità',
            'Stato': 'Stato',
            'LeadTime (giorni)': 'LeadTime'
        }
        
        try:
            df = pd.read_excel(self.excel_file, engine='openpyxl')
            
            # Applica filtri correnti se presenti
            macchina = self.macchina_filter.get()
            tipo = self.tipo_filter.get()
            fornitore = self.fornitore_filter.get()
            
            if macchina != "Tutte":
                df = df[df['Macchina Compatibile'].notna()]
                df = df[df['Macchina Compatibile'].str.contains(macchina, case=False, na=False)]
            
            if tipo != "Tutti":
                df = df[df['Tipo'] == tipo]
            
            if fornitore != "Tutti":
                df = df[df['Fornitore'] == fornitore]
            
            # Applica ricerca case-insensitive su codice e descrizione
            search_term = self.search_entry.get().strip()
            if search_term:
                search_mask = (
                    df['Codice Ricambio'].str.contains(search_term, case=False, na=False) |
                    df['Descrizione'].str.contains(search_term, case=False, na=False)
                )
                df = df[search_mask]
            
            # Calcola gli stati prima dell'ordinamento
            df['Stato'] = df.apply(lambda row: self.calculate_status(row['Quantità'], row['Giacenza Minima']), axis=1)
            
            # Ordina i dati
            df_col = column_mapping.get(col, col)
            if df_col in df.columns:
                if col == 'Stato':
                    # Ordinamento personalizzato per la colonna Stato
                    priority_map = {'CRITICO': 0, 'ATTENZIONE': 1, 'OK': 2}
                    df['stato_priority'] = df['Stato'].map(priority_map).fillna(999)
                    df = df.sort_values(by='stato_priority', ascending=self.sort_reverse)
                    df = df.drop('stato_priority', axis=1)
                else:
                    df = df.sort_values(by=df_col, ascending=self.sort_reverse)
            
            # Pulisci e ricarica la tabella
            for item in self.tree.get_children():
                self.tree.delete(item)
            
            for idx, (index, row) in enumerate(df.iterrows()):
                # Lo stato è già calcolato nel DataFrame
                stato = row['Stato']
                
                values = [
                    row['ID'], row['Codice Ricambio'], row['Descrizione'], 
                    row['Tipo'], row['Macchina Compatibile'], row.get('Fornitore', ''), row['Quantità'],
                    row['Giacenza Minima'], row['Livello Criticità'], stato,
                    row.get('LeadTime', 0)
                ]
                
                # Applica solo zebra tag
                row_tag = 'odd' if idx % 2 == 0 else 'even'
                self.tree.insert("", "end", values=values, tags=(row_tag,))
            
            self.update_statistics(df)
            
        except Exception as e:
            print(f"Errore nell'ordinamento: {str(e)}")

    def load_data(self):
        """Carica i dati dal file Excel con pallini colorati e checkbox ordinato"""
        try:
            df = pd.read_excel(self.excel_file, engine='openpyxl')
            
            # Pulisci la tabella
            for item in self.tree.get_children():
                self.tree.delete(item)
            
            # Configura solo zebra + hover (non colorare intere righe per lo stato)
            self.tree.tag_configure('odd', background='#252525')
            self.tree.tag_configure('even', background='#1E1E1E')
            self.tree.tag_configure('hover', background='#2D2D2D')
            
            # Aggiungi i dati alla tabella con pallini colorati
            for index, row in df.iterrows():
                # Calcola lo stato
                stato = self.calculate_status(row['Quantità'], row['Giacenza Minima'])
                
                # Criticità
                criticita = row['Livello Criticità']
                if pd.isna(criticita):
                    criticita_badge = "N/D"
                elif str(criticita).upper() == 'ALTA':
                    criticita_badge = "ALTA"
                elif str(criticita).upper() == 'MEDIA':
                    criticita_badge = "MEDIA"
                else:
                    criticita_badge = "BASSA"
                
                # Stato
                if stato == 'CRITICO':
                    stato_badge = "CRITICO"
                elif stato == 'ATTENZIONE':
                    stato_badge = "ATTENZIONE"
                elif stato == 'WARNING':
                    stato_badge = "WARNING"
                else:
                    stato_badge = "OK"
                
                # Ordinato: usa solo icone (Lucide-like). Represent as simple chars now; GUI will render centered.
                is_ordered = row.get('Ordinato', False)
                try:
                    is_ordered_bool = bool(int(is_ordered)) if not isinstance(is_ordered, bool) and not pd.isna(is_ordered) else bool(is_ordered)
                except Exception:
                    is_ordered_bool = bool(is_ordered)
                ordered_display = '✓' if is_ordered_bool else '−'
                
                values = [
                    row['ID'], row['Codice Ricambio'], row['Descrizione'], 
                    row['Tipo'], row['Macchina Compatibile'], row.get('Fornitore', ''), row['Quantità'],
                    row['Giacenza Minima'], criticita_badge, stato_badge, ordered_display,
                    row.get('LeadTime', 0)
                ]
                
                # Applica solo zebra tag (non colorare l'intera riga per lo stato)
                is_odd = index % 2 == 0
                row_tag = 'odd' if is_odd else 'even'
                self.tree.insert("", "end", values=values, tags=(row_tag,))
            
            # Aggiorna le statistiche
            self.update_statistics(df)
            
            # Aggiorna i KPI
            self.update_kpi(df)
            
            # Aggiorna i filtri
            self.update_filters(df)
            
            # Controlla se ci sono allarmi e aggiorna il pulsante
            self.check_for_alerts(df)

            # Aggiorna paginazione (placeholder)
            try:
                total = len(df)
                shown_to = min(50, total)
                self.pagination_label.configure(text=f"Mostrati 1-{shown_to} di {total}")
            except Exception:
                pass
            # If no rows, show empty state
            if len(df) == 0:
                self.update_table_with_data(df)
                return
            
        except Exception as e:
            messagebox.showerror("Errore", f"Errore nel caricamento dei dati: {str(e)}")
    
    def calculate_status(self, quantity, min_quantity):
        """Calcola lo stato del ricambio"""
        try:
            if pd.isna(quantity) or pd.isna(min_quantity):
                return 'N/D'
            
            if quantity < min_quantity:
                return 'CRITICO'  # Rosso - sotto la giacenza minima
            elif quantity == min_quantity:
                return 'ATTENZIONE'  # Arancione - uguale alla giacenza minima
            elif quantity <= min_quantity * 1.2:
                return 'WARNING'  # Giallo - vicino alla giacenza minima
            else:
                return 'OK'
        except:
            return 'N/D'
    
    def update_statistics(self, df):
        """Aggiorna le statistiche"""
        try:
            total_parts = len(df)
            critical_parts = 0
            warning_parts = 0
            
            for index, row in df.iterrows():
                status = self.calculate_status(row['Quantità'], row['Giacenza Minima'])
                if status == 'CRITICO':
                    critical_parts += 1
                elif status == 'ATTENZIONE':
                    warning_parts += 1
            
            stats_text = f"Totale Ricambi: {total_parts} | Critici: {critical_parts} | Attenzione: {warning_parts}"
            
            # Aggiorna stats_label solo se esiste
            if hasattr(self, 'stats_label') and self.stats_label:
                self.stats_label.configure(text=stats_text)
            
        except Exception as e:
            # Aggiorna stats_label solo se esiste
            if hasattr(self, 'stats_label') and self.stats_label:
                self.stats_label.configure(text="Errore nel calcolo statistiche")
    
    def update_filters(self, df):
        """Aggiorna i valori nei filtri"""
        try:
            # Aggiorna filtro macchine dal database macchine
            macchine = ['Tutte']
            try:
                df_machines = pd.read_excel(self.machines_file, engine='openpyxl')
                if len(df_machines) > 0:
                    machine_names = df_machines['Nome Macchina'].dropna().unique().tolist()
                    macchine.extend(sorted(machine_names))
            except:
                pass  # Se il file macchine non esiste o è vuoto
            
            self.macchina_filter.configure(values=macchine)
            
            # Aggiorna filtro fornitori dal database fornitori
            fornitori = ['Tutti']
            try:
                df_suppliers = load_fornitori()  # Usa la funzione dedicata
                if len(df_suppliers) > 0:
                    supplier_names = df_suppliers['nome'].dropna().unique().tolist()
                    fornitori.extend(sorted(supplier_names))
            except:
                pass  # Se il file fornitori non esiste o è vuoto
            
            self.fornitore_filter.configure(values=fornitori)
            
        except Exception as e:
            print(f"Errore aggiornamento filtri: {str(e)}")
    
    def filter_data(self):
        """Filtra i dati usando il sistema centralizzato"""
        # Aggiorna variabili di stato dai filtri UI
        self.filtro_macchina = self.macchina_filter.get()
        self.filtro_tipo = self.tipo_filter.get()
        self.filtro_fornitore = self.fornitore_filter.get()
        
        # Applica tutti i filtri usando il sistema centralizzato
        self.applica_filtri()
    
    def reset_filters(self):
        """Resetta i filtri usando il sistema centralizzato"""
        self.macchina_filter.set("Tutte")
        self.tipo_filter.set("Tutti")
        self.fornitore_filter.set("Tutti")
        self.search_entry.delete(0, 'end')
        
        # Reset variabili di stato
        self.filtro_macchina = "Tutte"
        self.filtro_tipo = "Tutti"
        self.filtro_fornitore = "Tutti"
        self.search_text = ""
        self.filtro_kpi = "all"
        
        # Reset visualizzazione KPI - imposta "Tutti" come attivo
        self.update_kpi_cards_visual("all")
        
        # Applica filtri resettati
        self.applica_filtri()
    
    def add_part(self):
        """Apre la finestra per aggiungere un nuovo ricambio"""
        self.open_part_dialog()
    
    def edit_part(self):
        """Apre la finestra per modificare un ricambio esistente"""
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("Attenzione", "Seleziona un ricambio da modificare")
            return
        
        item = self.tree.item(selected[0])
        part_id = item['values'][0]
        self.open_part_dialog(part_id)
    
    def delete_part(self):
        """Elimina un ricambio"""
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("Attenzione", "Seleziona un ricambio da eliminare")
            return
        
        if messagebox.askyesno("Conferma", "Sei sicuro di voler eliminare questo ricambio?"):
            try:
                item = self.tree.item(selected[0])
                part_id = item['values'][0]
                part_codice = item['values'][1]  # Codice ricambio
                part_descrizione = item['values'][2]  # Descrizione
                
                df = pd.read_excel(self.excel_file, engine='openpyxl')
                # Ottieni le macchine compatibili prima di eliminare
                part_row = df[df['ID'] == part_id].iloc[0]
                macchine_compatibili = part_row['Macchina Compatibile'] if pd.notna(part_row['Macchina Compatibile']) else "Nessuna"
                
                df = df[df['ID'] != part_id]
                df.to_excel(self.excel_file, index=False, engine='openpyxl')
                
                # Logging dell'operazione
                log_operazione(
                    tipo_operazione="Eliminazione Ricambio",
                    modulo="Gestione Ricambi",
                    macchina=macchine_compatibili,
                    ricambio=part_codice,
                    descrizione=f"Eliminato ricambio: {part_descrizione}",
                    note=f"ID eliminato: {part_id}"
                )
                
                self.applica_filtri()
                messagebox.showinfo("Successo", "Ricambio eliminato con successo")
                try:
                    self.show_toast(f"Articolo '{part_codice}' eliminato con successo", success=True)
                except Exception:
                    pass
                
            except Exception as e:
                messagebox.showerror("Errore", f"Errore nell'eliminazione: {str(e)}")
    
    def open_part_dialog(self, part_id=None):
        """Apre la finestra di dialogo per aggiungere/modificare un ricambio"""
        dialog = PartDialog(self.root, part_id, self.excel_file, self.machines_file)
        self.root.wait_window(dialog.dialog)
        self.applica_filtri()
    
    def withdraw_part(self):
        """Apre la finestra per prelevare un ricambio"""
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("Attenzione", "Seleziona un ricambio da prelevare")
            return
        
        item = self.tree.item(selected[0])
        part_id = item['values'][0]
        self.open_transaction_dialog(part_id, "withdraw")
    
    def deposit_part(self):
        """Apre la finestra per caricare un ricambio"""
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("Attenzione", "Seleziona un ricambio da caricare")
            return
        
        item = self.tree.item(selected[0])
        part_id = item['values'][0]
        self.open_transaction_dialog(part_id, "deposit")
    
    def open_transaction_dialog(self, part_id, transaction_type):
        """Apre la finestra per prelievo/carico"""
        dialog = TransactionDialog(self.root, part_id, transaction_type, self.excel_file, self.movements_file)
        self.root.wait_window(dialog.dialog)
        self.applica_filtri()
    
    def check_alerts(self):
        """Controlla e mostra gli allarmi"""
        try:
            df = pd.read_excel(self.excel_file, engine='openpyxl')
            alerts = []
            
            for index, row in df.iterrows():
                status = self.calculate_status(row['Quantità'], row['Giacenza Minima'])
                if status in ['CRITICO', 'ATTENZIONE']:
                    alerts.append({
                        'codice': row['Codice Ricambio'],
                        'descrizione': row['Descrizione'],
                        'quantita': row['Quantità'],
                        'minima': row['Giacenza Minima'],
                        'fornitore': row.get('Fornitore', ''),
                        'stato': status
                    })
            
            if alerts:
                alert_window = AlertWindow(self.root, alerts)
            else:
                messagebox.showinfo("Scorte", "Nessuna scorta in esaurimento")
                
        except Exception as e:
            messagebox.showerror("Errore", f"Errore nel controllo allarmi: {str(e)}")
    
    def export_excel(self):
        """Esporta il database in un nuovo file Excel"""
        try:
            file_path = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
            )
            
            if file_path:
                df = pd.read_excel(self.excel_file, engine='openpyxl')
                df.to_excel(file_path, index=False, engine='openpyxl')
                messagebox.showinfo("Successo", f"Dati esportati in: {file_path}")
                
        except Exception as e:
            messagebox.showerror("Errore", f"Errore nell'esportazione: {str(e)}")
    
    def run(self):
        """Avvia l'applicazione"""
        self.root.mainloop()
    
    def check_for_alerts(self, df):
        """Controlla se ci sono allarmi e aggiorna il pulsante"""
        critical_count = 0
        warning_count = 0
        
        for index, row in df.iterrows():
            status = self.calculate_status(row['Quantità'], row['Giacenza Minima'])
            if status == 'CRITICO':
                critical_count += 1
            elif status == 'ATTENZIONE':
                warning_count += 1
        
        if critical_count > 0:
            # Allarmi critici: pulsante rosso lampeggiante
            if not self.is_alerting:
                self.start_alert_animation(critical_count, 'critical')
        elif warning_count > 0:
            # Solo attenzione: pulsante arancione fisso
            self.stop_alert_animation()
            self.alert_button.configure(
                fg_color="orange",
                hover_color="darkorange",
                text=f"⚠️ Scorte in esaurimento ({warning_count})"
            )
        else:
            # Nessun allarme
            self.stop_alert_animation()
    
    def check_alerts_on_startup(self):
        """Controlla allarmi all'avvio del programma"""
        try:
            df = pd.read_excel(self.excel_file, engine='openpyxl')
            self.check_for_alerts(df)
        except:
            pass
    
    def animate_alert_button(self):
        """Animazione del pulsante di allarme in thread separato"""
        # Usa solo rosso per allarmi critici
        colors = ["red", "darkred"]
        hover_colors = ["darkred", "red"]
        color_index = 0
        
        while self.is_alerting and not self.stop_alert:
            try:
                if self.alert_button and self.alert_button.winfo_exists():
                    self.alert_button.configure(
                        fg_color=colors[color_index],
                        hover_color=hover_colors[color_index]
                    )
                    color_index = (color_index + 1) % 2
                    time.sleep(0.5)
                else:
                    break
            except:
                break
    
    def start_alert_animation(self, alerts_count, alert_type='critical'):
        """Avvia l'animazione del pulsante di allarme"""
        self.is_alerting = True
        self.stop_alert = False
        
        # Aggiorna il testo del pulsante con il conteggio
        if self.alert_button and self.alert_button.winfo_exists():
            if alert_type == 'critical':
                self.alert_button.configure(text=f"🚨 Scorte CRITICHE ({alerts_count})")
            else:
                self.alert_button.configure(text=f"⚠️ Scorte in Esaurimento ({alerts_count})")
        
        # Avvia il thread per l'animazione
        if self.alert_thread is None or not self.alert_thread.is_alive():
            self.alert_thread = threading.Thread(target=self.animate_alert_button)
            self.alert_thread.daemon = True
            self.alert_thread.start()
    
    def stop_alert_animation(self):
        """Ferma l'animazione del pulsante di allarme"""
        self.is_alerting = False
        self.stop_alert = True
        if self.alert_button and self.alert_button.winfo_exists():
            self.alert_button.configure(text="✅ Scorte OK", fg_color="green", hover_color="darkgreen")
    
    def run_auto_tests(self):
        """Run automatic QA tests"""
        try:
            from auto_test_runner import run_auto_tests
            return run_auto_tests()
        except ImportError:
            messagebox.showerror("Errore", "Modulo di test non disponibile")
            return False
            
    def run_comprehensive_tests(self):
        """Run comprehensive UI tests"""
        try:
            from test_runner_integration import run_comprehensive_auto_tests
            return run_comprehensive_auto_tests()
        except ImportError:
            messagebox.showerror("Errore", "Modulo di test non disponibile")
            return False
    
    def open_machines_manager(self):
        """Apre la finestra di gestione macchine"""
        machines_window = MachinesManager(self.root, self.machines_file)
        self.root.wait_window(machines_window.window)
    
    def open_suppliers_manager(self):
        """Apre la finestra di gestione fornitori"""
        suppliers_window = SuppliersManager(self.root, "fornitori.xlsx")
        # Ricarica i dati per aggiornare i filtri
        self.applica_filtri()
    
    def search_data(self):
        """Esegue la ricerca per parole chiave nei campi codice e descrizione"""
        try:
            search_text = self.search_entry.get().strip()
            if not search_text:
                self.filter_data()  # Se vuoto, applica filtri normali
                return
            
            df = pd.read_excel(self.excel_file, engine='openpyxl')
            
            # Applica filtri correnti se presenti
            macchina = self.macchina_filter.get()
            tipo = self.tipo_filter.get()
            fornitore = self.fornitore_filter.get()
            
            if macchina != "Tutte":
                df = df[df['Macchina Compatibile'].notna()]
                df = df[df['Macchina Compatibile'].str.contains(macchina, case=False, na=False)]
            
            if tipo != "Tutti":
                df = df[df['Tipo'] == tipo]
            
            if fornitore != "Tutti":
                df = df[df['Fornitore'] == fornitore]
            
            # Applica ricerca case-insensitive su codice e descrizione
            search_mask = (
                df['Codice Ricambio'].str.contains(search_text, case=False, na=False) |
                df['Descrizione'].str.contains(search_text, case=False, na=False)
            )
            df = df[search_mask]
            
            # Pulisci e ricarica la tabella
            for item in self.tree.get_children():
                self.tree.delete(item)
            
            # Aggiungi i dati alla tabella
            for index, row in df.iterrows():
                # Calcola lo stato
                stato = self.calculate_status(row['Quantità'], row['Giacenza Minima'])
                
                # Formatta la data
                data_agg = row.get('Data Ultimo Aggiornamento', '')
                if pd.notna(data_agg):
                    data_agg = data_agg.strftime('%d/%m/%Y')
                
                values = [
                    row['ID'], row['Codice Ricambio'], row['Descrizione'], 
                    row['Tipo'], row['Macchina Compatibile'], row.get('Fornitore', ''), row['Quantità'],
                    row['Giacenza Minima'], row['Livello Criticità'], stato,
                    row.get('LeadTime', 0)
                ]
                
                # Colora le righe in base allo stato
                tag = 'normal'
                if stato == 'CRITICO':
                    tag = 'critical'  # Rosso
                elif stato == 'ATTENZIONE':
                    tag = 'warning'  # Arancione
                elif stato == 'WARNING':
                    tag = 'caution'  # Giallo
                
                self.tree.insert("", "end", values=values, tags=(tag,))
            
            # Configura i colori
            self.tree.tag_configure('critical', background='#ffcccc')  # Rosso chiaro
            self.tree.tag_configure('warning', background='#ffcc99')  # Arancione
            self.tree.tag_configure('caution', background='#fff3cd')  # Giallo chiaro
            
            # Aggiorna le statistiche
            self.update_statistics(df)
            
            # Controlla se ci sono allarmi e aggiorna il pulsante
            self.check_for_alerts(df)
            
        except Exception as e:
            messagebox.showerror("Errore", f"Errore nella ricerca: {str(e)}")

class PartDialog:
    """Finestra di dialogo per aggiungere/modificare ricambi"""
    def __init__(self, parent, part_id=None, excel_file="magazzino_ricambi.xlsx", machines_file="macchine.xlsx"):
        self.excel_file = excel_file
        self.machines_file = machines_file
        self.part_id = part_id
        self.is_edit = part_id is not None
        self.machine_checkboxes = []
        
        # Crea la finestra
        self.dialog = ctk.CTkToplevel(parent)
        self.dialog.title("Modifica Ricambio" if self.is_edit else "Aggiungi Ricambio")
        
        # Imposta la finestra per auto-dimensionarsi
        self.dialog.withdraw()  # Nascondi temporaneamente per calcolare le dimensioni
        
        # Frame principale
        main_frame = ctk.CTkFrame(self.dialog)
        main_frame.pack(fill="both", expand=True, padx=10, pady=10)
        
        # Titolo
        title = ctk.CTkLabel(main_frame, 
                           text="Modifica Ricambio" if self.is_edit else "Nuovo Ricambio",
                           font=ctk.CTkFont(size=14, weight="bold"))
        title.pack(pady=4)
        
        # Crea i campi del form
        self.create_form_fields(main_frame)
        
        # Pulsanti
        button_frame = ctk.CTkFrame(main_frame)
        button_frame.pack(fill="x", pady=4)
        
        save_btn = ctk.CTkButton(button_frame, text="Salva", command=self.save_part)
        save_btn.pack(side="left", padx=5)
        
        cancel_btn = ctk.CTkButton(button_frame, text="Annulla", command=self.dialog.destroy)
        cancel_btn.pack(side="left", padx=5)
        
        # Forza l'aggiornamento del layout per calcolare dimensioni
        self.dialog.update_idletasks()
        
        # Calcola dimensioni necessarie
        required_width = main_frame.winfo_reqwidth() + 40  # Extra per bordi finestra
        required_height = main_frame.winfo_reqheight() + 40
        
        # Limita dimensioni massime allo schermo
        screen_width = self.dialog.winfo_screenwidth()
        screen_height = self.dialog.winfo_screenheight()
        
        max_width = int(screen_width * 0.9)
        max_height = int(screen_height * 0.9)
        
        # Applica dimensioni calcolate
        final_width = min(required_width, max_width)
        final_height = min(required_height, max_height)
        
        # Imposta dimensioni minime
        min_width = 800
        min_height = 450
        
        if final_width < min_width:
            final_width = min_width
        if final_height < min_height:
            final_height = min_height
        
        # Centra la finestra
        x = (screen_width - final_width) // 2
        y = (screen_height - final_height) // 2
        
        self.dialog.geometry(f"{final_width}x{final_height}+{x}+{y}")
        self.dialog.minsize(min_width, min_height)
        
        # Mostra la finestra
        self.dialog.deiconify()
        self.dialog.transient(parent)
        self.dialog.grab_set()
        
        # Carica i dati se in modalità modifica
        if self.is_edit:
            self.load_part_data()
    
    def create_machine_checkboxes(self, parent):
        """Crea checkbox per le macchine con layout ottimizzato"""
        try:
            # Carica macchine dal database
            df_machines = pd.read_excel(self.machines_file, engine='openpyxl')
            
            # Pulisci checkbox esistenti
            for widget in parent.winfo_children():
                widget.destroy()
            self.machine_checkboxes.clear()
            
            # Crea un frame per le checkbox senza scroll
            checkbox_frame = ctk.CTkFrame(parent)
            checkbox_frame.pack(fill="both", expand=True, pady=5)
            
            # Calcola layout ottimale per checkbox
            num_machines = len(df_machines)
            if num_machines == 0:
                no_machines_label = ctk.CTkLabel(checkbox_frame, text="Nessuna macchina configurata. Usa 'Gestione Macchine' per aggiungerne.")
                no_machines_label.pack(pady=10)
                return
            
            # Layout a griglia per checkbox (massimo 4 colonne)
            cols = min(4, max(2, num_machines // 3 + 1))
            rows = (num_machines + cols - 1) // cols
            
            for index, row in df_machines.iterrows():
                machine_name = row['Nome Macchina']
                machine_id = row['ID']
                
                # Calcola posizione nella griglia
                row_pos = index // cols
                col_pos = index % cols
                
                checkbox = ctk.CTkCheckBox(checkbox_frame, text=machine_name)
                checkbox.grid(row=row_pos, column=col_pos, padx=5, pady=2, sticky="w")
                self.machine_checkboxes.append({'id': machine_id, 'name': machine_name, 'checkbox': checkbox})
                
        except Exception as e:
            # Se non ci sono macchine, mostra un messaggio
            no_machines_label = ctk.CTkLabel(parent, text="Nessuna macchina configurata. Usa 'Gestione Macchine' per aggiungerne.")
            no_machines_label.pack(pady=5)
    
    def load_suppliers_for_dropdown(self):
        """Carica i fornitori nel dropdown"""
        try:
            df = load_fornitori()
            if len(df) > 0:
                # Crea lista di tuple (id, nome) per il dropdown
                suppliers_list = [(row['id'], row['nome']) for index, row in df.iterrows()]
                return suppliers_list
            else:
                return []
        except Exception as e:
            print(f"Errore caricamento fornitori: {e}")
            return []
    
    def create_form_fields(self, parent):
        """Crea i campi del form con layout a griglia 4 colonne compatto"""
        # Frame principale per il form
        form_frame = ctk.CTkFrame(parent)
        form_frame.pack(fill="both", expand=True, pady=2)
        
        # Configura griglia 4 colonne con pesi uguali
        form_frame.grid_columnconfigure(0, weight=1)
        form_frame.grid_columnconfigure(1, weight=1)
        form_frame.grid_columnconfigure(2, weight=1)
        form_frame.grid_columnconfigure(3, weight=1)
        
        # COLONNA SINISTRA | COLONNA DESTRA
        # RIGA 1: Codice Ricambio | Quantità
        ctk.CTkLabel(form_frame, text="Codice Ricambio:").grid(row=0, column=0, sticky="w", padx=5, pady=1)
        self.codice_entry = ctk.CTkEntry(form_frame)
        self.codice_entry.grid(row=0, column=1, sticky="ew", padx=5, pady=1)
        
        ctk.CTkLabel(form_frame, text="Quantità:").grid(row=0, column=2, sticky="w", padx=5, pady=1)
        self.quantita_entry = ctk.CTkEntry(form_frame)
        self.quantita_entry.grid(row=0, column=3, sticky="ew", padx=5, pady=1)
        
        # RIGA 2: Descrizione | Giacenza Minima
        ctk.CTkLabel(form_frame, text="Descrizione:").grid(row=1, column=0, sticky="w", padx=5, pady=1)
        self.descrizione_entry = ctk.CTkEntry(form_frame)
        self.descrizione_entry.grid(row=1, column=1, sticky="ew", padx=5, pady=1)
        
        ctk.CTkLabel(form_frame, text="Giacenza Minima:").grid(row=1, column=2, sticky="w", padx=5, pady=1)
        self.minima_entry = ctk.CTkEntry(form_frame)
        self.minima_entry.grid(row=1, column=3, sticky="ew", padx=5, pady=1)
        
        # RIGA 3: Tipo | Livello Criticità
        ctk.CTkLabel(form_frame, text="Tipo:").grid(row=2, column=0, sticky="w", padx=5, pady=1)
        self.tipo_combo = ctk.CTkComboBox(form_frame, values=["Elettrico", "Pneumatico", "Meccanico"])
        self.tipo_combo.grid(row=2, column=1, sticky="ew", padx=5, pady=1)
        
        ctk.CTkLabel(form_frame, text="Livello Criticità:").grid(row=2, column=2, sticky="w", padx=5, pady=1)
        self.criticita_combo = ctk.CTkComboBox(form_frame, values=["Alta", "Media", "Bassa"])
        self.criticita_combo.grid(row=2, column=3, sticky="ew", padx=5, pady=1)
        
        # RIGA 4: Ubicazione | Lead Time (giorni)
        ctk.CTkLabel(form_frame, text="Ubicazione:").grid(row=3, column=0, sticky="w", padx=5, pady=1)
        self.ubicazione_entry = ctk.CTkEntry(form_frame)
        self.ubicazione_entry.grid(row=3, column=1, sticky="ew", padx=5, pady=1)
        
        ctk.CTkLabel(form_frame, text="Lead Time (giorni):").grid(row=3, column=2, sticky="w", padx=5, pady=1)
        self.leadtime_entry = ctk.CTkEntry(form_frame)
        self.leadtime_entry.grid(row=3, column=3, sticky="ew", padx=5, pady=1)
        
        # RIGA 5: Fornitore | (vuoto)
        ctk.CTkLabel(form_frame, text="Fornitore:").grid(row=4, column=0, sticky="w", padx=5, pady=1)
        
        # Carica i fornitori per il dropdown
        suppliers_list = self.load_suppliers_for_dropdown()
        supplier_names = [name for id, name in suppliers_list] if suppliers_list else []
        
        self.fornitore_combo = ctk.CTkComboBox(form_frame, values=supplier_names, width=200)
        self.fornitore_combo.grid(row=4, column=1, sticky="ew", padx=5, pady=1)
        
        # Salva la lista dei fornitori per riferimento (id, nome)
        self.suppliers_list = suppliers_list
        
        # SEZIONE MACCHINE COMPATIBILI (span su tutte le colonne)
        ctk.CTkLabel(form_frame, text="Macchine Compatibili:", 
                    font=ctk.CTkFont(size=11, weight="bold")).grid(row=5, column=0, columnspan=4, sticky="w", padx=5, pady=(6, 2))
        
        # Frame per checkbox macchine in griglia orizzontale
        machines_frame = ctk.CTkFrame(form_frame)
        machines_frame.grid(row=6, column=0, columnspan=4, sticky="ew", padx=5, pady=2)
        machines_frame.grid_columnconfigure(0, weight=1)
        
        # Carica macchine e crea checkbox
        self.create_machine_checkboxes(machines_frame)
        
        # SEZIONE NOTE (span su tutte le colonne)
        ctk.CTkLabel(form_frame, text="Note:", 
                    font=ctk.CTkFont(size=11, weight="bold")).grid(row=7, column=0, columnspan=4, sticky="w", padx=5, pady=(6, 2))
        
        self.note_text = ctk.CTkTextbox(form_frame, height=60)
        self.note_text.grid(row=8, column=0, columnspan=4, sticky="ew", padx=5, pady=2)
    
    def load_part_data(self):
        """Carica i dati del ricambio da modificare"""
        try:
            df = pd.read_excel(self.excel_file, engine='openpyxl')
            part = df[df['ID'] == self.part_id].iloc[0]
            
            self.codice_entry.insert(0, part['Codice Ricambio'])
            self.descrizione_entry.insert(0, part['Descrizione'])
            self.tipo_combo.set(part['Tipo'])
            self.quantita_entry.insert(0, str(part['Quantità']))
            self.minima_entry.insert(0, str(part['Giacenza Minima']))
            self.criticita_combo.set(part['Livello Criticità'])
            self.leadtime_entry.insert(0, str(part.get('LeadTime', 0)))
            self.ubicazione_entry.insert(0, part.get('Ubicazione', ''))
            
            # Imposta il fornitore nel dropdown
            current_fornitore = part.get('Fornitore', '')
            if current_fornitore and current_fornitore in [name for id, name in self.suppliers_list]:
                self.fornitore_combo.set(current_fornitore)
            
            self.note_text.insert("1.0", part.get('Note', '') if pd.notna(part.get('Note', '')) else '')
            
            # Carica macchine compatibili
            self.load_selected_machines(part['Macchina Compatibile'])
            
        except Exception as e:
            messagebox.showerror("Errore", f"Errore nel caricamento dati: {str(e)}")
    
    def load_selected_machines(self, machines_string):
        """Carica le macchine selezionate dal ricambio"""
        try:
            if pd.notna(machines_string) and machines_string:
                selected_machines = [m.strip() for m in machines_string.split(',')]
                
                # Seleziona le checkbox corrispondenti
                for machine_data in self.machine_checkboxes:
                    if machine_data['name'] in selected_machines:
                        machine_data['checkbox'].select()
        except:
            pass
    
    def get_selected_machines(self):
        """Ottiene la lista delle macchine selezionate"""
        selected_machines = []
        for machine_data in self.machine_checkboxes:
            if machine_data['checkbox'].get():
                selected_machines.append(machine_data['name'])
        return selected_machines
    
    def save_part(self):
        """Salva il ricambio"""
        try:
            # Validazione
            if not self.codice_entry.get() or not self.descrizione_entry.get():
                messagebox.showwarning("Attenzione", "Compila i campi obbligatori")
                return
            
            # Validazione fornitore obbligatorio
            if not self.fornitore_combo.get():
                messagebox.showerror("Errore", "Selezionare un fornitore", parent=self.dialog)
                return
            
            # Carica il database
            df = pd.read_excel(self.excel_file, engine='openpyxl')
            
            # Dati del ricambio
            selected_machines = self.get_selected_machines()
            part_data = {
                'Codice Ricambio': self.codice_entry.get(),
                'Descrizione': self.descrizione_entry.get(),
                'Tipo': self.tipo_combo.get(),
                'Macchina Compatibile': ', '.join(selected_machines),
                'Quantità': int(self.quantita_entry.get() or 0),
                'Giacenza Minima': int(self.minima_entry.get() or 0),
                'Livello Criticità': self.criticita_combo.get(),
                'LeadTime': int(self.leadtime_entry.get() or 0),
                'Ubicazione': self.ubicazione_entry.get(),
                'Fornitore': self.fornitore_combo.get(),
                'Data Ultimo Aggiornamento': datetime.now(),
                'Note': self.note_text.get("1.0", "end-1c")
            }
            
            if self.is_edit:
                # Modifica esistente
                mask = df['ID'] == self.part_id
                df.loc[mask, list(part_data.keys())] = list(part_data.values())
            else:
                # Nuovo ricambio
                new_id = df['ID'].max() + 1 if len(df) > 0 else 1
                part_data['ID'] = new_id
                df = pd.concat([df, pd.DataFrame([part_data])], ignore_index=True)
            
            # Salva
            df.to_excel(self.excel_file, index=False, engine='openpyxl')
            
            # Logging dell'operazione
            macchine_compatibili = part_data['Macchina Compatibile'] if part_data['Macchina Compatibile'] else "Nessuna"
            
            if self.is_edit:
                log_operazione(
                    tipo_operazione="Modifica Ricambio",
                    modulo="Gestione Ricambi",
                    macchina=macchine_compatibili,
                    ricambio=part_data['Codice Ricambio'],
                    quantita=str(part_data['Quantità']),
                    descrizione=f"Modificato ricambio: {part_data['Descrizione']}",
                    note=f"ID modificato: {part_data.get('ID', 'N/D')}"
                )
            else:
                log_operazione(
                    tipo_operazione="Aggiunta Ricambio",
                    modulo="Gestione Ricambi",
                    macchina=macchine_compatibili,
                    ricambio=part_data['Codice Ricambio'],
                    quantita=str(part_data['Quantità']),
                    descrizione=f"Nuovo ricambio: {part_data['Descrizione']}",
                    note=f"ID nuovo: {part_data.get('ID', 'N/D')}"
                )
            
            messagebox.showinfo("Successo", "Ricambio salvato con successo")
            self.dialog.destroy()
            
        except Exception as e:
            messagebox.showerror("Errore", f"Errore nel salvataggio: {str(e)}")

class AlertWindow:
    """Finestra per visualizzare gli allarmi"""
    def __init__(self, parent, alerts):
        # Crea la finestra
        self.window = ctk.CTkToplevel(parent)
        self.window.title("Scorte in Esaurimento")
        
        # Imposta il file Excel per il database
        self.excel_file = "magazzino_ricambi.xlsx"
        
        # Imposta dimensione fissa come versione precedente
        self.window.geometry("900x500")
        self.window.minsize(900, 500)
        self.window.resizable(True, True)
        
        # Frame principale
        main_frame = ctk.CTkFrame(self.window)
        main_frame.pack(fill="both", expand=True, padx=15, pady=15)
        
        # Titolo
        title = ctk.CTkLabel(main_frame, text="Scorte in Esaurimento", 
                           font=ctk.CTkFont(size=16, weight="bold"))
        title.pack(pady=8)
        
        # Tabella allarmi
        columns = ['Codice', 'Descrizione', 'Quantità', 'Minima', 'Fornitore', 'Stato', 'Ordinato']
        self.tree = ttk.Treeview(main_frame, show="headings", columns=columns, height=min(15, len(alerts)))
        
        for col in columns:
            self.tree.heading(col, text=col)
            if col == 'Descrizione':
                self.tree.column(col, width=250)
            elif col == 'Fornitore':
                self.tree.column(col, width=120)
            elif col == 'Ordinato':
                self.tree.column(col, width=80, anchor="center")
            else:
                self.tree.column(col, width=100)
        
        # Carica gli alert con stato persistente
        self.load_alerts_with_state(alerts)
        
        # Intercetta click sulla colonna "Ordinato" per simulare checkbox
        self.tree.bind("<Button-1>", self.on_tree_click)
        
        # Intercetta click fuori dalla tabella per deselezionare
        self.window.bind("<Button-1>", self.on_background_click)
        
        # Colori
        self.tree.tag_configure('critical', background='#ffcccc')
        self.tree.tag_configure('warning', background='#fff3cd')
        
        self.tree.pack(fill="both", expand=True, pady=8)
        
        # Frame per i bottoni di esportazione
        button_frame = ctk.CTkFrame(main_frame)
        button_frame.pack(fill="x", pady=8)
        
        # Bottoni di esportazione
        export_critical_btn = ctk.CTkButton(button_frame, text="Esporta Lista Ricambi Esauriti", 
                                          command=lambda: self.export_alerts(alerts, 'critical'),
                                          font=ctk.CTkFont(size=10, weight="bold"))
        export_critical_btn.pack(side="left", padx=5, fill="x", expand=True)
        
        export_all_btn = ctk.CTkButton(button_frame, text="Esporta Lista Ricambi in Esaurimento", 
                                      command=lambda: self.export_alerts(alerts, 'all'),
                                      font=ctk.CTkFont(size=10, weight="bold"))
        export_all_btn.pack(side="left", padx=5, fill="x", expand=True)
        
        # Pulsante chiudi
        close_btn = ctk.CTkButton(main_frame, text="Chiudi", command=self.window.destroy)
        close_btn.pack(pady=8)
        
        # Mostra la finestra
        self.window.deiconify()
        self.window.state('normal')
        self.window.lift()
        self.window.focus_force()
        self.window.transient(parent)
        self.window.grab_set()
        
        # Assicura che il dialogo rimanga visibile
        self.window.after(100, lambda: self.window.lift())
        self.window.after(200, lambda: self.window.focus_force())
    
    def load_alerts_with_state(self, alerts):
        """Carica gli alert mantenendo lo stato 'ordinato' salvato"""
        try:
            # Carica lo stato degli alert dal database
            df = pd.read_excel(self.excel_file)
            
            # Aggiungi gli allarmi (ordinati: critici prima, poi attenzioni)
            critical_alerts = [alert for alert in alerts if alert['stato'] == 'CRITICO']
            warning_alerts = [alert for alert in alerts if alert['stato'] == 'ATTENZIONE']
            
            # Inserisci prima gli alert critici
            for alert in critical_alerts:
                # Cerca lo stato 'ordinato' nel database
                codice = alert['codice']
                matching_rows = df[df['Codice Ricambio'] == codice]
                
                if not matching_rows.empty:
                    # Usa lo stato salvato nel database
                    ordinato_value = matching_rows.iloc[0].get('ordinato', 0)
                    ordinato_symbol = '☑' if ordinato_value == 1 else '☐'
                else:
                    # Default se non trovato
                    ordinato_symbol = '☐'
                
                self.tree.insert("", "end", values=[
                    alert['codice'], alert['descrizione'], alert['quantita'],
                    alert['minima'], alert['fornitore'], alert['stato'], ordinato_symbol
                ], tags=('critical',))
            
            # Poi inserisci gli alert di attenzione
            for alert in warning_alerts:
                # Cerca lo stato 'ordinato' nel database
                codice = alert['codice']
                matching_rows = df[df['Codice Ricambio'] == codice]
                
                if not matching_rows.empty:
                    # Usa lo stato salvato nel database
                    ordinato_value = matching_rows.iloc[0].get('ordinato', 0)
                    ordinato_symbol = '☑' if ordinato_value == 1 else '☐'
                else:
                    # Default se non trovato
                    ordinato_symbol = '☐'
                
                self.tree.insert("", "end", values=[
                    alert['codice'], alert['descrizione'], alert['quantita'],
                    alert['minima'], alert['fornitore'], alert['stato'], ordinato_symbol
                ], tags=('warning',))
                
        except Exception as e:
            print(f"Errore nel caricamento stato alert: {str(e)}")
            # Fallback: carica senza stato
            critical_alerts = [alert for alert in alerts if alert['stato'] == 'CRITICO']
            warning_alerts = [alert for alert in alerts if alert['stato'] == 'ATTENZIONE']
            
            for alert in critical_alerts:
                self.tree.insert("", "end", values=[
                    alert['codice'], alert['descrizione'], alert['quantita'],
                    alert['minima'], alert['fornitore'], alert['stato'], '☐'
                ], tags=('critical',))
            
            for alert in warning_alerts:
                self.tree.insert("", "end", values=[
                    alert['codice'], alert['descrizione'], alert['quantita'],
                    alert['minima'], alert['fornitore'], alert['stato'], '☐'
                ], tags=('warning',))
    
    def on_background_click(self, event):
        """Deseleziona tutte le righe quando si clicca fuori dalla tabella"""
        try:
            # Rimuovi tutte le selezioni
            self.tree.selection_remove(self.tree.selection())
        except:
            pass
    
    def on_tree_click(self, event):
        """Gestisce il click sulla colonna 'Ordinato' per simulare checkbox e deselezione"""
        try:
            # Ottieni l'item cliccato
            item = self.tree.identify_row(event.y)
            if not item:
                # Click su area vuota, deseleziona tutto
                self.tree.selection_remove(self.tree.selection())
                return
            
            # Ottieni la colonna cliccata
            column = self.tree.identify_column(event.x)
            
            # Gestione deselezione
            current_selection = self.tree.selection()
            if item in current_selection and column != "#7":
                # Click su riga già selezionata (ma non sulla colonna Ordinato)
                self.tree.selection_remove(item)
                return
            
            # Seleziona la riga cliccata
            self.tree.selection_set(item)
            
            # Se il click è sulla colonna "Ordinato"
            if column == "#7":  # Colonna "Ordinato" è la 7a
                # Ottieni i valori attuali
                values = list(self.tree.item(item)['values'])
                if len(values) < 7:
                    return
                
                # Cambia lo stato della checkbox
                current_value = values[6]
                if current_value == '☐':
                    values[6] = '☑'
                    new_state = 1
                else:
                    values[6] = '☐'
                    new_state = 0
                
                # Aggiorna l'item nella UI
                self.tree.item(item, values=values)
                
                # Salva subito nel database
                self.save_ordinato_state(values[0], new_state)
            
        except Exception as e:
            print(f"Errore nel click sulla checkbox: {str(e)}")
            pass
    
    def save_ordinato_state(self, codice, state):
        """Salva lo stato 'ordinato' nel database"""
        try:
            # Carica il database
            df = pd.read_excel(self.excel_file)
            
            # Trova la riga corrispondente
            mask = df['Codice Ricambio'] == codice
            if mask.any():
                # Aggiorna lo stato
                df.loc[mask, 'ordinato'] = state
                
                # Salva il file
                df.to_excel(self.excel_file, index=False)
                
        except Exception as e:
            print(f"Errore nel salvataggio stato ordinato: {str(e)}")
            pass
    
    def export_alerts(self, alerts, export_type):
        """Esporta gli alert in un file di testo"""
        try:
            # Filtra gli alert in base al tipo di esportazione
            if export_type == 'critical':
                filtered_alerts = [alert for alert in alerts if alert['stato'] == 'CRITICO']
                filename_prefix = "ricambi_critici"
            else:  # export_type == 'all'
                filtered_alerts = alerts
                filename_prefix = "ricambi_scorte_esaurimento"
            
            if not filtered_alerts:
                messagebox.showinfo("Esportazione", "Nessun dato da esportare", parent=self.window)
                return
            
            # Apre la finestra per scegliere dove salvare
            file_path = filedialog.asksaveasfilename(
                title=f"Salva {filename_prefix}",
                defaultextension=".txt",
                filetypes=[("File di testo", "*.txt"), ("Tutti i file", "*.*")],
                initialfile=f"{filename_prefix}_{datetime.now().strftime('%d-%m-%y')}.txt"
            )
            
            if not file_path:  # L'utente ha annullato
                return
            
            # Crea il contenuto del file
            content = []
            content.append(f"REPORT SCORTE IN ESAURIMENTO")
            content.append(f"Generato il: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}")
            content.append(f"Tipo: {'SOLO CRITICI' if export_type == 'critical' else 'CRITICI + ATTENZIONE'}")
            content.append("=" * 80)
            content.append("")
            
            # Intestazioni tabella
            content.append(f"{'CODICE':<15} {'DESCRIZIONE':<30} {'QUANTITÀ':<10} {'MINIMA':<10} {'FORNITORE':<20} {'STATO':<12} {'ORDINATO':<10}")
            content.append("-" * 110)
            
            # Dati
            for alert in filtered_alerts:
                # Estrai i valori in modo sicuro con valori di default
                codice = str(alert.get('codice', ''))
                descrizione = str(alert.get('descrizione', ''))
                quantita = str(alert.get('quantita', ''))
                minima = str(alert.get('minima', ''))
                fornitore = str(alert.get('fornitore', ''))
                stato = str(alert.get('stato', ''))
                ordinato = 'Sì'  # Tutti gli alert nel popup sono già ordinati
                
                content.append(
                    f"{codice:<15} "
                    f"{descrizione[:28]:<30} "
                    f"{quantita:<10} "
                    f"{minima:<10} "
                    f"{fornitore[:18]:<20} "
                    f"{stato:<12} "
                    f"{ordinato:<10}"
                )
            
            content.append("")
            content.append("=" * 80)
            content.append(f"Totale ricambi: {len(filtered_alerts)}")
            
            # Scrive il file
            with open(file_path, 'w', encoding='utf-8') as f:
                f.write('\n'.join(content))
            
            messagebox.showinfo("Esportazione completata", 
                              f"File salvato con successo:\n{file_path}", 
                              parent=self.window)
            
        except Exception as e:
            messagebox.showerror("Errore", 
                              f"Errore durante l'esportazione:\n{str(e)}", 
                              parent=self.window)

class TransactionDialog:
    """Finestra di dialogo per prelievo/carico ricambi"""
    def __init__(self, parent, part_id, transaction_type, excel_file="magazzino_ricambi.xlsx", movements_file="movimenti.xlsx"):
        self.parent = parent
        self.excel_file = excel_file
        self.movements_file = movements_file
        self.part_id = part_id
        self.transaction_type = transaction_type  # "withdraw" o "deposit"
        self.is_withdraw = transaction_type == "withdraw"
        
        # Carica i dati del ricambio
        df = pd.read_excel(self.excel_file, engine='openpyxl')
        self.part_data = df[df['ID'] == part_id].iloc[0]
        
        # Crea la finestra
        self.dialog = ctk.CTkToplevel(parent)
        self.dialog.title("Prelievo Ricambio" if self.is_withdraw else "Carico Ricambio")
        
        # Imposta la finestra per auto-dimensionarsi
        self.dialog.withdraw()  # Nascondi temporaneamente per calcolare le dimensioni
        
        # Frame principale
        main_frame = ctk.CTkFrame(self.dialog)
        main_frame.pack(fill="both", expand=True, padx=15, pady=15)
        
        # Titolo
        title = ctk.CTkLabel(main_frame, 
                           text="Prelievo Ricambio" if self.is_withdraw else "Carico Ricambio",
                           font=ctk.CTkFont(size=16, weight="bold"))
        title.pack(pady=8)
        
        # Info ricambio
        info_frame = ctk.CTkFrame(main_frame)
        info_frame.pack(fill="x", pady=8)
        
        ctk.CTkLabel(info_frame, text=f"Codice: {self.part_data['Codice Ricambio']}").pack(anchor="w", padx=10, pady=2)
        ctk.CTkLabel(info_frame, text=f"Descrizione: {self.part_data['Descrizione']}").pack(anchor="w", padx=10, pady=2)
        ctk.CTkLabel(info_frame, text=f"Quantità Attuale: {self.part_data['Quantità']}").pack(anchor="w", padx=10, pady=2)
        
        # Quantità da movimentare
        ctk.CTkLabel(main_frame, text="Quantità:").pack(anchor="w", pady=5)
        self.quantity_entry = ctk.CTkEntry(main_frame, width=200)
        self.quantity_entry.pack(fill="x", pady=5)
        self.quantity_entry.focus()
        
        # Note
        ctk.CTkLabel(main_frame, text="Note (opzionale):").pack(anchor="w", pady=5)
        self.note_text = ctk.CTkTextbox(main_frame, height=60)
        self.note_text.pack(fill="x", pady=5)
        
        # Pulsanti
        button_frame = ctk.CTkFrame(main_frame)
        button_frame.pack(fill="x", pady=8)
        
        confirm_btn = ctk.CTkButton(button_frame, text="Conferma", command=self.confirm_transaction,
                                   fg_color="red" if self.is_withdraw else "green")
        confirm_btn.pack(side="left", padx=5)
        
        cancel_btn = ctk.CTkButton(button_frame, text="Annulla", command=self.dialog.destroy)
        cancel_btn.pack(side="left", padx=5)
        
        # Forza l'aggiornamento del layout per calcolare dimensioni
        self.dialog.update_idletasks()
        
        # Calcola dimensioni necessarie
        required_width = main_frame.winfo_reqwidth() + 40  # Extra per bordi finestra
        required_height = main_frame.winfo_reqheight() + 40
        
        # Limita dimensioni massime allo schermo
        screen_width = self.dialog.winfo_screenwidth()
        screen_height = self.dialog.winfo_screenheight()
        
        max_width = int(screen_width * 0.6)
        max_height = int(screen_height * 0.6)
        
        # Applica dimensioni calcolate
        final_width = min(required_width, max_width)
        final_height = min(required_height, max_height)
        
        # Imposta dimensioni minime
        min_width = 400
        min_height = 300
        
        if final_width < min_width:
            final_width = min_width
        if final_height < min_height:
            final_height = min_height
        
        # Centra la finestra
        x = (screen_width - final_width) // 2
        y = (screen_height - final_height) // 2
        
        self.dialog.geometry(f"{final_width}x{final_height}+{x}+{y}")
        self.dialog.minsize(min_width, min_height)
        
        # Mostra la finestra
        self.dialog.deiconify()
        self.dialog.transient(parent)
        self.dialog.grab_set()
        
        # Bind per Enter
        self.dialog.bind('<Return>', lambda e: self.confirm_transaction())
    
    def confirm_transaction(self):
        """Conferma la transazione"""
        try:
            quantity_str = self.quantity_entry.get()
            if not quantity_str:
                messagebox.showwarning("Attenzione", "Inserisci la quantità")
                return
            
            quantity = int(quantity_str)
            if quantity <= 0:
                messagebox.showwarning("Attenzione", "La quantità deve essere maggiore di 0")
                return
            
            current_quantity = int(self.part_data['Quantità'])
            
            if self.is_withdraw:
                if quantity > current_quantity:
                    messagebox.showerror("Errore", f"Quantità non disponibile. Disponibili: {current_quantity}")
                    return
                new_quantity = current_quantity - quantity
                operation = "PRELIEVO"
            else:
                new_quantity = current_quantity + quantity
                operation = "CARICO"
            
            # Aggiorna il database
            df = pd.read_excel(self.excel_file, engine='openpyxl')
            mask = df['ID'] == self.part_id
            df.loc[mask, 'Quantità'] = new_quantity
            df.loc[mask, 'Data Ultimo Aggiornamento'] = datetime.now()
            
            # Aggiungi note se presenti
            note = self.note_text.get("1.0", "end-1c").strip()
            if note:
                current_note = str(df.loc[mask, 'Note'].iloc[0]) if pd.notna(df.loc[mask, 'Note'].iloc[0]) else ""
                new_note = f"{current_note}\n{operation} {quantity} pezzi ({datetime.now().strftime('%d/%m/%Y %H:%M')}): {note}"
                df.loc[mask, 'Note'] = new_note.strip()
            
            df.to_excel(self.excel_file, index=False, engine='openpyxl')
            
            # Salva movimento nel database movimenti.xlsx
            try:
                df_movements = pd.read_excel(self.movements_file, engine='openpyxl')
                
                # Calcola nuovo ID movimento
                if len(df_movements) > 0:
                    new_id = df_movements['ID'].max() + 1
                else:
                    new_id = 1
                
                # Crea nuovo record movimento
                new_movement = pd.DataFrame([{
                    'ID': new_id,
                    'Data': datetime.now(),
                    'Tipo': operation,
                    'Codice Ricambio': self.part_data['Codice Ricambio'],
                    'Descrizione': self.part_data['Descrizione'],
                    'Quantità': quantity if not self.is_withdraw else -quantity,
                    'Macchina': self.part_data.get('Macchina Compatibile', ''),
                    'Fornitore': self.part_data.get('Fornitore', ''),
                    'Note': note
                }])
                
                df_movements = pd.concat([df_movements, new_movement], ignore_index=True)
                df_movements.to_excel(self.movements_file, index=False, engine='openpyxl')
                print(f"[LOG] Movimento salvato: {operation} {quantity} pezzi - {self.part_data['Codice Ricambio']}")
                
            except Exception as e:
                print(f"[ERROR] Errore nel salvataggio movimento: {str(e)}")
            
            # Se è un carico (non prelievo), resetta lo stato "ordinato"
            if not self.is_withdraw:
                try:
                    # Resetta lo stato "ordinato" a False (non ordinato)
                    df.loc[mask, 'Ordinato'] = False
                    df.to_excel(self.excel_file, index=False, engine='openpyxl')
                    print(f"Reset stato ordinato per ricambio {self.part_id}")
                    # Aggiorna la tabella nella finestra principale
                    try:
                        if hasattr(self.parent, 'applica_filtri'):
                            self.parent.applica_filtri()
                    except Exception:
                        pass
                except Exception as e:
                    print(f"Errore nel reset stato ordinato: {str(e)}")
            
            # Logging dell'operazione
            operation_type = "Utilizzo Ricambio" if self.is_withdraw else "Carico Ricambio"
            action_desc = f"Prelievo di {quantity} pezzi" if self.is_withdraw else f"Carico di {quantity} pezzi"
            macchine_compatibili = self.part_data['Macchina Compatibile'] if pd.notna(self.part_data['Macchina Compatibile']) else "Nessuna"
            
            log_operazione(
                tipo_operazione=operation_type,
                modulo="Gestione Ricambi",
                macchina=macchine_compatibili,
                ricambio=self.part_data['Codice Ricambio'],
                quantita=str(quantity),
                descrizione=action_desc,
                note=f"Quantità ante: {current_quantity}, Quantità post: {new_quantity}. Note: {note if note else 'Nessuna'}"
            )
            
            # Messaggio di successo
            action_text = "prelevati" if self.is_withdraw else "caricati"
            messagebox.showinfo("Successo", f"{quantity} pezzi {action_text} con successo")
            
            self.dialog.destroy()
            
        except ValueError:
            messagebox.showerror("Errore", "Inserisci un numero valido")
        except Exception as e:
            messagebox.showerror("Errore", f"Errore nella transazione: {str(e)}")

if __name__ == "__main__":
    app = WarehouseManager()
    app.run()
