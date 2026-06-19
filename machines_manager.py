import tkinter as tk
from tkinter import messagebox
import pandas as pd
import os
from datetime import datetime
import customtkinter as ctk

# Import funzione di logging dal main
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
        LOG_FILE = "log_operazioni.xlsx"
        if os.path.exists(LOG_FILE):
            df = pd.read_excel(LOG_FILE, engine='openpyxl')
            df = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)
        else:
            df = pd.DataFrame([new_row])
        
        # Salva il file aggiornato
        df.to_excel(LOG_FILE, index=False, engine='openpyxl')
        print(f"[LOG] Registrato: {tipo_operazione} - {macchina}")
        
    except Exception as e:
        print(f"[ERROR] Errore logging operazione: {e}")

class MachinesManager:
    """Finestra per la gestione delle macchine"""
    def __init__(self, parent, machines_file="macchine.xlsx"):
        self.machines_file = machines_file
        
        # Crea la finestra
        self.window = ctk.CTkToplevel(parent)
        self.window.title("Gestione Macchine")
        
        # Ottieni dimensioni schermo e imposta finestra
        screen_width = self.window.winfo_screenwidth()
        screen_height = self.window.winfo_screenheight()
        
        # Calcola dimensioni finestra (80% larghezza, 75% altezza)
        window_width = int(screen_width * 0.8)
        window_height = int(screen_height * 0.75)
        
        # Imposta dimensioni minime e massime
        min_width = 900
        min_height = 500
        max_width = int(screen_width * 0.85)
        max_height = int(screen_height * 0.8)
        
        # Applica le dimensioni
        self.window.geometry(f"{window_width}x{window_height}")
        self.window.minsize(min_width, min_height)
        self.window.maxsize(max_width, max_height)
        
        # Forza la finestra a non essere minimizzata e a essere visibile
        self.window.deiconify()
        self.window.state('normal')
        self.window.lift()
        self.window.focus_force()
        
        # Centra la finestra
        self.window.update_idletasks()
        x = (screen_width - window_width) // 2
        y = (screen_height - window_height) // 2
        self.window.geometry(f"{window_width}x{window_height}+{x}+{y}")
        
        # Assicura che la finestra rimanga visibile e in primo piano
        self.window.after(100, lambda: self.window.lift())
        self.window.after(200, lambda: self.window.focus_force())
        
        # Frame principale
        main_frame = ctk.CTkFrame(self.window)
        main_frame.pack(fill="both", expand=True, padx=8, pady=8)
        
        # Titolo
        title_label = ctk.CTkLabel(main_frame, text="Gestione Macchine", 
                                  font=ctk.CTkFont(size=18, weight="bold"))
        title_label.pack(pady=8)
        
        # Frame per i pulsanti
        button_frame = ctk.CTkFrame(main_frame)
        button_frame.pack(fill="x", padx=8, pady=6)
        
        # Pulsanti
        add_btn = ctk.CTkButton(button_frame, text="Aggiungi Macchina", command=self.add_machine,
                                font=ctk.CTkFont(size=9, weight="bold"), height=26)
        add_btn.pack(side="left", padx=4, pady=4)
        
        edit_btn = ctk.CTkButton(button_frame, text="Modifica", command=self.edit_machine,
                                font=ctk.CTkFont(size=9, weight="bold"), height=26, fg_color="blue", hover_color="darkblue")
        edit_btn.pack(side="left", padx=4, pady=4)
        
        delete_btn = ctk.CTkButton(button_frame, text="Elimina", command=self.delete_machine,
                                font=ctk.CTkFont(size=9, weight="bold"), height=26, fg_color="red", hover_color="darkred")
        delete_btn.pack(side="left", padx=4, pady=4)
        
        # Frame per la tabella
        table_frame = ctk.CTkFrame(main_frame)
        table_frame.pack(fill="both", expand=True, padx=8, pady=6)
        
        # Treeview per i dati
        from tkinter import ttk
        self.tree = ttk.Treeview(table_frame, show="headings", height=30)
        
        # Colonne
        columns = ['ID', 'Nome Macchina', 'Modello', 'Codice', 'Note']
        self.tree["columns"] = columns
        
        # Configura le colonne
        for col in columns:
            self.tree.heading(col, text=col)
            if col == 'Note':
                self.tree.column(col, width=280)
            elif col == 'Nome Macchina':
                self.tree.column(col, width=140)
            else:
                self.tree.column(col, width=100)
        
        self.tree.pack(fill="both", expand=True)
        
        # Bind per doppio click
        self.tree.bind("<Double-1>", lambda e: self.edit_machine())
        
        # Carica i dati
        self.load_data()
    
    def load_data(self):
        """Carica i dati dal file Excel"""
        try:
            if os.path.exists(self.machines_file):
                df = pd.read_excel(self.machines_file, engine='openpyxl')
            else:
                df = pd.DataFrame(columns=['ID', 'Nome Macchina', 'Modello', 'Codice', 'Note'])
            
            # Pulisci la tabella
            for item in self.tree.get_children():
                self.tree.delete(item)
            
            # Aggiungi i dati alla tabella
            for index, row in df.iterrows():
                values = [
                    row['ID'], row['Nome Macchina'], row['Modello'],
                    row['Codice'], row.get('Note', '')
                ]
                self.tree.insert("", "end", values=values)
                
        except Exception as e:
            messagebox.showerror("Errore", f"Errore nel caricamento dati: {str(e)}")
    
    def add_machine(self):
        """Apre la finestra per aggiungere una nuova macchina"""
        self.open_machine_dialog()
    
    def edit_machine(self):
        """Apre la finestra per modificare una macchina esistente"""
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("Attenzione", "Seleziona una macchina da modificare")
            return
        
        item = self.tree.item(selected[0])
        machine_id = item['values'][0]
        self.open_machine_dialog(machine_id)
    
    def delete_machine(self):
        """Elimina una macchina"""
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("Attenzione", "Seleziona una macchina da eliminare", parent=self.window)
            return
        
        if messagebox.askyesno("Conferma", "Sei sicuro di voler eliminare questa macchina?", parent=self.window):
            try:
                item = self.tree.item(selected[0])
                machine_id = item['values'][0]
                machine_nome = item['values'][1]  # Nome macchina
                machine_modello = item['values'][2]  # Modello
                
                if os.path.exists(self.machines_file):
                    df = pd.read_excel(self.machines_file, engine='openpyxl')
                    df = df[df['ID'] != machine_id]
                    df.to_excel(self.machines_file, index=False, engine='openpyxl')
                
                # Logging dell'operazione
                log_operazione(
                    tipo_operazione="Eliminazione Macchina",
                    modulo="Gestione Macchine",
                    macchina=machine_nome,
                    descrizione=f"Eliminata macchina: {machine_modello}",
                    note=f"ID eliminato: {machine_id}"
                )
                
                self.load_data()
                messagebox.showinfo("Successo", "Macchina eliminata con successo", parent=self.window)
                
            except Exception as e:
                messagebox.showerror("Errore", f"Errore nell'eliminazione: {str(e)}", parent=self.window)
    
    def open_machine_dialog(self, machine_id=None):
        """Apre la finestra di dialogo per aggiungere/modificare una macchina"""
        dialog = MachineDialog(self.window, machine_id, self.machines_file)
        # Rimuovi wait_window per non bloccare la finestra principale
        # self.window.wait_window(dialog.dialog)  # Commentato per non chiudere la finestra
        # self.load_data()  # Commentato per non ricaricare subito i dati
        
        # Aggiungi riferimento alla finestra padre per il refresh
        dialog.parent_manager = self

class MachineDialog:
    """Finestra di dialogo per aggiungere/modificare macchine"""
    def __init__(self, parent, machine_id=None, machines_file="macchine.xlsx"):
        self.machines_file = machines_file
        self.machine_id = machine_id
        self.is_edit = machine_id is not None
        
        # Crea la finestra
        self.dialog = ctk.CTkToplevel(parent)
        self.dialog.title("Modifica Macchina" if self.is_edit else "Aggiungi Macchina")
        
        # Imposta la finestra per auto-dimensionarsi
        self.dialog.withdraw()  # Nascondi temporaneamente per calcolare le dimensioni
        
        # Frame principale
        main_frame = ctk.CTkFrame(self.dialog)
        main_frame.pack(fill="both", expand=True, padx=12, pady=12)
        
        # Titolo
        title = ctk.CTkLabel(main_frame, 
                           text="Modifica Macchina" if self.is_edit else "Nuova Macchina",
                           font=ctk.CTkFont(size=14, weight="bold"))
        title.pack(pady=8)
        
        # Campi del form
        self.create_form_fields(main_frame)
        
        # Pulsanti
        button_frame = ctk.CTkFrame(main_frame)
        button_frame.pack(fill="x", pady=8)
        
        save_btn = ctk.CTkButton(button_frame, text="Salva", command=self.save_machine)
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
        
        max_width = int(screen_width * 0.6)
        max_height = int(screen_height * 0.6)
        
        # Applica dimensioni calcolate
        final_width = min(required_width, max_width)
        final_height = min(required_height, max_height)
        
        # Imposta dimensioni minime
        min_width = 600
        min_height = 350
        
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
        self.dialog.state('normal')
        self.dialog.lift()
        self.dialog.focus_force()
        self.dialog.transient(parent)
        self.dialog.grab_set()
        
        # Assicura che il dialogo rimanga visibile
        self.dialog.after(100, lambda: self.dialog.lift())
        self.dialog.after(200, lambda: self.dialog.focus_force())
        
        # Aggiungi callback per ricaricare dati quando il dialogo si chiude
        self.dialog.bind("<Destroy>", lambda e: self.refresh_parent_data())
        
        # Carica i dati se in modalità modifica
        if self.is_edit:
            self.load_machine_data()
    
    def refresh_parent_data(self):
        """Ricarica i dati nella finestra padre quando il dialogo si chiude"""
        try:
            # Usa il riferimento alla finestra padre se disponibile
            if hasattr(self, 'parent_manager') and self.parent_manager:
                self.parent_manager.load_data()
            else:
                # Fallback: trova la finestra padre e ricarica i dati
                parent = self.dialog.master
                if hasattr(parent, 'load_data'):
                    parent.load_data()
        except:
            pass
    
    def create_form_fields(self, parent):
        """Crea i campi del form con layout orizzontale"""
        # Frame principale per layout a colonne
        columns_frame = ctk.CTkFrame(parent)
        columns_frame.pack(fill="both", expand=True, pady=4)
        
        # Colonna sinistra
        left_column = ctk.CTkFrame(columns_frame)
        left_column.pack(side="left", fill="both", expand=True, padx=(0, 8))
        
        # Colonna destra
        right_column = ctk.CTkFrame(columns_frame)
        right_column.pack(side="left", fill="both", expand=True, padx=(8, 0))
        
        # CAMPI SINISTRA
        # Nome macchina
        ctk.CTkLabel(left_column, text="Nome Macchina:").pack(anchor="w", pady=2)
        self.nome_entry = ctk.CTkEntry(left_column, width=200)
        self.nome_entry.pack(fill="x", pady=2)
        
        # Modello
        ctk.CTkLabel(left_column, text="Modello:").pack(anchor="w", pady=2)
        self.modello_entry = ctk.CTkEntry(left_column, width=200)
        self.modello_entry.pack(fill="x", pady=2)
        
        # CAMPI DESTRA
        # Codice
        ctk.CTkLabel(right_column, text="Codice:").pack(anchor="w", pady=2)
        self.codice_entry = ctk.CTkEntry(right_column, width=200)
        self.codice_entry.pack(fill="x", pady=2)
        
        # Note (span su larghezza completa)
        ctk.CTkLabel(parent, text="Note:", 
                    font=ctk.CTkFont(size=11, weight="bold")).pack(anchor="w", pady=(8, 4))
        self.note_text = ctk.CTkTextbox(parent, height=60)
        self.note_text.pack(fill="x", pady=4)
    
    def load_machine_data(self):
        """Carica i dati della macchina da modificare"""
        try:
            if os.path.exists(self.machines_file):
                df = pd.read_excel(self.machines_file, engine='openpyxl')
                machine = df[df['ID'] == self.machine_id].iloc[0]
                
                self.nome_entry.insert(0, machine['Nome Macchina'])
                self.modello_entry.insert(0, machine['Modello'])
                self.codice_entry.insert(0, machine['Codice'])
                self.note_text.insert("1.0", machine.get('Note', ''))
                
        except Exception as e:
            messagebox.showerror("Errore", f"Errore nel caricamento dati: {str(e)}", parent=self.dialog)
    
    def save_machine(self):
        """Salva la macchina"""
        try:
            # Validazione
            if not self.nome_entry.get():
                messagebox.showwarning("Attenzione", "Inserisci il nome della macchina", parent=self.dialog)
                return
            
            # Carica il database
            if os.path.exists(self.machines_file):
                df = pd.read_excel(self.machines_file, engine='openpyxl')
            else:
                df = pd.DataFrame(columns=['ID', 'Nome Macchina', 'Modello', 'Codice', 'Note'])
            
            # Dati della macchina
            machine_data = {
                'Nome Macchina': self.nome_entry.get(),
                'Modello': self.modello_entry.get(),
                'Codice': self.codice_entry.get(),
                'Note': self.note_text.get("1.0", "end-1c")
            }
            
            if self.is_edit:
                # Modifica esistente
                mask = df['ID'] == self.machine_id
                df.loc[mask, list(machine_data.keys())] = list(machine_data.values())
            else:
                # Nuova macchina
                new_id = df['ID'].max() + 1 if len(df) > 0 else 1
                machine_data['ID'] = new_id
                df = pd.concat([df, pd.DataFrame([machine_data])], ignore_index=True)
            
            # Salva
            df.to_excel(self.machines_file, index=False, engine='openpyxl')
            
            # Logging dell'operazione
            if self.is_edit:
                log_operazione(
                    tipo_operazione="Modifica Macchina",
                    modulo="Gestione Macchine",
                    macchina=machine_data['Nome Macchina'],
                    descrizione=f"Modificata macchina: {machine_data['Modello']} ({machine_data['Codice']})",
                    note=f"ID modificato: {self.machine_id}"
                )
            else:
                log_operazione(
                    tipo_operazione="Aggiunta Macchina",
                    modulo="Gestione Macchine",
                    macchina=machine_data['Nome Macchina'],
                    descrizione=f"Nuova macchina: {machine_data['Modello']} ({machine_data['Codice']})",
                    note=f"ID nuovo: {machine_data['ID']}"
                )
            
            messagebox.showinfo("Successo", "Macchina salvata con successo", parent=self.dialog)
            self.dialog.destroy()
            
        except Exception as e:
            messagebox.showerror("Errore", f"Errore nel salvataggio: {str(e)}", parent=self.dialog)
