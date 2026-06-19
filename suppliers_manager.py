import tkinter as tk
from tkinter import ttk, messagebox
import pandas as pd
import os
from datetime import datetime
import customtkinter as ctk

# Import funzioni di gestione dati
from fornitori_data import load_fornitori, save_fornitori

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

class SuppliersManager:
    """Finestra per la gestione dei fornitori"""
    def __init__(self, parent, suppliers_file="fornitori.xlsx"):
        self.suppliers_file = suppliers_file
        
        # Crea la finestra
        self.window = ctk.CTkToplevel(parent)
        self.window.title("Gestione Fornitori")
        
        # Imposta z-index alto per apparire sopra tutto
        self.window.attributes('-topmost', True)
        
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
        
        # Centra la finestra
        x = (screen_width - window_width) // 2
        y = (screen_height - window_height) // 2
        
        self.window.geometry(f"{window_width}x{window_height}+{x}+{y}")
        self.window.minsize(min_width, min_height)
        self.window.maxsize(max_width, max_height)
        
        # Frame principale
        main_frame = ctk.CTkFrame(self.window)
        main_frame.pack(fill="both", expand=True, padx=10, pady=10)
        
        # Frame pulsanti
        button_frame = ctk.CTkFrame(main_frame)
        button_frame.pack(fill="x", pady=(0, 10))
        
        # Pulsanti (identici al popup macchine)
        add_btn = ctk.CTkButton(button_frame, text="Aggiungi Fornitore", command=self.add_supplier,
                                font=ctk.CTkFont(size=9, weight="bold"), height=26)
        add_btn.pack(side="left", padx=4, pady=4)
        
        edit_btn = ctk.CTkButton(button_frame, text="Modifica", command=self.edit_selected_supplier,
                                font=ctk.CTkFont(size=9, weight="bold"), height=26, fg_color="blue", hover_color="darkblue")
        edit_btn.pack(side="left", padx=4, pady=4)
        
        delete_btn = ctk.CTkButton(button_frame, text="Elimina", command=self.delete_selected_supplier,
                                font=ctk.CTkFont(size=9, weight="bold"), height=26, fg_color="red", hover_color="darkred")
        delete_btn.pack(side="left", padx=4, pady=4)
        
        # Frame tabella
        table_frame = ctk.CTkFrame(main_frame)
        table_frame.pack(fill="both", expand=True, pady=(0, 10))
        
        # Treeview per i dati
        self.tree = ttk.Treeview(table_frame, show="headings", height=20)
        
        # Colonne
        columns = ['id', 'nome', 'note']
        self.tree["columns"] = columns
        
        # Configura le colonne
        self.tree.column('id', width=50)
        self.tree.column('nome', width=200)
        self.tree.column('note', width=300)
        
        # Intestazioni
        for col in columns:
            self.tree.heading(col, text=col.capitalize(), anchor='center')
            self.tree.column(col, anchor='center')
        
        # Scrollbar
        scrollbar = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        scrollbar.configure(command=self.tree.yview)
        
        # Layout
        self.tree.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        # Menu contestuale
        self.tree.bind("<Button-3>", self.show_context_menu)
        
        # Bind per doppio click
        self.tree.bind("<Double-1>", self.edit_supplier)
        
        # Carica i dati
        self.load_data()
        
        # Forza l'aggiornamento del layout
        self.window.update_idletasks()
    
    def load_data(self):
        """Carica i dati dal file Excel usando la funzione dedicata"""
        try:
            df = load_fornitori()
            
            # Pulisci la tabella
            for item in self.tree.get_children():
                self.tree.delete(item)
            
            # Aggiungi i dati alla tabella
            for index, row in df.iterrows():
                values = [
                    row['id'], row['nome'], row.get('note', '')
                ]
                self.tree.insert("", "end", values=values)
                
        except Exception as e:
            messagebox.showerror("Errore", f"Errore nel caricamento dati: {str(e)}")
    
    def edit_selected_supplier(self):
        """Modifica il fornitore selezionato"""
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("Attenzione", "Seleziona un fornitore da modificare", parent=self.window)
            return
        
        item = self.tree.item(selected[0])
        supplier_id = item['values'][0]
        self.open_supplier_dialog(supplier_id)
    
    def delete_selected_supplier(self):
        """Elimina il fornitore selezionato"""
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("Attenzione", "Seleziona un fornitore da eliminare", parent=self.window)
            return
        
        item = self.tree.item(selected[0])
        supplier_id = item['values'][0]
        supplier_name = item['values'][1]  # Nome fornitore
        
        if messagebox.askyesno("Conferma", "Sei sicuro di voler eliminare questo fornitore?", parent=self.window):
            try:
                # Carica, modifica e salva usando le funzioni dedicate
                df = load_fornitori()
                df = df[df['id'] != supplier_id]
                save_fornitori(df)
                
                # Logging dell'operazione
                log_operazione(
                    tipo_operazione="Eliminazione Fornitore",
                    modulo="Gestione Fornitori",
                    macchina=supplier_name,
                    descrizione=f"Eliminato fornitore: {supplier_name}",
                    note=f"ID eliminato: {supplier_id}"
                )
                
                self.load_data()
                messagebox.showinfo("Successo", "Fornitore eliminato con successo", parent=self.window)
                
            except Exception as e:
                messagebox.showerror("Errore", f"Errore nell'eliminazione: {str(e)}", parent=self.window)
    
    def add_supplier(self):
        """Apre la finestra per aggiungere un nuovo fornitore"""
        self.open_supplier_dialog()
    
    def edit_supplier(self, event):
        """Apre la finestra per modificare un fornitore esistente"""
        selected = self.tree.selection()
        if not selected:
            return
        
        item = self.tree.item(selected[0])
        supplier_id = item['values'][0]
        self.open_supplier_dialog(supplier_id)
    
    def delete_supplier(self):
        """Elimina un fornitore"""
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("Attenzione", "Seleziona un fornitore da eliminare", parent=self.window)
            return
        
        if messagebox.askyesno("Conferma", "Sei sicuro di voler eliminare questo fornitore?", parent=self.window):
            try:
                item = self.tree.item(selected[0])
                supplier_id = item['values'][0]
                supplier_name = item['values'][1]  # Nome fornitore
                
                # Carica, modifica e salva usando le funzioni dedicate
                df = load_fornitori()
                df = df[df['id'] != supplier_id]
                save_fornitori(df)
                
                # Logging dell'operazione
                log_operazione(
                    tipo_operazione="Eliminazione Fornitore",
                    modulo="Gestione Fornitori",
                    macchina=supplier_name,
                    descrizione=f"Eliminato fornitore: {supplier_name}",
                    note=f"ID eliminato: {supplier_id}"
                )
                
                self.load_data()
                messagebox.showinfo("Successo", "Fornitore eliminato con successo", parent=self.window)
                
            except Exception as e:
                messagebox.showerror("Errore", f"Errore nell'eliminazione: {str(e)}", parent=self.window)
    
    def show_context_menu(self, event):
        """Mostra il menu contestuale"""
        selected = self.tree.selection()
        if selected:
            context_menu = tk.Menu(self.window, tearoff=0)
            context_menu.add_command(label="✏️ Modifica", command=self.edit_supplier)
            context_menu.add_command(label="🗑️ Elimina", command=self.delete_supplier)
            context_menu.post(event.x_root, event.y_root)
    
    def open_supplier_dialog(self, supplier_id=None):
        """Apre la finestra di dialogo per aggiungere/modificare un fornitore"""
        dialog = SupplierDialog(self.window, supplier_id, self.suppliers_file)
        self.window.wait_window(dialog.dialog)
        self.load_data()

class SupplierDialog:
    """Finestra di dialogo per aggiungere/modificare fornitori"""
    def __init__(self, parent, supplier_id=None, suppliers_file="fornitori.xlsx"):
        self.supplier_id = supplier_id
        self.suppliers_file = suppliers_file
        self.is_edit = supplier_id is not None
        
        # Crea la finestra
        self.dialog = ctk.CTkToplevel(parent)
        self.dialog.title("Modifica Fornitore" if self.is_edit else "Nuovo Fornitore")
        
        # Imposta la finestra per auto-dimensionarsi
        self.dialog.withdraw()  # Nascondi temporaneamente per calcolare le dimensioni
        
        # Frame principale
        main_frame = ctk.CTkFrame(self.dialog)
        main_frame.pack(fill="both", expand=True, padx=6, pady=6)
        
        # Titolo
        title = ctk.CTkLabel(main_frame, 
                           text="Modifica Fornitore" if self.is_edit else "Nuovo Fornitore",
                           font=ctk.CTkFont(size=14, weight="bold"))
        title.pack(pady=(8, 12))
        
        # Campi del form
        self.create_form_fields(main_frame)
        
        # Pulsanti
        button_frame = ctk.CTkFrame(main_frame)
        button_frame.pack(fill="x", pady=(8, 4))
        
        save_btn = ctk.CTkButton(button_frame, text="Salva", command=self.save_supplier)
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
        min_width = 380
        min_height = 220
        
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
            self.load_supplier_data()
    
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
        """Crea i campi del form con layout compatto"""
        # Nome fornitore
        ctk.CTkLabel(parent, text="Nome Fornitore:").pack(anchor="w", pady=(4, 2))
        self.nome_entry = ctk.CTkEntry(parent, width=250)
        self.nome_entry.pack(fill="x", pady=(0, 8))
        
        # Note
        ctk.CTkLabel(parent, text="Note:").pack(anchor="w", pady=(4, 2))
        self.note_text = ctk.CTkTextbox(parent, height=60)
        self.note_text.pack(fill="x", pady=(0, 4))
    
    def load_supplier_data(self):
        """Carica i dati del fornitore da modificare"""
        try:
            df = load_fornitori()
            supplier = df[df['id'] == self.supplier_id].iloc[0]
            
            self.nome_entry.insert(0, supplier['nome'])
            self.note_text.insert("1.0", supplier.get('note', ''))
            
        except Exception as e:
            messagebox.showerror("Errore", f"Errore nel caricamento dati: {str(e)}", parent=self.dialog)
    
    def save_supplier(self):
        """Salva il fornitore"""
        try:
            # Validazione
            if not self.nome_entry.get():
                messagebox.showwarning("Attenzione", "Inserisci il nome del fornitore", parent=self.dialog)
                return
            
            # Carica il database usando la funzione dedicata
            df = load_fornitori()
            
            # Dati del fornitore
            supplier_data = {
                'nome': self.nome_entry.get(),
                'note': self.note_text.get("1.0", "end-1c")
            }
            
            if self.is_edit:
                # Modifica esistente
                mask = df['id'] == self.supplier_id
                df.loc[mask, list(supplier_data.keys())] = list(supplier_data.values())
            else:
                # Nuovo fornitore
                new_id = df['id'].max() + 1 if len(df) > 0 else 1
                supplier_data['id'] = new_id
                df = pd.concat([df, pd.DataFrame([supplier_data])], ignore_index=True)
            
            # Salva usando la funzione dedicata
            save_fornitori(df)
            
            # Logging dell'operazione
            if self.is_edit:
                log_operazione(
                    tipo_operazione="Modifica Fornitore",
                    modulo="Gestione Fornitori",
                    macchina=supplier_data['nome'],
                    descrizione=f"Modificato fornitore: {supplier_data['nome']}",
                    note=f"ID modificato: {self.supplier_id}"
                )
            else:
                log_operazione(
                    tipo_operazione="Aggiunta Fornitore",
                    modulo="Gestione Fornitori",
                    macchina=supplier_data['nome'],
                    descrizione=f"Nuovo fornitore: {supplier_data['nome']}",
                    note=f"ID nuovo: {supplier_data['id']}"
                )
            
            messagebox.showinfo("Successo", "Fornitore salvato con successo", parent=self.dialog)
            self.dialog.destroy()
            
        except Exception as e:
            messagebox.showerror("Errore", f"Errore nel salvataggio: {str(e)}", parent=self.dialog)
