import pandas as pd
import os
from datetime import datetime

def init_fornitori_file():
    """Crea il file fornitori.xlsx con struttura vuota"""
    print("CREO FILE FORNITORI")
    try:
        # Crea DataFrame vuoto con le colonne corrette
        df = pd.DataFrame(columns=["id", "nome", "note"])
        
        # Salva il file
        df.to_excel("fornitori.xlsx", index=False, engine="openpyxl")
        print("File fornitori.xlsx creato con successo")
        return True
    except Exception as e:
        print(f"Errore creazione file fornitori: {e}")
        return False

def load_fornitori():
    """Carica i dati dal file fornitori.xlsx in modo sicuro"""
    print("CARICO FILE FORNITORI")
    try:
        if os.path.exists("fornitori.xlsx"):
            df = pd.read_excel("fornitori.xlsx", engine="openpyxl")
            print("File fornitori.xlsx caricato con successo")
            return df
        else:
            print("File fornitori.xlsx non esistente, lo creo...")
            init_fornitori_file()
            return pd.DataFrame(columns=["id", "nome", "note"])
    except Exception as e:
        print(f"ERRORE LETTURA → RICREO FILE: {e}")
        # Elimina file corrotto e ricrealo
        if os.path.exists("fornitori.xlsx"):
            os.remove("fornitori.xlsx")
        init_fornitori_file()
        return pd.DataFrame(columns=["id", "nome", "note"])

def save_fornitori(df):
    """Salva i dati nel file fornitori.xlsx in modo sicuro"""
    try:
        df.to_excel("fornitori.xlsx", index=False, engine="openpyxl")
        print("File fornitori.xlsx salvato con successo")
        return True
    except Exception as e:
        print(f"Errore salvataggio file fornitori: {e}")
        return False
