#!/usr/bin/env python3
"""
Script Ottimizzato per creare build in modalità ONEDIR dell'applicazione Gestione Magazzino Ricambi
Versione ottimizzata per avvio rapido
"""

import os
import sys
import shutil
import subprocess
from pathlib import Path
from datetime import datetime

def check_dependencies():
    """Verifica che tutte le dipendenze siano installate"""
    print("[CHECK] Verifica dipendenze...")
    
    required_packages = [
        'customtkinter',
        'pandas',
        'openpyxl',
        'psutil'
    ]
    
    missing_packages = []
    
    for package in required_packages:
        try:
            __import__(package)
            print(f"[OK] {package}")
        except ImportError:
            missing_packages.append(package)
            print(f"[ERROR] {package} - MANCANTE")
    
    if missing_packages:
        print(f"\n[ERROR] Pacchetti mancanti: {', '.join(missing_packages)}")
        print("Installa con: pip install " + " ".join(missing_packages))
        return False
    
    print("[OK] Tutte le dipendenze sono presenti")
    return True

def install_pyinstaller():
    """Installa PyInstaller se non presente"""
    try:
        import PyInstaller
        print("[OK] PyInstaller gia installato")
        return True
    except ImportError:
        print("[INSTALL] Installazione PyInstaller...")
        try:
            subprocess.check_call([sys.executable, "-m", "pip", "install", "pyinstaller"])
            print("[OK] PyInstaller installato con successo")
            return True
        except subprocess.CalledProcessError as e:
            print(f"[ERROR] Errore installazione PyInstaller: {e}")
            return False

def clean_build_dirs():
    """Pulisce le cartelle di build precedenti"""
    print("[CLEAN] Pulizia cartelle build precedenti...")
    
    dirs_to_clean = ['dist', 'build']
    for dir_name in dirs_to_clean:
        if os.path.exists(dir_name):
            shutil.rmtree(dir_name)
            print(f"[CLEAN] Pulita cartella {dir_name} esistente")

def build_executable_onedir():
    """Esegue la build in modalità ONEDIR con collect-all"""
    print("[BUILD] Inizio build ONEDIR con collect-all...")
    
    try:
        # Comando PyInstaller per modalità ONEDIR con collect-all
        cmd = [
            'pyinstaller',
            '--clean',
            '--noconfirm',
            '--onedir',
            '--distpath=dist_onedir',
            '--collect-all=numpy',
            '--collect-all=pandas',
            '--add-data=magazzino_ricambi.xlsx;.',
            '--add-data=macchine.xlsx;.',
            '--name=GestioneMagazzino',
            '--windowed',
            '--icon=icon.ico' if os.path.exists('icon.ico') else '',
            'main.py'
        ]
        
        # Rimuovi l'elemento vuoto se icon non esiste
        if '' in cmd:
            cmd.remove('')
        
        print(f"[BUILD] Esecuzione comando: {' '.join(cmd)}")
        result = subprocess.run(cmd, capture_output=True, text=True)
        
        if result.returncode == 0:
            print("[OK] Build ONEDIR completata con successo!")
            return True
        else:
            print(f"[ERROR] Errore durante la build:")
            print(result.stderr)
            return False
            
    except Exception as e:
        print(f"[ERROR] Errore durante la build: {e}")
        return False

def copy_additional_files():
    """Copia file aggiuntivi nella cartella di distribuzione"""
    print("[COPY] Copia file aggiuntivi...")
    
    # Usa dist_onedir se disponibile, altrimenti dist
    dist_path = "dist_onedir" if Path("dist_onedir").exists() else "dist"
    dist_dir = Path(f'{dist_path}/GestioneMagazzino')
    
    if not dist_dir.exists():
        print(f"[ERROR] Cartella di distribuzione non trovata: {dist_dir}")
        return False
    
    # Copia i file Excel dalla directory principale
    excel_files = [
        'magazzino_ricambi.xlsx',
        'macchine.xlsx'
    ]
    
    for file_name in excel_files:
        if os.path.exists(file_name):
            dest_path = dist_dir / file_name
            shutil.copy2(file_name, dest_path)
            print(f"[OK] Copiato: {file_name}")
        else:
            print(f"[WARNING] File non trovato: {file_name}")
    
    additional_files = [
        'README_TESTING.md',
        'requirements.txt',
        'auto_test_runner.py',
        'test_runner_integration.py',
        'run_tests.py',
        'machines_manager.py',
    ]
    
    for file_name in additional_files:
        if os.path.exists(file_name):
            dest_path = dist_dir / file_name
            shutil.copy2(file_name, dest_path)
            print(f"[OK] Copiato: {file_name}")
    
    # Crea README.txt per la distribuzione
    readme_content = f'''Gestione Magazzino Ricambi - Versione ONEDIR Ottimizzata
============================================================

AVVIO RAPIDO:
- Fare doppio click su GestioneMagazzino.exe
- Nessuna installazione richiesta

CONTENUTO CARTALLA:
- GestioneMagazzino.exe (eseguibile principale)
- Librerie e dipendenze necessarie
- File di configurazione Excel
- File di supporto e documentazione

REQUISITI:
- Windows 10 o superiore
- Nessuna dipendenza esterna richiesta

BUILD INFO:
- Modalità: ONEDIR (avvio rapido)
- Ottimizzazione: Livello 2
- Data build: {datetime.now().strftime('%d/%m/%Y %H:%M')}

Per assistenza, consultare i file README inclusi.
'''
    
    with open(dist_dir / 'README.txt', 'w', encoding='utf-8') as f:
        f.write(readme_content)
    
    print("[OK] README.txt creato nella cartella di distribuzione")
    return True

def show_build_summary():
    """Mostra il riepilogo della build"""
    # Usa dist_onedir se disponibile, altrimenti dist
    dist_path = "dist_onedir" if Path("dist_onedir").exists() else "dist"
    dist_dir = Path(f'{dist_path}/GestioneMagazzino')
    
    if dist_dir.exists():
        print("\n" + "="*60)
        print("RIEPILOGO BUILD ONEDIR")
        print("="*60)
        
        # Calcola dimensione totale
        total_size = sum(f.stat().st_size for f in dist_dir.rglob('*') if f.is_file())
        size_mb = total_size / (1024 * 1024)
        
        print(f"Cartella: {dist_dir.absolute()}")
        print(f"Dimensione totale: {size_mb:.1f} MB")
        print(f"Modalità: ONEDIR (avvio rapido)")
        print(f"Data: {datetime.now().strftime('%d/%m/%Y %H:%M')}")
        
        # Conta i file principali
        exe_files = list(dist_dir.glob('*.exe'))
        dll_files = list(dist_dir.glob('*.dll'))
        pyd_files = list(dist_dir.glob('*.pyd'))
        
        print(f"\nContenuto:")
        print(f"   • Eseguibili: {len(exe_files)}")
        print(f"   • Librerie DLL: {len(dll_files)}")
        print(f"   • Moduli PYD: {len(pyd_files)}")
        
        if exe_files:
            for exe in exe_files:
                print(f"   • {exe.name}")
        
        print("\nBuild completata con successo!")
        print("AVVIO: Fare doppio click su GestioneMagazzino.exe")
        print("="*60)
        
        return True
    else:
        print("[ERROR] Cartella di distribuzione non trovata")
        return False

def main():
    """Funzione principale"""
    print("[BUILD] Build Eseguibile Standalone ONEDIR - Gestione Magazzino Ricambi")
    print("="*70)
    
    # Verifica dipendenze
    if not check_dependencies():
        return False
    
    # Installa PyInstaller se necessario
    if not install_pyinstaller():
        return False
    
    # Pulisce cartelle precedenti (esclusa dist se in uso)
    try:
        clean_build_dirs()
    except PermissionError:
        print("[WARN] Cartella dist in uso, uso cartella alternativa...")
        if os.path.exists("dist_onedir"):
            shutil.rmtree("dist_onedir")
    
    # Esegue la build con collect-all
    if not build_executable_onedir():
        return False
    
    # Copia file aggiuntivi
    if not copy_additional_files():
        return False
    
    # Mostra riepilogo
    show_build_summary()
    
    return True

if __name__ == "__main__":
    success = main()
    sys.exit(0 if success else 1)
