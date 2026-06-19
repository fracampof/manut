#!/usr/bin/env python3
"""
Script per creare build standalone eseguibile Windows dell'applicazione Gestione Magazzino Ricambi
Versione corretta senza errori di encoding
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
        'psutil'  # Per il test system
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

def create_spec_file():
    """Crea il file spec per PyInstaller"""
    spec_content = '''# -*- mode: python ; coding: utf-8 -*-

block_cipher = None

a = Analysis(
    ['main.py'],
    pathex=[],
    binaries=[],
    datas=[
        ('magazzino_ricambi.xlsx', '.'),
        ('macchine.xlsx', '.'),
    ],
    hiddenimports=[
        'customtkinter',
        'pandas',
        'openpyxl',
        'tkinter',
        'tkinter.ttk',
        'tkinter.messagebox',
        'tkinter.filedialog',
        'threading',
        'queue',
        'datetime',
        'os',
        'sys',
        'pathlib',
        'psutil',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.zipfiles,
    a.datas,
    [],
    name='GestioneMagazzino',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon='icon.ico' if os.path.exists('icon.ico') else None,
)
'''
    
    with open('GestioneMagazzino.spec', 'w', encoding='utf-8') as f:
        f.write(spec_content)
    
    print("[OK] File spec creato: GestioneMagazzino.spec")

def build_executable():
    """Esegue la build dell'eseguibile"""
    print("[BUILD] Inizio build eseguibile...")
    
    try:
        # Comando PyInstaller
        cmd = [
            'pyinstaller',
            '--clean',
            '--noconfirm',
            'GestioneMagazzino.spec'
        ]
        
        result = subprocess.run(cmd, capture_output=True, text=True)
        
        if result.returncode == 0:
            print("[OK] Build completata con successo!")
            return True
        else:
            print("[ERROR] Errore durante la build:")
            print(result.stdout)
            print(result.stderr)
            return False
            
    except Exception as e:
        print(f"[ERROR] Errore esecuzione build: {e}")
        return False

def create_icon():
    """Crea un'icona base se non esiste"""
    if not os.path.exists('icon.ico'):
        print("[ICON] Creazione icona base...")
        try:
            # Crea un'icona semplice usando PIL se disponibile
            try:
                from PIL import Image, ImageDraw
                import numpy as np
                
                # Crea icona 32x32 pixel
                img = Image.new('RGBA', (32, 32), (0, 120, 215, 255))
                draw = ImageDraw.Draw(img)
                
                # Disegna una "M" per Magazzino
                draw.text((8, 8), "M", fill=(255, 255, 255, 255))
                
                img.save('icon.ico')
                print("[OK] Icona creata: icon.ico")
            except ImportError:
                print("[WARN] PIL non disponibile, creo icona vuota")
                # Crea file icona vuoto
                with open('icon.ico', 'wb') as f:
                    f.write(b'')
                print("[OK] File icona vuoto creato: icon.ico")
        except Exception as e:
            print(f"[WARN] Errore creazione icona: {e}")
            print("[INFO] L'eseguibile funzionera comunque senza icona")

def prepare_distribution():
    """Prepara la cartella di distribuzione"""
    print("[PREP] Preparazione distribuzione...")
    
    dist_dir = Path("dist")
    if dist_dir.exists():
        shutil.rmtree(dist_dir)
        print("[CLEAN] Pulita cartella dist esistente")
    
    build_dir = Path("build")
    if build_dir.exists():
        shutil.rmtree(build_dir)
        print("[CLEAN] Pulita cartella build esistente")
    
    return True

def copy_additional_files():
    """Copia file aggiuntivi nella distribuzione"""
    print("[COPY] Copia file aggiuntivi...")
    
    dist_path = Path("dist/GestioneMagazzino")
    
    # Crea cartella se non esiste
    dist_path.mkdir(parents=True, exist_ok=True)
    
    # File da copiare
    files_to_copy = [
        'README_TESTING.md',
        'requirements.txt',
        'auto_test_runner.py',
        'test_runner_integration.py',
        'run_tests.py'
    ]
    
    for file_name in files_to_copy:
        src = Path(file_name)
        if src.exists():
            dst = dist_path / file_name
            shutil.copy2(src, dst)
            print(f"[OK] Copiato: {file_name}")
        else:
            print(f"[WARN] File non trovato: {file_name}")
    
    # Copia anche l'intero modulo machines_manager
    machines_src = Path("machines_manager.py")
    if machines_src.exists():
        machines_dst = dist_path / "machines_manager.py"
        shutil.copy2(machines_src, machines_dst)
        print("[OK] Copiato: machines_manager.py")

def create_readme():
    """Crea README per la distribuzione"""
    readme_content = f'''# Gestione Magazzino Ricambi - Versione Standalone

## Informazioni
- **Applicazione**: Gestione Magazzino Ricambi
- **Versione**: Standalone per Windows
- **Data build**: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}

## Come Eseguire
1. Estrai il file ZIP in una cartella
2. Fai doppio click su `GestioneMagazzino.exe`
3. L'applicazione si avviera automaticamente

## Requisiti di Sistema
- Windows 10 o Windows 11
- 4GB RAM consigliati
- 100MB spazio su disco

## Funzionalita
- [OK] Gestione ricambi con database Excel
- [OK] Gestione macchine compatibili
- [OK] Allarmi scorte in esaurimento
- [OK] Interfaccia responsive a schermo intero
- [OK] Popup auto-dimensionanti
- [OK] Sistema di test automatico QA

## File Inclusi
- `GestioneMagazzino.exe` - Eseguibile principale
- `magazzino_ricambi.xlsx` - Database ricambi
- `macchine.xlsx` - Database macchine
- `icon.ico` - Icona applicazione

## Note
- L'applicazione e completamente standalone
- Non richiede installazione di Python o dipendenze
- I database Excel vengono creati automaticamente al primo avvio

## Supporto
Per problemi o domande, contattare l'amministratore di sistema.

---
Generato con PyInstaller
'''
    
    with open('dist/GestioneMagazzino/README.txt', 'w', encoding='utf-8') as f:
        f.write(readme_content)
    
    print("[OK] README.txt creato nella cartella di distribuzione")

def main():
    """Funzione principale di build"""
    print("[BUILD] Build Eseguibile Standalone - Gestione Magazzino Ricambi")
    print("=" * 60)
    
    # 1. Verifica dipendenze
    if not check_dependencies():
        print("\n[ERROR] Impossibile procedere senza dipendenze")
        return False
    
    # 2. Installa PyInstaller
    if not install_pyinstaller():
        print("\n[ERROR] Impossibile installare PyInstaller")
        return False
    
    # 3. Crea icona
    create_icon()
    
    # 4. Prepara ambiente
    if not prepare_distribution():
        print("\n[ERROR] Errore preparazione ambiente")
        return False
    
    # 5. Crea file spec
    create_spec_file()
    
    # 6. Esegue build
    if not build_executable():
        print("\n[ERROR] Build fallita")
        return False
    
    # 7. Copia file aggiuntivi
    copy_additional_files()
    
    # 8. Crea README
    create_readme()
    
    # 9. Mostra risultati
    dist_path = Path("dist/GestioneMagazzino")
    exe_path = dist_path / "GestioneMagazzino.exe"
    
    if exe_path.exists():
        file_size = exe_path.stat().st_size / (1024 * 1024)  # MB
        size_mb = file_size / (1024 * 1024)
        
        print("\n" + "=" * 60)
        print("[OK] BUILD COMPLETATA CON SUCCESSO!")
        print("=" * 60)
        print(f"[FOLDER] Cartella distribuzione: {dist_path.absolute()}")
        print(f"[EXE] Eseguibile: {exe_path.absolute()}")
        print(f"[SIZE] Dimensione: {size_mb:.1f} MB")
        
        # Conta file senza problemi di encoding
        try:
            file_count = len(list(dist_path.glob('*')))
            print(f"[FILE] File inclusi: {file_count}")
        except Exception as e:
            print(f"[FILE] Errore conteggio file: {e}")
            file_count = "?"
        
        print("\n[INFO] Istruzioni:")
        print("1. Vai in: dist/GestioneMagazzino/")
        print("2. Fai doppio click su GestioneMagazzino.exe")
        print("3. L'applicazione si avviera automaticamente")
        print("\n[SUCCESS] L'eseguibile e pronto per la distribuzione!")
        
        return True
    else:
        print("\n[ERROR] Eseguibile non trovato dopo la build")
        return False

if __name__ == "__main__":
    try:
        success = main()
        sys.exit(0 if success else 1)
    except KeyboardInterrupt:
        print("\n[INTERRUPT] Build interrotta dall'utente")
        sys.exit(1)
    except Exception as e:
        print(f"\n[FATAL] Errore imprevisto: {e}")
        sys.exit(1)
