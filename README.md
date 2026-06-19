# Gestione Magazzino Ricambi

Applicazione desktop per la gestione del magazzino di ricambi industriali con interfaccia grafica moderna.

## Caratteristiche Principali

### 📋 Gestione Completa
- **Database Excel**: Tutti i dati salvati in file Excel facilmente consultabile
- **Tipologie Ricambi**: Elettrico, Pneumatico, Meccanico
- **Compatibilità Macchine**: Filtra ricambi per macchina specifica
- **Livelli di Criticità**: Alta, Media, Bassa

### ⚠️ Sistema Allarmi
- **Giacenza Minima**: Allarmi automatici quando scende sotto la soglia
- **Stati Visuali**: 
  - 🔴 CRITICO: Quantità ≤ minima
  - 🟡 ATTENZIONE: Quantità ≤ minima × 1.2
  - 🟢 OK: Quantità sufficiente

### 🎨 Interfaccia Moderna
- Design moderno con CustomTkinter
- Colori codificati per stato rapido
- Filtri multipli simultanei
- Statistiche in tempo reale

## Installazione

### Prerequisiti
- Python 3.7 o superiore
- Windows (raccomandato)

### Installazione Dipendenze
```bash
pip install -r requirements.txt
```

## Avvio

```bash
python main.py
```

## Utilizzo

### Aggiunta Ricambi
1. Clicca "Aggiungi Ricambio"
2. Compila i campi obbligatori:
   - Codice Ricambio
   - Descrizione
   - Tipo (Elettrico/Pneumatico/Meccanico)
   - Macchina Compatibile
   - Quantità
   - Giacenza Minima
   - Livello Criticità
3. Salva

### Filtri
- **Macchina**: Seleziona macchina specifica
- **Tipo**: Filtra per tipologia ricambio
- **Criticità**: Mostra solo ricambi con certo livello

### Allarmi
- Clicca "Controlla Allarmi" per vedere ricambi sotto soglia
- Gli allarmi sono evidenziati con colori:
  - Rosso: Critico
  - Giallo: Attenzione

### Esportazione
- Clicca "Esporta Excel" per salvare copia del database

## Struttura Database Excel

Il file `magazzino_ricambi.xlsx` contiene le seguenti colonne:

| Colonna | Descrizione |
|---------|-------------|
| ID | Identificativo unico |
| Codice Ricambio | Codice articolo |
| Descrizione | Descrizione completa |
| Tipo | Elettrico/Pneumatico/Meccanico |
| Macchina Compatibile | Macchina di destinazione |
| Quantità | Quantità attuale |
| Giacenza Minima | Soglia minima |
| Livello Criticità | Alta/Media/Bassa |
| Ubicazione | Posizione in magazzino |
| Fornitore | Fornitore del ricambio |
| Prezzo | Costo del ricambio |
| Data Ultimo Aggiornamento | Timestamp modifica |
| Note | Note aggiuntive |

## Sicurezza

- Backup automatico del database Excel
- Validazione input numerici
- Conferma eliminazione dati

## Supporto

Per problemi o suggerimenti, controllare che:
1. Python sia installato correttamente
2. Tutte le dipendenze siano installate
3. Il file Excel non sia aperto in altri programmi durante l'uso
