# Convertitore Allmakes per Business Cube

## Uso quotidiano

1. Apri **Convertitore-Allmakes** e scegli il riepilogo Excel `.xlsx` ricevuto da Allmakes. Il riepilogo mostra spedizione, righe, pezzi e totale merce in euro.
2. Premi **Prepara file per Cube**. Al primo utilizzo seleziona il percorso completo del TXT. Usa lo stesso percorso nella scheda **3 – Importazione file** del profilo `AMProva0`. L'applicazione riutilizza il percorso e sostituisce il TXT a ogni preparazione riuscita. Dopo un errore il messaggio indica che un eventuale TXT già presente è quello della conversione precedente.
3. In Cube, apri il corpo del documento in euro e usa **Riga → Seleziona → Importa righe da file**. Confronta il numero di righe importate con quello mostrato dal convertitore. Controlla articoli, quantità e prezzi prima di salvare il documento e gestisci gli eventuali codici con prefisso e le righe segnalate nel log.

Nel profilo `AMProva0`, imposta il separatore di campo `;`, il separatore decimale `,` e la griglia **Articolo** (posizione 1), **Quantità** (2), **Prezzo** (3). Imposta **Dividi per** a 1. Lascia disattivati **Ignora primo record**, **Usa tipo riga** e **Ricalcola prezzi**. Attiva il log degli errori. Il TXT contiene codice articolo, quantità e prezzo unitario in euro. Le spese di trasporto vanno gestite nel documento come d'abitudine.

## Creare l'eseguibile Windows

Su un PC o una VM Windows con Python 3.12 completo di Tkinter e launcher `py`, estrai lo ZIP e avvia `Crea-exe-Windows.bat`. La compilazione scarica le dipendenze al primo utilizzo. Distribuisci l'intera cartella `dist\Convertitore-Allmakes`, incluso `_internal`. L'eseguibile al suo interno si avvia anche su un PC privo di Python ed Excel. Puoi creare sul desktop di Roberto un collegamento all'eseguibile.

## Provarlo su Mac

Da Terminale, entra nella cartella estratta e usa Python 3 con Tkinter, ad esempio quello dell'installer di python.org.

```sh
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
.venv/bin/python app.py
```

Per eseguire le prove automatiche usa `.venv/bin/python -m unittest -v`. Per il primo collaudo con il riepilogo Allmakes della spedizione 00756078, verifica **67 righe, 207 pezzi e 2.986,55 €**. Apri anche l'allegato doganale con i fogli Customs e Packages e verifica che venga rifiutato.
