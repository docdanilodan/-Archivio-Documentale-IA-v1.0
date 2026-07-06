# FinancePlus App 10_07 - Cartella Streamlit

Cartella pronta per **GitHub** e **Streamlit Cloud**.

## Funzioni principali

- Dashboard riepilogativa documenti, aziende, tipologie e spazio archivio.
- Upload file multipli da browser.
- Upload ZIP con lettura automatica delle sottocartelle.
- Importazione cartella locale + tutte le sottocartelle quando Streamlit gira in locale.
- Classificazione automatica per tipologia: visura, bilancio, Centrale Rischi, estratti conto, contratti, documenti identita, mail, report, immagini, altro.
- Deduplica con hash SHA-256.
- Archivio per azienda, mese e tipologia.
- Ricerca azienda con anteprima/sintesi e download documento.
- Export archivio + database + report in ZIP.
- Report CSV.
- PDF di sintesi illustrativa incluso nella cartella `docs`.

## Struttura

```text
FinancePlus_App_10_07_Stream/
├── app.py
├── requirements.txt
├── README.md
├── start_locale.bat
├── start_locale.sh
├── .streamlit/
│   └── config.toml
├── archivio/
├── data/
├── reports/
├── docs/
│   └── Guida_Sintesi_Illustrativa_App_10_07.pdf
└── sample_files/
```

## Avvio locale Windows

Apri la cartella e fai doppio clic su:

```text
start_locale.bat
```

Oppure da terminale:

```bash
python -m pip install -r requirements.txt
streamlit run app.py
```

## Avvio locale Mac/Linux

```bash
chmod +x start_locale.sh
./start_locale.sh
```

## Pubblicazione su GitHub + Streamlit Cloud

1. Crea un repository GitHub.
2. Carica tutto il contenuto della cartella `FinancePlus_App_10_07_Stream`.
3. Vai su Streamlit Cloud.
4. Seleziona il repository.
5. Come file principale imposta:

```text
app.py
```

## Nota importante su Streamlit Cloud

Streamlit Cloud non puo leggere direttamente le cartelle presenti sul tuo PC.
Per importare cartelle e sottocartelle dal cloud usa uno ZIP.
Per usare il comando `IMPORTA CARTELLA + TUTTE LE SOTTOCARTELLE`, esegui Streamlit in locale sul tuo computer.
