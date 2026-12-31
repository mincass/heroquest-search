# Archivio HeroQuest

**Sito:** https://mincass.github.io/heroquest-search/

Motore di ricerca per le avventure amatoriali di HeroQuest pubblicate sul [Forum Italiano di HeroQuest](https://heroquestforum.it/). Per ogni avventura indica tema, durata, materiali, espansioni richieste e contenuto del download, con il collegamento alla scheda e alla discussione originale.

Il progetto non ospita e non distribuisce i file delle avventure: restano sul forum e appartengono ai rispettivi autori. Non è collegato a Hasbro, Avalon Hill, Games Workshop o al forum.

## Segnalare un errore

Usa il pulsante "Segnala bug o errore" del sito, che apre un modulo Google senza bisogno di un account, oppure apri una issue (pubblica). Le segnalazioni riguardano solo il motore di ricerca: per i file, i download e gli account bisogna rivolgersi al forum.

## Struttura

- `docs/`: il sito (pagina e `dati.json`), senza dipendenze esterne.
- `strumenti/genera.py`: rigenera `docs/dati.json` da un catalogo Excel e dalle cartelle delle avventure.
- `strumenti/discussioni.json`: numero della discussione del forum per ogni scheda.
- `strumenti/descrizioni.json`: descrizioni riscritte, che hanno la precedenza sulla colonna "Tema" del catalogo. Le descrizioni vanno scritte con parole proprie, senza copiare i testi del forum.
- `strumenti/requisiti.json`: che cosa serve per giocare, controllato sui libretti (espansioni necessarie e consigliate, miniature, avventure da giocare prima). Ha la precedenza sulle colonne del catalogo.
- `strumenti/regole.json`: regolamenti alternativi con il link alla scheda del forum e avventure che li usano (filtro "Regole").

## Requisiti da verificare

Il foglio "Da verificare" dell'Excel elenca le schede con requisiti incerti. Si compilano "Che cosa serve", "Espansioni necessarie", "Miniature extra" e "Note", poi si scrive "sì" in "Verificato": alla rigenerazione successiva quelle righe vincono su tutto il resto. Per correggere un'altra scheda basta aggiungere una riga con il suo ID.

## Aggiornare i dati

1. Correggere o aggiungere righe in `Catalogo_HeroQuest.xlsx`.
2. Per una scheda nuova, aggiungere la discussione in `strumenti/discussioni.json` (`multi` è vero se il forum fa scegliere tra più file).
3. `python strumenti/genera.py CARTELLA_ARCHIVIO` (serve `openpyxl`).
4. Commit e push: il sito si aggiorna in pochi minuti.

## Licenze

- Codice: [MIT-0](LICENSE).
- Testi e dati originali del catalogo: [CC BY 4.0](LICENSE-DATI.md).
- Le avventure, i titoli, i nomi dei file e i marchi appartengono ai rispettivi titolari e sono esclusi da entrambe le licenze.
