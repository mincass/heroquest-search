"""Rigenera docs/dati.json dal catalogo Excel e dalle cartelle delle avventure.

Uso:  python strumenti/genera.py CARTELLA_ARCHIVIO [--anteprima FILE.html]

CARTELLA_ARCHIVIO contiene Catalogo_HeroQuest.xlsx e le cartelle delle avventure.
I file delle avventure vengono solo elencati: nessuno viene copiato nel sito.
"""
import argparse, json, os, re, sys
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
from datetime import date
from pathlib import Path
from urllib.parse import unquote

import openpyxl

QUI = Path(__file__).resolve().parent
DOCS = QUI.parent / "docs"
FORUM = "https://heroquestforum.it/index.php?"
SCARTA = re.compile(r"^(_SCHEDA_MISSIONE\.txt|\.DS_Store|Thumbs\.db|desktop\.ini|HeroquestgameFileID.*\.txt|\._.*|.*\.url)$", re.I)
MAX_NOMI = 15  # nomi di file mostrati per ogni cartella

COL = {"edizione": "Edizione", "tipo": "Tipo", "titolo": "Titolo", "lingua": "Lingua", "autore": "Autore",
       "tema": "Tema (senza spoiler)", "imprese": "Imprese", "durata": "Durata stimata",
       "mat": "Materiali inclusi nei file",
       "stampa": "Stampabile su carta?"}

ESPANSIONI = {
    "KELLAR": "La Rocca di Kellar", "RITORNO": "Il Ritorno del Signore degli Stregoni",
    "ORRORE": "L'Orrore Ghiacciato", "MAGA": "La Maga dello Specchio", "LUNA": "L'Ascesa della Luna del Terrore",
    "OGRE": "L'Orda degli Ogre", "TELOR": "La Profezia di Telor", "GIUNGLE": "Le Giungle di Delthrak",
    "CRIPTA": "The Crypt of Perpetual Darkness", "MORCAR": "I Maghi di Morcar (solo classica)"}
COSA = {"base": "solo gioco base", "stampe": "gioco base + stampe incluse", "adatt": "gioco base con sostituzioni",
        "esp": "richiede espansioni", "altro": "servono altri elementi", "dub": "da verificare"}
FOGLIO = "Da verificare"  # foglio dell'Excel compilato a mano: vince su requisiti.json


def dal_foglio(wb):
    """Requisiti verificati a mano: contano solo le righe con «sì» nella colonna Verificato."""
    if FOGLIO not in wb.sheetnames:
        return {}
    righe = list(wb[FOGLIO].iter_rows(values_only=True))
    inizio = next(i for i, r in enumerate(righe) if r[0] == "ID")
    testa, esito = {n: i for i, n in enumerate(righe[inizio])}, {}
    for r in righe[inizio + 1:]:
        val = lambda n: str(r[testa[n]] if r[testa[n]] is not None else "").strip()
        if not val("ID") or val("Verificato").lower() not in ("sì", "si", "x"):
            continue
        cosa = next((k for k, v in COSA.items() if v == val("Che cosa serve").lower()), None)
        if not cosa:
            sys.exit(f"Foglio «{FOGLIO}», scheda {val('ID')}: manca «Che cosa serve»")
        testo = val("Espansioni necessarie").lower()
        esp = [k for k, v in ESPANSIONI.items() if v.split(" (")[0].lower() in testo or k.lower() in testo.split()]
        if cosa == "esp" and not esp:
            sys.exit(f"Foglio «{FOGLIO}», scheda {val('ID')}: espansioni non riconosciute: «{testo}»")
        mini = {"stampabili in 3d": ["stl"], "di carta incluse": ["carta"], "da procurare": ["procurare"]}
        nuovo = {"cosa": cosa, "esp": esp, "mini": mini.get(val("Miniature extra").lower()), "nota": val("Note")}
        esito[val("ID").split(".")[0]] = {k: x for k, x in nuovo.items() if x}
    return esito


def requisiti(val, trovati):
    """Che cosa serve per giocare: requisiti verificati oppure, se mancano, le colonne del catalogo."""
    r = {k: x for k, x in trovati.items() if k != "chiedi"}
    serve, req = val("Serve materiale aggiuntivo?"), val("Espansioni / elementi richiesti")
    r.setdefault("cosa", "base" if serve.startswith("No") else "stampe" if "tutto incluso" in serve else "dub")
    if not ({"nota", "esp", "cons", "prima"} & r.keys()) and not req.startswith("solo gioco base"):
        r["nota"] = req
    return r


def contenuto(cartella):
    """Elenco schematico: totale, tipi di file e nomi raggruppati per cartella."""
    gruppi, tipi, peso = {}, Counter(), 0
    for base, dirs, files in os.walk(cartella):
        dirs.sort(key=str.lower)
        for f in sorted(files, key=str.lower):
            if SCARTA.match(f):
                continue
            p = Path(base) / f
            peso += p.stat().st_size
            tipi[(p.suffix.lstrip(".") or "altro").upper()] += 1
            gruppi.setdefault(Path(base).relative_to(cartella).parts, []).append(unquote(f))
    if not tipi:
        return None
    # toglie la cartella esterna dello zip, uguale per tutti
    while gruppi and all(gruppi) and len({k[0] for k in gruppi}) == 1:
        gruppi = {k[1:]: v for k, v in gruppi.items()}
    return {"n": sum(tipi.values()), "mb": round(peso / 1048576, 1), "tipi": tipi.most_common(),
            "cart": [[" / ".join(unquote(x) for x in k), len(v), v[:MAX_NOMI]] for k, v in sorted(gruppi.items())]}


def main():
    a = argparse.ArgumentParser(description=__doc__)
    a.add_argument("archivio", type=Path)
    a.add_argument("--anteprima", type=Path, help="scrive anche una pagina unica, apribile senza server")
    a = a.parse_args()

    disc = json.loads((QUI / "discussioni.json").read_text(encoding="utf-8"))
    descr = json.loads((QUI / "descrizioni.json").read_text(encoding="utf-8"))
    wb = openpyxl.load_workbook(a.archivio / "Catalogo_HeroQuest.xlsx", data_only=True)
    ws = wb["Catalogo"]
    req = json.loads((QUI / "requisiti.json").read_text(encoding="utf-8"))
    regole = json.loads((QUI / "regole.json").read_text(encoding="utf-8"))
    for i, x in dal_foglio(wb).items():
        req[i] = {k: y for k, y in req.get(i, {}).items() if k in ("prima", "solo")} | x
    righe = list(ws.iter_rows(values_only=True))
    testa = {n: i for i, n in enumerate(righe[0])}

    def scheda(v):
        val = lambda n: str(v[testa[n]] if v[testa[n]] is not None else "").strip()
        link = val("Link al forum")
        ident = re.search(r"/file/(\d+)", link).group(1)
        r = {"id": ident, **{k: val(n) for k, n in COL.items()}, "link": link}
        r["tema"] = descr.get(ident, r["tema"])
        stato = val("Stato")
        r["stato"] = "ok" if stato == "scaricato" or stato.startswith("sul forum") else "morto" if "MEGA" in stato else "esterno"
        d = disc.get(ident)
        if d:
            r["disc"] = f"{FORUM}/topic/{d['topic']}-{link.rstrip('/').split('/file/')[1].split('-', 1)[1]}/"
            r["multi"] = d["multi"]
        cartella = val("Cartella")
        if r["stato"] == "ok" and cartella:
            dove = a.archivio / cartella.replace("\\", "/")
            r["zip"] = contenuto(dove)
        if r["stato"] == "ok":
            r |= requisiti(val, req.get(ident, {}))
            r["reg"] = regole["schede"].get(ident)
        return {k: x for k, x in r.items() if x not in ("", None, False)}

    with ThreadPoolExecutor(8) as ex:
        schede = list(ex.map(scheda, [v for v in righe[1:] if v[testa["Titolo"]]]))

    senza = [r["titolo"] for r in schede if "disc" not in r]
    if senza:
        print("Senza discussione (aggiungerle in discussioni.json):", *senza, sep="\n  ")
    assert len({r["id"] for r in schede}) == len(schede), "ID doppi nel catalogo"
    codici = {e for r in schede for k in ("esp", "cons") for e in r.get(k, [])}
    assert codici <= ESPANSIONI.keys(), codici - ESPANSIONI.keys()
    assert regole["schede"].keys() <= {r["id"] for r in schede}, "regole.json: ID sconosciuti"
    corpo = ",\n".join(json.dumps(r, ensure_ascii=False, separators=(",", ":")) for r in schede)
    testo = f'{{"aggiornato":"{date.today().isoformat()}","espansioni":{json.dumps(ESPANSIONI, ensure_ascii=False)},"regolamenti":{json.dumps(regole["regolamenti"], ensure_ascii=False)},"schede":[\n{corpo}\n]}}\n'
    # controllo di impersonalità: niente percorsi del PC, e-mail o chiavi di sessione
    spia = re.search(r"[A-Za-z]:\\|[\\/]Users[\\/]|csrfKey|mega\.(?:nz|co)|do=download|[\w.+-]+@[\w-]+\.\w+", testo)
    if spia:
        sys.exit(f"Fermato: nei dati c'è «{testo[max(0, spia.start() - 60):spia.end() + 30]}»")
    json.loads(testo)
    (DOCS / "dati.json").write_text(testo, encoding="utf-8", newline="\n")
    if a.anteprima:
        html = (DOCS / "index.html").read_text(encoding="utf-8")
        dati = testo.replace("</", "<\\/")
        a.anteprima.write_text(html.replace("<script>", f"<script>window.DATI={dati}</script>\n<script>", 1), encoding="utf-8")
    print(len(schede), "schede,", len(testo) // 1024, "KB;", dict(Counter(COSA.get(r.get("cosa"), "non disponibile") for r in schede)))
    print("miniature:", dict(Counter(m for r in schede for m in r.get("mini", []))), "espansioni:", dict(Counter(e for r in schede for e in r.get("esp", []))))


main()
