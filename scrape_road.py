#!/usr/bin/env python3
"""Agente Cycling Road – risultati del ciclismo su strada (UCI Competitions -> Notion) (scheda 85)

Versione 0.2 (17/12/2026) · senza le gare di classe 1.2 (decisione di Gualtiero, scheda 85 §7)
---------------------------------------------------------------------------
Legge dal sito ufficiale «UCI Competitions» (uci-competition.tech.uci.ch) le classifiche delle gare
principali e le scrive nel database Notion «🚴 Agente Cycling Road»: UNA RIGA PER CORRIDORE E PER PROVA.

Gare lette (classe UCI della gara):
    1.UWT / 2.UWT  UCI WorldTour uomini (un giorno / a tappe)  -> Livello «WorldTour»
    1.WWT / 2.WWT  UCI Women's WorldTour                       -> «WorldTour»
    CM             Campionati del Mondo                        -> «Campionati del Mondo»
    CC             Campionati continentali                     -> «Campionati continentali»
    JR, JC         Giochi multisport (JC = Giochi asiatici)    -> «Giochi multisport»
    JO             Giochi Olimpici                             -> «Giochi Olimpici»

Specialità (nomi di Athletes: Gender + 's + Specialità = «Men's Road Race»):
    Road Race               gare in linea (e tappe in linea, solo con TAPPE = tutte)
    Time Trial              cronometro individuali, comprese le TAPPE a cronometro e i prologhi
    General Classification  classifica finale delle corse a tappe (non è una prova olimpica)
Fuori: cronometro a squadre (TTT), staffetta mista (TTM), Junior, Under 23, tutte le gare .Pro/.1/.2
(compresi i Giochi registrati come 1.2: Bolivariani, Mediterraneo, Centroamericani, ODESUR, ORDECA).

Regole:
- scrive SOLO righe nuove: non modifica e non cancella mai (regola 10 del README);
- «ID univoco» = UCI|<codice gara D2CP…>|<IRR ITT GC>|<F oppure S1, S2… S0 = prologo>|<Gender>|<codice UCI>;
- doppio controllo: stesso corridore, stessa specialità, stessa tappa, stessa data = non si riscrive;
- legge le righe già in Notion mese per mese (limite delle 10.000 righe) e due volte, in ordine
  diverso, perché Notion a volte ne nasconde qualcuna (README, regola 12); prima di scrivere in un
  database non vuoto ricontrolla ogni classifica.

Variabili (Secrets del repository): NOTION_TOKEN, NOTION_DATABASE_ID.
    In prova (DRY_RUN = true) possono mancare: l'agente legge il sito e prepara solo il rapporto.
Variabili del workflow:
    DRY_RUN     "true" = prova, non scrive
    TAPPE       "cronometro" = solo le tappe a cronometro · "tutte" = anche quelle in linea ·
                "nessuna" = delle corse a tappe solo la classifica finale
    DATA_INIZIO AAAA-MM-GG
    SOLO_GARA   facoltativo: testo del nome, oppure il codice (es. D2CP74227)
Risultati del lancio: rapporto_road.txt e prova_road.csv (punto e virgola, si apre con Excel).
"""

import csv
import os
import re
import sys
import time
from collections import Counter
from datetime import date, datetime, timezone
from pathlib import Path

import requests

# ====================================================================== IMPOSTAZIONI
VERSIONE = "0.2"
CARTELLA = Path(".")
BASE = "https://uci-competition.tech.uci.ch"
API = BASE + "/api"
PAUSA = 1.0                 # secondi tra una richiesta e l'altra al sito UCI (cortesia)
PAUSA_NOTION = 0.35         # secondi tra una scrittura e l'altra su Notion
TEMPO_MAX_MINUTI = float(os.getenv("TEMPO_MAX_MINUTI", "").strip() or 330)


def valore_campo(nome, predefinito=""):
    """Legge un campo del workflow. Nel campo va scritto solo il valore; tolgo comunque
    «solo_gara =» e le virgolette (errore già capitato con altri agenti, README §5)."""
    v = os.getenv(nome, "") or ""
    v = re.sub(rf"^\s*{nome}\s*[:=]\s*", "", v, flags=re.I).strip().strip("'\"").strip()
    return v or predefinito


NOTION_TOKEN = os.getenv("NOTION_TOKEN", "").strip()
_grezzo = os.getenv("NOTION_DATABASE_ID", "").strip().replace("-", "")
_trovato = re.search(r"[0-9a-fA-F]{32}", _grezzo)      # accetta anche il link completo
DATABASE_ID = _trovato.group(0) if _trovato else _grezzo
DRY_RUN = valore_campo("DRY_RUN", "true").lower() != "false"
DATA_INIZIO = valore_campo("DATA_INIZIO", "2025-01-01")
SOLO_GARA = valore_campo("SOLO_GARA")
TAPPE = valore_campo("TAPPE", "cronometro").lower()

# Classi UCI tenute e il «Livello» scritto in Notion
LIVELLI = {
    "JO": "Giochi Olimpici",
    "CM": "Campionati del Mondo",
    "1.UWT": "WorldTour", "2.UWT": "WorldTour",      # uomini: gare di un giorno / a tappe
    "1.WWT": "WorldTour", "2.WWT": "WorldTour",      # donne
    "CC": "Campionati continentali",
    "JR": "Giochi multisport", "JC": "Giochi multisport",
}
# Categorie del sito tenute -> valore di «Gender» in Notion
CATEGORIE = {"ME": "Men", "WE": "Women"}
# Codice della prova sul sito -> «Specialità». GC non è un codice del sito: lo uso per la
# classifica finale delle corse a tappe, che il sito segna come IRR.
SPECIALITA = {"IRR": "Road Race", "ITT": "Time Trial", "GC": "General Classification"}
# Stati (campo «mark») senza posizione. Uno stato nuovo viene scritto e segnalato.
# DNF ritirato · DNS non partito · DSQ squalificato · OTL fuori tempo massimo. In alcune gare il sito
# dà loro anche un numero d'ordine (es. Europei 2026): non è un piazzamento e non lo scrivo.
# LAP = doppiato, ma CLASSIFICATO: tiene la posizione, come nell'agente MTB.
STATI_SENZA_POSIZIONE = {"DNF", "DNS", "DSQ", "OTL"}
STATI_NOTI = STATI_SENZA_POSIZIONE | {"LAP"}
# Tappe a cronometro che il sito segna per errore come «in linea» (5 casi nel 2025-2026, scheda 85 §4):
# le riconosco perché il vincitore impiega poco e quasi tutti i corridori hanno tempi diversi.
CRONO_MAX_SECONDI = 3600
CRONO_TEMPI_DIVERSI = 0.4

# Nomi ESATTI delle colonne del database (scheda 85 §7)
COLONNE = {
    "titolo": "Riga", "corridore": "Corridore", "noc": "NOC", "iduci": "ID UCI", "squadra": "Squadra",
    "gender": "Gender", "specialita": "Specialità", "tappa": "Tappa",
    "posizione": "Posizione", "stato": "Stato", "tempo": "Tempo",
    "risultato": "Risultato sito", "punti": "Punti UCI", "partenti": "Partenti",
    "torneo": "Torneo", "livello": "Livello", "data": "Data", "fonte": "Fonte", "uid": "ID univoco",
}

NOTION_HEADERS = {
    "Authorization": f"Bearer {NOTION_TOKEN}",
    "Notion-Version": "2022-06-28",          # stessa versione degli altri agenti dei risultati
    "Content-Type": "application/json",
}

INIZIO_LANCIO = time.time()
righe_rapporto = []
sessione = requests.Session()
sessione.headers.update({
    # ci presentiamo per quello che siamo: un programma, con il link al progetto
    "User-Agent": f"agente-cycling-road-LA28/{VERSIONE} (+https://github.com/vier80/agente-cycling-road)",
    "Accept": "application/json",
})
richieste_fatte = 0
errori_sito = []


# ====================================================================== PICCOLI AIUTI
def log(testo=""):
    """Stampa nel log di GitHub e conserva la riga per il rapporto."""
    print(testo, flush=True)
    righe_rapporto.append(str(testo))


def minuti():
    return (time.time() - INIZIO_LANCIO) / 60


def pulisci(testo):
    """Toglie tabulazioni e spazi doppi."""
    return re.sub(r"\s+", " ", str(testo) if testo is not None else "").strip()


def nome_corridore(x):
    """«COGNOME Nome». Alcuni asiatici hanno anche gli ideogrammi («馮 FENG 俊凱 Chun Kai»): li tolgo."""
    n = pulisci(f"{x.get('lastName') or ''} {x.get('firstName') or ''}")
    return pulisci(re.sub(r"[\u3040-\u30ff\u3400-\u9fff\uac00-\ud7af]+", " ", n)) or n


def codice_uci(x):
    return str(x.get("riderRef") or "").strip()


def noc(x):
    """NOC a 3 lettere. Due casi particolari del sito (scheda 80 §4):
    - russi neutrali: «nationality» = '***', ma «nationalityCode» = 'RUS';
    - Singapore: «nationalityCode» vuoto, il codice sta in «nationality»."""
    for campo in ("nationalityCode", "nationality"):
        v = pulisci(x.get(campo))
        if v and "*" not in v:
            return v
    return ""


def in_secondi(valore):
    """'3:43:32' · '00:00:22' · '30:26.96' · '0:49:12.419' · '76:00:32' · '+13' · '+3.00' · '24.56'
    -> secondi (con i decimali). Restituisce None se non è un tempo."""
    v = pulisci(valore).replace(" ", "").replace(",", ".")
    if re.fullmatch(r"\+\d{1,2}(?:\.\d{1,3})?|\d{1,2}\.\d{1,3}", v):      # distacco in soli secondi
        return float(v.lstrip("+"))
    v = v.lstrip("+")
    m = re.fullmatch(r"(?:(\d{1,3}):)?(\d{1,2}):(\d{2}(?:\.\d{1,3})?)", v)
    if not m:
        return None
    return int(m[1] or 0) * 3600 + int(m[2]) * 60 + float(m[3])


def scrivi_tempo(secondi):
    """13412 -> '3:43:32' · 1826.96 -> '30:26.96'"""
    if secondi is None:
        return ""
    millesimi = round(secondi * 1000)
    ore, resto = divmod(millesimi, 3600000)
    minuti_, resto = divmod(resto, 60000)
    sec = f"{resto // 1000:02d}" + (f".{resto % 1000:03d}".rstrip("0") if resto % 1000 else "")
    return f"{ore}:{minuti_:02d}:{sec}" if ore else f"{minuti_}:{sec}"


def secondi_finali(valore, sec_vincitore, precedente):
    """Secondi totali del corridore. Nel WorldTour il sito dà il tempo del vincitore e per gli altri il
    DISTACCO, spesso senza il segno + («00:00:22»); nei continentali dà il tempo intero. Li distinguo
    così: un valore con il +, o più basso del tempo del vincitore, può essere solo un distacco, e lo
    sommo. «ST» (same time) = stesso tempo del corridore precedente."""
    if not sec_vincitore:
        return None
    if re.fullmatch(r"s\.?t\.?", pulisci(valore), re.I):
        return precedente
    s = in_secondi(valore)
    if s is None:
        return None
    distacco = pulisci(valore).startswith("+") or s < sec_vincitore
    return sec_vincitore + s if distacco else s


def nome_torneo(g):
    """Nome per il select «Torneo», senza virgole, sempre con anno e paese."""
    anno, paese = g["endDate"][:4], g.get("countryCode") or "?"
    n = pulisci((g.get("name") or "").replace(",", " "))
    if not re.search(r"\b20\d{2}\b", n):
        n = f"{n} {anno}"
    coda = f" ({paese})"
    return n[:100 - len(coda)].rstrip() + coda         # un'opzione di Notion ha al massimo 100 caratteri


def numero_tappa(nome):
    """'Stage 5' -> 'S5' · 'Stage 3a' -> 'S3A' · 'Prologue' -> 'S0' · altro -> '' (non è una tappa)"""
    n = pulisci(nome)
    if re.match(r"prolog", n, re.I):
        return "S0"
    m = re.match(r"stage\s*(\d+\s*[a-z]?)\b", n, re.I)
    return "S" + m[1].replace(" ", "").upper() if m else ""


def sembra_cronometro(risultati):
    """True se una tappa segnata «in linea» è in realtà una cronometro individuale."""
    vincitore = next((x for x in risultati if x.get("rank") == 1), {})
    secondi = in_secondi(vincitore.get("result"))
    tempi = [pulisci(x.get("result")) for x in risultati if x.get("rank") and not x.get("mark")]
    return bool(secondi and secondi < CRONO_MAX_SECONDI and tempi
                and len(set(tempi)) / len(tempi) >= CRONO_TEMPI_DIVERSI)


# ====================================================================== SITO UCI
def chiama(percorso, parametri=None):
    """Una chiamata al sito UCI con 3 tentativi. Restituisce il JSON (oppure None)."""
    global richieste_fatte
    errore = ""
    for tentativo in range(1, 4):
        try:
            r = sessione.get(API + percorso, params=parametri, timeout=60)
            richieste_fatte += 1
            time.sleep(PAUSA)
            if r.status_code == 200:
                try:
                    return r.json()
                except ValueError:
                    errore = "risposta non JSON"
            else:
                errore = f"HTTP {r.status_code}"
                if r.status_code in (401, 403, 404):      # inutile insistere
                    break
        except requests.RequestException as e:
            errore = f"{type(e).__name__}: {e}"
        time.sleep(3 * tentativo)
    errori_sito.append(f"{percorso} {parametri or ''}: {errore}")
    return None


def elenco_gare():
    """Gare principali già concluse dal DATA_INIZIO, con categorie Elite."""
    oggi, gare = date.today().isoformat(), []
    for classe in LIVELLI:
        salto, lette, tenute = 0, 0, 0
        while True:
            dati = chiama("/competitions", {
                "disciplineCode": "ROA", "classCode": classe, "dateFrom": DATA_INIZIO, "dateTo": oggi,
                "sortBy": "startDate", "sortOrder": "asc", "limit": 50, "offset": salto})
            if dati is None:
                sys.exit(f"ERRORE: il sito UCI non dà l'elenco delle gare ({errori_sito[-1]}).")
            blocco = dati.get("items") or []
            lette += len(blocco)
            for g in blocco:
                if g.get("classCode") != classe:
                    continue                                   # se il filtro del sito non funzionasse
                categorie = g.get("categoryCodes") or []
                if categorie and not any(c in CATEGORIE for c in categorie):
                    continue                                   # gare solo Junior o Under 23
                if not g.get("endDate") or g["endDate"] < DATA_INIZIO or g["endDate"] >= oggi:
                    continue                                   # in corso: si legge quando è finita
                if SOLO_GARA:
                    dove = f"{g.get('name')} {g.get('venue')} {nome_torneo(g)}".lower()
                    if SOLO_GARA.lower() not in dove and SOLO_GARA not in (g.get("code"), g.get("v1Code")):
                        continue
                gare.append(g)
                tenute += 1
            salto += 50
            if not blocco or salto >= (dati.get("count") or 0):
                break
        log(f"  {classe}: {lette} gare su strada nell'elenco del sito, {tenute} da leggere")
    gare.sort(key=lambda g: (g["endDate"], g["code"]))
    return gare


def leggi_gara(g):
    """Tutte le righe (Men Elite e Women Elite) di una gara."""
    righe, note = [], []
    dettaglio = chiama(f"/competitions/{g['id']}")
    if not dettaglio:
        return righe, ["dettaglio della gara non letto"]
    torneo, livello = nome_torneo(g), LIVELLI[g["classCode"]]
    codice = g.get("v1Code") or g["code"]          # v1Code (D2CP…) resta uguale anche nelle gare 2027
    prove = sorted(dettaglio.get("races") or [], key=lambda p: (p.get("startDate") or "", p.get("name") or ""))
    a_tappe = any(numero_tappa(p.get("name")) for p in prove)
    for p in prove:
        gender, tipo = CATEGORIE.get(p.get("categoryCode")), p.get("raceTypeCode")
        if not gender or tipo not in ("IRR", "ITT"):
            continue                                           # fuori TTT (a squadre) e TTM (staffetta)
        tappa = numero_tappa(p.get("name"))
        if tappa:
            if TAPPE == "nessuna":
                continue
            classifica = "ST"                                  # ordine d'arrivo della tappa
        else:
            classifica = "FNGE"                                # classifica finale
            if a_tappe:
                tipo = "GC"
        eventi = p.get("events") or []
        evento = next((e for e in eventi if e.get("classificationCode") == classifica), None)
        if evento is None:
            note.append(f"{p.get('name')}: manca la classifica {classifica} (saltata)")
            continue
        dati = chiama(f"/competitions/{g['id']}/events/{evento['id']}/results")
        risultati = (dati or {}).get("results") or []
        if not risultati:
            note.append(f"{p.get('name')}: classifica vuota o non ancora pubblicata")
            continue
        if all(pulisci(x.get("firstName")).lower() == "cancelled" for x in risultati):
            note.append(f"{p.get('name')}: tappa annullata")
            continue
        if tappa and tipo == "IRR":
            if tappa == "S0" or sembra_cronometro(risultati):
                tipo = "ITT"
                note.append(f"{p.get('name')}: il sito la segna «in linea», ma è una cronometro: letta come tale")
            elif TAPPE == "cronometro":
                continue                                       # vera tappa in linea: non richiesta
        vincitore = next((x for x in risultati if x.get("rank") == 1), {})
        sec_vincitore = in_secondi(vincitore.get("result"))
        fonte = f"{BASE}/competitions/{g['id']}/races/{p['id']}/events/{evento['id']}/results"
        # sulla strada ogni prova ha il SUO giorno (a differenza di MTB e pista). Uso la data della prova:
        # quella della classifica («evento») è sbagliata in 28 casi, es. Giro 2026 e Asiatici 2026.
        giorno = p.get("startDate") or g["endDate"]
        etichetta = "" if not tappa else ("Prologue" if tappa == "S0" else f"Stage {tappa[1:]}")
        secondi = sec_vincitore
        for x in risultati:
            nome, id_uci = nome_corridore(x), codice_uci(x)
            if not nome or not id_uci:
                note.append(f"{p.get('name')}: riga senza nome o senza codice UCI, saltata ({nome or '?'})")
                continue
            stato, rank, valore = pulisci(x.get("mark")).upper(), x.get("rank"), pulisci(x.get("result"))
            posizione = rank if isinstance(rank, int) and rank > 0 and stato not in STATI_SENZA_POSIZIONE else None
            if posizione is None and not stato:
                note.append(f"{p.get('name')}: {nome} è senza posizione e senza stato (come sul sito)")
            punti, attuali = x.get("points"), None
            if posizione:
                attuali = secondi_finali(valore, sec_vincitore, secondi)
                secondi = attuali or secondi                   # serve alla riga dopo, se è «ST»
            righe.append({
                "Riga": " · ".join(v for v in (nome, SPECIALITA[tipo], etichetta, torneo) if v),
                "Corridore": nome, "NOC": noc(x), "ID UCI": id_uci, "Squadra": pulisci(x.get("teamName")),
                "Gender": gender, "Specialità": SPECIALITA[tipo], "Tappa": etichetta,
                "Posizione": posizione, "Stato": stato,
                "Tempo": scrivi_tempo(attuali),
                "Risultato sito": valore,
                "Punti UCI": float(punti) if isinstance(punti, (int, float)) else None,
                "Partenti": len(risultati),
                "Torneo": torneo, "Livello": livello, "Data": giorno[:10], "Fonte": fonte,
                # ID univoco: NON va mai cambiato (creerebbe doppioni)
                "ID univoco": f"UCI|{codice}|{tipo}|{tappa or 'F'}|{gender}|{id_uci}",
            })
    return righe, note


# ====================================================================== NOTION
class ErroreServer(RuntimeError):
    """Notion non ha risposto bene a una scrittura: non si sa se la riga è stata creata."""


def notion(metodo, percorso, **kwargs):
    """Chiamata all'API di Notion; riprova se Notion è occupato (429) o in errore (5xx).
    Una scrittura finita in errore 5xx NON si ripete qui: la riga potrebbe esserci già (vedi crea_riga)."""
    scrittura = percorso == "/pages"
    r = None
    for tentativo in range(5):
        r = requests.request(metodo, "https://api.notion.com/v1" + percorso,
                             headers=NOTION_HEADERS, timeout=60, **kwargs)
        if r.status_code >= 500 and scrittura:
            raise ErroreServer(f"Notion ha risposto {r.status_code}")
        if r.status_code == 429 or r.status_code >= 500:
            time.sleep(float(r.headers.get("Retry-After", 2)) + tentativo)
            continue
        break
    if r.status_code == 404:
        raise RuntimeError("Notion non trova il database: aprilo, ••• → Connessioni, "
                           "aggiungi la connessione «Agente Squash».")
    if not r.ok:
        raise RuntimeError(f"Notion ha risposto {r.status_code}: {r.text[:400]}")
    return r.json()


def controlla_colonne():
    """Si ferma se nel database manca una colonna con il nome esatto della scheda 85."""
    props = notion("GET", f"/databases/{DATABASE_ID}")["properties"]
    mancanti = [c for c in COLONNE.values() if c not in props]
    if mancanti:
        sys.exit("ERRORE: nel database non trovo le colonne: " + ", ".join(mancanti)
                 + ". Colonne presenti: " + ", ".join(props))


# Se una classifica è già in Notion e le mancano al massimo tante righe così, quasi certamente Notion
# le sta nascondendo: non le scrivo e le segnalo (README, regola 12).
POCHE_MANCANTI = 5
LIMITE_NOTION = 10000   # una ricerca dell'API restituisce al massimo 10.000 righe (regola 11 del README)


def mesi(inizio, fine):
    """Coppie (primo giorno del mese, primo giorno del mese dopo) da «inizio» a «fine»."""
    anno, mese = int(inizio[:4]), int(inizio[5:7])
    while f"{anno}-{mese:02d}" <= fine[:7]:
        dopo = (anno + mese // 12, mese % 12 + 1)
        yield f"{anno}-{mese:02d}-01", f"{dopo[0]}-{dopo[1]:02d}-01"
        anno, mese = dopo


def testo_di(props, chiave):
    """Testo di una colonna di una riga letta da Notion."""
    parti = (props.get(COLONNE[chiave]) or {}).get("rich_text") or []
    return "".join(x.get("plain_text", "") for x in parti)


def righe_notion(filtro, ordine):
    """Tutte le righe di una ricerca, una alla volta. L'ordine fisso serve: senza, Notion può
    rimescolare le righe tra una pagina e l'altra (scheda 61 §12). Salta le righe nel cestino."""
    n, cursore = 0, None
    while True:
        corpo = {"page_size": 100, "filter": filtro, "sorts": [ordine]}
        if cursore:
            corpo["start_cursor"] = cursore
        dati = notion("POST", f"/databases/{DATABASE_ID}/query", json=corpo)
        for pagina in dati["results"]:
            n += 1
            if not (pagina.get("archived") or pagina.get("in_trash")):
                yield pagina["properties"]
        if not dati.get("has_more"):
            break
        cursore = dati["next_cursor"]
    if n >= LIMITE_NOTION:
        sys.exit(f"ERRORE: una lettura ha {n} righe, il limite di Notion. Va divisa ancora.")


PER_ID = {"property": COLONNE["uid"], "direction": "ascending"}
PER_CREAZIONE = {"timestamp": "created_time", "direction": "ascending"}


def ricorda(props, ids, quaterne):
    """Aggiunge una riga di Notion ai due insiemi usati per non scrivere doppioni."""
    uid = testo_di(props, "uid")
    if uid:
        ids.add(uid)
    giorno = ((props.get(COLONNE["data"]) or {}).get("date") or {}).get("start", "")
    spec = ((props.get(COLONNE["specialita"]) or {}).get("select") or {}).get("name", "")
    quaterne.add((testo_di(props, "iduci"), spec, testo_di(props, "tappa"), giorno))


def gia_in_notion():
    """Legge le righe già scritte, un mese e un genere alla volta (così nessuna lettura supera le
    10.000 righe). Ogni blocco si legge DUE volte, in due ordini diversi, e si uniscono le letture:
    Notion a volte nasconde qualche riga, e quali dipende dall'ordine (README, regola 12).
    Restituisce gli «ID univoco» e le quaterne (codice UCI, Specialità, Tappa, Data), che
    riconoscono la riga anche se il sito cambia il codice della gara."""
    ids, quaterne = set(), set()
    for da, a in mesi(DATA_INIZIO, date.today().isoformat()):
        for gender in CATEGORIE.values():
            filtro = {"and": [{"property": COLONNE["data"], "date": {"on_or_after": da}},
                              {"property": COLONNE["data"], "date": {"before": a}},
                              {"property": COLONNE["gender"], "select": {"equals": gender}}]}
            for ordine in (PER_ID, PER_CREAZIONE):
                for props in righe_notion(filtro, ordine):
                    ricorda(props, ids, quaterne)
    return ids, quaterne


def testo(v):
    return {"rich_text": [{"text": {"content": str(v)[:2000]}}] if v else []}


def scelta(v):
    return {"select": {"name": str(v).replace(",", " ")[:100]} if v else None}


def numero(v):
    return {"number": v}


def crea_riga(r):
    """Scrive una riga nuova (non modifica e non cancella mai righe esistenti)."""
    props = {COLONNE["titolo"]: {"title": [{"text": {"content": r["Riga"][:2000]}}]},
             COLONNE["data"]: {"date": {"start": r["Data"]}}, COLONNE["fonte"]: {"url": r["Fonte"]}}
    for chiave in ("corridore", "noc", "iduci", "squadra", "tappa", "tempo", "risultato", "uid"):
        props[COLONNE[chiave]] = testo(r[COLONNE[chiave]])
    for chiave in ("gender", "specialita", "stato", "torneo", "livello"):
        props[COLONNE[chiave]] = scelta(r[COLONNE[chiave]])
    for chiave in ("posizione", "punti", "partenti"):
        props[COLONNE[chiave]] = numero(r[COLONNE[chiave]])
    for tentativo in range(1, 5):
        try:
            notion("POST", "/pages", json={"parent": {"database_id": DATABASE_ID}, "properties": props})
            return
        except (ErroreServer, requests.ConnectionError, requests.Timeout) as e:
            time.sleep(5 * tentativo)
            filtro = {"property": COLONNE["uid"], "rich_text": {"equals": r["ID univoco"]}}
            if any(True for _ in righe_notion(filtro, PER_CREAZIONE)):
                return                                         # era stata scritta lo stesso
            if tentativo == 4:
                raise RuntimeError(f"riga non scritta dopo 4 tentativi: {e}") from e


# ====================================================================== GIRO COMPLETO
COLONNE_CSV = ["ID univoco", "Torneo", "Livello", "Data", "Gender", "Specialità", "Tappa", "Posizione",
               "Stato", "Corridore", "NOC", "ID UCI", "Squadra", "Tempo", "Risultato sito",
               "Punti UCI", "Partenti", "Fonte", "Esito"]


def main():
    log(f"Agente Cycling Road {VERSIONE} · {datetime.now(timezone.utc):%d/%m/%Y %H:%M} UTC · "
        f"{'PROVA (non scrive su Notion)' if DRY_RUN else 'LANCIO VERO'} · dal {DATA_INIZIO} · tappe: {TAPPE}"
        + (f" · solo gara «{SOLO_GARA}»" if SOLO_GARA else ""))
    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", DATA_INIZIO):
        sys.exit(f"ERRORE: DATA_INIZIO deve essere AAAA-MM-GG (ho ricevuto «{DATA_INIZIO}»).")

    if TAPPE not in ("cronometro", "tutte", "nessuna"):
        sys.exit(f"ERRORE: TAPPE deve essere cronometro, tutte o nessuna (ho ricevuto «{TAPPE}»).")

    # 1. Notion: controllo delle colonne e lettura delle righe già scritte
    ids, quaterne = set(), set()
    if NOTION_TOKEN and DATABASE_ID:
        controlla_colonne()
        ids, quaterne = gia_in_notion()
        log(f"Righe già in Notion: {len(ids):,}")
    elif not DRY_RUN:
        sys.exit("ERRORE: mancano NOTION_TOKEN o NOTION_DATABASE_ID (Secrets del repository).")
    else:
        log("Notion non letto (prova senza Secrets): tutte le righe risultano nuove.")

    # 2. Sito UCI: elenco delle gare
    gare = elenco_gare()
    log(f"Gare principali da leggere: {len(gare)}\n")
    if not gare:
        log("Nessuna gara scelta: controlla DATA_INIZIO e SOLO_GARA.")

    # 3. Lettura delle classifiche e scrittura delle righe nuove
    tutte, visti, scritte, errori_notion, fermato = [], Counter(), 0, 0, False
    pieno, ritrovate = bool(ids), 0
    for g in gare:
        if minuti() > TEMPO_MAX_MINUTI:
            log(f"\n⏱ Limite di {TEMPO_MAX_MINUTI:.0f} minuti: mi fermo, il prossimo lancio riprende da qui.")
            fermato = True
            break
        righe, note = leggi_gara(g)
        # Ultimo controllo prima di scrivere: rileggo da Notion le classifiche che hanno righe «nuove».
        # Se il database era vuoto all'inizio non serve.
        if pieno and not DRY_RUN:
            for link in {r["Fonte"] for r in righe if r["ID univoco"] not in ids}:
                prima = len(ids)
                for props in righe_notion({"property": COLONNE["fonte"], "url": {"equals": link}}, PER_CREAZIONE):
                    ricorda(props, ids, quaterne)
                ritrovate += len(ids) - prima
        sospette = set()
        for link in {r["Fonte"] for r in righe}:
            blocco = [r for r in righe if r["Fonte"] == link]
            mancano = {r["ID univoco"] for r in blocco if r["ID univoco"] not in ids}
            if 0 < len(mancano) <= POCHE_MANCANTI and any(r["ID univoco"] in ids for r in blocco):
                sospette |= mancano
        for r in righe:
            uid = r["ID univoco"]
            visti[uid] += 1
            if visti[uid] > 1:
                r["Esito"] = "ripetuta nel lancio (non scritta)"
            elif uid in ids:
                r["Esito"] = "già in Notion"
            elif (r["ID UCI"], r["Specialità"], r["Tappa"], r["Data"]) in quaterne:
                r["Esito"] = "possibile doppione (non scritta)"
            elif uid in sospette:
                r["Esito"] = "da controllare (non scritta)"
                note.append(f"{r['Riga']}: manca in Notion ma la sua classifica c'è già: non scritta, da controllare")
            else:
                r["Esito"] = "nuova"
                if not DRY_RUN:
                    try:
                        crea_riga(r)
                        scritte += 1
                        r["Esito"] = "scritta"
                        time.sleep(PAUSA_NOTION)
                    except (RuntimeError, requests.RequestException) as e:
                        errori_notion += 1
                        r["Esito"] = f"ERRORE: {e}"[:200]
                        log(f"      Errore Notion: {e}")
        tutte.extend(righe)
        log(f"· {g['endDate']} {nome_torneo(g)} [{g['classCode']}, {g.get('v1Code') or g['code']}] · righe "
            f"{len(righe)}, nuove {sum(r['Esito'] in ('nuova', 'scritta') for r in righe)}")
        for link in dict.fromkeys(r["Fonte"] for r in righe):          # una riga per ogni classifica
            blocco = [r for r in righe if r["Fonte"] == link]
            podio = sorted((r for r in blocco if r["Posizione"] and r["Posizione"] <= 3),
                           key=lambda r: r["Posizione"])
            log(f"    {blocco[0]['Data']} {blocco[0]['Gender']} {blocco[0]['Specialità']} {blocco[0]['Tappa']}"
                f": {len(blocco)} · " + ", ".join(f"{r['Corridore']} {r['Tempo']}".strip() for r in podio))
        for n in note:
            log(f"    nota: {n}")

    # 4. Rapporto
    with open(CARTELLA / "prova_road.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=COLONNE_CSV, delimiter=";", extrasaction="ignore")
        w.writeheader()
        w.writerows(tutte)

    def conta(chiave):
        return " · ".join(f"{k} {v:,}" for k, v in Counter(r[chiave] for r in tutte if r[chiave]).most_common())

    stati_nuovi = sorted({r["Stato"] for r in tutte if r["Stato"]} - STATI_NOTI)
    log("\n" + "=" * 70)
    log(f"Gare lette: {len(gare)} · righe: {len(tutte):,} · corridori diversi: "
        f"{len({r['ID UCI'] for r in tutte}):,}"
        f" · nuove: {sum(r['Esito'] in ('nuova', 'scritta') for r in tutte):,} · scritte: {scritte:,}"
        f" · errori Notion: {errori_notion}")
    log(f"Per livello: {conta('Livello')}")
    log(f"Per genere: {conta('Gender')}")
    log(f"Per specialità: {conta('Specialità')}")
    log(f"Classifiche: {len({r['Fonte'] for r in tutte})}"
        f" · righe con Posizione 1: {sum(r['Posizione'] == 1 for r in tutte)} (di norma uguali)")
    log(f"Stati: {conta('Stato') or 'nessuno'}")
    if stati_nuovi:
        log(f"  ⚠ stati mai visti prima: {', '.join(stati_nuovi)} (Notion crea l'opzione da solo)")
    log(f"Righe senza NOC: {sum(not r['NOC'] for r in tutte)} · senza posizione: {sum(not r['Posizione'] for r in tutte)}")
    strani = sorted({r["Risultato sito"] for r in tutte
                     if r["Posizione"] and r["Risultato sito"] and not r["Tempo"]})
    log(f"Righe con un tempo: {sum(bool(r['Tempo']) for r in tutte):,}")
    if strani:
        log(f"  ⚠ risultati che non so leggere come tempo: {', '.join(strani[:20])}")
    log(f"ID univoci ripetuti nel lancio: {sum(v > 1 for v in visti.values())} (deve essere 0) · "
        f"possibili doppioni non scritti: {sum(r['Esito'].startswith('possibile') for r in tutte)}")
    log(f"Righe da controllare a mano (classifica già in Notion, non scritte): "
        f"{sum(r['Esito'].startswith('da controllare') for r in tutte)}")
    log(f"Righe che Notion aveva nascosto, ritrovate al controllo prima di scrivere: {ritrovate}")
    italiani = [r for r in tutte if r["NOC"] == "ITA"]
    log(f"Italia: {len(italiani)} righe, {len({r['ID UCI'] for r in italiani})} corridori · "
        "migliori piazzamenti:")
    for r in sorted(italiani, key=lambda x: (x["Posizione"] or 999, x["Data"]))[:20]:
        log(f"  {r['Posizione'] or r['Stato']} · {r['Corridore']} · {r['Gender']} {r['Specialità']} {r['Tappa']} · {r['Torneo']}")
    log(f"Richieste al sito UCI: {richieste_fatte} · errori del sito: {len(errori_sito)}")
    for e in errori_sito[:20]:
        log(f"  ✗ {e}")
    log(f"Durata: {minuti():.1f} minuti" + (" (fermato per il limite di tempo)" if fermato else ""))


if __name__ == "__main__":
    try:
        main()
    except SystemExit as e:
        if isinstance(e.code, str):      # errore spiegato a parole: lo metto anche nel rapporto
            log(e.code)
            e.code = 1
        raise
    finally:
        (CARTELLA / "rapporto_road.txt").write_text("\n".join(righe_rapporto) + "\n", encoding="utf-8")
    # lancio «rosso» su GitHub se c'è qualcosa da guardare nel rapporto
    if errori_sito or any("Errore Notion" in r for r in righe_rapporto):
        sys.exit(1)
