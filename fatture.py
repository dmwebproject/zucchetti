import requests
import json
from datetime import datetime
import time
import re
import os

# Configurazione
COOKIES_FILE = "cookies.json"
DATA_LIST_URL = "https://digitalhub2.zucchetti.it/fatelw/servlet/SQLDataProviderServer"
DOWNLOAD_URL = "https://digitalhub2.zucchetti.it/fatelw/servlet/gsdm_btlk_openfile"
DOWNLOAD_FOLDER = "./fatture"  # Cartella di destinazione per i file scaricati

# Funzione per caricare i cookie salvati
def load_cookies(filename):
    with open(filename, "r", encoding="utf-8") as f:
        return {c['name']: c['value'] for c in json.load(f)}

# Generatore dinamico del parametro m_cCheck
def generate_m_cCheck(session_id, include_hash=False):
    now = datetime.now()
    timestamp = now.strftime("%Y%m%d%H%M%S")
    millis = str(int(time.time() * 1000))
    
    # Usa un prefisso diverso per il download (basato sull'esempio funzionante)
    if include_hash:
        prefix = "egm12nfpeu"  # Prefisso dall'esempio funzionante
        hash_value = "9bd0376c24929677"  # Hash dall'esempio funzionante
        # Proviamo a usare il session_id estratto dinamicamente dalla pagina
        # ma con valori temporali più vicini all'esempio funzionante
        # timestamp = "20250806172240"  # Dall'esempio funzionante
        # millis = "1754492797724"      # Dall'esempio funzionante
    else:
        prefix = "dklcsr11zi"  # Prefisso originale per lista fatture
        hash_value = None
    
    # Replica la struttura vista nel traffico di rete
    base = f"{prefix}{timestamp}https://digitalhub2.zucchetti.it:/fatelw/{millis}~{session_id}"
    if include_hash:
        return f"{base} {hash_value}"
    return base

# Scarica la lista fatture
def fetch_fatture(session):
    # Otteniamo il cmdhash e session_id dinamici per la lista fatture
    cmdhash, session_id = get_cmdhash_and_session(session, "list")
    
    payload = {
        "rows": "10000",
        "startrow": "0",
        "count": "false",
        "cmdhash": cmdhash,  # Usiamo il cmdhash dinamico
        "sqlcmd": "gsftw_qfe_dashboard_p_fatture",
        "isclientdb": "false",
        "orderby": "DONODATACE desc",
        "p_CONTENITORE": "RICEV",
        "p_DODATA_FROM": "2025-07-01",
        "p_DODATA_TO": "2025-08-07",
        "p_FLGRSM": "SDI",
        "p_GruppoAzi": "0",
        "m_cCheck": generate_m_cCheck(session_id),
    }

    print("➡️ Recupero elenco fatture...")
    r = session.post(DATA_LIST_URL, data=payload)
    r.raise_for_status()

    try:
        data = r.json()
        return data, session_id
    except Exception:
        print("❌ Risposta non in JSON:", r.text)
        return {}, session_id

# Scarica singola fattura
def get_cmdhash_and_session(session, operation="list"):
    """
    Ottiene il cmdhash e session_id dalla pagina.
    :param session: Sessione requests
    :param operation: Tipo di operazione ("list" per lista fatture, "download" per download fattura)
    :return: (cmdhash, session_id)
    """
    # Prima facciamo una richiesta alla pagina per ottenere il cmdhash corrente
    url = "https://digitalhub2.zucchetti.it/fatelw/jsp/gsftw_pfe_fp.jsp"
    r = session.get(url)
    r.raise_for_status()
    
    # Debug: salviamo la risposta solo se necessario per troubleshooting
    # with open("debug_page.html", "w", encoding="utf-8") as f:
    #     f.write(r.text)
    
    # Estraiamo il session_id (m_cSPPageletId) dalla pagina
    session_match = re.search(r"var m_cSPPageletId = '([a-z0-9]+)';", r.text)
    if session_match:
        session_id = session_match.group(1)
    else:
        session_id = "qej62hczyo"  # fallback
    
    # Cerchiamo tutti i cmdHash nella pagina con pattern più flessibile
    all_hashes = re.findall(r'cmdHash.*?([a-f0-9]{32})', r.text)
    
    if operation == "list":
        # Per la lista fatture, cerchiamo il cmdHash associato a gsftw_qfe_dashboard_p_fatture
        list_pattern = r'cmd=[\'"]gsftw_qfe_dashboard_p_fatture[\'"].*?cmdHash=[\'"]([a-f0-9]{32})[\'"]'
        match = re.search(list_pattern, r.text)
        if match:
            return match.group(1), session_id
        # Fallback: usa il primo hash trovato o quello noto
        fallback = "4c1900e2469fbe4a9ba41d4595623e20"
    else:  # download
        # Per il download, proviamo con diversi hash disponibili
        # Proviamo prima con quello del tuo esempio manuale
        fallback = "f01638c96e58a3608621873fb182d739"
        
        # Se abbiamo trovato hash nella pagina, proviamo il primo disponibile
        if all_hashes:
            return all_hashes[0], session_id
    
    # Se non troviamo il cmdhash, usiamo quello di fallback
    return fallback, session_id

def download_fattura(session, fattura, session_id):
    # Proviamo a usare il cmdhash dall'esempio funzionante
    cmdhash = "8e88587c41718ce4a897df98e118f9b0"  # Dall'esempio funzionante
    
    m_ccheck = generate_m_cCheck(session_id, include_hash=True)
    
    payload = {
        "rows": "1",
        "startrow": "0",
        "count": "false",
        "cmdhash": cmdhash,
        "sqlcmd": "gsftw_qget_dmauthcode",
        "isclientdb": "false",
        "p_DOIDDMS": fattura["DOIDDMS"],
        "m_cCheck": m_ccheck,  # Include l'hash nel m_cCheck
    }
    
    print(f"⬇️ Scarico authcode per DOSERIALE {fattura['DOSERIALE']}...")
    r = session.post(DATA_LIST_URL, data=payload)
    r.raise_for_status()
    
    # Debug rimosso per produzione
    
    try:
        # La risposta potrebbe non essere JSON valido se c'è un errore
        if r.text.startswith('{ERROR:'):
            print(f"❌ Errore dal server: {r.text}")
            print("💡 Suggerimento: La sessione potrebbe essere scaduta. Aggiorna i cookie in cookies.json")
            return
        
        data = r.json()
    except json.JSONDecodeError as e:
        print(f"❌ Errore JSON: {e}")
        print(f"❌ Risposta completa: {r.text}")
        return

    if "Data" not in data or not data["Data"]:
        print(f"⚠️ Nessun file trovato per {fattura['DOSERIALE']}")
        return

    # Check if Data contains the expected structure
    if len(data["Data"]) < 1:
        print(f"⚠️ Nessun dato trovato per {fattura['DOSERIALE']}")
        return
    
    # Check if the first element is a list (success) or string (error)
    if not isinstance(data["Data"][0], list):
        print(f"⚠️ Errore dal server per {fattura['DOSERIALE']}: {data['Data'][0]}")
        return
    
    if len(data["Data"][0]) < 2:
        print(f"⚠️ Struttura dati non valida per {fattura['DOSERIALE']}")
        return

    codice = data["Data"][0][0]
    nome_file = data["Data"][0][1]

    print(f"⬇️ Scarico file: {nome_file} con codice: {codice}")

    # Usiamo l'endpoint corretto trovato nella pagina HTML
    params = {
        "p_VFCODICEID": fattura["DOIDDMS"],  # ID del documento
        "p_VFAUTHCODE": codice,              # Codice di autorizzazione
        "p_InfinityConnect": "N"             # Parametro aggiuntivo
    }
    
    # Debug rimosso per produzione
    
    headers = {
        "User-Agent": session.headers.get("User-Agent", "Mozilla/5.0"),
        "Referer": "https://digitalhub2.zucchetti.it/fatelw/jsp/gsftw_pfe_fp.jsp",
    }
    
    # Facciamo la richiesta GET con i parametri corretti
    r2 = session.get(DOWNLOAD_URL, params=params, headers=headers)
    if r2.status_code == 404:
        print(f"❌ 404 - Codice non valido: {codice}")
        return
    r2.raise_for_status()

    # Crea la cartella di destinazione se non esiste
    os.makedirs(DOWNLOAD_FOLDER, exist_ok=True)
    
    # Percorso completo del file
    file_path = os.path.join(DOWNLOAD_FOLDER, nome_file)
    
    with open(file_path, "wb") as f:
        f.write(r2.content)
    print(f"✔️ Salvato: {file_path}")


# Funzione principale
def main():
    cookies = load_cookies(COOKIES_FILE)
    
    session = requests.Session()
    session.cookies.update(cookies)
    session.headers.update({
        "Content-Type": "application/x-www-form-urlencoded",
        "Referer": "https://digitalhub2.zucchetti.it/fatelw/jsp/gsftw_pfe_fp.jsp",
        "Origin": "https://digitalhub2.zucchetti.it",
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/138.0.0.0 Safari/537.36"
    })

    data, session_id = fetch_fatture(session)
    fields = data.get("Fields")
    rows = data.get("Data", [])

    if not rows:
        print("❌ Nessuna fattura trovata.")
        return

    for i, row in enumerate(rows):
        fattura = dict(zip(fields, row))
        download_fattura(session, fattura, session_id)
        # Scarica tutte le fatture
        pass


if __name__ == "__main__":
    main()
