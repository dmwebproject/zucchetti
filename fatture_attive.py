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
DOWNLOAD_FOLDER = "./fatture_attive"  # Cartella di destinazione per le fatture attive

# Funzione per caricare i cookie salvati
def load_cookies(filename):
    with open(filename, "r", encoding="utf-8") as f:
        return {c['name']: c['value'] for c in json.load(f)}

# Generatore dinamico del parametro m_cCheck per fatture attive
def generate_m_cCheck_attive(session_id, include_hash=False):
    now = datetime.now()
    timestamp = now.strftime("%Y%m%d%H%M%S")
    millis = str(int(time.time() * 1000))
    
    # Prefissi dall'esempio fornito per le attive
    if include_hash:
        prefix = "kprbvcy2t1"  # Prefisso per download dall'esempio
        hash_value = "8e75ec1126df32ba"  # Hash per download dall'esempio
    else:
        prefix = "jjbjd28fq8"  # Prefisso per lista dall'esempio
        hash_value = "bb329eb2b2b5592d"  # Hash per lista dall'esempio
    
    # Replica la struttura vista nel traffico di rete per le attive
    base = f"{prefix}{timestamp}https://digitalhub2.zucchetti.it:/fatelw/{millis}~{session_id}"
    if include_hash:
        return f"{base} {hash_value}"
    else:
        return f"{base} {hash_value}"  # Per le attive sembra che anche la lista abbia l'hash

# Scarica la lista fatture attive
def fetch_fatture_attive(session):
    # Otteniamo il cmdhash e session_id dinamici per la lista fatture attive
    cmdhash, session_id = get_cmdhash_and_session_attive(session, "list")
    
    payload = {
        "rows": "10000",
        "startrow": "0",
        "count": "false",
        "cmdhash": cmdhash,
        "sqlcmd": "gsftw_qfe_fa_dashboard",  # Comando per fatture attive
        "isclientdb": "false",
        "orderby": "DODATA desc",
        "p_DSCODICE": "",
        "p_CONTENITORE": "ITERC",  # ITERC per attive vs RICEV per passive
        "p_CECODICE": "",
        "p_FLGB2B": "B2B",
        "p_DODATA_FROM": "2025-07-01",
        "p_DODATA_TO": "2025-08-08", 
        "p_DONUMERO": "",
        "p_DOTRCODDEST": "",
        "p_DOCCRAGSOC": "",
        "p_DOTRFILEGEST": "",
        "p_DOTRFILESDI": "",
        "p_DOUPLOADCOMPANY": "",
        "p_docEmesso": "",
        "p_docInSos": "",
        "p_docStorico": "",
        "p_docSospesi": "",
        "p_GruppoAzi": "0",
        "m_cCheck": generate_m_cCheck_attive(session_id),
    }

    print("➡️ Recupero elenco fatture ATTIVE...")
    r = session.post(DATA_LIST_URL, data=payload)
    r.raise_for_status()

    try:
        data = r.json()
        return data, session_id
    except Exception:
        print("❌ Risposta non in JSON:", r.text)
        return {}, session_id

# Ottiene cmdhash e session_id per fatture attive
def get_cmdhash_and_session_attive(session, operation="list"):
    """
    Ottiene il cmdhash e session_id dalla pagina per fatture attive.
    :param session: Sessione requests
    :param operation: Tipo di operazione ("list" per lista fatture, "download" per download fattura)
    :return: (cmdhash, session_id)
    """
    # Facciamo una richiesta alla pagina delle fatture attive
    url = "https://digitalhub2.zucchetti.it/fatelw/jsp/gsftw_pfe_fa.jsp"  # Pagina fatture attive
    r = session.get(url)
    r.raise_for_status()
    
    # Estraiamo il session_id (m_cSPPageletId) dalla pagina
    session_match = re.search(r"var m_cSPPageletId = '([a-z0-9]+)';", r.text)
    if session_match:
        session_id = session_match.group(1)
    else:
        session_id = "qy5ifrqphhczd6"  # fallback dall'esempio
    
    # Cerchiamo tutti i cmdHash nella pagina
    all_hashes = re.findall(r'cmdHash.*?([a-f0-9]{32})', r.text)
    
    if operation == "list":
        # Per la lista fatture attive, cerchiamo il cmdHash associato a gsftw_qfe_fa_dashboard
        list_pattern = r'cmd=[\'"]gsftw_qfe_fa_dashboard[\'"].*?cmdHash=[\'"]([a-f0-9]{32})[\'"]'
        match = re.search(list_pattern, r.text)
        if match:
            return match.group(1), session_id
        # Fallback dall'esempio fornito
        fallback = "cb2d0a4f7568e7fa54c275ee61e43fdc"
    else:  # download
        # Per il download, usiamo l'hash dall'esempio
        fallback = "93c082d015c7d885fbe1ba9644a3af64"
        
        # Se abbiamo trovato hash nella pagina, proviamo il primo disponibile
        if all_hashes:
            return all_hashes[0], session_id
    
    # Se non troviamo il cmdhash, usiamo quello di fallback
    return fallback, session_id

def download_fattura_attiva(session, fattura, session_id):
    # Usiamo il cmdhash dall'esempio per download
    cmdhash = "93c082d015c7d885fbe1ba9644a3af64"
    
    m_ccheck = generate_m_cCheck_attive(session_id, include_hash=True)
    
    payload = {
        "rows": "1",
        "startrow": "0",
        "count": "false",
        "cmdhash": cmdhash,
        "sqlcmd": "gsftw_qget_dmauthcode",  # Stesso comando per il download
        "isclientdb": "false",
        "p_DOIDDMS": fattura["DOIDDMS"],
        "m_cCheck": m_ccheck,
    }
    
    print(f"⬇️ Scarico authcode per fattura attiva DOSERIALE {fattura['DOSERIALE']}...")
    r = session.post(DATA_LIST_URL, data=payload)
    r.raise_for_status()
    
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

    print(f"⬇️ Scarico file attivo: {nome_file} con codice: {codice}")

    # Usiamo l'endpoint corretto
    params = {
        "p_VFCODICEID": fattura["DOIDDMS"],  # ID del documento
        "p_VFAUTHCODE": codice,              # Codice di autorizzazione
        "p_InfinityConnect": "N"             # Parametro aggiuntivo
    }
    
    headers = {
        "User-Agent": session.headers.get("User-Agent", "Mozilla/5.0"),
        "Referer": "https://digitalhub2.zucchetti.it/fatelw/jsp/gsftw_pfe_fa.jsp",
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
        "Referer": "https://digitalhub2.zucchetti.it/fatelw/jsp/gsftw_pfe_fa.jsp",
        "Origin": "https://digitalhub2.zucchetti.it",
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/138.0.0.0 Safari/537.36"
    })

    data, session_id = fetch_fatture_attive(session)
    fields = data.get("Fields")
    rows = data.get("Data", [])

    if not rows:
        print("❌ Nessuna fattura attiva trovata.")
        return

    print(f"✅ Trovate {len(rows)} fatture attive")

    for i, row in enumerate(rows):
        fattura = dict(zip(fields, row))
        print(f"📄 Processando fattura {i+1}/{len(rows)}: {fattura.get('DOSERIALE', 'N/A')}")
        download_fattura_attiva(session, fattura, session_id)

if __name__ == "__main__":
    main()