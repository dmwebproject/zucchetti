import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import xml.etree.ElementTree as ET
import os
import json
from datetime import datetime
import re
from decimal import Decimal, ROUND_HALF_UP
import pandas as pd
import shutil

class DASAnalyzer:
    def __init__(self, root):
        self.root = root
        self.root.title("Analizzatore DAS - Confronto Attive/Passive")
        self.root.geometry("1600x900")
        
        # Variabili
        self.passive_invoices = []
        self.active_invoices = []
        self.matched_das = []
        self.filtered_das = []
        
        # Configurazione stile
        style = ttk.Style()
        style.theme_use('clam')
        
        self.setup_ui()
        self.load_invoices()
        
    def setup_ui(self):
        # Frame principale
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Configurazione grid
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        main_frame.rowconfigure(2, weight=1)
        
        # Header
        header_frame = ttk.Frame(main_frame)
        header_frame.grid(row=0, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 10))
        
        title_label = ttk.Label(header_frame, text="🔄 Analizzatore DAS - Confronto Margini", 
                               font=('Arial', 16, 'bold'))
        title_label.pack(side=tk.LEFT)
        
        # Pulsanti azione
        action_frame = ttk.Frame(header_frame)
        action_frame.pack(side=tk.RIGHT)
        
        ttk.Button(action_frame, text="🔄 Ricarica", 
                  command=self.load_invoices).pack(side=tk.LEFT, padx=2)
        ttk.Button(action_frame, text="📊 Esporta Excel", 
                  command=self.export_to_excel).pack(side=tk.LEFT, padx=2)
        
        # Filtri
        self.setup_filters(main_frame)
        
        # Tabella DAS
        self.setup_table(main_frame)
        
        # Panel dettagli
        self.setup_details_panel(main_frame)
        
        # Status bar
        self.status_var = tk.StringVar()
        status_bar = ttk.Label(main_frame, textvariable=self.status_var, relief=tk.SUNKEN)
        status_bar.grid(row=4, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(5, 0))
        
        # Tooltip info
        info_frame = ttk.Frame(main_frame)
        info_frame.grid(row=5, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(2, 0))
        ttk.Label(info_frame, text="💡 Suggerimento: Fai doppio click su una riga per visualizzare le fatture complete", 
                 font=('Arial', 9), foreground='gray').pack()
        
    def setup_filters(self, parent):
        filter_frame = ttk.LabelFrame(parent, text="🔍 Filtri DAS", padding="10")
        filter_frame.grid(row=1, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 10))
        
        # Configurazione grid per layout responsive
        for i in range(6):
            filter_frame.columnconfigure(i, weight=1)
        
        # RIGA 1: Data e Cerca
        # Data da
        ttk.Label(filter_frame, text="📅 Data da:").grid(row=0, column=0, padx=5, pady=5, sticky=tk.W)
        self.date_from_var = tk.StringVar()
        self.date_from_entry = ttk.Entry(filter_frame, textvariable=self.date_from_var, width=12)
        self.date_from_entry.grid(row=0, column=1, padx=5, pady=5, sticky=(tk.W, tk.E))
        self.date_from_entry.bind('<KeyRelease>', lambda e: self.apply_filters())
        
        # Data a
        ttk.Label(filter_frame, text="📅 Data a:").grid(row=0, column=2, padx=5, pady=5, sticky=tk.W)
        self.date_to_var = tk.StringVar()
        self.date_to_entry = ttk.Entry(filter_frame, textvariable=self.date_to_var, width=12)
        self.date_to_entry.grid(row=0, column=3, padx=5, pady=5, sticky=(tk.W, tk.E))
        self.date_to_entry.bind('<KeyRelease>', lambda e: self.apply_filters())
        
        # Cerca DAS
        ttk.Label(filter_frame, text="🔍 Cerca DAS:").grid(row=0, column=4, padx=5, pady=5, sticky=tk.W)
        self.search_var = tk.StringVar()
        self.search_entry = ttk.Entry(filter_frame, textvariable=self.search_var, width=20)
        self.search_entry.grid(row=0, column=5, padx=5, pady=5, sticky=(tk.W, tk.E))
        self.search_entry.bind('<KeyRelease>', lambda e: self.apply_filters())
        
        # RIGA 2: Dropdown filtri
        # Cedente
        ttk.Label(filter_frame, text="🏢 Cedente:").grid(row=1, column=0, padx=5, pady=5, sticky=tk.W)
        self.cedente_var = tk.StringVar()
        self.cedente_combo = ttk.Combobox(filter_frame, textvariable=self.cedente_var, width=20, state="readonly")
        self.cedente_combo.grid(row=1, column=1, padx=5, pady=5, sticky=(tk.W, tk.E))
        self.cedente_combo.bind('<<ComboboxSelected>>', lambda e: self.apply_filters())
        
        # Prodotto
        ttk.Label(filter_frame, text="📦 Prodotto:").grid(row=1, column=2, padx=5, pady=5, sticky=tk.W)
        self.product_var = tk.StringVar()
        self.product_combo = ttk.Combobox(filter_frame, textvariable=self.product_var, width=20, state="readonly")
        self.product_combo.grid(row=1, column=3, padx=5, pady=5, sticky=(tk.W, tk.E))
        self.product_combo.bind('<<ComboboxSelected>>', lambda e: self.apply_filters())
        
        # Margine minimo
        ttk.Label(filter_frame, text="💰 Margine min %:").grid(row=1, column=4, padx=5, pady=5, sticky=tk.W)
        self.margin_var = tk.StringVar()
        self.margin_entry = ttk.Entry(filter_frame, textvariable=self.margin_var, width=12)
        self.margin_entry.grid(row=1, column=5, padx=5, pady=5, sticky=(tk.W, tk.E))
        self.margin_entry.bind('<KeyRelease>', lambda e: self.apply_filters())
        
        # RIGA 3: Opzioni e Pulsanti
        # Checkbox Solo con margine
        self.only_margin_var = tk.BooleanVar()
        ttk.Checkbutton(filter_frame, text="💹 Solo DAS con margine calcolabile", 
                       variable=self.only_margin_var, 
                       command=self.apply_filters).grid(row=2, column=0, columnspan=2, padx=5, pady=5, sticky=tk.W)
        
        # Checkbox Solo con litri
        self.only_liters_var = tk.BooleanVar()
        ttk.Checkbutton(filter_frame, text="⛽ Solo DAS con litri", 
                       variable=self.only_liters_var, 
                       command=self.apply_filters).grid(row=2, column=2, columnspan=2, padx=5, pady=5, sticky=tk.W)
        
        # Pulsanti
        button_frame = ttk.Frame(filter_frame)
        button_frame.grid(row=2, column=4, columnspan=2, padx=5, pady=5, sticky=tk.E)
        
        ttk.Button(button_frame, text="🔄 Reset", 
                  command=self.reset_filters).pack(side=tk.LEFT, padx=2)
        ttk.Button(button_frame, text="🔍 Applica", 
                  command=self.apply_filters).pack(side=tk.LEFT, padx=2)
        
    def setup_table(self, parent):
        # Frame tabella
        table_frame = ttk.Frame(parent)
        table_frame.grid(row=2, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), padx=(0, 10))
        table_frame.columnconfigure(0, weight=1)
        table_frame.rowconfigure(0, weight=1)
        
        # Treeview - COLONNE RIORGANIZZATE COME RICHIESTO
        columns = ('data_consegna', 'das', 'prodotto', 'cliente', 'litri', 'cedente', 'fatt_passiva', 'fatt_attiva', 'prezzo_acquisto', 'prezzo_vendita', 'margine_euro', 'margine_perc')
        self.tree = ttk.Treeview(table_frame, columns=columns, show='headings', height=20)
        
        # Definizione colonne
        self.tree.heading('data_consegna', text='Data Consegna')
        self.tree.heading('das', text='DAS')
        self.tree.heading('prodotto', text='Prodotto')
        self.tree.heading('cliente', text='Cliente')
        self.tree.heading('litri', text='Litri')
        self.tree.heading('cedente', text='Cedente/Fornitore')
        self.tree.heading('fatt_passiva', text='Fatt. Passiva')
        self.tree.heading('fatt_attiva', text='Fatt. Attiva')
        self.tree.heading('prezzo_acquisto', text='Prezzo Acquisto')
        self.tree.heading('prezzo_vendita', text='Prezzo Vendita')
        self.tree.heading('margine_euro', text='Margine €')
        self.tree.heading('margine_perc', text='Margine %')
        
        # Larghezza colonne
        self.tree.column('data_consegna', width=90)
        self.tree.column('das', width=80)
        self.tree.column('prodotto', width=120)
        self.tree.column('cliente', width=150)
        self.tree.column('litri', width=70)
        self.tree.column('cedente', width=130)
        self.tree.column('fatt_passiva', width=100)
        self.tree.column('fatt_attiva', width=100)
        self.tree.column('prezzo_acquisto', width=90)
        self.tree.column('prezzo_vendita', width=90)
        self.tree.column('margine_euro', width=80)
        self.tree.column('margine_perc', width=80)
        
        # Scrollbar
        scrollbar_v = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.tree.yview)
        scrollbar_h = ttk.Scrollbar(table_frame, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=scrollbar_v.set, xscrollcommand=scrollbar_h.set)
        
        # Grid
        self.tree.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        scrollbar_v.grid(row=0, column=1, sticky=(tk.N, tk.S))
        scrollbar_h.grid(row=1, column=0, sticky=(tk.W, tk.E))
        
        # Bind eventi
        self.tree.bind('<<TreeviewSelect>>', self.on_select_das)
        self.tree.bind('<Double-1>', self.on_double_click_das)
        
    def setup_details_panel(self, parent):
        # Frame dettagli
        details_frame = ttk.LabelFrame(parent, text="📋 Dettagli DAS", padding="5")
        details_frame.grid(row=2, column=1, sticky=(tk.W, tk.E, tk.N, tk.S))
        details_frame.columnconfigure(0, weight=1)
        details_frame.rowconfigure(0, weight=1)
        
        # Text widget per dettagli
        self.details_text = tk.Text(details_frame, wrap=tk.WORD, width=40, height=20)
        details_scrollbar = ttk.Scrollbar(details_frame, orient=tk.VERTICAL, command=self.details_text.yview)
        self.details_text.configure(yscrollcommand=details_scrollbar.set)
        
        self.details_text.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        details_scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))
    
    def parse_xml_invoice(self, file_path, invoice_type="passivo"):
        """Analizza una fattura XML e estrae i dati per l'analisi DAS"""
        try:
            tree = ET.parse(file_path)
            root = tree.getroot()
            
            invoice_data = {
                'file_path': file_path,
                'file_name': os.path.basename(file_path),
                'invoice_type': invoice_type
            }
            
            # Header fattura
            header = root.find('.//FatturaElettronicaHeader')
            if header is not None:
                # Cedente/Prestatore
                cedente = header.find('.//CedentePrestatore')
                if cedente is not None:
                    dati_anag = cedente.find('.//DatiAnagrafici')
                    if dati_anag is not None:
                        # Nome/Denominazione
                        anagrafica = dati_anag.find('.//Anagrafica')
                        if anagrafica is not None:
                            denom = anagrafica.find('Denominazione')
                            if denom is not None and denom.text:
                                invoice_data['issuer_name'] = denom.text.strip()
                            else:
                                # Prova con Nome e Cognome
                                nome = anagrafica.find('Nome')
                                cognome = anagrafica.find('Cognome')
                                if nome is not None and cognome is not None:
                                    invoice_data['issuer_name'] = f"{nome.text} {cognome.text}".strip()
                
                # Cessionario/Committente (cliente per fatture attive)
                cessionario = header.find('.//CessionarioCommittente')
                if cessionario is not None:
                    dati_anag_cess = cessionario.find('.//DatiAnagrafici')
                    if dati_anag_cess is not None:
                        anagrafica_cess = dati_anag_cess.find('.//Anagrafica')
                        if anagrafica_cess is not None:
                            denom_cess = anagrafica_cess.find('Denominazione')
                            if denom_cess is not None and denom_cess.text:
                                invoice_data['client_name'] = denom_cess.text.strip()
                            else:
                                # Prova con Nome e Cognome
                                nome_cess = anagrafica_cess.find('Nome')
                                cognome_cess = anagrafica_cess.find('Cognome')
                                if nome_cess is not None and cognome_cess is not None:
                                    invoice_data['client_name'] = f"{nome_cess.text} {cognome_cess.text}".strip()
            
            # Body fattura
            body = root.find('.//FatturaElettronicaBody')
            if body is not None:
                # Data fattura e numero
                dati_gen = body.find('.//DatiGenerali/DatiGeneraliDocumento')
                if dati_gen is not None:
                    data = dati_gen.find('.//Data')
                    if data is not None:
                        invoice_data['date'] = data.text
                    
                    # Numero fattura
                    numero = dati_gen.find('.//Numero')
                    if numero is not None:
                        invoice_data['invoice_number'] = numero.text
                
                # Linee di dettaglio
                invoice_data['invoice_lines'] = []
                dettaglio_linee = body.findall('.//DatiBeniServizi/DettaglioLinee')
                
                for linea in dettaglio_linee:
                    line_data = {}
                    
                    # Descrizione
                    desc = linea.find('.//Descrizione')
                    if desc is not None:
                        line_data['description'] = desc.text
                    
                    # Quantità
                    qta = linea.find('.//Quantita')
                    if qta is not None:
                        line_data['quantity'] = float(qta.text)
                    
                    # Unità di misura
                    um = linea.find('.//UnitaMisura')
                    if um is not None:
                        line_data['unit_of_measure'] = um.text
                    
                    # Prezzo unitario
                    prezzo_unit = linea.find('.//PrezzoUnitario')
                    if prezzo_unit is not None:
                        line_data['unit_value'] = float(prezzo_unit.text)
                    
                    # AltriDatiGestionali (per Q8)
                    altri_dati_list = []
                    altri_dati_elements = linea.findall('.//AltriDatiGestionali')
                    for altri_dati in altri_dati_elements:
                        tipo_dato = altri_dati.find('TipoDato')
                        rif_testo = altri_dati.find('RiferimentoTesto')
                        
                        if rif_testo is not None and rif_testo.text:
                            altri_dati_list.append({
                                'tipo_dato': tipo_dato.text if tipo_dato is not None else '',
                                'riferimento_testo': rif_testo.text
                            })
                    
                    line_data['altri_dati_gestionali'] = altri_dati_list
                    
                    invoice_data['invoice_lines'].append(line_data)
            
            # Estrai dati DAS e prodotto
            self.extract_das_data(invoice_data)
            
            return invoice_data
            
        except Exception as e:
            print(f"Errore parsing {file_path}: {e}")
            return None
    
    def extract_das_data(self, invoice_data):
        """Estrae prodotti con DAS/DDT dalle linee fattura - SISTEMA AGGIORNATO CON DatiDDT"""
        lines = invoice_data.get('invoice_lines', [])
        invoice_type = invoice_data.get('invoice_type', 'passivo')
        file_path = invoice_data.get('file_path', '')
        
        # Lista dei prodotti trovati nella fattura
        invoice_data['products'] = []
        
        # Identifica se è Q8 per logging specifico (se necessario)
        is_q8 = 'Q8' in invoice_data.get('issuer_name', '').upper()
        
        if invoice_type == 'passivo':
            # Per fatture passive, cerca prima i DatiDDT (Enimoov), poi nelle descrizioni (Geavis)
            try:
                import xml.etree.ElementTree as ET
                tree = ET.parse(file_path)
                root = tree.getroot()
                
                # METODO 1: Cerca DatiDDT nella struttura XML (Enimoov)
                dati_ddt_list = root.findall('.//DatiGenerali//DatiDDT')
                ddt_by_line = {}
                
                for dati_ddt in dati_ddt_list:
                    numero_elem = dati_ddt.find('NumeroDDT')
                    data_elem = dati_ddt.find('DataDDT')
                    rif_linea_elem = dati_ddt.find('RiferimentoNumeroLinea')
                    
                    if numero_elem is not None and rif_linea_elem is not None:
                        numero_ddt = numero_elem.text
                        data_ddt = data_elem.text if data_elem is not None else None
                        linea_num = int(rif_linea_elem.text)
                        
                        ddt_by_line[linea_num] = {
                            'numero': numero_ddt,
                            'data': data_ddt
                        }
                
                # METODO 2: Se non ci sono DatiDDT, cerca nelle descrizioni (Geavis) o AltriDatiGestionali (Q8)
                if not ddt_by_line:
                    # Prima trova tutti i DAS nelle linee
                    das_info = {}
                    for i, line in enumerate(lines, 1):
                        desc = line.get('description', '').upper()
                        
                        # METODO 2A: Cerca nei campi AltriDatiGestionali (Q8 e IP)
                        altri_dati = line.get('altri_dati_gestionali', [])
                        das_found_in_altri_dati = False
                        
                        # Raccogli tutti i dati per linea (per IP che ha NUM.DDT e DATA DDT separati)
                        ddt_data = {}
                        for dati in altri_dati:
                            tipo_dato = dati.get('tipo_dato', '')
                            testo = dati.get('riferimento_testo', '')
                            
                            if tipo_dato == 'NUM.DDT':
                                ddt_data['numero'] = testo
                            elif tipo_dato == 'DATA DDT':
                                ddt_data['data'] = testo
                        
                        # IP: Se ha NUM.DDT, usa quello
                        if 'numero' in ddt_data:
                            numero_ddt = ddt_data['numero'].upper()
                            data_ddt = ddt_data.get('data', None)
                            
                            # Pattern IP passive - estrae DAS da vari formati NUM.DDT
                            ip_patterns = [
                                # Formato standard: 25IT9605448RMO00024O8
                                r'25IT(\d{7})[A-Z0-9]+',  # 25IT9605448... → 9605448 (7 cifre)
                                r'25IT(\d{6})[A-Z0-9]+',  # 25IT605448... → 605448 (6 cifre)
                                
                                # Formato alternativo: 25ITRMO00024O05045524 (DAS alla fine)
                                r'25IT[A-Z0-9]*(\d{6,7})$',  # ...05045524 → 5045524 (6-7 cifre finali)
                                r'25IT[A-Z0-9]*(\d{6,7})[A-Z]$',  # ...5045524R → 5045524 (6-7 cifre prima di lettera finale)
                                
                                # Formato misto: 25IT9830764RMO00024O4
                                r'25IT(\d{7})[A-Z]+\d+[A-Z]+\d*',  # 25IT9830764RMO... → 9830764
                            ]
                            
                            for pattern in ip_patterns:
                                das_match = re.search(pattern, numero_ddt)
                                if das_match:
                                    das_number = das_match.group(1)
                                    
                                    # Normalizza a 6 cifre (rimuovi primo digit se 7 cifre)
                                    if len(das_number) == 7:
                                        das_number = das_number[1:]  # 9605448 → 605448
                                    
                                    das_info[i] = {
                                        'das_number': das_number,
                                        'das_date': data_ddt
                                    }
                                    das_found_in_altri_dati = True
                                    break
                        
                        # Q8: Se non è IP, prova pattern Q8
                        if not das_found_in_altri_dati:
                            for dati in altri_dati:
                                testo = dati.get('riferimento_testo', '').upper()
                                
                                # Pattern Q8 passive
                                q8_patterns = [
                                    r'DAS\s+(\d{6})[A-Z0-9]+\s+Del\s+(\d{1,2}\.\d{1,2}\.\d{4})',
                                    r'DAS\s+(\d{6})[A-Z0-9]+',
                                ]
                                
                                for pattern in q8_patterns:
                                    das_match = re.search(pattern, testo)
                                    if das_match:
                                        das_number = das_match.group(1)  # Q8 già a 6 cifre
                                        das_date = das_match.group(2) if len(das_match.groups()) > 1 else None
                                        
                                        das_info[i] = {
                                            'das_number': das_number,
                                            'das_date': das_date
                                        }
                                        das_found_in_altri_dati = True
                                        break
                                
                                if das_found_in_altri_dati:
                                    break
                        
                        # METODO 2B: Se non trovato in AltriDatiGestionali, cerca nelle descrizioni (Geavis)
                        if not das_found_in_altri_dati:
                            das_patterns = [
                                # Pattern Geavis passive - D. Fisc.
                                r'D\.\s*FISC\.\s*N[rR]\.\s*(\d{6,7})\s+del\s+(\d{1,2}[-/]\d{1,2}[-/]\d{4})',
                                r'D\.\s*FISC\.\s*N[rR]\.\s*(\d{6,7})',
                                # Pattern Geavis passive - Rif. DAS
                                r'RIF\.\s*DAS\s+DAS\s+N[rR]\.\s*\d{2}IT\d(\d{6})[A-Z0-9]*\s+del\s+(\d{1,2}[-/]\d{1,2}[-/]\d{4})',
                                r'RIF\.\s*DAS\s+DAS\s+N[rR]\.\s*\d{2}IT\d(\d{6})[A-Z0-9]*',
                                # Pattern generici
                                r'DAS\s+N[rR]\.\s*\d{2}IT\d(\d{6})[A-Z0-9]*',
                                r'DAS\s+N[rR]\.\s*(\d{6,7})',
                            ]
                            
                            for pattern in das_patterns:
                                das_match = re.search(pattern, desc)
                                if das_match:
                                    das_number = das_match.group(1)
                                    das_date = das_match.group(2) if len(das_match.groups()) > 1 else None
                                    
                                    # Normalizza il numero DAS (6 cifre)
                                    # Per Geavis: 9229080 -> 229080 (rimuovi prima cifra se è 7 cifre)
                                    # Per Enimoov: già estratto a 6 cifre dai pattern IT
                                    if len(das_number) == 7:
                                        das_number = das_number[1:]  # Rimuovi prima cifra: 9229080 -> 229080
                                    elif len(das_number) > 7:
                                        das_number = das_number[:6]  # Tronca a 6 cifre
                                    
                                    das_info[i] = {
                                        'das_number': das_number,
                                        'das_date': das_date
                                    }
                                    break
                    
                    # Poi trova i prodotti e associa il DAS più vicino (stessa logica fatture attive)
                    for i, line in enumerate(lines, 1):
                        desc = line.get('description', '').upper()
                        quantity = line.get('quantity', 0)
                        unit_measure = line.get('unit_of_measure', '').upper()
                        unit_price = line.get('unit_value', 0)
                        
                        # Controlla se questa linea è un prodotto (ha litri e prezzo > 0)
                        is_product = (unit_measure in ['L', 'LITRI', 'LT', 'LITRO'] and 
                                     quantity > 0 and unit_price > 0)
                        
                        if is_product:
                            # Trova il DAS più vicino
                            das_number = None
                            das_date = None
                            
                            # PRIMA: Cerca nella linea corrente (Q8)
                            if i in das_info:
                                das_number = das_info[i]['das_number']
                                das_date = das_info[i]['das_date']
                            
                            # SECONDA: Cerca nelle linee precedenti (Geavis)
                            if not das_number:
                                for j in range(i-1, 0, -1):
                                    if j in das_info:
                                        das_number = das_info[j]['das_number']
                                        das_date = das_info[j]['das_date']
                                        break
                            
                            # TERZA: Se non trovato, cerca nelle linee successive
                            if not das_number:
                                for j in range(i+1, len(lines)+1):
                                    if j in das_info:
                                        das_number = das_info[j]['das_number']
                                        das_date = das_info[j]['das_date']
                                        break
                            
                            if das_number:
                                # Identifica tipo prodotto
                                product_type = None
                                if 'GASOLIO' in desc or 'DIESEL' in desc:
                                    if 'AUTOTRAZIONE' in desc or 'AUTO' in desc:
                                        product_type = 'GASOLIO AUTO'
                                    elif 'AGR' in desc or 'AGRICOLO' in desc:
                                        product_type = 'GASOLIO AGR'
                                    else:
                                        product_type = 'GASOLIO'
                                elif 'BENZINA' in desc:
                                    product_type = 'BENZINA'
                                elif 'HVO' in desc:
                                    product_type = 'HVO'
                                else:
                                    product_type = 'CARBURANTE'  # Generico
                                
                                # Calcola litri per questo prodotto
                                product_liters = quantity if unit_measure in ['L', 'LITRI', 'LT', 'LITRO'] else 0
                                

                                
                                # Crea record prodotto
                                product_data = {
                                    'das_number': das_number,
                                    'das_date': das_date,
                                    'product_type': product_type,
                                    'description': line.get('description', ''),
                                    'quantity': quantity,
                                    'unit_measure': unit_measure,
                                    'unit_price': unit_price,
                                    'total_liters': product_liters,
                                    'line_total': quantity * unit_price if quantity and unit_price else 0,
                                    'line_number': i
                                }
                                
                                invoice_data['products'].append(product_data)
                
                else:
                    # METODO 1: Usa DatiDDT (Enimoov)
                    for i, line in enumerate(lines, 1):
                        if i in ddt_by_line:
                            ddt_info = ddt_by_line[i]
                            das_number = ddt_info['numero']
                            das_date = ddt_info['data']
                            
                            # Normalizza il numero DAS (6 cifre)
                            # Per Geavis: 9229080 -> 229080 (rimuovi prima cifra se è 7 cifre)
                            # Per Enimoov: già estratto a 6 cifre dai pattern IT
                            if len(das_number) == 7:
                                das_number = das_number[1:]  # Rimuovi prima cifra: 9229080 -> 229080
                            elif len(das_number) > 7:
                                das_number = das_number[:6]  # Tronca a 6 cifre
                            
                            desc = line.get('description', '').upper()
                            quantity = line.get('quantity', 0)
                            unit_measure = line.get('unit_of_measure', '').upper()
                            unit_price = line.get('unit_value', 0)
                            
                            # Identifica tipo prodotto
                            product_type = None
                            if 'GASOLIO' in desc or 'DIESEL' in desc:
                                if 'AUTOTRAZIONE' in desc or 'AUTO' in desc:
                                    product_type = 'GASOLIO AUTO'
                                elif 'AGR' in desc or 'AGRICOLO' in desc:
                                    product_type = 'GASOLIO AGR'
                                else:
                                    product_type = 'GASOLIO'
                            elif 'BENZINA' in desc:
                                product_type = 'BENZINA'
                            elif 'HVO' in desc:
                                product_type = 'HVO'
                            else:
                                product_type = 'CARBURANTE'  # Generico
                            
                            # Calcola litri per questo prodotto
                            product_liters = 0
                            if unit_measure in ['L', 'LITRI', 'LT'] and quantity > 0:
                                product_liters = quantity
                            
                            # Crea record prodotto
                            product_data = {
                                'das_number': das_number,
                                'das_date': das_date,
                                'product_type': product_type,
                                'description': line.get('description', ''),
                                'quantity': quantity,
                                'unit_measure': unit_measure,
                                'unit_price': unit_price,
                                'total_liters': product_liters,
                                'line_total': quantity * unit_price if quantity and unit_price else 0,
                                'line_number': i
                            }
                            
                            invoice_data['products'].append(product_data)
                
            except Exception as e:
                print(f"Errore parsing DatiDDT per {file_path}: {e}")
        
        else:  # fatture attive - sistema migliorato per DAS separato dal prodotto
            # Prima trova tutti i DAS nelle linee
            das_info = {}
            for i, line in enumerate(lines, 1):
                desc = line.get('description', '').upper()
                
                das_patterns = [
                    # Con data
                    r'DAS\s+N[rR]\.\s*(\d{6,7})\s+del\s+(\d{1,2}[-/]\d{1,2}[-/]\d{4})',
                    r'DAS:\s*(\d{6,7})\s+del\s+(\d{1,2}[-/]\d{1,2}[-/]\d{4})',
                    r'DAS\s+(\d{6,7})\s+del\s+(\d{1,2}[-/]\d{1,2}[-/]\d{4})',
                    # Pattern con IT (Enimoov)
                    r'DAS\s+N[rR]\.\s*\d{2}IT\d(\d{6})[A-Z0-9]*',
                    # Pattern Geavis passive (nelle descrizioni)
                    r'RIF\.\s*DAS\s+DAS\s+N[rR]\.\s*\d{2}IT\d(\d{6})[A-Z0-9]*\s+del\s+(\d{1,2}[-/]\d{1,2}[-/]\d{4})',
                    r'RIF\.\s*DAS\s+DAS\s+N[rR]\.\s*\d{2}IT\d(\d{6})[A-Z0-9]*',
                    # Senza data
                    r'DAS\s+N[rR]\.\s*(\d{6,7})',
                    r'DAS:\s*(\d{6,7})',
                    r'DAS\s+(\d{6,7})',
                ]
                
                for pattern in das_patterns:
                    das_match = re.search(pattern, desc)
                    if das_match:
                        das_number = das_match.group(1)
                        das_date = das_match.group(2) if len(das_match.groups()) > 1 else None
                        
                        # Normalizza il numero DAS (6 cifre)
                        # Per Geavis: 9229080 -> 229080 (rimuovi prima cifra se è 7 cifre)
                        # Per Enimoov: già estratto a 6 cifre dai pattern IT
                        if len(das_number) == 7:
                            das_number = das_number[1:]  # Rimuovi prima cifra: 9229080 -> 229080
                        elif len(das_number) > 7:
                            das_number = das_number[:6]  # Tronca a 6 cifre
                        
                        das_info[i] = {
                            'das_number': das_number,
                            'das_date': das_date
                        }
                        break
            
            # Poi trova i prodotti e associa il DAS più vicino
            for i, line in enumerate(lines, 1):
                desc = line.get('description', '').upper()
                quantity = line.get('quantity', 0)
                unit_measure = line.get('unit_of_measure', '').upper()
                unit_price = line.get('unit_value', 0)
                
                # Controlla se questa linea è un prodotto (ha litri e prezzo > 0)
                is_product = (unit_measure in ['L', 'LITRI', 'LT', 'LITRO'] and 
                             quantity > 0 and unit_price > 0)
                
                if is_product:
                    # Trova il DAS più vicino (di solito nella linea precedente)
                    das_number = None
                    das_date = None
                    
                    # Cerca nelle linee precedenti (di solito linea 1 ha il DAS)
                    for j in range(i-1, 0, -1):
                        if j in das_info:
                            das_number = das_info[j]['das_number']
                            das_date = das_info[j]['das_date']
                            break
                    
                    # Se non trovato, cerca nelle linee successive
                    if not das_number:
                        for j in range(i+1, len(lines)+1):
                            if j in das_info:
                                das_number = das_info[j]['das_number']
                                das_date = das_info[j]['das_date']
                                break
                    
                    if das_number:  # Solo se abbiamo trovato un DAS
                        # Identifica tipo prodotto
                        product_type = None
                        if 'GASOLIO' in desc or 'DIESEL' in desc:
                            if 'AUTOTRAZIONE' in desc or 'AUTO' in desc:
                                product_type = 'GASOLIO AUTO'
                            elif 'AGR' in desc or 'AGRICOLO' in desc:
                                product_type = 'GASOLIO AGR'
                            else:
                                product_type = 'GASOLIO'
                        elif 'BENZINA' in desc:
                            product_type = 'BENZINA'
                        elif 'HVO' in desc:
                            product_type = 'HVO'
                        else:
                            product_type = 'CARBURANTE'  # Generico
                        
                        # Calcola litri per questo prodotto
                        product_liters = quantity if unit_measure in ['L', 'LITRI', 'LT', 'LITRO'] else 0
                        
                        # Crea record prodotto
                        product_data = {
                            'das_number': das_number,
                            'das_date': das_date,
                            'product_type': product_type,
                            'description': line.get('description', ''),
                            'quantity': quantity,
                            'unit_measure': unit_measure,
                            'unit_price': unit_price,
                            'total_liters': product_liters,
                            'line_total': quantity * unit_price if quantity and unit_price else 0,
                            'line_number': i
                        }
                        
                        invoice_data['products'].append(product_data)
        
        # Per compatibilità con il codice esistente, mantieni i campi principali
        # usando il primo prodotto trovato
        if invoice_data['products']:
            first_product = invoice_data['products'][0]
            invoice_data['das_number'] = first_product['das_number']
            invoice_data['product_type'] = first_product['product_type']
            invoice_data['total_liters'] = sum(p['total_liters'] for p in invoice_data['products'])
            invoice_data['unit_price'] = first_product['unit_price']
        else:
            # Nessun DAS/DDT trovato
            invoice_data['das_number'] = None
            invoice_data['product_type'] = None
            invoice_data['total_liters'] = 0
            invoice_data['unit_price'] = 0
    
    def load_invoices(self):
        """Carica fatture passive e attive, poi le matcha per DAS"""
        print("🔄 Caricamento fatture...")
        
        # Carica fatture passive
        self.passive_invoices = []
        passive_dir = "./fatture"
        if os.path.exists(passive_dir):
            passive_files = [f for f in os.listdir(passive_dir) 
                           if f.lower().endswith(('.xml', '.p7m')) or f.endswith('.XML')]
            
            for filename in passive_files:
                file_path = os.path.join(passive_dir, filename)
                invoice_data = self.parse_xml_invoice(file_path, "passivo")
                if invoice_data:
                    self.passive_invoices.append(invoice_data)
        
        # Carica fatture attive
        self.active_invoices = []
        active_dir = "./fatture_attive"
        if os.path.exists(active_dir):
            active_files = [f for f in os.listdir(active_dir) 
                          if f.lower().endswith(('.xml', '.p7m')) or f.endswith('.XML')]
            
            for filename in active_files:
                file_path = os.path.join(active_dir, filename)
                invoice_data = self.parse_xml_invoice(file_path, "attivo")
                if invoice_data:
                    self.active_invoices.append(invoice_data)
        
        print(f"✅ Caricate {len(self.passive_invoices)} fatture passive e {len(self.active_invoices)} fatture attive")
        
        # Matcha i DAS
        self.match_das()
        
        # Popola filtri e applica
        self.update_filter_combos()
        self.apply_filters()
    
    def match_das(self):
        """Matcha prodotti per numero DAS/DDT - NUOVO SISTEMA MULTI-PRODOTTO"""
        self.matched_das = []
        
        # Crea liste di prodotti per matching
        passive_products = []
        active_products = []
        
        # Estrai tutti i prodotti dalle fatture passive
        for invoice in self.passive_invoices:
            products = invoice.get('products', [])
            for product in products:
                product_copy = product.copy()
                product_copy['source_invoice'] = invoice
                product_copy['invoice_type'] = 'passivo'
                passive_products.append(product_copy)
        
        # Estrai tutti i prodotti dalle fatture attive
        for invoice in self.active_invoices:
            products = invoice.get('products', [])
            for product in products:
                product_copy = product.copy()
                product_copy['source_invoice'] = invoice
                product_copy['invoice_type'] = 'attivo'
                active_products.append(product_copy)
        
        print(f"🔍 Trovati {len(passive_products)} prodotti passivi e {len(active_products)} prodotti attivi")
        

        
        # Matching esatto per numero DAS
        matched_das_numbers = set()
        
        for passive_product in passive_products:
            passive_das = passive_product.get('das_number')
            if not passive_das or passive_das in matched_das_numbers:
                continue
                
            # Cerca corrispondenza nelle fatture attive
            for active_product in active_products:
                active_das = active_product.get('das_number')
                if not active_das or active_das in matched_das_numbers:
                    continue
                
                # Match esatto
                if passive_das == active_das:

                    
                    self.create_product_match(passive_das, passive_product, active_product)
                    matched_das_numbers.add(passive_das)
                    matched_das_numbers.add(active_das)
                    break
                
                # Match parziale (6 cifre)
                elif self.partial_das_match(passive_das, active_das):
                    match_key = f"{passive_das}~{active_das}"
                    self.create_product_match(match_key, passive_product, active_product)
                    matched_das_numbers.add(passive_das)
                    matched_das_numbers.add(active_das)
                    break
        
        print(f"🔗 Matchati {len(self.matched_das)} prodotti per DAS/DDT")
    
    def partial_das_match(self, das1, das2):
        """Controlla se due DAS hanno match parziale intelligente - AGGIORNATO per 6/7 cifre"""
        # Se entrambi sono numeri di 6 o 7 cifre, devono essere identici
        if (re.match(r'^\d{6,7}$', das1) and re.match(r'^\d{6,7}$', das2)):
            return das1 == das2
        
        # Estrai parti numeriche di 6+ cifre da entrambi
        num1 = re.search(r'\d{6,7}', das1)
        num2 = re.search(r'\d{6,7}', das2)
        
        if num1 and num2:
            # Se uno è 6 cifre e l'altro 7, confronta i primi 6
            n1 = num1.group()
            n2 = num2.group()
            
            if len(n1) == 6 and len(n2) == 7:
                return n1 == n2[:6]
            elif len(n1) == 7 and len(n2) == 6:
                return n1[:6] == n2
            else:
                return n1 == n2
        
        # Fallback: controlla sottostringhe di almeno 6 caratteri
        min_len = min(len(das1), len(das2))
        if min_len < 6:
            return False
        
        for length in range(max(6, min_len-2), min_len + 1):
            for i in range(len(das1) - length + 1):
                substring = das1[i:i + length]
                if substring in das2:
                    return True
        return False
    
    def create_product_match(self, das_key, passive_product, active_product):
        """Crea un record di match per prodotto specifico"""
        passive_invoice = passive_product.get('source_invoice', {})
        active_invoice = active_product.get('source_invoice', {})
        
        # Calcola margine basato sui prezzi del prodotto specifico
        passive_price = passive_product.get('unit_price', 0)
        active_price = active_product.get('unit_price', 0)
        
        margin_euro = active_price - passive_price if active_price > 0 and passive_price > 0 else 0
        margin_perc = (margin_euro / passive_price * 100) if passive_price > 0 else 0
        
        match_data = {
            'das_number': das_key,
            'das_date': passive_product.get('das_date') or active_product.get('das_date', ''),
            'data_consegna': passive_product.get('das_date') or active_product.get('das_date', ''),  # Data consegna = data DDT/DAS
            'date': passive_invoice.get('date', ''),  # Data fattura passiva come riferimento
            'cedente': passive_invoice.get('issuer_name', 'N/A'),
            'cliente': active_invoice.get('client_name', 'N/A'),  # Cliente dalla fattura attiva
            'product_type': passive_product.get('product_type', 'N/A'),
            'total_liters': passive_product.get('total_liters', 0),
            'purchase_price': passive_price,
            'sale_price': active_price,
            'margin_euro': margin_euro,
            'margin_perc': margin_perc,
            # Dati del prodotto passivo
            'passive_product': passive_product,
            'passive_invoice': passive_invoice,
            # Dati del prodotto attivo
            'active_product': active_product,
            'active_invoice': active_invoice,
            # Descrizioni prodotti
            'passive_description': passive_product.get('description', 'N/A'),
            'active_description': active_product.get('description', 'N/A'),
        }
        
        self.matched_das.append(match_data)
    
    def create_das_match(self, das_key, passive_invoice, active_invoice):
        """Crea un record di match DAS - METODO DI COMPATIBILITÀ"""
        # Questo metodo è mantenuto per compatibilità ma non dovrebbe essere più usato
        # con il nuovo sistema multi-prodotto
        passive_price = passive_invoice.get('unit_price', 0)
        active_price = active_invoice.get('unit_price', 0)
        
        margin_euro = active_price - passive_price if active_price > 0 and passive_price > 0 else 0
        margin_perc = (margin_euro / passive_price * 100) if passive_price > 0 else 0
        
        match_data = {
            'das_number': das_key,
            'date': passive_invoice.get('date', ''),
            'cedente': passive_invoice.get('issuer_name', 'N/A'),
            'product_type': passive_invoice.get('product_type', 'N/A'),
            'total_liters': passive_invoice.get('total_liters', 0),
            'purchase_price': passive_price,
            'sale_price': active_price,
            'margin_euro': margin_euro,
            'margin_perc': margin_perc,
            'passive_invoice': passive_invoice,
            'active_invoice': active_invoice
        }
        
        self.matched_das.append(match_data)
    
    def update_filter_combos(self):
        """Aggiorna le combobox dei filtri"""
        cedenti = set()
        products = set()
        
        for match in self.matched_das:
            cedente = match.get('cedente', '')
            if cedente and cedente.strip():
                cedenti.add(cedente.strip())
            
            product = match.get('product_type', '')
            if product and product.strip():
                products.add(product.strip())
        
        self.cedente_combo['values'] = [''] + sorted(list(cedenti))
        self.product_combo['values'] = [''] + sorted(list(products))
    
    def apply_filters(self):
        """Applica i filtri ai DAS matchati"""
        cedente_filter = self.cedente_var.get().strip()
        product_filter = self.product_var.get().strip()
        date_from = self.date_from_var.get().strip()
        date_to = self.date_to_var.get().strip()
        search_text = self.search_var.get().strip().lower()
        margin_min = self.margin_var.get().strip()
        only_margin = self.only_margin_var.get()
        only_liters = self.only_liters_var.get()
        
        self.filtered_das = []
        
        for match in self.matched_das:
            # Filtro cedente
            if cedente_filter and cedente_filter not in match.get('cedente', ''):
                continue
            
            # Filtro prodotto
            if product_filter and product_filter not in match.get('product_type', ''):
                continue
            
            # Filtro data
            match_date = match.get('date', '')
            if date_from and match_date < date_from:
                continue
            if date_to and match_date > date_to:
                continue
            
            # Filtro cerca DAS
            if search_text:
                das_text = match.get('das_number', '').lower()
                if search_text not in das_text:
                    continue
            
            # Filtro margine minimo
            if margin_min:
                try:
                    min_margin = float(margin_min)
                    if match.get('margin_perc', 0) < min_margin:
                        continue
                except ValueError:
                    pass
            
            # Filtro solo con margine
            if only_margin:
                if match.get('purchase_price', 0) <= 0 or match.get('sale_price', 0) <= 0:
                    continue
            
            # Filtro solo con litri
            if only_liters:
                if match.get('total_liters', 0) <= 0:
                    continue
            
            self.filtered_das.append(match)
        
        self.update_table()
    
    def reset_filters(self):
        """Reset tutti i filtri"""
        self.cedente_var.set('')
        self.product_var.set('')
        self.date_from_var.set('')
        self.date_to_var.set('')
        self.search_var.set('')
        self.margin_var.set('')
        self.only_margin_var.set(False)
        self.only_liters_var.set(False)
        self.apply_filters()
    
    def update_table(self):
        """Aggiorna la tabella con i DAS filtrati"""
        # Pulisci tabella
        for item in self.tree.get_children():
            self.tree.delete(item)
        
        # Aggiungi DAS matchati
        for match in self.filtered_das:
            # Formatta i valori
            das_display = match.get('das_number', 'N/A')[:15] + "..." if len(match.get('das_number', '')) > 15 else match.get('das_number', 'N/A')
            cedente_display = match.get('cedente', 'N/A')[:20] + "..." if len(match.get('cedente', '')) > 20 else match.get('cedente', 'N/A')
            
            purchase_price = match.get('purchase_price', 0)
            sale_price = match.get('sale_price', 0)
            margin_euro = match.get('margin_euro', 0)
            margin_perc = match.get('margin_perc', 0)
            
            # Colore per margine
            margin_color = "🟢" if margin_perc > 5 else "🟡" if margin_perc > 0 else "🔴"
            
            # Numeri fatture
            passive_inv = match.get('passive_invoice', {})
            active_inv = match.get('active_invoice', {})
            passive_number = passive_inv.get('invoice_number', 'N/A')
            active_number = active_inv.get('invoice_number', 'N/A')
            
            # Cliente
            cliente_display = match.get('cliente', 'N/A')[:25] + "..." if len(match.get('cliente', '')) > 25 else match.get('cliente', 'N/A')
            
            # Data consegna
            data_consegna = match.get('data_consegna', 'N/A')
            if data_consegna and data_consegna != 'N/A':
                # Formatta la data se è in formato ISO
                try:
                    from datetime import datetime
                    if 'T' in data_consegna:
                        data_consegna = data_consegna.split('T')[0]
                    elif len(data_consegna) == 10 and '-' in data_consegna:
                        # Formato YYYY-MM-DD -> DD/MM/YYYY
                        parts = data_consegna.split('-')
                        if len(parts) == 3:
                            data_consegna = f"{parts[2]}/{parts[1]}/{parts[0]}"
                except:
                    pass  # Mantieni il formato originale se non riesci a convertire
            
            self.tree.insert('', 'end', values=(
                data_consegna,                                              # Data Consegna
                das_display,                                                # DAS
                match.get('product_type', 'N/A'),                         # Prodotto
                cliente_display,                                            # Cliente
                f"{match.get('total_liters', 0):.0f} L",                   # Litri
                cedente_display,                                            # Cedente/Fornitore
                passive_number,                                             # Fatt. Passiva
                active_number,                                              # Fatt. Attiva
                f"€ {purchase_price:.6f}" if purchase_price > 0 else "N/A", # Prezzo Acquisto
                f"€ {sale_price:.6f}" if sale_price > 0 else "N/A",        # Prezzo Vendita
                f"€ {margin_euro:.6f}" if margin_euro != 0 else "N/A",     # Margine €
                f"{margin_color} {margin_perc:.2f}%" if margin_perc != 0 else "N/A" # Margine %
            ))
        
        # Aggiorna status
        total_margin = sum(match.get('margin_euro', 0) for match in self.filtered_das)
        avg_margin = sum(match.get('margin_perc', 0) for match in self.filtered_das if match.get('margin_perc', 0) != 0)
        count_with_margin = len([m for m in self.filtered_das if m.get('margin_perc', 0) != 0])
        
        if count_with_margin > 0:
            avg_margin = avg_margin / count_with_margin
        
        status_text = f"Visualizzati {len(self.filtered_das)} DAS matchati"
        if count_with_margin > 0:
            status_text += f" | Margine totale: € {total_margin:.2f} | Margine medio: {avg_margin:.2f}%"
        
        self.status_var.set(status_text)
    
    def on_select_das(self, event):
        """Gestisce la selezione di un DAS"""
        selection = self.tree.selection()
        if not selection:
            return
        
        # Ottieni indice DAS selezionato
        item = self.tree.item(selection[0])
        das_value = item['values'][0]
        das_number = str(das_value).replace("...", "") if das_value else ""  # Rimuovi troncamento
        
        # Trova il DAS corrispondente
        selected_das = None
        for match in self.filtered_das:
            if match.get('das_number', '').startswith(das_number):
                selected_das = match
                break
        
        if selected_das:
            self.show_das_details(selected_das)
    
    def show_das_details(self, das_match):
        """Mostra dettagli del DAS nel panel - AGGIORNATO PER SISTEMA MULTI-PRODOTTO"""
        self.details_text.delete(1.0, tk.END)
        
        passive_inv = das_match.get('passive_invoice', {})
        active_inv = das_match.get('active_invoice', {})
        passive_product = das_match.get('passive_product', {})
        active_product = das_match.get('active_product', {})
        
        # Data DAS se disponibile
        das_date_info = ""
        if das_match.get('das_date'):
            das_date_info = f" (del {das_match.get('das_date')})"
        
        text = f"""🔄 DAS/DDT: {das_match.get('das_number', 'N/A')}{das_date_info}
📅 Data Fattura: {das_match.get('date', 'N/A')}
📦 Prodotto: {das_match.get('product_type', 'N/A')}
⛽ Litri: {das_match.get('total_liters', 0):.0f} L

💰 ANALISI MARGINE:
• Prezzo Acquisto: € {das_match.get('purchase_price', 0):.6f}
• Prezzo Vendita: € {das_match.get('sale_price', 0):.6f}
• Margine: € {das_match.get('margin_euro', 0):.6f}
• Margine %: {das_match.get('margin_perc', 0):.2f}%

📋 DESCRIZIONI PRODOTTO:
• DDT (Passiva): {das_match.get('passive_description', 'N/A')[:100]}{"..." if len(das_match.get('passive_description', '')) > 100 else ""}
• DAS (Attiva): {das_match.get('active_description', 'N/A')[:100]}{"..." if len(das_match.get('active_description', '')) > 100 else ""}

📄 FATTURA PASSIVA (ACQUISTO):
• Numero: {passive_inv.get('invoice_number', 'N/A')}
• File: {passive_inv.get('file_name', 'N/A')}
• Fornitore: {passive_inv.get('issuer_name', 'N/A')}
• Data: {passive_inv.get('date', 'N/A')}

📄 FATTURA ATTIVA (VENDITA):
• Numero: {active_inv.get('invoice_number', 'N/A')}
• File: {active_inv.get('file_name', 'N/A')}
• Cliente: {active_inv.get('issuer_name', 'N/A')} (Romabitumi emette)
• Data: {active_inv.get('date', 'N/A')}"""
        
        self.details_text.insert(1.0, text)
    
    def on_double_click_das(self, event):
        """Gestisce il doppio click per aprire la finestra delle fatture complete"""
        selection = self.tree.selection()
        if not selection:
            return
        
        # Ottieni indice DAS selezionato
        item = self.tree.item(selection[0])
        das_value = item['values'][0]
        das_number = str(das_value).replace("...", "") if das_value else ""
        
        # Trova il DAS corrispondente
        selected_das = None
        for match in self.filtered_das:
            if match.get('das_number', '').startswith(das_number):
                selected_das = match
                break
        
        if selected_das:
            self.show_invoice_viewer(selected_das)
    
    def show_invoice_viewer(self, das_match):
        """Mostra finestra popup con le fatture complete"""
        # Crea finestra popup
        popup = tk.Toplevel(self.root)
        popup.title(f"📄 Fatture DAS: {das_match.get('das_number', 'N/A')}")
        popup.geometry("1200x800")
        popup.transient(self.root)
        popup.grab_set()
        
        # Centra la finestra
        popup.update_idletasks()
        x = (popup.winfo_screenwidth() // 2) - (1200 // 2)
        y = (popup.winfo_screenheight() // 2) - (800 // 2)
        popup.geometry(f"1200x800+{x}+{y}")
        
        # Frame principale
        main_frame = ttk.Frame(popup, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Header con info DAS
        header_frame = ttk.Frame(main_frame)
        header_frame.pack(fill=tk.X, pady=(0, 10))
        
        header_text = f"🔄 DAS: {das_match.get('das_number', 'N/A')} | "
        header_text += f"📦 {das_match.get('product_type', 'N/A')} | "
        header_text += f"⛽ {das_match.get('total_liters', 0):.0f} L | "
        header_text += f"💰 Margine: €{das_match.get('margin_euro', 0):.4f} ({das_match.get('margin_perc', 0):.2f}%)"
        
        ttk.Label(header_frame, text=header_text, font=('Arial', 12, 'bold')).pack()
        
        # Notebook per i tab
        notebook = ttk.Notebook(main_frame)
        notebook.pack(fill=tk.BOTH, expand=True)
        
        # Tab 1: Fattura Passiva
        passive_frame = ttk.Frame(notebook)
        notebook.add(passive_frame, text="📄 Fattura Passiva (Acquisto)")
        
        # Tab 2: Fattura Attiva
        active_frame = ttk.Frame(notebook)
        notebook.add(active_frame, text="📄 Fattura Attiva (Vendita)")
        
        # Popola contenuti
        self.populate_invoice_tab(passive_frame, das_match.get('passive_invoice', {}), "PASSIVA")
        self.populate_invoice_tab(active_frame, das_match.get('active_invoice', {}), "ATTIVA")
        
        # Pulsante chiudi
        close_frame = ttk.Frame(main_frame)
        close_frame.pack(fill=tk.X, pady=(10, 0))
        
        ttk.Button(close_frame, text="❌ Chiudi", 
                  command=popup.destroy).pack(side=tk.RIGHT)
        
        # Pulsante esporta fatture
        ttk.Button(close_frame, text="💾 Esporta XML", 
                  command=lambda: self.export_invoice_files(das_match)).pack(side=tk.RIGHT, padx=(0, 5))
    
    def populate_invoice_tab(self, parent_frame, invoice_data, invoice_type):
        """Popola un tab con i dati completi della fattura"""
        # Frame scrollabile
        canvas = tk.Canvas(parent_frame)
        scrollbar = ttk.Scrollbar(parent_frame, orient="vertical", command=canvas.yview)
        scrollable_frame = ttk.Frame(canvas)
        
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        # Contenuto della fattura
        content_frame = ttk.Frame(scrollable_frame, padding="10")
        content_frame.pack(fill=tk.BOTH, expand=True)
        
        # Informazioni generali
        info_frame = ttk.LabelFrame(content_frame, text=f"ℹ️ Informazioni Generali - {invoice_type}", padding="10")
        info_frame.pack(fill=tk.X, pady=(0, 10))
        
        info_text = f"""📁 File: {invoice_data.get('file_name', 'N/A')}
📄 Numero Fattura: {invoice_data.get('invoice_number', 'N/A')}
📅 Data: {invoice_data.get('date', 'N/A')}
🏢 Emittente: {invoice_data.get('issuer_name', 'N/A')}
🔢 DAS Estratto: {invoice_data.get('das_number', 'N/A')}
📦 Tipo Prodotto: {invoice_data.get('product_type', 'N/A')}
⛽ Litri Totali: {invoice_data.get('total_liters', 0):.2f} L
💰 Prezzo Unitario: €{invoice_data.get('unit_price', 0):.6f}"""
        
        ttk.Label(info_frame, text=info_text, justify=tk.LEFT).pack(anchor=tk.W)
        
        # Linee di dettaglio
        lines_frame = ttk.LabelFrame(content_frame, text="📋 Linee di Dettaglio", padding="10")
        lines_frame.pack(fill=tk.BOTH, expand=True)
        
        # Treeview per le linee
        lines_columns = ('num', 'descrizione', 'quantita', 'um', 'prezzo_unit', 'totale')
        lines_tree = ttk.Treeview(lines_frame, columns=lines_columns, show='headings', height=15)
        
        # Headers
        lines_tree.heading('num', text='#')
        lines_tree.heading('descrizione', text='Descrizione')
        lines_tree.heading('quantita', text='Quantità')
        lines_tree.heading('um', text='U.M.')
        lines_tree.heading('prezzo_unit', text='Prezzo Unit.')
        lines_tree.heading('totale', text='Totale')
        
        # Larghezze colonne
        lines_tree.column('num', width=40)
        lines_tree.column('descrizione', width=400)
        lines_tree.column('quantita', width=80)
        lines_tree.column('um', width=50)
        lines_tree.column('prezzo_unit', width=100)
        lines_tree.column('totale', width=100)
        
        # Scrollbar per le linee
        lines_scrollbar = ttk.Scrollbar(lines_frame, orient=tk.VERTICAL, command=lines_tree.yview)
        lines_tree.configure(yscrollcommand=lines_scrollbar.set)
        
        # Popola le linee
        invoice_lines = invoice_data.get('invoice_lines', [])
        for i, line in enumerate(invoice_lines, 1):
            desc = line.get('description', 'N/A')
            qty = line.get('quantity', 0)
            um = line.get('unit_of_measure', 'N/A')
            unit_price = line.get('unit_value', 0)
            total = qty * unit_price if qty and unit_price else 0
            
            # Evidenzia linee con litri
            if um.upper() in ['L', 'LITRI', 'LT'] and qty > 0:
                desc = f"⛽ {desc}"
            
            lines_tree.insert('', 'end', values=(
                i,
                desc[:80] + "..." if len(desc) > 80 else desc,
                f"{qty:.2f}" if qty else "0",
                um,
                f"€{unit_price:.6f}" if unit_price else "€0.00",
                f"€{total:.2f}" if total else "€0.00"
            ))
        
        # Grid per linee
        lines_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        lines_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # Grid principale
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        # Bind scroll con mouse wheel
        def _on_mousewheel(event):
            canvas.yview_scroll(int(-1*(event.delta/120)), "units")
        canvas.bind_all("<MouseWheel>", _on_mousewheel)
    
    def export_invoice_files(self, das_match):
        """Esporta i file XML delle fatture"""
        try:
            
            # Selezione cartella
            export_dir = filedialog.askdirectory(title="Seleziona cartella per esportare le fatture")
            if not export_dir:
                return
            
            passive_inv = das_match.get('passive_invoice', {})
            active_inv = das_match.get('active_invoice', {})
            
            exported_files = []
            
            # Copia fattura passiva
            if passive_inv.get('file_path'):
                src_path = passive_inv['file_path']
                if os.path.exists(src_path):
                    filename = f"PASSIVA_{das_match.get('das_number', 'UNKNOWN')}_{passive_inv.get('file_name', 'unknown.xml')}"
                    dst_path = os.path.join(export_dir, filename)
                    shutil.copy2(src_path, dst_path)
                    exported_files.append(filename)
            
            # Copia fattura attiva
            if active_inv.get('file_path'):
                src_path = active_inv['file_path']
                if os.path.exists(src_path):
                    filename = f"ATTIVA_{das_match.get('das_number', 'UNKNOWN')}_{active_inv.get('file_name', 'unknown.xml')}"
                    dst_path = os.path.join(export_dir, filename)
                    shutil.copy2(src_path, dst_path)
                    exported_files.append(filename)
            
            if exported_files:
                messagebox.showinfo("Successo", 
                                   f"Esportati {len(exported_files)} file in:\n{export_dir}\n\n" + 
                                   "\n".join(exported_files))
            else:
                messagebox.showwarning("Avviso", "Nessun file trovato da esportare")
                
        except Exception as e:
            messagebox.showerror("Errore", f"Errore durante l'esportazione: {e}")
    
    def export_to_excel(self):
        """Esporta analisi DAS in Excel"""
        if not self.filtered_das:
            messagebox.showwarning("Avviso", "Nessun DAS da esportare")
            return
        
        file_path = filedialog.asksaveasfilename(
            title="Salva analisi DAS Excel",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")]
        )
        
        if not file_path:
            return
        
        try:
            export_data = []
            
            for match in self.filtered_das:
                passive_inv = match.get('passive_invoice', {})
                active_inv = match.get('active_invoice', {})
                
                # Formatta data consegna per Excel
                data_consegna = match.get('data_consegna', '')
                if data_consegna and data_consegna != 'N/A':
                    try:
                        if 'T' in data_consegna:
                            data_consegna = data_consegna.split('T')[0]
                        elif len(data_consegna) == 10 and '-' in data_consegna:
                            parts = data_consegna.split('-')
                            if len(parts) == 3:
                                data_consegna = f"{parts[2]}/{parts[1]}/{parts[0]}"
                    except:
                        pass
                
                row = {
                    'Data Consegna': data_consegna,
                    'DAS': match.get('das_number', ''),
                    'Prodotto': match.get('product_type', ''),
                    'Cliente': match.get('cliente', ''),
                    'Litri': match.get('total_liters', 0),
                    'Cedente/Fornitore': match.get('cedente', ''),
                    'Numero Fattura Passiva': passive_inv.get('invoice_number', ''),
                    'Numero Fattura Attiva': active_inv.get('invoice_number', ''),
                    'Prezzo Acquisto €': match.get('purchase_price', 0),
                    'Prezzo Vendita €': match.get('sale_price', 0),
                    'Margine €': match.get('margin_euro', 0),
                    'Margine %': match.get('margin_perc', 0),
                    'Data Fattura Passiva': passive_inv.get('date', ''),
                    'Data Fattura Attiva': active_inv.get('date', ''),
                    'File Fattura Passiva': passive_inv.get('file_name', ''),
                    'File Fattura Attiva': active_inv.get('file_name', ''),
                    'Descrizione Passiva': match.get('passive_description', ''),
                    'Descrizione Attiva': match.get('active_description', '')
                }
                
                export_data.append(row)
            
            # Crea DataFrame e esporta
            df = pd.DataFrame(export_data)
            
            with pd.ExcelWriter(file_path, engine='openpyxl') as writer:
                df.to_excel(writer, sheet_name='Analisi DAS', index=False)
                
                # Formattazione
                workbook = writer.book
                worksheet = writer.sheets['Analisi DAS']
                
                from openpyxl.styles import Font, PatternFill
                header_font = Font(bold=True, color="FFFFFF")
                header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
                
                for cell in worksheet[1]:
                    cell.font = header_font
                    cell.fill = header_fill
                
                # Auto-adjust column widths
                for column in worksheet.columns:
                    max_length = 0
                    column_letter = column[0].column_letter
                    for cell in column:
                        try:
                            if len(str(cell.value)) > max_length:
                                max_length = len(str(cell.value))
                        except:
                            pass
                    adjusted_width = min(max_length + 2, 30)
                    worksheet.column_dimensions[column_letter].width = adjusted_width
            
            messagebox.showinfo("Successo", 
                               f"Esportati {len(export_data)} DAS in:\n{os.path.basename(file_path)}")
            
        except Exception as e:
            messagebox.showerror("Errore", f"Errore esportazione: {e}")

def main():
    root = tk.Tk()
    app = DASAnalyzer(root)
    root.mainloop()

if __name__ == "__main__":
    main()