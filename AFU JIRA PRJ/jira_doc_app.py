import pandas as pd
import os
import re
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from jira import JIRA
from datetime import datetime
import threading
import sys
import config_loader

# === CONFIGURAZIONE JIRA (Caricata via config_loader) ===
JIRA_URL = config_loader.JIRA_URL
DEFAULT_EMAIL = config_loader.JIRA_EMAIL
API_TOKEN = config_loader.JIRA_TOKEN

def map_priority(prio_val):
    p = str(prio_val).strip().lower()
    mapping = {
        'bloccante': 'Bloccante',
        'blocker': 'Bloccante',
        'critico': 'Critico',
        'critical': 'Critico',
        'grave': 'Critico',
        'high': 'High',
        'alta': 'High',
        'alto': 'High',
        'highest': 'High',
        'medium': 'Medium',
        'media': 'Medium',
        'medio': 'Medium',
        'mediun': 'Medium',
        'low': 'Low',
        'bassa': 'Low',
        'basso': 'Low',
        'lowest': 'Low'
    }
    return mapping.get(p, 'Medium')


def get_row_value(row, possible_names, default=""):
    for name in possible_names:
        if name in row:
            return row[name]
    # Fallback to case-insensitive and whitespace-insensitive search
    for k in row.keys():
        k_clean = str(k).strip().lower().replace('\n', ' ')
        for name in possible_names:
            name_clean = str(name).strip().lower().replace('\n', ' ')
            if k_clean == name_clean or k_clean.startswith(name_clean) or name_clean.startswith(k_clean):
                return row[k]
    return default


def extract_labels(row):
    """
    Estrae le etichette dalle colonne: Labels, Service, Tipo Documento, Platform, Mail, Nexi Validator, Procedure.
    Supporta i nomi delle colonne con o senza a capo e descrizione (es. 'Service\n\nEtichette').
    Ogni colonna può contenere più etichette separate da ';'.
    Restituisce una lista di stringhe (case originale, spazi sostituiti da '_').
    """
    labels_list = []
    
    # Estrae labels dalla colonna Labels con prefisso 'Plt:' (Piattaforma Anno)
    labels_val = get_row_value(row, ['Labels', 'Labels\n\nEtichette', 'Labels Etichette', 'Etichette'], default="")
    labels_val_str = str(labels_val).strip()
    if labels_val_str and labels_val_str.lower() not in ('nan', 'none', ''):
        for lbl in labels_val_str.split(';'):
            l_clean = lbl.strip().replace(' ', '_')
            if l_clean:
                # Rimuove eventuale prefisso numerico già presente
                l_clean = re.sub(r'^\d+\.', '', l_clean)
                # Aggiunge il prefisso 'Plt:' se non è già presente
                if not l_clean.startswith("Plt:"):
                    l_clean = f"Plt:{l_clean}"
                labels_list.append(l_clean)

    # Ordine convenuto: Prc, Plt, Srv, Tdc, Nvl, Mail
    # Jira rispetta l'ordine di inserimento delle label
    label_mappings = [
        ('Prc',  ['Procedure', 'Procedure\n\nEtichette', 'Procedure Etichette']),
        ('Plt',  ['Platform', 'Platform\n\nEtichette', 'Platform Etichette']),
        ('Tdc',  ['Tipo Documento', 'Tipo Documento\n\nEtichette', 'Tipo Documento Etichette']),
        ('Nvl',  ['Nexi Validator', 'Nexi Validator\n\nEtichette', 'Nexi Validator Etichette']),
        ('Mail', ['Mail', 'Mail\n\nEtichette', 'Mail Etichette'])
    ]
    
    for prefix, possible_names in label_mappings:
        val = get_row_value(row, possible_names, default="")
        val_str = str(val).strip()
        if val_str and val_str.lower() not in ('nan', 'none', ''):
            for lbl in val_str.split(';'):
                l_clean = lbl.strip().replace(' ', '_')
                if l_clean:
                    # Rimuove eventuale prefisso numerico già presente (es. "1.Prc:DC")
                    l_clean = re.sub(r'^\d+\.', '', l_clean)
                    # Aggiunge il prefisso se non è già presente
                    if not l_clean.startswith(f"{prefix}:"):
                        l_clean = f"{prefix}:{l_clean}"
                    labels_list.append(l_clean)

    # Etichette Task: derivate da Approver e Mail (riga 19 tabella conversione)
    # Se 'Approver' o 'Mail' contengono 'NEXI' → 'Task:NEXI'
    # Se 'Approver' o 'Mail' contengono 'EBACL' → 'Task:EBACL'
    approver_val = str(get_row_value(row, ['Approver', 'Approver\n\nApproval Group', 'Approval Group'], default="")).strip().upper()
    mail_val = str(get_row_value(row, ['Mail', 'Mail\n\nEtichette', 'Mail Etichette'], default="")).strip().upper()
    combined = f"{approver_val};{mail_val}"
    if 'NEXI' in combined and 'Task:NEXI' not in labels_list:
        labels_list.append('Task:NEXI')
    if 'EBACL' in combined and 'Task:EBACL' not in labels_list:
        labels_list.append('Task:EBACL')

    return labels_list



def parse_and_format_date(val):
    if pd.isnull(val):
        return None
    if isinstance(val, (datetime, pd.Timestamp)):
        return val.strftime('%Y-%m-%d')
    s = str(val).strip()
    if not s or s.lower() in ('nan', 'none'):
        return None
    try:
        # Se inizia con l'anno (4 cifre), non applichiamo dayfirst=True
        if re.match(r'^\d{4}', s):
            dt = pd.to_datetime(s, dayfirst=False, errors='coerce')
        else:
            dt = pd.to_datetime(s, dayfirst=True, errors='coerce')
        if pd.notnull(dt):
            return dt.strftime('%Y-%m-%d')
    except Exception:
        pass
    return None


class SheetSelectionDialog(tk.Toplevel):
    """Dialog modale per selezione foglio Excel."""
    def __init__(self, parent, sheets, last_sheet=None):
        super().__init__(parent)
        self.title("Selezione Foglio")
        self.geometry("380x180")
        self.resizable(False, False)
        self.result = None
        self.transient(parent)
        self.grab_set()

        font_family = "Segoe UI" if sys.platform == "win32" else "Helvetica Neue"

        frame = ttk.Frame(self, padding="20")
        frame.pack(expand=True, fill=tk.BOTH)

        ttk.Label(frame, text="Seleziona il foglio da caricare:", font=(font_family, 10, "bold")).pack(pady=(0, 10))

        self.combo = ttk.Combobox(frame, values=sheets, state="readonly", font=(font_family, 10))
        if last_sheet and last_sheet in sheets:
            self.combo.set(last_sheet)
        elif sheets:
            self.combo.set(sheets[0])
        self.combo.pack(pady=5, fill=tk.X)

        btn_frame = ttk.Frame(frame)
        btn_frame.pack(pady=(15, 0))
        ttk.Button(btn_frame, text="Annulla", command=self.destroy).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="OK", command=self.on_ok).pack(side=tk.LEFT, padx=5)

        self.protocol("WM_DELETE_WINDOW", self.destroy)
        self.update_idletasks()
        x = (self.winfo_screenwidth() // 2) - (self.winfo_width() // 2)
        y = (self.winfo_screenheight() // 2) - (self.winfo_height() // 2)
        self.geometry(f'+{x}+{y}')

    def on_ok(self):
        self.result = self.combo.get()
        self.destroy()

    def show(self):
        self.wait_window()
        return self.result


class JiraDocApp:
    def __init__(self, root):
        self.root = root
        self.root.title("AFU JIRA - Acquisizione DOC")
        self.root.geometry("1400x900")

        # Gestione stato massimizzato cross-platform
        try:
            if sys.platform == "win32":
                self.root.state('zoomed')
            else:
                self.root.attributes('-zoomed', True)
        except Exception:
            pass

        self.root.configure(bg="#eff3f7")

        # Stile moderno con font cross-platform
        font_family = "Segoe UI" if sys.platform == "win32" else "Helvetica Neue"
        font_tree = (font_family, 9) if sys.platform == "win32" else (font_family, 10)
        font_header = (font_family, 10, "bold") if sys.platform == "win32" else (font_family, 12, "bold")

        style = ttk.Style()
        style.theme_use('clam')
        style.configure("Treeview", rowheight=26, font=font_tree)
        style.configure("Treeview.Heading", font=font_header)
        style.configure("TFrame", background="#eff3f7")
        style.configure("TLabelframe", background="#ffffff", borderwidth=1, relief="flat")
        style.configure("TLabelframe.Label", background="#ffffff", font=(font_family, 11, "bold"), foreground="#102a43")
        style.configure("TButton", font=(font_family, 10, "bold"), padding=10)
        style.configure("Action.TButton", font=(font_family, 10, "bold"), padding=10, foreground="#ffffff", background="#2563eb")
        style.map("Action.TButton",
                     background=[('active', '#1d4ed8'), ('pressed', '#1e40af')],
                     foreground=[('disabled', '#cbd5e1')])
        style.configure("Secondary.TButton", font=(font_family, 10, "bold"), padding=10, foreground="#102a43", background="#e2e8f0")
        style.map("Secondary.TButton",
                     background=[('active', '#cbd5e1'), ('pressed', '#94a3b8')])
        style.configure("Accent.TButton", font=(font_family, 10, "bold"), foreground="white", background="#2563eb")
        style.map("Accent.TButton",
                     background=[('active', '#1d4ed8'), ('pressed', '#1e40af')])

        self.excel_path = None
        self.input_df = None
        self.last_sheet = None      # Memoria dell'ultimo foglio selezionato
        self.current_sheet = None   # Foglio attualmente caricato

        # Determina la cartella dell'applicazione
        if getattr(sys, 'frozen', False):
            self.app_dir = os.path.dirname(sys.executable)
        else:
            self.app_dir = os.path.dirname(os.path.abspath(__file__))

        # Carica l'ultimo file selezionato, se presente
        self.last_file_cache_path = os.path.join(self.app_dir, 'last_doc_file.txt')
        self.last_sheet_cache_path = os.path.join(self.app_dir, 'last_doc_sheet.txt')
        if os.path.exists(self.last_file_cache_path):
            try:
                with open(self.last_file_cache_path, 'r', encoding='utf-8') as f:
                    saved_path = f.read().strip()
                    if os.path.exists(saved_path):
                        self.excel_path = saved_path
            except Exception:
                pass
        if os.path.exists(self.last_sheet_cache_path):
            try:
                with open(self.last_sheet_cache_path, 'r', encoding='utf-8') as f:
                    self.last_sheet = f.read().strip()
            except Exception:
                pass

        self.create_widgets()

        # Caricamento automatico all'avvio se c'è un file salvato
        if self.excel_path:
            self.root.after(100, self._load_cached_file)

    def _load_cached_file(self):
        if self.excel_path and os.path.exists(self.excel_path):
            self.log(f"Caricamento automatico ultimo file: {os.path.basename(self.excel_path)}")
            self._select_and_load_sheet()

    def create_widgets(self):
        font_family = "Segoe UI" if sys.platform == "win32" else "Helvetica Neue"

        # 1. HEADER (Selezione e Config) - Ancorato in ALTO
        top_container = ttk.Frame(self.root, padding="15")
        top_container.pack(side=tk.TOP, fill=tk.X)

        # Selezione File
        file_frame = ttk.LabelFrame(top_container, text=" 1. Selezione File di Input ", padding="10")
        file_frame.pack(side=tk.LEFT, fill=tk.Y, padx=5)
        init_val = os.path.basename(self.excel_path) if self.excel_path else "Nessun file selezionato"
        self.path_var = tk.StringVar(value=init_val)
        ttk.Entry(file_frame, textvariable=self.path_var, width=40, state='readonly').pack(side=tk.LEFT, padx=5)
        ttk.Button(file_frame, text="Sfoglia...", command=self.browse_file).pack(side=tk.LEFT, padx=(0, 5))
        # Etichetta foglio corrente
        self.sheet_var = tk.StringVar(value="")
        ttk.Label(file_frame, textvariable=self.sheet_var, foreground="#0056b3", font=(font_family, 9, "bold")).pack(side=tk.LEFT, padx=5)

        # Configurazione Parametri Globali
        config_frame = ttk.LabelFrame(top_container, text=" 2. Parametri Globali ", padding="10")
        config_frame.pack(side=tk.LEFT, fill=tk.Y, padx=5)
        ttk.Label(config_frame, text="Project Key:").pack(side=tk.LEFT, padx=5)
        self.project_var = tk.StringVar(value="IAG")
        ttk.Combobox(config_frame, textvariable=self.project_var, values=["IAG", "IAFC", "ICL"], width=10, state='readonly').pack(side=tk.LEFT, padx=5)
        ttk.Label(config_frame, text="Richiedente (Email):").pack(side=tk.LEFT, padx=5)
        self.requester_var = tk.StringVar(value=DEFAULT_EMAIL)
        ttk.Entry(config_frame, textvariable=self.requester_var, width=35).pack(side=tk.LEFT, padx=5)

        # 2. FOOTER (Log, Button Upload, Detail) - Ancorato in BASSO
        footer_container = ttk.Frame(self.root, padding="15")
        footer_container.pack(side=tk.BOTTOM, fill=tk.X)

        # Bottone Caricamento Finale
        self.btn_upload = ttk.Button(footer_container, text="Acquisizione dati in JIRA (Epics & Tasks)",
                                     command=self.start_upload, state='disabled', style="Accent.TButton")
        self.btn_upload.pack(side=tk.BOTTOM, pady=10, fill=tk.X)

        # Area Log
        self.log_text = tk.Text(footer_container, height=6, state='disabled', wrap='word',
                                font=("Consolas", 8), bg="#f1f3f5", fg="#495057", borderwidth=0)
        self.log_text.pack(side=tk.BOTTOM, fill=tk.X, pady=2)

        # Area Dettaglio
        detail_frame = ttk.LabelFrame(footer_container, text=" Dettaglio Riga Selezionata ", padding="10")
        detail_frame.pack(side=tk.BOTTOM, fill=tk.X, pady=5)
        font_detail = (font_family, 9) if sys.platform == "win32" else (font_family, 10)
        self.detail_text = tk.Text(detail_frame, height=4, state='disabled', wrap='word',
                                   font=font_detail, bg="#ffffff", borderwidth=1, relief="solid")
        self.detail_text.pack(fill=tk.X)

        # 3. CENTRO (Anteprima dati) - Prende lo spazio residuo
        frame_input = ttk.LabelFrame(self.root, padding="5")
        frame_input.pack(fill=tk.BOTH, expand=True, padx=15, pady=5)

        header_3 = ttk.Frame(frame_input)
        header_3.pack(fill=tk.X, pady=(0, 5))
        font_sub = (font_family, 10, "bold") if sys.platform == "win32" else (font_family, 11, "bold")
        ttk.Label(header_3, text="3. Anteprima Dati di Input", font=font_sub, foreground="#0056b3").pack(side=tk.LEFT)

        self.tree_input = self.create_treeview(frame_input)

    def create_treeview(self, parent):
        cols = ["Summary", "Description", "Issue Type", "Priority", "Richiedente",
                "Servizio", "Labels", "Release", "Delivery Date", "Effective Delivery Date", 
                "Validation Date", "Effective End Date", "Approval Group", "Owner", "Project Key"]
        container = ttk.Frame(parent)
        container.pack(fill=tk.BOTH, expand=True)

        tree = ttk.Treeview(container, columns=cols, show='headings', height=15)

        yscroll = ttk.Scrollbar(container, orient=tk.VERTICAL, command=tree.yview)
        xscroll = ttk.Scrollbar(parent, orient=tk.HORIZONTAL, command=tree.xview)
        tree.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)

        for col in cols:
            tree.heading(col, text=col)
            if col == "Summary":       width = 250
            elif col == "Description": width = 300
            elif col == "Labels":      width = 250
            elif col == "Servizio":    width = 150
            elif "Date" in col:        width = 120
            else:                      width = 110
            tree.column(col, width=width, minwidth=80)

        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        yscroll.pack(side=tk.RIGHT, fill=tk.Y)
        xscroll.pack(side=tk.BOTTOM, fill=tk.X)

        tree.bind("<<TreeviewSelect>>", self.on_tree_select)
        return tree

    def on_tree_select(self, event):
        tree = event.widget
        selected = tree.selection()
        if not selected:
            return
        item = tree.item(selected[0])
        values = item['values']
        if len(values) > 1:
            desc = values[1]
            self.detail_text.config(state='normal')
            self.detail_text.delete("1.0", tk.END)
            self.detail_text.insert(tk.END, desc)
            self.detail_text.config(state='disabled')

    def log(self, message):
        timestamp = datetime.now().strftime("[%H:%M:%S]")
        self.log_text.config(state='normal')
        self.log_text.insert(tk.END, f"{timestamp} {message}\n")
        self.log_text.see(tk.END)
        self.log_text.config(state='disabled')

    # -----------------------------------------------------------------------
    # Selezione file e foglio
    # -----------------------------------------------------------------------

    def browse_file(self):
        initial_dir = os.path.dirname(self.excel_path) if self.excel_path and os.path.exists(self.excel_path) else None
        file_path = filedialog.askopenfilename(
            parent=self.root,
            title="Seleziona il file di input (DOC)",
            initialdir=initial_dir,
            filetypes=[("Excel files", "*.xlsx *.xls")]
        )
        if file_path:
            self.excel_path = file_path
            self.path_var.set(os.path.basename(file_path))
            
            # Salva il percorso nel file cache
            try:
                with open(self.last_file_cache_path, 'w', encoding='utf-8') as f:
                    f.write(file_path)
            except Exception:
                pass
                
            self._select_and_load_sheet()

    def _select_and_load_sheet(self):
        """Mostra la dialog di selezione foglio (se ce n'è più di uno) e carica i dati."""
        try:
            xl = pd.ExcelFile(self.excel_path, engine='openpyxl')
            sheets = xl.sheet_names
            xl.close()

            if len(sheets) == 1:
                # Un solo foglio: carica direttamente
                self.current_sheet = sheets[0]
                self.last_sheet = sheets[0]
            else:
                dialog = SheetSelectionDialog(self.root, sheets, self.last_sheet)
                selected = dialog.show()
                if not selected:
                    return  # Utente ha annullato
                self.current_sheet = selected
                self.last_sheet = selected

            # Salva il foglio selezionato nella cache
            try:
                with open(self.last_sheet_cache_path, 'w', encoding='utf-8') as f:
                    f.write(self.current_sheet)
            except Exception:
                pass

            self.sheet_var.set(f"Foglio: {self.current_sheet}")
            self.load_input_data()

        except Exception as e:
            messagebox.showerror("Errore", f"Impossibile aprire il file:\n{e}")

    # -----------------------------------------------------------------------
    # Caricamento dati dal foglio selezionato
    # -----------------------------------------------------------------------

    def load_input_data(self):
        try:
            raw_df = pd.read_excel(self.excel_path, sheet_name=self.current_sheet, engine="openpyxl")
            self.log(f"Caricato: {os.path.basename(self.excel_path)}  |  Foglio: {self.current_sheet}")

            mapped_rows = []
            for _, row in raw_df.iterrows():
                summary = str(get_row_value(row, ['Summary'], '')).strip()
                if not summary or summary.lower() in ['nan', '0', '0.0', 'none']:
                    break

                desc = str(get_row_value(row, ['Description', 'Descrizion', 'Descrizione'], '')).strip()
                if desc.lower() in ('nan', 'none'):
                    desc = ''

                # Etichette: case originale, spazi → '_', separate da ';' nelle celle
                labels_list = extract_labels(row)
                
                # Gestione colonna "Errata SI/NO"
                errata_val = get_row_value(row, ['Errata SI/NO', 'Errata'], '')
                if str(errata_val).strip().upper() == 'SI':
                    if 'Errata:SI' not in labels_list:
                        labels_list.append('Errata:SI')

                # Aggiunta etichetta fissa Prc:DC per l'opzione 5 (Doc)
                if 'Prc:DC' not in labels_list:
                    labels_list.append('Prc:DC')
                    
                labels_str = ','.join(labels_list)

                # Servizio e Date
                servizio = str(get_row_value(row, ['Service', 'Service\n\nEtichette', 'Service Etichette', 'Servizio'], '')).strip()
                if servizio.lower() in ('nan', 'none'): servizio = ''

                delivery_date = str(get_row_value(row, ['Delivery Date', 'Delivery'], '')).strip()
                if delivery_date.lower() in ('nan', 'none'): delivery_date = ''
                
                effective_delivery_date = str(get_row_value(row, ['Effective Delivery Date', 'Effective Delivery'], '')).strip()
                if effective_delivery_date.lower() in ('nan', 'none'): effective_delivery_date = ''

                validation_date = str(get_row_value(row, ['Validation Date', 'Validation'], '')).strip()
                if validation_date.lower() in ('nan', 'none'): validation_date = ''

                effective_end_date = str(get_row_value(row, ['Effective End Date', 'Effective End'], '')).strip()
                if effective_end_date.lower() in ('nan', 'none'): effective_end_date = ''

                # Release e Approval Group
                release = str(get_row_value(row, ['Quarter', 'Quarter\n\nRelease', 'Release'], '')).strip()
                if release.lower() in ('nan', 'none'):
                    release = ''

                approval_group = str(get_row_value(row, ['Approver', 'Approver\n\nApproval Group', 'Approval Group'], '')).strip()
                if approval_group.lower() in ('nan', 'none'):
                    approval_group = ''

                owner = str(get_row_value(row, ['Owner', 'Assegnatario', 'Assignee'], '')).strip()
                if owner.lower() in ('nan', 'none'):
                    owner = ''

                prio_val = get_row_value(row, ['Priority'], 'Medium')

                mapped_rows.append({
                    'Summary':        summary,
                    'Description':    desc,
                    'Issue Type':     "Epic",
                    'Priority':       map_priority(prio_val),
                    'Richiedente':    self.requester_var.get(),
                    'Servizio':       servizio,
                    'Labels':         labels_str,
                    'Release':        release,
                    'Delivery Date':  delivery_date,
                    'Effective Delivery Date': effective_delivery_date,
                    'Validation Date': validation_date,
                    'Effective End Date': effective_end_date,
                    'Approval Group': approval_group,
                    'Owner':          owner,
                    'Project Key':    self.project_var.get()
                })

            self.input_df = pd.DataFrame(mapped_rows)
            self.update_tree(self.tree_input, self.input_df)
            self.log(f"Caricate {len(mapped_rows)} righe. Pronto per il caricamento.")
            self.btn_upload.config(state='normal')

        except Exception as e:
            messagebox.showerror("Errore caricamento", str(e))

    def update_tree(self, tree, df):
        for i in tree.get_children():
            tree.delete(i)
        if df is not None:
            df_display = df.fillna("")
            for _, row in df_display.iterrows():
                tree.insert("", tk.END, values=list(row))

    # -----------------------------------------------------------------------
    # Upload su Jira
    # -----------------------------------------------------------------------

    def start_upload(self):
        if self.input_df is None or len(self.input_df) == 0:
            messagebox.showerror("Errore", "Nessun dato da caricare.")
            return

        # Aggiorna i campi dinamici dall'interfaccia
        self.input_df['Richiedente'] = self.requester_var.get()
        self.input_df['Project Key'] = self.project_var.get()
        self.update_tree(self.tree_input, self.input_df)

        if messagebox.askyesno("Conferma", f"Caricare {len(self.input_df)} Epic (con relativi Task) su Jira?"):
            self.btn_upload.config(state='disabled')
            threading.Thread(target=self.process_jira_upload, daemon=True).start()

    def _build_issue_fields(self, row, issuetype_name, summary_override=None):
        """
        Costruisce il dizionario 'fields' per la creazione di un issue Jira.
        Usato sia per Epic che per i Task figli.
        """
        summary = summary_override if summary_override else str(row.get('Summary', '')).strip()

        fields = {
            'project':     {'key': str(row.get('Project Key', '')).strip()},
            'summary':     summary,
            'description': str(row.get('Description', '')).strip(),
            'issuetype':   {'name': issuetype_name},
        }

        # Epic Name is required for Epic issues in Jira Company-managed projects
        if issuetype_name == 'Epic':
            fields['customfield_10011'] = summary

        # Priority
        prio = str(row.get('Priority', '')).strip()
        if prio and prio.lower() not in ('nan', 'none', ''):
            fields['priority'] = {'name': map_priority(prio)}

        # Labels
        labels_str = str(row.get('Labels', '')).strip()
        if labels_str and labels_str.lower() not in ('nan', 'none', ''):
            labels_list = [l.strip() for l in labels_str.split(',') if l.strip()]
            if labels_list:
                # I prefissi numerici (1.Prc, 2.Plt, ...) forzano l'ordine in Jira
                fields['labels'] = labels_list

        # Release → customfield_10591
        release = str(row.get('Release', '')).strip()
        if release and release.lower() not in ('nan', 'none', ''):
            fields['customfield_10591'] = release

        # Approval Group → customfield_10590
        approval_group = str(row.get('Approval Group', '')).strip()
        if approval_group and approval_group.lower() not in ('nan', 'none', ''):
            fields['customfield_10590'] = approval_group

        # Owner viene risolto in process_jira_upload interrogando le API di Jira per gestire correttamente le email.
        # NOTA: Servizio (customfield_10322) non è disponibile sullo screen di creazione.
        # Viene impostato successivamente tramite update in process_jira_upload.

        # Date fields
        dd = row.get('Delivery Date', '')
        val = parse_and_format_date(dd)
        if val: fields['customfield_10587'] = val
            
        # NOTA: Effective Delivery Date (customfield_10338) non è disponibile sullo screen di creazione.
        # Viene impostato successivamente tramite update in process_jira_upload.
            
        vd = row.get('Validation Date', '')
        val = parse_and_format_date(vd)
        if val: fields['customfield_10588'] = val
            
        eed = row.get('Effective End Date', '')
        val = parse_and_format_date(eed)
        if val: fields['customfield_10326'] = val

        return fields

    def create_task_for_epic(self, jira, epic_key, row, suffix):
        """Crea un Task figlio dell'Epic con il suffisso specificato nel Summary."""
        base_summary = str(row.get('Summary', '')).strip()
        task_summary = f"{base_summary}_{suffix}"

        task_fields = self._build_issue_fields(row, 'Task', summary_override=task_summary)
        task_fields['parent'] = {'key': epic_key}

        try:
            new_task = jira.create_issue(fields=task_fields)
            self.log(f"  ↳ Task {suffix}: {new_task.key}")
        except Exception as e:
            self.log(f"  ❌ Errore creazione Task {suffix} per {epic_key}: {e}")

    def process_jira_upload(self):
        try:
            self.log("🚀 Inizio caricamento DOC in JIRA...")
            jira = JIRA(server=JIRA_URL, basic_auth=(DEFAULT_EMAIL, API_TOKEN), options={"verify": False})

            for index, row in self.input_df.iterrows():
                # 1. Costruzione campi Epic
                epic_fields = self._build_issue_fields(row, 'Epic')

                try:
                    new_epic = jira.create_issue(fields=epic_fields)
                    summary_display = str(row.get('Summary', '')).strip()[:50]
                    self.log(f"✅ Epic {new_epic.key}: {summary_display}")

                    # Update campi non disponibili sullo screen di creazione
                    update_fields = {}
                    servizio = str(row.get('Servizio', '')).strip()
                    if servizio and servizio.lower() not in ('nan', 'none', ''):
                        update_fields['customfield_10322'] = servizio
                    eff_del = row.get('Effective Delivery Date', '')
                    val = parse_and_format_date(eff_del)
                    if val:
                        update_fields['customfield_10338'] = val
                    if update_fields:
                        try:
                            new_epic.update(fields=update_fields)
                            self.log(f"  ↳ Aggiornati campi post-creazione")
                        except Exception as e_upd:
                            self.log(f"  ⚠️ Errore update post-creazione per {new_epic.key}: {e_upd}")

                    # --- ASSEGNAZIONE OWNER POST-CREAZIONE ---
                    owner_email = str(row.get('Owner', '')).strip()
                    if owner_email and owner_email.lower() not in ('nan', 'none', ''):
                        username = owner_email.split('@')[0]
                        try:
                            jira.assign_issue(new_epic.key, username)
                            self.log(f"  ↳ Assegnato a: {username}")
                        except Exception as e_assign:
                            # Se fallisce con lo username, proviamo con l'email intera
                            try:
                                jira.assign_issue(new_epic.key, owner_email)
                                self.log(f"  ↳ Assegnato a: {owner_email}")
                            except Exception as e_assign2:
                                self.log(f"  ⚠️ Impossibile assegnare a {owner_email}: {e_assign2}")

                    # --- ASSEGNAZIONE RICHIEDENTE (REPORTER) POST-CREAZIONE ---
                    requester_email = str(row.get('Richiedente', '')).strip()
                    if requester_email and requester_email.lower() not in ('nan', 'none', ''):
                        try:
                            # Cerchiamo l'utente su Jira per ottenere l'accountId (necessario per Jira Cloud)
                            users = jira.search_users(query=requester_email)
                            if users:
                                new_epic.update(reporter={'id': users[0].accountId})
                                self.log(f"  ↳ Richiedente impostato: {users[0].displayName}")
                            else:
                                self.log(f"  ⚠️ Nessun utente Jira trovato per il richiedente: {requester_email}")
                        except Exception as e_rep:
                            self.log(f"  ⚠️ Impossibile impostare il richiedente {requester_email}: {e_rep}")

                    # Transizione a "In progress" (ID 11)
                    try:
                        jira.transition_issue(new_epic.key, transition='11')
                        self.log(f"  ↳ Stato aggiornato a 'In corso'")
                    except Exception as e_trans:
                        self.log(f"  ⚠️ Errore transizione per {new_epic.key}: {e_trans}")

                except Exception as e:
                    self.log(f"❌ Errore riga {index + 2}: {e}")

            self.log("🏁 Completato!")
        except Exception as e:
            self.log(f"❌ ERRORE GENERALE: {e}")
        finally:
            self.root.after(0, lambda: self.btn_upload.config(state='normal'))


if __name__ == "__main__":
    root = tk.Tk()
    app = JiraDocApp(root)
    root.mainloop()
