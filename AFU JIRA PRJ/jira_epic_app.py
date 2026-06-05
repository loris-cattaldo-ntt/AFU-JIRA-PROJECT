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
FIXED_OUTPUT_NAME = "tasks_to_jira_ready.xlsx"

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

class JiraEpicApp:
    def __init__(self, root):
        self.root = root
        self.root.title("AFU JIRA - Acquisizione CR")
        self.root.geometry("1400x900")
        self.root.title("AFU JIRA - Acquisizione CR")
        self.root.geometry("1200x800")
        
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
        self.ready_df = None
        
        # Determina la cartella dell'applicazione
        if getattr(sys, 'frozen', False):
            self.app_dir = os.path.dirname(sys.executable)
        else:
            self.app_dir = os.path.dirname(os.path.abspath(__file__))

        # Carica l'ultimo file selezionato, se presente
        self.last_file_cache_path = os.path.join(self.app_dir, 'last_epic_file.txt')
        if os.path.exists(self.last_file_cache_path):
            try:
                with open(self.last_file_cache_path, 'r', encoding='utf-8') as f:
                    saved_path = f.read().strip()
                    if os.path.exists(saved_path):
                        self.excel_path = saved_path
            except Exception:
                pass
            
        self.create_widgets()
        
        # Caricamento automatico all'avvio
        self.load_fixed_ready_file()
        if self.excel_path:
            self.root.after(100, self._load_cached_file)

    def _load_cached_file(self):
        if self.excel_path and os.path.exists(self.excel_path):
            self.log(f"Caricamento automatico ultimo file input: {os.path.basename(self.excel_path)}")
            self.load_input_data()
        
    def create_widgets(self):
        # 1. HEADER (Selezione e Config) - Ancorato in ALTO
        top_container = ttk.Frame(self.root, padding="15")
        top_container.pack(side=tk.TOP, fill=tk.X)

        # Selezione File
        file_frame = ttk.LabelFrame(top_container, text=" 1. Selezione File di Input ", padding="10")
        file_frame.pack(side=tk.LEFT, fill=tk.Y, padx=5)
        init_val = self.excel_path if self.excel_path else "Nessun file selezionato"
        self.path_var = tk.StringVar(value=init_val)
        ttk.Entry(file_frame, textvariable=self.path_var, width=50, state='readonly').pack(side=tk.LEFT, padx=5)
        ttk.Button(file_frame, text="Sfoglia...", command=self.browse_file).pack(side=tk.LEFT)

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

        # Bottone Caricamento Finale (Acquisizione dati in JIRA)
        self.btn_upload = ttk.Button(footer_container, text="Acquisizione dati in JIRA", 
                                     command=self.start_upload, state='disabled', style="Accent.TButton")
        self.btn_upload.pack(side=tk.BOTTOM, pady=10, fill=tk.X)

        # Area Log
        self.log_text = tk.Text(footer_container, height=3, state='disabled', wrap='word', font=("Consolas", 8), bg="#f1f3f5", fg="#495057", borderwidth=0)
        self.log_text.pack(side=tk.BOTTOM, fill=tk.X, pady=2)

        # Area Dettaglio
        detail_frame = ttk.LabelFrame(footer_container, text=" Dettaglio Riga Selezionata ", padding="10")
        detail_frame.pack(side=tk.BOTTOM, fill=tk.X, pady=5)
        font_detail = (font_family, 9) if sys.platform == "win32" else (font_family, 10)
        self.detail_text = tk.Text(detail_frame, height=4, state='disabled', wrap='word', font=font_detail, bg="#ffffff", borderwidth=1, relief="solid")
        self.detail_text.pack(fill=tk.X)

        # 3. CENTRO (PanedWindow per Anteprime) - Prende lo spazio residuo
        self.paned = ttk.PanedWindow(self.root, orient=tk.VERTICAL)
        self.paned.pack(fill=tk.BOTH, expand=True, padx=15, pady=5)

        # Frame Superiore (Dati di input)
        frame_input = ttk.LabelFrame(self.paned, padding="5")
        self.paned.add(frame_input, weight=1)
        
        # Header riga 3
        header_3 = ttk.Frame(frame_input)
        header_3.pack(fill=tk.X, pady=(0, 5))
        font_sub = (font_family, 10, "bold") if sys.platform == "win32" else (font_family, 11, "bold")
        ttk.Label(header_3, text="3. Dati di input", font=font_sub, foreground="#0056b3").pack(side=tk.LEFT)
        self.btn_prepare = ttk.Button(header_3, text="Acquisizione dati su file temporaneo", 
                                    command=self.prepare_ready_data)
        self.btn_prepare.pack(side=tk.RIGHT)

        self.tree_input = self.create_treeview(frame_input)

        # Frame Inferiore (Anteprima file temporaneo)
        frame_ready = ttk.LabelFrame(self.paned, padding="5")
        self.paned.add(frame_ready, weight=1)
        
        # Header riga 4
        header_4 = ttk.Frame(frame_ready)
        header_4.pack(fill=tk.X, pady=(0, 5))
        ttk.Label(header_4, text="4. Anteprima file temporaneo", font=font_sub, foreground="#0056b3").pack(side=tk.LEFT)
        btn_refresh = ttk.Button(header_4, text="Refresh file temporaneo", 
                                command=self.load_fixed_ready_file)
        btn_refresh.pack(side=tk.RIGHT)

        self.tree_ready = self.create_treeview(frame_ready)
        self.tree_ready.bind("<Double-1>", self.open_ready_file)

    def create_treeview(self, parent):
        cols = ["Summary", "Description", "Issue Type", "Priority", "Richiedente", "Labels", "Release", "Owner", "Project Key"]
        container = ttk.Frame(parent)
        container.pack(fill=tk.BOTH, expand=True)

        tree = ttk.Treeview(container, columns=cols, show='headings', height=15)
        
        yscroll = ttk.Scrollbar(container, orient=tk.VERTICAL, command=tree.yview)
        xscroll = ttk.Scrollbar(parent, orient=tk.HORIZONTAL, command=tree.xview)
        tree.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)
        
        for col in cols:
            tree.heading(col, text=col)
            if col == "Summary": width = 250
            elif col == "Description": width = 300
            else: width = 100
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
        
    def browse_file(self):
        initial_dir = os.path.dirname(self.excel_path) if self.excel_path and os.path.exists(self.excel_path) else None
        file_path = filedialog.askopenfilename(
            parent=self.root,
            title="Seleziona il file di input",
            initialdir=initial_dir,
            filetypes=[("Excel files", "*.xlsx *.xls")]
        )
        if file_path:
            self.excel_path = file_path
            self.path_var.set(file_path)
            
            # Salva il percorso nel file cache
            try:
                with open(self.last_file_cache_path, 'w', encoding='utf-8') as f:
                    f.write(file_path)
            except Exception:
                pass
                
            self.load_input_data()

    def load_input_data(self):
        try:
            raw_df = pd.read_excel(self.excel_path, engine="openpyxl")
            self.log(f"Caricato file input: {os.path.basename(self.excel_path)}")
            mapped_rows = []
            for _, row in raw_df.iterrows():
                code = str(row.get('Code', '')).strip()
                title = str(row.get('Title', '')).strip()
                if (not code or code.lower() in ['nan', '0', '0.0', 'none']) and (not title or title.lower() in ['nan', '0', '0.0', 'none']):
                    break
                    
                desc = str(row.get('Description', row.get('Requirements', ''))).strip()
                
                labels_str = str(row.get('Impacted Services', '')).strip()
                errata_val = str(row.get('Errata SI/NO', '')).strip().upper()
                errata_label = "Err:SI" if errata_val == "SI" else "Err:NO"
                if labels_str:
                    labels_str = f"{labels_str},{errata_label}"
                else:
                    labels_str = errata_label

                mapped_rows.append({
                    'Summary': f"{code} {title}".strip(),
                    'Description': desc,
                    'Issue Type': "Epic",
                    'Priority': map_priority(row.get('Priority', 'Medium')),
                    'Richiedente': self.requester_var.get(),
                    'Labels': labels_str,
                    'Release': str(row.get('Request Planning from EBACL', '')).strip(),
                    'Owner': str(row.get('Owner', row.get('Assegnatario', row.get('Assignee', '')))).strip(),
                    'Project Key': self.project_var.get()
                })
            self.input_df = pd.DataFrame(mapped_rows)
            self.update_tree(self.tree_input, self.input_df)
            self.log("Anteprima input aggiornata.")
        except Exception as e:
            messagebox.showerror("Errore", str(e))

    def update_tree(self, tree, df):
        for i in tree.get_children():
            tree.delete(i)
        if df is not None:
            df_display = df.fillna("")
            for _, row in df_display.iterrows():
                tree.insert("", tk.END, values=list(row))

    def prepare_ready_data(self):
        if self.input_df is None:
            messagebox.showwarning("Attenzione", "Carica prima un file di input.")
            return
        try:
            self.input_df['Richiedente'] = self.requester_var.get()
            self.input_df['Project Key'] = self.project_var.get()
            output_path = os.path.join(self.app_dir, FIXED_OUTPUT_NAME)
            self.input_df.to_excel(output_path, index=False, engine='openpyxl')
            self.log(f"💾 File salvato: {FIXED_OUTPUT_NAME}")
            self.load_fixed_ready_file()
            self.btn_upload.config(state='normal')
        except Exception as e:
            messagebox.showerror("Errore Salvataggio", str(e))

    def load_fixed_ready_file(self):
        ready_path = os.path.join(self.app_dir, FIXED_OUTPUT_NAME)
        if os.path.exists(ready_path):
            try:
                self.ready_df = pd.read_excel(ready_path, engine="openpyxl")
                self.update_tree(self.tree_ready, self.ready_df)
                self.btn_upload.config(state='normal')
                self.log(f"🔄 Caricato {FIXED_OUTPUT_NAME}")
            except Exception as e:
                self.log(f"❌ Errore caricamento: {e}")

    def open_ready_file(self, event=None):
        ready_path = os.path.join(self.app_dir, FIXED_OUTPUT_NAME)
        if os.path.exists(ready_path):
            if sys.platform == "win32":
                os.startfile(ready_path)
            elif sys.platform == "darwin":
                import subprocess
                subprocess.call(["open", ready_path])
            else:
                import subprocess
                subprocess.call(["xdg-open", ready_path])
        else:
            self.log("⚠️ File non trovato.")

    def start_upload(self):
        ready_path = os.path.join(self.app_dir, FIXED_OUTPUT_NAME)
        if not os.path.exists(ready_path):
            messagebox.showerror("Errore", "File non trovato.")
            return
        try:
            self.ready_df = pd.read_excel(ready_path, engine="openpyxl")
            self.update_tree(self.tree_ready, self.ready_df)
        except Exception as e:
            messagebox.showerror("Errore Lettura", str(e))
            return
        if messagebox.askyesno("Conferma", f"Caricare {len(self.ready_df)} Epic su Jira?"):
            self.btn_upload.config(state='disabled')
            threading.Thread(target=self.process_jira_upload, daemon=True).start()

    def process_jira_upload(self):
        try:
            self.log("🚀 Inizio caricamento...")
            jira = JIRA(server=JIRA_URL, basic_auth=(DEFAULT_EMAIL, API_TOKEN), options={"verify": False})

            for index, row in self.ready_df.iterrows():
                summary_val = str(row.get('Summary', '')).strip()
                issue_dict = {
                    'project': {'key': str(row.get('Project Key', '')).strip()},
                    'summary': summary_val,
                    'description': str(row.get('Description', '')).strip(),
                    'issuetype': {'name': 'Epic'},
                    'customfield_10011': summary_val  # Epic Name is required for Epic issues in Jira
                }
                prio = str(row.get('Priority', '')).strip()
                if prio and str(prio).lower() != 'nan': issue_dict['priority'] = {'name': map_priority(prio)}
                labels = str(row.get('Labels', '')).strip()
                if labels and labels.lower() not in ('nan', 'none', ''):
                    lbl_list = [l.strip() for l in labels.split(',') if l.strip()]
                    lbl_list.sort() # Alpha-numeric sort based on prefixes
                    # Rimuove il numero iniziale e il punto (es. "1.Prc:DC" -> "Prc:DC")
                    cleaned_labels = [re.sub(r'^\d+\.', '', l) for l in lbl_list]
                    issue_dict['labels'] = cleaned_labels
                release = str(row.get('Release', '')).strip()
                if release: issue_dict['customfield_10591'] = release

                try:
                    new_issue = jira.create_issue(fields=issue_dict)
                    self.log(f"✅ Creata: {new_issue.key}")
                    
                    # Assegnazione post-creazione
                    owner_email = str(row.get('Owner', '')).strip()
                    if owner_email and owner_email.lower() not in ('nan', 'none', ''):
                        username = owner_email.split('@')[0]
                        try:
                            jira.assign_issue(new_issue.key, username)
                            self.log(f"  ↳ Assegnato a: {username}")
                        except Exception as e_assign:
                            try:
                                jira.assign_issue(new_issue.key, owner_email)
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
                                new_issue.update(reporter={'id': users[0].accountId})
                                self.log(f"  ↳ Richiedente impostato: {users[0].displayName}")
                            else:
                                self.log(f"  ⚠️ Nessun utente Jira trovato per il richiedente: {requester_email}")
                        except Exception as e_rep:
                            self.log(f"  ⚠️ Impossibile impostare il richiedente {requester_email}: {e_rep}")
                                
                except Exception as e:
                    self.log(f"❌ Errore riga {index+2}: {e}")
            self.log("🏁 Completato!")
        except Exception as e:
            self.log(f"❌ ERRORE: {e}")
        finally:
            self.root.after(0, lambda: self.btn_upload.config(state='normal'))

if __name__ == "__main__":
    root = tk.Tk()
    app = JiraEpicApp(root)
    root.mainloop()
