import tkinter as tk
from tkinter import messagebox, ttk, simpledialog
import threading
import sys
from version import __version__

# Importazione dei moduli esistenti
try:
    import extract_tasks_summary
    import extract_last_approvals
    import extract_last_approvals_impacts
    from jira_epic_app import JiraEpicApp
    from jira_doc_app import JiraDocApp
except ImportError as e:
    messagebox.showerror("Errore Importazione", f"Non è stato possibile caricare i moduli: {e}")
    sys.exit(1)

class ProjectSelectionDialog(tk.Toplevel):
    def __init__(self, parent, title, prompt):
        super().__init__(parent)
        self.title(title)
        self.geometry("380x180")
        self.resizable(False, False)
        self.result = None
        self.transient(parent)
        self.grab_set()

        frame = ttk.Frame(self, padding="20")
        frame.pack(expand=True, fill=tk.BOTH)

        font_label = ("Segoe UI", 10) if sys.platform == "win32" else ("Helvetica Neue", 11)
        font_combo = ("Segoe UI", 10) if sys.platform == "win32" else ("Helvetica Neue", 11)

        ttk.Label(frame, text=prompt, font=font_label).pack(anchor=tk.W, pady=(0, 12))
        self.combo = ttk.Combobox(frame, values=["IAG", "IAFC", "ICL"], state="readonly", font=font_combo)
        self.combo.set("IAG")
        self.combo.pack(fill=tk.X, pady=(0, 10))

        btn_frame = ttk.Frame(frame)
        btn_frame.pack(fill=tk.X, pady=(10, 0))

        ttk.Button(btn_frame, text="Annulla", command=self.destroy, style="Secondary.TButton").pack(side=tk.RIGHT, padx=5)
        ttk.Button(btn_frame, text="OK", command=self.on_ok, style="Action.TButton").pack(side=tk.RIGHT, padx=5)

        self.protocol("WM_DELETE_WINDOW", self.destroy)
        self.center_window()

    def center_window(self):
        self.update_idletasks()
        width = self.winfo_width()
        height = self.winfo_height()
        x = (self.winfo_screenwidth() // 2) - (width // 2)
        y = (self.winfo_screenheight() // 2) - (height // 2)
        self.geometry(f"{width}x{height}+{x}+{y}")

    def on_ok(self):
        self.result = self.combo.get()
        self.destroy()

    def show(self):
        self.wait_window()
        return self.result

class MainDashboard:
    def __init__(self, root, is_admin=True):
        self.root = root
        self.is_admin = is_admin
        self.root.title(f"AFU JIRA - Suite d'Integrazione v{__version__}" + (" (ADMIN)" if is_admin else ""))
        self.root.geometry("1100x720")
        self.root.minsize(980, 660)

        try:
            if sys.platform == "win32":
                self.root.state('zoomed')
            else:
                self.root.attributes('-zoomed', True)
        except Exception:
            pass

        self.root.configure(bg="#eff3f7")

        font_family = "Segoe UI" if sys.platform == "win32" else "Helvetica Neue"
        self.style = ttk.Style()
        self.style.theme_use('clam')

        self.style.configure("Dashboard.TFrame", background="#eff3f7")
        self.style.configure("Header.TLabel", font=(font_family, 26, "bold"), foreground="#102a43", background="#eff3f7")
        self.style.configure("SubHeader.TLabel", font=(font_family, 11), foreground="#334e68", background="#eff3f7")
        self.style.configure("Card.TLabelframe", background="#ffffff", borderwidth=1, relief="flat")
        self.style.configure("Card.TLabelframe.Label", font=(font_family, 15, "bold"), foreground="#102a43", background="#ffffff")
        self.style.configure("CardBody.TFrame", background="#ffffff")
        self.style.configure("Action.TButton", font=(font_family, 12, "bold"), padding=14, foreground="#ffffff", background="#2563eb")
        self.style.map("Action.TButton",
                         background=[('active', '#1d4ed8'), ('pressed', '#1e40af')],
                         foreground=[('disabled', '#cbd5e1')])
        self.style.configure("Secondary.TButton", font=(font_family, 10, "bold"), padding=10, foreground="#102a43", background="#e2e8f0")
        self.style.map("Secondary.TButton",
                         background=[('active', '#cbd5e1'), ('pressed', '#94a3b8')])
        self.style.configure("Footer.TLabel", font=(font_family, 10), foreground="#5b7083", background="#eff3f7")

        self.create_widgets()

    def create_widgets(self):
        main_frame = ttk.Frame(self.root, style="Dashboard.TFrame", padding=(30, 20, 30, 20))
        main_frame.pack(expand=True, fill=tk.BOTH)

        header_frame = ttk.Frame(main_frame, style="Dashboard.TFrame")
        header_frame.pack(fill=tk.X, pady=(0, 18))

        ttk.Label(header_frame, text="AFU JIRA ADMIN", style="Header.TLabel").pack(anchor=tk.W)
        ttk.Label(header_frame, text="Interfaccia amministrativa per controllare CR, documenti e report in JIRA.", style="SubHeader.TLabel").pack(anchor=tk.W, pady=(6, 0))

        cards_frame = ttk.Frame(main_frame, style="Dashboard.TFrame")
        cards_frame.pack(expand=True, fill=tk.BOTH)
        cards_frame.columnconfigure(0, weight=1)
        cards_frame.columnconfigure(1, weight=1)

        self.create_card(cards_frame,
                         "Gestione CR",
                         "Tutte le funzionalità di controllo delle modifiche richieste, report e approvazioni in un'unica area.",
                         [
                             ("1. Acquisizione CR in JIRA", self.launch_epic_creator, self.is_admin),
                             ("2. Jira Task Summary (Report)", lambda: self.confirm_report_generation("summary"), True),
                             ("3. Last Approvals (Report)", lambda: self.confirm_report_generation("last_approvals"), True),
                             ("4. Last Approvals Impacts (Report)", lambda: self.confirm_report_generation("last_approvals_impacts"), True)
                         ],
                         row=0,
                         column=0)

        if self.is_admin:
            self.create_card(cards_frame,
                             "Gestione DOC",
                             "Caricamento documenti e gestione flusso di approvazione DOC direttamente su JIRA.",
                             [
                                 ("5. Acquisizione DOC in JIRA", self.launch_doc_creator, True)
                             ],
                             row=0,
                             column=1)

        footer_frame = ttk.Frame(main_frame, style="Dashboard.TFrame")
        footer_frame.pack(fill=tk.X, pady=(22, 0))
        ttk.Separator(footer_frame, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=(0, 14))

        footer_inner = ttk.Frame(footer_frame, style="Dashboard.TFrame")
        footer_inner.pack(fill=tk.X)
        ttk.Label(footer_inner, text=f"AFU JIRA v{__version__}", style="Footer.TLabel").pack(side=tk.LEFT)
        ttk.Label(footer_inner, text="© 2026 NEXI AFU JIRA Integration Tool", style="Footer.TLabel").pack(side=tk.RIGHT)

    def create_card(self, parent, title, description, actions, row, column):
        card_frame = ttk.LabelFrame(parent, text=title, style="Card.TLabelframe", padding=22)
        card_frame.grid(row=row, column=column, sticky="nsew", padx=10, pady=10)

        body = ttk.Frame(card_frame, style="CardBody.TFrame")
        body.pack(fill=tk.BOTH, expand=True)

        ttk.Label(body, text=description, style="SubHeader.TLabel", wraplength=420).pack(anchor=tk.W, pady=(0, 18))
        for text, command, enabled in actions:
            btn = ttk.Button(body, text=text, command=command if enabled else None,
                             style="Action.TButton" if enabled else "Secondary.TButton")
            if not enabled:
                btn.state(['disabled'])
            btn.pack(fill=tk.X, pady=7)

    def launch_epic_creator(self):
        creator_window = tk.Toplevel(self.root)
        JiraEpicApp(creator_window)

    def launch_doc_creator(self):
        creator_window = tk.Toplevel(self.root)
        JiraDocApp(creator_window)

    def confirm_report_generation(self, report_type):
        if report_type == "summary":
            title = "Jira Task Summary"
        elif report_type == "last_approvals":
            title = "Last Approvals"
        else:
            title = "Last Approvals Impacts"

        dialog = ProjectSelectionDialog(self.root, "Selezione Progetto", f"Scegli il Project Key per il report {title}:")
        project_key = dialog.show()

        if not project_key:
            return

        if messagebox.askyesno("Produzione Report", f"Vuoi avviare la generazione del report {title} per il progetto {project_key}?"):
            self.show_processing_window(report_type, project_key)

    def show_processing_window(self, report_type, project_key):
        self.proc_win = tk.Toplevel(self.root)
        self.proc_win.title("Elaborazione...")
        self.proc_win.geometry("420x160")
        self.proc_win.resizable(False, False)
        self.proc_win.transient(self.root)
        self.proc_win.grab_set()

        frame = ttk.Frame(self.proc_win, padding="20")
        frame.pack(expand=True, fill=tk.BOTH)

        font_proc = ("Segoe UI", 11, "bold") if sys.platform == "win32" else ("Helvetica Neue", 12, "bold")
        ttk.Label(frame, text="Elaborazione in corso...", font=font_proc).pack(pady=10)
        self.pb = ttk.Progressbar(frame, mode='indeterminate', length=320)
        self.pb.pack(pady=10)
        self.pb.start(10)

        threading.Thread(target=self.run_report, args=(report_type, project_key), daemon=True).start()

    def run_report(self, report_type, project_key):
        try:
            if report_type == "summary":
                success, result = extract_tasks_summary.main(project_key)
            elif report_type == "last_approvals":
                success, result = extract_last_approvals.main(project_key)
            else:
                success, result = extract_last_approvals_impacts.main(project_key)
            self.root.after(0, lambda: self.finish_report(success, result))
        except Exception as e:
            self.root.after(0, lambda: self.finish_report(False, str(e)))

    def finish_report(self, success, result):
        self.pb.stop()
        self.proc_win.destroy()

        if success:
            messagebox.showinfo("Completato", f"Report generato con successo!\n\nPercorso:\n{result}")
        else:
            messagebox.showerror("Errore", f"Si è verificato un errore durante la generazione:\n{result}")

if __name__ == "__main__":
    is_admin = "--admin" in sys.argv
    root = tk.Tk()
    app = MainDashboard(root, is_admin=is_admin)
    root.mainloop()
