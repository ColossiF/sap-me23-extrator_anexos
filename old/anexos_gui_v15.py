# -*- coding: utf-8 -*-
"""
SAP ME23 - Download de Anexos (GOS) v15
- "Dica..." na mesma linha do indicador de conexão (rodapé).
- Botão "Carregar →" posicionado ENTRE a área de entrada e a tabela de status.
- Parâmetros iniciais (SID, Cliente, Pasta + Procurar...) na mesma linha.
- Mantém: botão Interromper abaixo da tabela; persistência; log contínuo; indicador SAP; sem forçar maximizar.
"""

import os
import re
import time
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from datetime import datetime

import pywintypes  # type: ignore
import win32com.client as win32  # type: ignore

# ========= Caminhos de arquivos auxiliares =========
def _base_dir():
    try:
        return os.path.dirname(os.path.abspath(__file__))
    except NameError:
        return os.getcwd()

APP_DIR = _base_dir()
INI_PATH = os.path.join(APP_DIR, "config.ini")
LOG_PATH = os.path.join(APP_DIR, "usage.log")

# ========= Persistência (config.ini) =========
def load_config():
    cfg = {"SID": "F04", "Cliente": "400", "PastaBase": os.path.expanduser("~/Downloads/SAP_Anexos")}
    try:
        import configparser
        cp = configparser.ConfigParser()
        if os.path.exists(INI_PATH):
            cp.read(INI_PATH, encoding="utf-8")
            sect = cp["DEFAULT"]
            cfg["SID"] = sect.get("SID", cfg["SID"])
            cfg["Cliente"] = sect.get("Cliente", cfg["Cliente"])
            pasta = sect.get("PastaBase", cfg["PastaBase"])
            if os.path.isdir(pasta):
                cfg["PastaBase"] = pasta
    except Exception:
        pass
    return cfg

def save_config(sid: str, cliente: str, pasta: str):
    try:
        import configparser
        cp = configparser.ConfigParser()
        cp["DEFAULT"] = {"SID": sid, "Cliente": cliente, "PastaBase": pasta}
        with open(INI_PATH, "w", encoding="utf-8") as f:
            cp.write(f)
    except Exception:
        pass

# ========= Log contínuo (usage.log) =========
def append_logfile(line: str):
    try:
        with open(LOG_PATH, "a", encoding="utf-8") as f:
            f.write(line.rstrip() + "\n")
    except Exception:
        pass

def log_session_header():
    sep = "=" * 12
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    append_logfile(f"{sep} Execução iniciada em {ts} {sep}")

# ========= HELPERS SAP =========
def sanitize_for_path(s: str) -> str:
    return re.sub(r'[\\/:*?\"<>|]', "_", s or "").strip()

def wait_find(sess, ctrl_id: str, timeout: float = 5.0):
    t0 = time.time()
    last_err = None
    while time.time() - t0 < timeout:
        try:
            return sess.findById(ctrl_id)
        except pywintypes.com_error as e:
            last_err = e
            time.sleep(0.1)
    raise last_err if last_err else pywintypes.com_error

def try_find(sess, ctrl_id: str, timeout: float = 1.0):
    try:
        return wait_find(sess, ctrl_id, timeout=timeout)
    except pywintypes.com_error:
        return None

def bfs_find_presscontext_in_wnd(sess, wnd_id: str):
    root = sess.findById(wnd_id)
    queue = [root]
    while queue:
        node = queue.pop(0)
        try:
            if getattr(node, "PressContextButton", None):
                return node
        except Exception:
            pass
        try:
            for i in range(node.Children.Count):
                queue.append(node.Children.Item(i))
        except Exception:
            pass
    return None

def bfs_find_grid_with_getcell(sess, wnd_id: str):
    root = sess.findById(wnd_id)
    queue = [root]
    while queue:
        node = queue.pop(0)
        try:
            if getattr(node, "GetCellValue", None) and getattr(node, "RowCount", None) is not None:
                return node
        except Exception:
            pass
        try:
            for i in range(node.Children.Count):
                # Alguns containers usam .Item(i), outros index direto
                try:
                    queue.append(node.Children.Item(i))
                except Exception:
                    queue.append(node.Children[i])
        except Exception:
            pass
    return None

# ========= LÓGICA SAP =========
def get_sap():
    SapGuiAuto = win32.GetObject("SAPGUI")
    application = SapGuiAuto.GetScriptingEngine
    return application

def attach_session(application, w_system_joined: str):
    for conn in application.Children:
        for sess in conn.Children:
            try:
                sysclient = f"{sess.Info.SystemName}{sess.Info.Client}"
            except pywintypes.com_error:
                continue
            if sysclient == w_system_joined:
                return conn, sess
    raise RuntimeError(f"Não encontrei sessão ativa para {w_system_joined} (ou scripting desabilitado).")

def send_ok(sess, wnd="wnd[0]"):
    sess.findById(wnd).sendVKey(0)

def return_to_easy_access(sess):
    try:
        okcd = sess.findById("wnd[0]/tbar[0]/okcd")
        okcd.text = "/n"
        send_ok(sess, "wnd[0]")
        time.sleep(0.1)
        okcd = sess.findById("wnd[0]/tbar[0]/okcd")
        okcd.text = "/n"
        send_ok(sess, "wnd[0]")
    except pywintypes.com_error:
        pass

def set_po_number(sess, docno: str) -> bool:
    fields = [
        "wnd[0]/usr/ctxtRM06E-BSTNR",
        "wnd[1]/usr/ctxtRM06E-BSTNR",
        "wnd[0]/usr/ctxtEKKO-EBELN",
        "wnd[0]/usr/ctxtRM06E-EBELN",
        "wnd[0]/usr/ctxtMEPO_SELECT-EBELN",
    ]
    try:
        sess.findById("wnd[0]/tbar[0]/okcd").text = "/nME23"
        send_ok(sess, "wnd[0]")
        time.sleep(0.2)
    except pywintypes.com_error:
        return False

    for fid in fields:
        try:
            fld = sess.findById(fid)
            fld.text = docno
            send_ok(sess, fid.split("/usr/")[0])
            time.sleep(0.2)
            return True
        except pywintypes.com_error:
            pass
    return False

def open_gos_attachment_list(sess):
    candidates = [
        "wnd[0]/titl/shellcont/shell",
        "wnd[0]/titl/shellcont[0]/shell",
        "wnd[0]/titl/shellcont[1]/shell",
    ]
    for cid in candidates:
        try:
            tb = wait_find(sess, cid, timeout=3.0)
            tb.PressContextButton("%GOS_TOOLBOX")
            tb.SelectContextMenuItem("%GOS_VIEW_ATTA")
            return True
        except pywintypes.com_error:
            continue

    tb = bfs_find_presscontext_in_wnd(sess, "wnd[0]")
    if tb:
        tb.PressContextButton("%GOS_TOOLBOX")
        tb.SelectContextMenuItem("%GOS_VIEW_ATTA")
        return True
    return False

def get_supplier_name(sess) -> str:
    try:
        ctrl = wait_find(sess, "wnd[0]/usr/txtLFA1-NAME1", timeout=2.0)
        return ctrl.text.strip()
    except pywintypes.com_error:
        return ""

def get_attachment_ordinal(alist, row: int) -> str:
    candidates = ["NO", "NUMBER", "NUM", "BITM_NO", "DOC_NO", "DOCNUMBER"]
    for col in candidates:
        try:
            v = str(alist.GetCellValue(row, col)).strip()
            if v:
                n = int(re.sub(r"\D", "", v) or "0")
                return f"Anx{n:02d}"
        except Exception:
            pass
    return f"Anx{row+1:02d}"

def get_attachment_grid(sess):
    candidates = [
        "wnd[1]/usr/cntlCONTAINER_0100/shellcont/shell",
        "wnd[1]/usr/cntlCONTAINER_0100/shell",
        "wnd[1]/usr/shellcont/shell",
    ]
    for cid in candidates:
        try:
            grid = wait_find(sess, cid, timeout=2.5)
            _ = int(grid.RowCount)
            return grid
        except Exception:
            continue

    grid = bfs_find_grid_with_getcell(sess, "wnd[1]")
    if grid:
        _ = int(grid.RowCount)
        return grid
    return None

def check_has_attachments(sess) -> int:
    ok = open_gos_attachment_list(sess)
    if not ok:
        return 0

    time.sleep(0.2)
    w1 = try_find(sess, "wnd[1]", timeout=1.0)
    if w1 is None:
        return 0

    alist = get_attachment_grid(sess)
    if alist is None:
        try:
            sess.findById("wnd[1]/tbar[0]/btn[12]").press()
        except pywintypes.com_error:
            pass
        return 0

    try:
        count = int(alist.RowCount)
    except Exception:
        count = 0
    return count

def export_all_attachments(sess, docno: str, base_folder: str, total: int, log_fn, stop_event: threading.Event, progress_cb=None) -> int:
    """Exporta anexos; respeita stop_event e atualiza progresso via callback (saved, total)."""
    time.sleep(0.1)
    alist = get_attachment_grid(sess)
    if alist is None:
        return 0

    supplier = sanitize_for_path(get_supplier_name(sess))
    if supplier:
        folder = os.path.join(base_folder, f"{docno} - {supplier}")
    else:
        folder = os.path.join(base_folder, docno)

    os.makedirs(folder, exist_ok=True)

    rowcount = int(alist.RowCount)
    saved = 0
    for i in range(rowcount):
        if stop_event.is_set():
            break

        alist.CurrentCellRow = str(i)
        alist.selectedRows   = str(i)

        try:
            desc = str(alist.GetCellValue(i, "BITM_DESCR"))
        except Exception:
            desc = ""

        alist.PressToolbarButton("%ATTA_EXPORT")

        try:
            focus_text = sess.ActiveWindow.GuiFocus.Text
        except pywintypes.com_error:
            focus_text = ""

        if focus_text == "SAPGUI.GridViewCtrl.1":
            # popup não abriu, p/ este item não há download
            continue

        dy_path = try_find(sess, "wnd[1]/usr/ctxtDY_PATH", timeout=2.0)
        dy_file = try_find(sess, "wnd[1]/usr/ctxtDY_FILENAME", timeout=2.0)
        if dy_path is None or dy_file is None:
            continue

        att_no = get_attachment_ordinal(alist, i)
        orig_name = dy_file.Text
        new_name  = f"{docno}_{att_no}_{orig_name}"

        dy_path.Text = folder
        dy_file.Text = new_name

        sess.findById("wnd[1]/tbar[0]/btn[11]").press()
        saved += 1

        if progress_cb:
            try:
                progress_cb(saved, total)
            except Exception:
                pass

    try:
        sess.findById("wnd[1]/tbar[0]/btn[12]").press()
    except pywintypes.com_error:
        pass

    return saved

# ========= GUI =========
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("SAP ME23 - Download de Anexos (GOS) v15")
        self.geometry("1100x900")
        self.resizable(True, True)

        # Controle de interrupção e mapeamento de linhas
        self.stop_event = threading.Event()
        self.worker_thread = None
        self.po_to_iid = {}

        # Carrega config persistida
        cfg = load_config()
        self.var_sid     = tk.StringVar(value=cfg.get("SID", "F04"))
        self.var_client  = tk.StringVar(value=cfg.get("Cliente", "400"))
        self.var_base    = tk.StringVar(value=cfg.get("PastaBase", os.path.expanduser("~/Downloads/SAP_Anexos")))

        # Estilos visuais
        self.style = ttk.Style(self)
        try:
            self.style.configure("Treeview.Heading", background="#d0d0d0")
        except Exception:
            pass
        self.style.configure("Run.TButton", font=("Segoe UI", 9, "bold"))
        self.style.configure("Stop.TButton", font=("Segoe UI", 9, "bold"))

        # Estilo da Treeview + fundo azul para todo o quadro
        self.status_bg = "#e6f2ff"
        self.style.configure("Status.Treeview",
                             background=self.status_bg,
                             fieldbackground=self.status_bg)

        self._build_ui()

        # Configura cores de tags por status
        self.tree.tag_configure("ok", background="#d4edda")    # verde
        self.tree.tag_configure("fail", background="#f8d7da")  # vermelho
        self.tree.tag_configure("none", background="#e2e3e5")  # cinza
        self.tree.tag_configure("pending", background=self.status_bg)  # azul (processando)

        # Cabeçalho no log contínuo
        log_session_header()
        self._log_local_and_file("[INFO] Aplicação iniciada.")

        # Inicializa status SAP e agenda verificação periódica
        self._set_sap_status(False, "desconectado")
        self.after(500, self._sap_monitor_tick)

        # Salva config ao fechar
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ---- UI ----
    def _build_ui(self):
        pad = {"padx": 8, "pady": 6}

        # Top inputs: TUDO NA MESMA LINHA
        frm_top = ttk.Frame(self)
        frm_top.pack(fill="x", **pad)

        ttk.Label(frm_top, text="SID:").grid(row=0, column=0, sticky="w")
        ttk.Entry(frm_top, textvariable=self.var_sid, width=8).grid(row=0, column=1, sticky="w", padx=(4, 12))

        ttk.Label(frm_top, text="Cliente:").grid(row=0, column=2, sticky="w")
        ttk.Entry(frm_top, textvariable=self.var_client, width=8).grid(row=0, column=3, sticky="w", padx=(4, 12))

        ttk.Label(frm_top, text="Pasta base:").grid(row=0, column=4, sticky="w")
        ent_base = ttk.Entry(frm_top, textvariable=self.var_base)
        ent_base.grid(row=0, column=5, sticky="we", padx=(4, 6))
        ttk.Button(frm_top, text="Procurar...", command=self._choose_folder).grid(row=0, column=6, sticky="w")

        frm_top.columnconfigure(5, weight=1)  # entry da pasta cresce

        # Middle split (entrada | BOTÃO | status)
        frm_mid = ttk.Frame(self)
        frm_mid.pack(fill="both", expand=True, **pad)

        # 3 colunas: 0 entrada, 1 centro (botão+seta), 2 status
        frm_mid.grid_columnconfigure(0, weight=1)  # entrada
        frm_mid.grid_columnconfigure(1, weight=0)  # centro (fixo)
        frm_mid.grid_columnconfigure(2, weight=2)  # status (maior)
        frm_mid.grid_rowconfigure(0, weight=1)

        # Entrada de POs (esquerda)
        frm_input = ttk.LabelFrame(frm_mid, text="Pedidos (um por linha, vírgula ou ponto e vírgula)")
        frm_input.grid(row=0, column=0, sticky="nsew", padx=(0,6))
        self.txt_pos = tk.Text(frm_input, height=12, wrap="none")
        self.txt_pos.pack(fill="both", expand=True, padx=6, pady=6)

        # Coluna central: botão "Carregar →" + seta
        frm_center = ttk.Frame(frm_mid)
        frm_center.grid(row=0, column=1, sticky="ns", padx=4)
        # seta grande
        lbl_arrow = tk.Label(frm_center, text="→", font=("Segoe UI", 20))
        lbl_arrow.pack(pady=(20, 6))
        # botão carregar
        self.btn_load = ttk.Button(frm_center, text="Carregar →", command=self._load_table_from_text, cursor="hand2")
        self.btn_load.pack()

        # Status (direita)
        frm_table = ttk.LabelFrame(frm_mid, text="Status")
        frm_table.grid(row=0, column=2, sticky="nsew", padx=(6,0))

        container = tk.Frame(frm_table, bg=self.status_bg)  # cobre área vazia também
        container.pack(fill="both", expand=True, padx=6, pady=6)

        self.tree = ttk.Treeview(container,
                                 columns=("po", "status", "anexos"),
                                 show="headings",
                                 height=18,
                                 style="Status.Treeview")
        self.tree.heading("po", text="Pedido")
        self.tree.heading("status", text="Status")
        self.tree.heading("anexos", text="Anexos")
        self.tree.column("po", width=160, anchor="center")
        self.tree.column("status", width=120, anchor="center")
        self.tree.column("anexos", width=140, anchor="center")
        self.tree.pack(fill="both", expand=True)

        # ---- Botão Interromper abaixo da tabela ----
        stop_bar = tk.Frame(container, bg=self.status_bg)
        stop_bar.pack(side="bottom", fill="x", pady=(6, 0))
        self.btn_stop = ttk.Button(stop_bar, text="Interromper", style="Stop.TButton",
                                   command=self._stop_clicked, cursor="hand2")
        self.btn_stop.pack(side="right")
        self.btn_stop.config(state="disabled")

        # Linha de botões inferior (sem o "Carregar" aqui)
        frm_btn = ttk.Frame(self)
        frm_btn.pack(fill="x", **pad)
        self.btn_run = ttk.Button(frm_btn, text="Executar", style="Run.TButton", command=self._run_clicked, cursor="hand2")
        self.btn_run.pack(side="left")
        ttk.Button(frm_btn, text="Limpar", command=self._clear_all).pack(side="left", padx=(8,0))

        # Log
        frm_log = ttk.LabelFrame(self, text="Log")
        frm_log.pack(fill="both", expand=True, **pad)
        self.txt_log = tk.Text(frm_log, height=10, state="disabled", wrap="none")
        self.txt_log.pack(fill="both", expand=True, padx=6, pady=6)

        # Rodapé: Dica + Indicador de conexão na MESMA LINHA
        footer = ttk.Frame(self)
        footer.pack(fill="x", padx=8, pady=(0, 8))

        # Dica (à esquerda)
        lbl_tip = ttk.Label(footer, text="Dica: deixe o SAP GUI logado no mesmo SID/Cliente informados.")
        lbl_tip.pack(side="left")

        # Indicador (à direita)
        right_box = ttk.Frame(footer)
        right_box.pack(side="right")

        footer_bg = self.cget("background")
        self.sap_status_canvas = tk.Canvas(right_box, width=16, height=16, highlightthickness=0, bg=footer_bg, bd=0)
        self.sap_status_canvas.pack(side="right", padx=(0, 4))

        self.sap_status_lbl = tk.Label(right_box, text=" SAP desconectado", anchor="e")
        self.sap_status_lbl.pack(side="right")

    # ---- Persistência e Log ----
    def _on_close(self):
        try:
            save_config(self.var_sid.get().strip(), self.var_client.get().strip(), self.var_base.get().strip())
        finally:
            self.destroy()

    def _log_local_and_file(self, msg: str):
        ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        line = f"{ts} {msg}"
        append_logfile(line)
        self.txt_log.configure(state="normal")
        self.txt_log.insert("end", msg.rstrip() + "\n")
        self.txt_log.see("end")
        self.txt_log.configure(state="disabled")
        self.update_idletasks()

    def log(self, msg: str):
        self._log_local_and_file(msg)

    # ---- Util GUI ----
    def _choose_folder(self):
        d = filedialog.askdirectory(initialdir=self.var_base.get() or os.path.expanduser("~"))
        if d:
            self.var_base.set(d)

    def _clear_all(self):
        self.txt_pos.delete("1.0", "end")
        self.txt_log.configure(state="normal")
        self.txt_log.delete("1.0", "end")
        self.txt_log.configure(state="disabled")
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.po_to_iid.clear()

    def _parse_po_list(self, raw: str):
        tokens = re.split(r"[\n,;]+", raw)
        pos = [t.strip() for t in tokens if t.strip()]
        pos = [re.sub(r"\D", "", p) or p for p in pos]
        pos = [p for p in pos if p]
        seen = set()
        uniq = []
        for p in pos:
            if p not in seen:
                seen.add(p)
                uniq.append(p)
        return uniq

    def _load_table_from_text(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.po_to_iid.clear()

        po_list = self._parse_po_list(self.txt_pos.get("1.0", "end"))
        for po in po_list:
            iid = self.tree.insert("", "end", values=(po, "⏳", ""), tags=("pending",))
            self.po_to_iid[po] = iid

    # ---- Execução / Interrupção ----
    def _run_clicked(self):
        sid = self.var_sid.get().strip()
        client = self.var_client.get().strip()
        base = self.var_base.get().strip()

        if not sid or not client:
            messagebox.showerror("Erro", "Preencha SID e Cliente.")
            return
        if not base:
            messagebox.showerror("Erro", "Escolha a pasta base de destino.")
            return

        if not self.tree.get_children():
            self._load_table_from_text()
            if not self.tree.get_children():
                messagebox.showerror("Erro", "Informe pelo menos um pedido.")
                return

        w_system_joined = f"{sid}{client}"

        self.stop_event.clear()
        self.btn_run.config(state="disabled")
        self.btn_stop.config(state="normal")

        self.worker_thread = threading.Thread(target=self._worker, args=(w_system_joined, base), daemon=True)
        self.worker_thread.start()

    def _stop_clicked(self):
        self.stop_event.set()
        self.log("[INFO] Interrupção solicitada pelo usuário. Aguardar finalizar passo atual...")

    # ---- Helpers de atualização segura (UI thread) ----
    def _update_cell_async(self, iid, column, value):
        def _do():
            vals = list(self.tree.item(iid, "values"))
            cols = {"po":0, "status":1, "anexos":2}
            vals[cols[column]] = value
            self.tree.item(iid, values=vals)
        self.after(0, _do)

    def _set_row_status(self, iid, status: str):
        symbol = {"ok": "✅", "fail": "❌", "none": "➖"}.get(status, "⏳")
        def _do():
            vals = list(self.tree.item(iid, "values"))
            vals[1] = symbol
            self.tree.item(iid, values=vals, tags=(status,))
        self.after(0, _do)

    def _progress_cb_factory(self, iid, total):
        # retorna função progress_cb(saved, total)
        def cb(saved, total_inner):
            self._update_cell_async(iid, "anexos", f"{saved} / {total_inner}")
        return cb

    # ========= Worker =========
    def _worker(self, w_system_joined: str, base_folder: str):
        try:
            app = get_sap()
            conn, sess = attach_session(app, w_system_joined)

            # Mantém estado da janela do SAP GUI (não maximiza)

            self.log(f"[INFO] Sessão conectada em {w_system_joined}.")

            for iid in self.tree.get_children():
                if self.stop_event.is_set():
                    self.log("[INFO] Interrupção detectada — encerrando processamento dos pedidos restantes.")
                    break

                po = str(self.tree.set(iid, "po")).strip()
                if not po:
                    self._set_row_status(iid, "fail")
                    continue

                self.log(f"[INFO] Processando PO {po}...")
                ok_pos = set_po_number(sess, po)
                if not ok_pos:
                    self.log(f"[ERRO] {po}: campo do pedido não encontrado.")
                    self._set_row_status(iid, "fail")
                    continue

                if self.stop_event.is_set():
                    break

                # Checa anexos e seta "0 / N" (ou "0 / 0")
                try:
                    total = check_has_attachments(sess)
                except Exception as e:
                    self.log(f"[ERRO] {po}: ao abrir/verificar GOS - {e}")
                    self._set_row_status(iid, "fail")
                    continue

                if total <= 0:
                    self._update_cell_async(iid, "anexos", "0 / 0")
                    self.log(f"[INFO] {po}: nenhum anexo encontrado. Nada a baixar.")
                    try:
                        sess.findById("wnd[1]/tbar[0]/btn[12]").press()
                    except pywintypes.com_error:
                        pass
                    self._set_row_status(iid, "none")
                    continue

                # Inicializa contador 0 / N
                self._update_cell_async(iid, "anexos", f"0 / {total}")

                if self.stop_event.is_set():
                    # marca interrompido visualmente
                    self._update_cell_async(iid, "anexos", f"0 / {total} (interrompido)")
                    break

                # Exporta anexos com callback de progresso
                saved = 0
                try:
                    progress_cb = self._progress_cb_factory(iid, total)
                    saved = export_all_attachments(sess, po, base_folder, total, self.log, self.stop_event, progress_cb)
                except Exception as e:
                    self._set_row_status(iid, "fail")
                    self._update_cell_async(iid, "anexos", f"{saved} / {total}")
                    self.log(f"[ERRO] {po}: ao exportar anexos - {e}")
                    continue

                # Interrompido?
                if self.stop_event.is_set():
                    self._update_cell_async(iid, "anexos", f"{saved} / {total} (interrompido)")
                    # Status: se pelo menos 1 salvo, considerar ok parcial como ok; senão neutro
                    if saved > 0:
                        self._set_row_status(iid, "ok")
                    else:
                        self._set_row_status(iid, "none")
                    self.log(f"[INFO] {po}: extração interrompida; {saved} anexos salvos (de {total}).")
                    break

                # Final normal
                if saved > 0:
                    self._set_row_status(iid, "ok")
                    self._update_cell_async(iid, "anexos", f"{saved} / {total}")
                    self.log(f"[OK] {po}: {saved} anexos exportados.")
                else:
                    self._set_row_status(iid, "none")
                    self._update_cell_async(iid, "anexos", f"0 / {total}")
                    self.log(f"[WARN] {po}: nenhum anexo exportado (após checagem positiva).")

            # Após sair do loop (normal ou interrupção), voltar ao menu
            self.log("[INFO] Retornando ao menu geral...]")
            try:
                return_to_easy_access(sess)
            except Exception:
                pass

            if self.stop_event.is_set():
                self.log("[FIM] Processo interrompido pelo usuário.")
            else:
                self.log("[FIM] Processo finalizado.")

        except Exception as e:
            self.log(f"[FATAL] {e}")
        finally:
            self.btn_run.config(state="normal")
            self.btn_stop.config(state="disabled")

    # ---- Indicador de conexão SAP (rodapé) ----
    def _set_sap_status(self, ok: bool, text: str = ""):
        """Atualiza o círculo colorido + texto."""
        color = "#28a745" if ok else "#dc3545"  # verde / vermelho
        if not text:
            text = "conectado" if ok else "desconectado"

        # Redesenha o círculo no Canvas
        self.sap_status_canvas.delete("all")
        # círculo 12x12 com leve margem
        self.sap_status_canvas.create_oval(2, 2, 14, 14, fill=color, outline=color)

        # Atualiza texto
        self.sap_status_lbl.config(text=f" SAP {text}")

    def _sap_monitor_tick(self):
        # Checa periodicamente a conexão e atualiza o rodapé
        sid = self.var_sid.get().strip()
        client = self.var_client.get().strip()
        joined = f"{sid}{client}" if sid and client else ""

        ok = False
        info = ""
        try:
            app = get_sap()  # pode lançar se SAPGUI não estiver aberto
            if joined:
                try:
                    _, sess = attach_session(app, joined)
                    ok = True
                    info = f"{sess.Info.SystemName}{sess.Info.Client} · Usuário {sess.Info.User}"
                except Exception:
                    ok = False
            else:
                # Se SID/Cliente não preenchidos, tenta detectar qualquer sessão aberta
                for conn in app.Children:
                    for sess in conn.Children:
                        ok = True
                        info = f"{sess.Info.SystemName}{sess.Info.Client} · Usuário {sess.Info.User}"
                        break
                    if ok:
                        break
        except Exception:
            ok = False

        self._set_sap_status(ok, info if info else ("conectado" if ok else "desconectado"))
        self.after(2000, self._sap_monitor_tick)  # verifica a cada 2s


if __name__ == "__main__":
    app = App()
    app.mainloop()
