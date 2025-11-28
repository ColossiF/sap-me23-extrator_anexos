# -*- coding: utf-8 -*-
"""
SAP ME23 - Download de Anexos (GOS) v17
- Base v16 (com scrollbars e layout da v15).
- NOVO: Botão "Pausar" à esquerda de "Interromper", ativo somente durante execução.
- Pausa cooperativa: permite Continuar do ponto exato onde parou (PO e anexo corrente).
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
                try:
                    queue.append(node.Children.Item(i))
                except Exception:
                    queue.append(node.Children[i])
        except Exception:
            pass
    return None

# ======= CONEXÃO SAP (ajustada para ficar igual ao segundo script) =======

def get_sap(max_tentativas=8, espera=0.7):
    """
    Obtém o ScriptingEngine do SAPGUI com tentativas e espera,
    igual ao segundo script, para evitar erros em máquinas diferentes.
    """
    for _ in range(max_tentativas):
        try:
            SapGuiAuto = win32.GetObject("SAPGUI")
            return SapGuiAuto.GetScriptingEngine
        except pywintypes.com_error:
            time.sleep(espera)
        except Exception:
            time.sleep(espera)
    raise RuntimeError("SAPGUI não está disponível.")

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
            _ = int(getattr(grid, "RowCount", 0))
            return grid
        except Exception:
            continue

    grid = bfs_find_grid_with_getcell(sess, "wnd[1]")
    if grid:
        _ = int(getattr(grid, "RowCount", 0))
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

def export_all_attachments(sess, docno: str, base_folder: str, total: int,
                           log_fn, stop_event: threading.Event, pause_event: threading.Event,
                           progress_cb=None) -> int:
    """
    Exporta anexos; respeita stop_event/pause_event e atualiza progresso via callback (saved, total).
    Pode ser retomada sem perder o índice corrente do anexo.
    """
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
        # Parada/pausa cooperativa antes de cada item
        if stop_event.is_set():
            break
        while pause_event.is_set() and not stop_event.is_set():
            time.sleep(0.1)

        # Seleciona a linha corrente
        alist.CurrentCellRow = str(i)
        alist.selectedRows   = str(i)

        # (opcional) leitura de descrição
        try:
            _ = str(alist.GetCellValue(i, "BITM_DESCR"))
        except Exception:
            pass

        # Dispara export
        alist.PressToolbarButton("%ATTA_EXPORT")

        try:
            focus_text = sess.ActiveWindow.GuiFocus.Text
        except pywintypes.com_error:
            focus_text = ""

        if focus_text == "SAPGUI.GridViewCtrl.1":
            # popup não abriu, p/ este item não há download
            continue

        # Pausa novamente enquanto o popup está aberto (antes de preencher)
        if stop_event.is_set():
            break
        while pause_event.is_set() and not stop_event.is_set():
            time.sleep(0.1)

        dy_path = try_find(sess, "wnd[1]/usr/ctxtDY_PATH", timeout=2.0)
        dy_file = try_find(sess, "wnd[1]/usr/ctxtDY_FILENAME", timeout=2.0)
        if dy_path is None or dy_file is None:
            continue

        att_no = get_attachment_ordinal(alist, i)
        orig_name = dy_file.Text
        new_name  = f"{docno}_{att_no}_{orig_name}"

        dy_path.Text = folder
        dy_file.Text = new_name

        # Confirma salvar
        sess.findById("wnd[1]/tbar[0]/btn[11]").press()
        saved += 1

        if progress_cb:
            try:
                progress_cb(saved, total)
            except Exception:
                pass

        # Pausa após salvar, caso acionada
        if stop_event.is_set():
            break
        while pause_event.is_set() and not stop_event.is_set():
            time.sleep(0.1)

    # Fecha lista de anexos, se estiver aberta
    try:
        sess.findById("wnd[1]/tbar[0]/btn[12]").press()
    except pywintypes.com_error:
        pass

    return saved

# ========= GUI =========
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("SAP ME23 - Download de Anexos (GOS) v17")
        self.geometry("1100x900")
        self.resizable(True, True)

        # Controle de interrupção/pausa e mapeamento de linhas
        self.stop_event = threading.Event()
        self.pause_event = threading.Event()
        self.is_paused = False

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
        self.style.configure("Pause.TButton", font=("Segoe UI", 9, "bold"))

        # Estilo da Treeview + fundo azul para todo o quadro
        self.status_bg = "#e6f2ff"
        self.style.configure("Status.Treeview",
                             background=self.status_bg,
                             fieldbackground=self.status_bg)

        self._build_ui()

        # Cores por status
        self.tree.tag_configure("ok", background="#d4edda")
        self.tree.tag_configure("fail", background="#f8d7da")
        self.tree.tag_configure("none", background="#e2e3e5")
        self.tree.tag_configure("pending", background=self.status_bg)

        # Log header
        log_session_header()
        self._log_local_and_file("[INFO] Aplicação iniciada.")

        # Status SAP (inicial)
        self._set_sap_status("fail", "desconectado")
        self.after(500, self._sap_monitor_tick)

        # Persistência ao fechar
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ---- UI ----
    def _build_ui(self):
        pad = {"padx": 8, "pady": 6}

        # Top inputs (uma linha)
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

        frm_top.columnconfigure(5, weight=1)

        # Middle split (entrada | botão | status)
        frm_mid = ttk.Frame(self)
        frm_mid.pack(fill="both", expand=True, **pad)

        frm_mid.grid_columnconfigure(0, weight=1)  # entrada
        frm_mid.grid_columnconfigure(1, weight=0)  # centro
        frm_mid.grid_columnconfigure(2, weight=2)  # status
        frm_mid.grid_rowconfigure(0, weight=1)

        # Entrada com scrollbars
        frm_input = ttk.LabelFrame(frm_mid, text="Pedidos (um por linha, vírgula ou ponto e vírgula)")
        frm_input.grid(row=0, column=0, sticky="nsew", padx=(0,6))

        frm_input_inner = ttk.Frame(frm_input)
        frm_input_inner.pack(fill="both", expand=True, padx=6, pady=6)

        y_in = ttk.Scrollbar(frm_input_inner, orient="vertical")
        x_in = ttk.Scrollbar(frm_input_inner, orient="horizontal")
        self.txt_pos = tk.Text(frm_input_inner, height=12, wrap="none",
                               yscrollcommand=y_in.set, xscrollcommand=x_in.set)
        y_in.config(command=self.txt_pos.yview)
        x_in.config(command=self.txt_pos.xview)

        self.txt_pos.grid(row=0, column=0, sticky="nsew")
        y_in.grid(row=0, column=1, sticky="ns")
        x_in.grid(row=1, column=0, sticky="we")
        frm_input_inner.grid_rowconfigure(0, weight=1)
        frm_input_inner.grid_columnconfigure(0, weight=1)

        # Coluna central: seta + botão Carregar
        frm_center = ttk.Frame(frm_mid)
        frm_center.grid(row=0, column=1, sticky="ns", padx=4)
        lbl_arrow = tk.Label(frm_center, text="", font=("Segoe UI", 20))
        lbl_arrow.pack(pady=(20, 6))
        self.btn_load = ttk.Button(frm_center, text="Carregar →", command=self._load_table_from_text, cursor="hand2")
        self.btn_load.pack()

        # Status com scrollbars
        frm_table = ttk.LabelFrame(frm_mid, text="Status")
        frm_table.grid(row=0, column=2, sticky="nsew", padx=(6,0))

        container = tk.Frame(frm_table, bg=self.status_bg)
        container.pack(fill="both", expand=True, padx=6, pady=6)

        tree_wrap = tk.Frame(container, bg=self.status_bg)
        tree_wrap.pack(fill="both", expand=True)

        self.tree = ttk.Treeview(tree_wrap,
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

        y_tv = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.tree.yview)
        x_tv = ttk.Scrollbar(tree_wrap, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=y_tv.set, xscrollcommand=x_tv.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        y_tv.grid(row=0, column=1, sticky="ns")
        x_tv.grid(row=1, column=0, sticky="we")
        tree_wrap.grid_rowconfigure(0, weight=1)
        tree_wrap.grid_columnconfigure(0, weight=1)

        # ---- Barra inferior sob a tabela: PAUSAR (à esquerda) e INTERROMPER (à direita) ----
        stop_bar = tk.Frame(container, bg=self.status_bg)
        stop_bar.pack(side="bottom", fill="x", pady=(6, 0))

        # Interromper (direita)
        self.btn_stop = ttk.Button(stop_bar, text="Interromper", style="Stop.TButton",
                                   command=self._stop_clicked, cursor="hand2")
        self.btn_stop.pack(side="right")
        self.btn_stop.config(state="disabled")

        # Pausar (à esquerda de Interromper -> também side="right", adicionado depois para ficar à esquerda)
        self.btn_pause = ttk.Button(stop_bar, text="Pausar", style="Pause.TButton",
                                    command=self._pause_resume_clicked, cursor="hand2")
        self.btn_pause.pack(side="right", padx=(0, 6))
        self.btn_pause.config(state="disabled")

        # Linha de botões inferior
        frm_btn = ttk.Frame(self)
        frm_btn.pack(fill="x", **pad)
        self.btn_run = ttk.Button(frm_btn, text="Executar", style="Run.TButton",
                                  command=self._run_clicked, cursor="hand2")
        self.btn_run.pack(side="left")
        ttk.Button(frm_btn, text="Limpar", command=self._clear_all).pack(side="left", padx=(8,0))

        # Log com scrollbars
        frm_log = ttk.LabelFrame(self, text="Log")
        frm_log.pack(fill="both", expand=True, **pad)

        log_wrap = ttk.Frame(frm_log)
        log_wrap.pack(fill="both", expand=True, padx=6, pady=6)

        y_log = ttk.Scrollbar(log_wrap, orient="vertical")
        x_log = ttk.Scrollbar(log_wrap, orient="horizontal")
        self.txt_log = tk.Text(log_wrap, height=10, state="disabled", wrap="none",
                               yscrollcommand=y_log.set, xscrollcommand=x_log.set)
        y_log.config(command=self.txt_log.yview)
        x_log.config(command=self.txt_log.xview)

        self.txt_log.grid(row=0, column=0, sticky="nsew")
        y_log.grid(row=0, column=1, sticky="ns")
        x_log.grid(row=1, column=0, sticky="we")
        log_wrap.grid_rowconfigure(0, weight=1)
        log_wrap.grid_columnconfigure(0, weight=1)

        # Rodapé: Dica + Indicador de conexão na mesma linha
        footer = ttk.Frame(self)
        footer.pack(fill="x", padx=8, pady=(0, 8))

        lbl_tip = ttk.Label(footer, text="Dica: deixe o SAP GUI logado no mesmo SID/Cliente informados.")
        lbl_tip.pack(side="left")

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

    # ---- Execução / Pausa / Interrupção ----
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
        self.pause_event.clear()
        self.is_paused = False

        self.btn_run.config(state="disabled")
        self._set_pause_button(enabled=True, paused=False)
        self.btn_stop.config(state="normal")

        self.worker_thread = threading.Thread(target=self._worker, args=(w_system_joined, base), daemon=True)
        self.worker_thread.start()

    def _set_pause_button(self, enabled: bool, paused: bool):
        if enabled:
            self.btn_pause.config(state="normal")
        else:
            self.btn_pause.config(state="disabled")
        self.btn_pause.config(text="Continuar" if paused else "Pausar")

    def _pause_resume_clicked(self):
        if not self.is_paused:
            # colocar em pausa
            self.pause_event.set()
            self.is_paused = True
            self._set_pause_button(enabled=True, paused=True)
            self.log("[INFO] Pausado pelo usuário.")
        else:
            # continuar
            self.pause_event.clear()
            self.is_paused = False
            self._set_pause_button(enabled=True, paused=False)
            self.log("[INFO] Continuação solicitada pelo usuário.")

    def _stop_clicked(self):
        self.stop_event.set()
        # Ao interromper, também limpa a pausa (para não travar encerramento)
        self.pause_event.clear()
        self.is_paused = False
        self._set_pause_button(enabled=False, paused=False)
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
        def cb(saved, total_inner):
            self._update_cell_async(iid, "anexos", f"{saved} / {total_inner}")
        return cb

    # ========= Worker =========
    def _worker(self, w_system_joined: str, base_folder: str):
        import pythoncom
        pythoncom.CoInitialize()

        try:
            app = get_sap()
            _, sess = attach_session(app, w_system_joined)

            self.log(f"[INFO] Sessão conectada em {w_system_joined}.")

            for iid in self.tree.get_children():
                # Verifica stop/pausa entre POs
                if self.stop_event.is_set():
                    self.log("[INFO] Interrupção detectada — encerrando pedidos restantes.")
                    break
                while self.pause_event.is_set() and not self.stop_event.is_set():
                    time.sleep(0.1)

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
                while self.pause_event.is_set() and not self.stop_event.is_set():
                    time.sleep(0.1)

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
                    self._update_cell_async(iid, "anexos", f"0 / {total} (interrompido)")
                    break
                while self.pause_event.is_set() and not self.stop_event.is_set():
                    time.sleep(0.1)

                # Exporta anexos com callback de progresso e suporte a pausa
                saved = 0
                try:
                    progress_cb = self._progress_cb_factory(iid, total)
                    saved = export_all_attachments(
                        sess, po, base_folder, total, self.log,
                        self.stop_event, self.pause_event, progress_cb
                    )
                except Exception as e:
                    self._set_row_status(iid, "fail")
                    self._update_cell_async(iid, "anexos", f"{saved} / {total}")
                    self.log(f"[ERRO] {po}: ao exportar anexos - {e}")
                    continue

                # Interrompido?
                if self.stop_event.is_set():
                    self._update_cell_async(iid, "anexos", f"{saved} / {total} (interrompido)")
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
            self.log("[INFO] Retornando ao menu geral...")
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
            # Reset botões
            self.btn_run.config(state="normal")
            self.btn_stop.config(state="disabled")
            self._set_pause_button(enabled=False, paused=False)
            self.pause_event.clear()
            self.is_paused = False

            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass

    # ---- Indicador de conexão SAP (rodapé) ----
    def _set_sap_status(self, status_or_ok, text: str = ""):
        """
        Compatível com:
        - bool (True/False) como nas versões anteriores;
        - string "ok" / "warn" / "fail", como no segundo script.
        """
        if isinstance(status_or_ok, bool):
            status = "ok" if status_or_ok else "fail"
        else:
            status = str(status_or_ok)

        if status == "ok":
            color = "#28a745"
            default = "conectado"
        elif status == "warn":
            color = "#ffc107"
            default = "sem usuário"
        else:
            color = "#dc3545"
            default = "desconectado"

        if not text:
            text = default

        self.sap_status_canvas.delete("all")
        self.sap_status_canvas.create_oval(2, 2, 14, 14, fill=color, outline=color)
        self.sap_status_lbl.config(text=f" SAP {text}")

    def _autofill_sid_cliente_from_session(self, sess):
        """
        Mesmo comportamento do segundo script:
        só preenche SID/Cliente se ambos estiverem vazios na GUI
        e se o cliente da sessão não for '000'.
        """
        sid_gui = self.var_sid.get().strip()
        client_gui = self.var_client.get().strip()
        if sid_gui or client_gui:
            return

        try:
            sid = str(sess.Info.SystemName).strip()
            client = str(sess.Info.Client).strip()
        except Exception:
            return

        if not sid or not client or client == "000":
            return

        self.var_sid.set(sid)
        self.var_client.set(client)

    def _sap_monitor_tick(self):
        """
        Lógica espelhada do segundo script:
        - busca qualquer sessão SAP (logada ou não);
        - se tiver sessão logada -> status 'ok' (verde);
        - se tiver só sessão sem usuário -> status 'warn' (amarelo);
        - se não tiver sessão -> 'fail' (vermelho);
        - texto mostra SYS/CLIENT e usuário (ou 'sem usuário');
        - faz autofill de SID/Cliente se vazios.
        """
        sid_txt = self.var_sid.get().strip()
        client_txt = self.var_client.get().strip()
        joined = f"{sid_txt}{client_txt}" if sid_txt and client_txt else ""

        status = "fail"
        text = "desconectado"
        sess_for_fill = None

        try:
            app = get_sap()

            has_session = False
            chosen_any = None
            chosen_logged = None

            for conn in app.Children:
                for sess in conn.Children:
                    try:
                        sysname = str(sess.Info.SystemName)
                        client = str(sess.Info.Client).strip()
                        user = str(sess.Info.User or "").strip()
                    except Exception:
                        continue

                    has_session = True
                    sidclient = f"{sysname}{client}"

                    if chosen_any is None:
                        chosen_any = sess
                    if user and chosen_logged is None:
                        chosen_logged = sess

                    if joined and sidclient == joined:
                        if user:
                            chosen_logged = sess
                        else:
                            chosen_any = sess

            if has_session:
                sess_status = chosen_logged or chosen_any
                if chosen_logged:
                    status = "ok"
                else:
                    status = "warn"

                if sess_status:
                    try:
                        sysname = sess_status.Info.SystemName
                        client = sess_status.Info.Client
                        user = sess_status.Info.User
                        if user:
                            text = f"{sysname}{client} · Usuário {user}"
                        else:
                            text = f"{sysname}{client} · sem usuário"
                    except Exception:
                        text = "conectado" if status == "ok" else "sem usuário"

                sess_for_fill = chosen_logged or chosen_any
            else:
                status = "fail"
                text = "desconectado"
                sess_for_fill = None

        except Exception:
            status = "fail"
            text = "desconectado"
            sess_for_fill = None

        self._set_sap_status(status, text)

        if sess_for_fill:
            self._autofill_sid_cliente_from_session(sess_for_fill)

        self.after(2000, self._sap_monitor_tick)


if __name__ == "__main__":
    app = App()
    app.mainloop()
