import os
import re
import time
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import threading
import requests
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment

# ── palette ──────────────────────────────────────────────────────────────────
BG        = "#0d0e0f"
BG2       = "#161819"
BG3       = "#1e2022"
BORDER    = "#2a2d30"
ACCENT    = "#7c3aed"       # purple (tracker active-row vibe)
ACCENT2   = "#a855f7"
GREEN     = "#22c55e"
RED       = "#ef4444"
CYAN      = "#22d3ee"
YELLOW    = "#facc15"
FG        = "#d4d4d8"
FG_DIM    = "#71717a"
FG_BRIGHT = "#f4f4f5"
FONT_MONO = ("Courier New", 9)
FONT_SM   = ("Courier New", 8)
FONT_LG   = ("Courier New", 11, "bold")
FONT_HEAD = ("Courier New", 13, "bold")

HTTP_HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}
MAPS_RE = re.compile(r"https?://(maps\.app\.goo\.gl|goo\.gl/maps|maps\.google\.com|www\.google\.com/maps)")


def is_maps_url(val):
    return isinstance(val, str) and bool(MAPS_RE.search(val))


def detect_maps_column(ws):
    header_keywords = ["maps", "link", "localiz", "mapa", "url", "endereço", "endereco"]
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and not cell.value.strip().startswith("http"):
                lower = cell.value.lower().strip()
                if any(k in lower for k in header_keywords):
                    col = cell.column
                    for r in range(cell.row + 1, min(cell.row + 30, ws.max_row + 1)):
                        if is_maps_url(ws.cell(row=r, column=col).value):
                            return col, cell.row
        if row[0].row > 20:
            break
    col_counts = {}
    for row in ws.iter_rows():
        for cell in row:
            if is_maps_url(cell.value):
                col_counts[cell.column] = col_counts.get(cell.column, 0) + 1
    if not col_counts:
        return None, None
    best_col = max(col_counts, key=lambda c: col_counts[c])
    for row in ws.iter_rows(min_col=best_col, max_col=best_col):
        if is_maps_url(row[0].value):
            return best_col, max(1, row[0].row - 1)
    return best_col, 1


def find_label_column(ws, header_row, col_maps):
    label_keywords = ["local", "endereço", "endereco", "relação", "relacao", "logradouro", "rua", "av"]
    if header_row:
        for cell in ws[header_row]:
            if isinstance(cell.value, str) and any(k in cell.value.lower() for k in label_keywords):
                return cell.column
    return max(1, col_maps - 1)


def resolve_maps_link(url: str):
    try:
        resp = requests.get(url, headers=HTTP_HEADERS, allow_redirects=True, timeout=15)
        fu = resp.url
        m = re.search(r"@(-?\d+\.\d+),(-?\d+\.\d+)", fu)
        if m: return m.group(1), m.group(2)
        m = re.search(r"/search/(-?\d+\.\d+),\+?(-?\d+\.\d+)", fu)
        if m: return m.group(1), m.group(2)
        m = re.search(r"[?&]q=(-?\d+\.\d+)[,+]+(-?\d+\.\d+)", fu)
        if m: return m.group(1), m.group(2)
        m = re.search(r"@(-?\d+\.\d+),(-?\d+\.\d+)", resp.text)
        if m: return m.group(1), m.group(2)
        return None, None
    except Exception:
        return None, None


def process_file(filepath, log_cb, done_cb):
    try:
        wb_in = openpyxl.load_workbook(filepath)
        ws_in = wb_in.active
        log_cb(f"ARQV  {os.path.basename(filepath)}")
        log_cb(f"ABA   '{ws_in.title}'  {ws_in.max_row} linhas x {ws_in.max_column} colunas")
        log_cb("SCAN  detectando coluna de links...")

        col_maps, header_row = detect_maps_column(ws_in)
        if col_maps is None:
            log_cb("ERR   nenhum link do Google Maps encontrado")
            done_cb(filepath, None, 0, 0); return

        from openpyxl.utils import get_column_letter
        log_cb(f"COL   {get_column_letter(col_maps)} (#{col_maps})  cabecalho linha {header_row}")

        col_label  = find_label_column(ws_in, header_row, col_maps)
        data_start = (header_row or 1) + 1

        links = []
        for r in range(data_start, ws_in.max_row + 1):
            url   = ws_in.cell(row=r, column=col_maps).value
            local = ws_in.cell(row=r, column=col_label).value or ""
            if is_maps_url(url):
                links.append((r, url, str(local)))

        if not links:
            log_cb("ERR   nenhum link valido para processar")
            done_cb(filepath, None, 0, 0); return

        log_cb(f"ROWS  {len(links)} links na fila\n")

        wb_out = openpyxl.Workbook()
        ws_out = wb_out.active
        ws_out.title = "Coordenadas"

        hfill = PatternFill(start_color="1F3864", end_color="1F3864", fill_type="solid")
        hfont = Font(color="FFFFFF", bold=True, size=11)
        for ci, lbl in enumerate(["Link Google Maps", "Latitude", "Longitude"], 1):
            c = ws_out.cell(row=1, column=ci, value=lbl)
            c.fill = hfill; c.font = hfont
            c.alignment = Alignment(horizontal="center", vertical="center")
        ws_out.row_dimensions[1].height = 22
        ws_out.column_dimensions["A"].width = 48
        ws_out.column_dimensions["B"].width = 16
        ws_out.column_dimensions["C"].width = 16

        fill_ok  = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        fill_err = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        ok_count = err_count = 0

        for i, (row_idx, url, local) in enumerate(links, 1):
            log_cb(f"[{i:02d}/{len(links):02d}]  {local[:48]}...")
            lat, lng = resolve_maps_link(url)
            out_row = i + 1
            ws_out.cell(row=out_row, column=1, value=url)
            if lat and lng:
                ws_out.cell(row=out_row, column=2, value=lat).fill = fill_ok
                ws_out.cell(row=out_row, column=3, value=lng).fill = fill_ok
                log_cb(f"  >>   {lat}  {lng}")
                ok_count += 1
            else:
                ws_out.cell(row=out_row, column=2, value="ERRO").fill = fill_err
                ws_out.cell(row=out_row, column=3, value="ERRO").fill = fill_err
                log_cb(f"  !!   nao foi possivel extrair coordenadas")
                err_count += 1
            time.sleep(0.5)

        done_cb(filepath, wb_out, ok_count, err_count)
    except Exception as e:
        log_cb(f"FATAL erro critico: {e}")
        done_cb(None, None, 0, 0)


# ── helpers ───────────────────────────────────────────────────────────────────
def flat_btn(parent, text, cmd, fg=FG, bg=BG3, active_bg=ACCENT, w=None):
    b = tk.Button(
        parent, text=text, command=cmd,
        font=FONT_MONO, fg=fg, bg=bg,
        activeforeground=FG_BRIGHT, activebackground=active_bg,
        relief="flat", bd=0, cursor="hand2",
        padx=10, pady=4,
        **({"width": w} if w else {})
    )
    b.bind("<Enter>", lambda e: b.config(bg=active_bg, fg=FG_BRIGHT))
    b.bind("<Leave>", lambda e: b.config(bg=bg, fg=fg))
    return b


def h_sep(parent):
    tk.Frame(parent, bg=BORDER, height=1).pack(fill="x")


class TrackerLabel(tk.Frame):
    """A label with a left 'key' in dim color and a right 'value' in bright."""
    def __init__(self, parent, key, value="—", **kw):
        super().__init__(parent, bg=BG2, **kw)
        tk.Label(self, text=f" {key} ", font=FONT_SM, fg=FG_DIM, bg=BG2).pack(side="left")
        self._val = tk.Label(self, text=value, font=FONT_SM, fg=CYAN, bg=BG2)
        self._val.pack(side="left")

    def set(self, v):
        self._val.config(text=str(v))


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("GOALT  ◈  Extrator de Coordenadas")
        self.geometry("660x580")
        self.resizable(False, False)
        self.configure(bg=BG)
        self.option_add("*tearOff", False)
        self._blink_state = True
        self._blink_job   = None
        self._build()
        self._start_blink()

    # ── UI ────────────────────────────────────────────────────────────────────
    def _build(self):
        # ── title bar com logo GOALT ──
        top = tk.Frame(self, bg=BG, height=52)
        top.pack(fill="x")
        top.pack_propagate(False)

        # logo à esquerda
        logo_frame = tk.Frame(top, bg=BG)
        logo_frame.pack(side="left", padx=12, pady=6)
        tk.Label(logo_frame, text="G", font=("Courier New", 22, "bold"),
                 fg=ACCENT2, bg=BG).pack(side="left")
        tk.Label(logo_frame, text="O", font=("Courier New", 22, "bold"),
                 fg=FG_BRIGHT, bg=BG).pack(side="left")
        tk.Label(logo_frame, text="A", font=("Courier New", 22, "bold"),
                 fg=ACCENT2, bg=BG).pack(side="left")
        tk.Label(logo_frame, text="L", font=("Courier New", 22, "bold"),
                 fg=FG_BRIGHT, bg=BG).pack(side="left")
        tk.Label(logo_frame, text="T", font=("Courier New", 22, "bold"),
                 fg=ACCENT2, bg=BG).pack(side="left")

        # subtítulo à direita
        sub = tk.Frame(top, bg=BG)
        sub.pack(side="right", padx=12, pady=6)
        tk.Label(sub, text="extrator de coordenadas", font=("Courier New", 8),
                 fg=FG_DIM, bg=BG).pack(anchor="e")
        tk.Label(sub, text="google maps  →  lat / lng", font=("Courier New", 8),
                 fg=ACCENT, bg=BG).pack(anchor="e")

        # linha roxa decorativa abaixo do título
        tk.Frame(self, bg=ACCENT, height=2).pack(fill="x")

        # ── file row ──
        file_row = tk.Frame(self, bg=BG2, pady=7)
        file_row.pack(fill="x")
        tk.Label(file_row, text="  ARQUIVO:", font=FONT_SM, fg=FG_DIM, bg=BG2).pack(side="left")
        self.path_var = tk.StringVar(value="nenhum arquivo selecionado")
        tk.Label(file_row, textvariable=self.path_var,
                 font=FONT_SM, fg=YELLOW, bg=BG2,
                 anchor="w", width=52).pack(side="left", padx=4)

        # botão ABRIR — vai piscar até o usuário selecionar
        self._btn_open = tk.Button(
            file_row, text="[ ABRIR ARQUIVO ]",
            command=self._choose_file,
            font=("Courier New", 9, "bold"),
            fg=BG, bg=GREEN,
            activeforeground=BG, activebackground=ACCENT2,
            relief="flat", bd=0, cursor="hand2",
            padx=10, pady=4
        )
        self._btn_open.pack(side="right", padx=8)

        h_sep(self)

        # ── stats row ──
        stats = tk.Frame(self, bg=BG2)
        stats.pack(fill="x")
        self._lbl_links  = TrackerLabel(stats, "LINKS")
        self._lbl_links.pack(side="left", padx=(6, 0))
        self._lbl_ok     = TrackerLabel(stats, "OK")
        self._lbl_ok.pack(side="left", padx=6)
        self._lbl_err    = TrackerLabel(stats, "ERROS")
        self._lbl_err.pack(side="left")
        self._lbl_status = TrackerLabel(stats, "STATUS", "aguardando")
        self._lbl_status.pack(side="right", padx=6)

        h_sep(self)

        # ── progress bar ──
        prog_frame = tk.Frame(self, bg=BG, pady=3)
        prog_frame.pack(fill="x")
        style = ttk.Style()
        style.theme_use("default")
        style.configure("Tracker.Horizontal.TProgressbar",
                        troughcolor=BG3, background=ACCENT,
                        darkcolor=ACCENT, lightcolor=ACCENT2,
                        bordercolor=BG, thickness=6)
        self._prog = ttk.Progressbar(prog_frame, style="Tracker.Horizontal.TProgressbar",
                                     mode="indeterminate", length=660)
        self._prog.pack(fill="x")

        # ── log panel ──
        log_outer = tk.Frame(self, bg=BORDER, padx=1, pady=1)
        log_outer.pack(fill="both", expand=True, padx=8, pady=6)

        log_header = tk.Frame(log_outer, bg=BG3)
        log_header.pack(fill="x")
        for txt, w in [("  LINHA", 7), ("  MENSAGEM", 70)]:
            tk.Label(log_header, text=txt, font=FONT_SM, fg=FG_DIM, bg=BG3,
                     anchor="w", width=w).pack(side="left")

        tk.Frame(log_outer, bg=BORDER, height=1).pack(fill="x")

        log_inner = tk.Frame(log_outer, bg=BG2)
        log_inner.pack(fill="both", expand=True)
        sb = tk.Scrollbar(log_inner, bg=BG3, troughcolor=BG, bd=0, relief="flat")
        sb.pack(side="right", fill="y")
        self._log = tk.Text(log_inner, font=FONT_MONO, bg=BG2, fg=FG,
                            insertbackground=ACCENT2, selectbackground=ACCENT,
                            yscrollcommand=sb.set, state="disabled",
                            relief="flat", bd=0, padx=4, pady=2,
                            wrap="none", height=14)
        self._log.pack(fill="both", expand=True)
        sb.config(command=self._log.yview)

        self._log.tag_config("ok",    foreground=GREEN)
        self._log.tag_config("err",   foreground=RED)
        self._log.tag_config("info",  foreground=CYAN)
        self._log.tag_config("dim",   foreground=FG_DIM)
        self._log.tag_config("warn",  foreground=YELLOW)
        self._log.tag_config("coord", foreground=ACCENT2)

        # ── bottom bar ──
        h_sep(self)
        bot = tk.Frame(self, bg=BG2, pady=5)
        bot.pack(fill="x")
        tk.Label(bot, text="  celulas verdes = ok   vermelhas = erro  ", font=FONT_SM,
                 fg=FG_DIM, bg=BG2).pack(side="left")
        self._btn_run = tk.Button(
            bot, text="▶  EXTRAIR COORDENADAS",
            command=self._run,
            font=("Courier New", 10, "bold"),
            fg=FG_BRIGHT, bg=ACCENT,
            activeforeground=FG_BRIGHT, activebackground=ACCENT2,
            relief="flat", bd=0, cursor="hand2",
            padx=14, pady=6, state="disabled"
        )
        self._btn_run.bind("<Enter>", lambda e: self._btn_run.config(bg=ACCENT2) if str(self._btn_run["state"]) != "disabled" else None)
        self._btn_run.bind("<Leave>", lambda e: self._btn_run.config(bg=ACCENT))
        self._btn_run.pack(side="right", padx=8)

        self._row_counter = 0

    # ── blink do botão ABRIR ───────────────────────────────────────────────────
    def _start_blink(self):
        self._blink_job = self.after(500, self._blink_tick)

    def _blink_tick(self):
        if not hasattr(self, "_filepath"):
            self._blink_state = not self._blink_state
            self._btn_open.config(
                bg=GREEN if self._blink_state else BG3,
                fg=BG    if self._blink_state else GREEN
            )
        self._blink_job = self.after(500, self._blink_tick)

    def _stop_blink(self):
        if self._blink_job:
            self.after_cancel(self._blink_job)
            self._blink_job = None
        self._btn_open.config(bg=BG3, fg=FG_DIM)

    # ── logic ─────────────────────────────────────────────────────────────────
    def _choose_file(self):
        path = filedialog.askopenfilename(
            title="Selecione o arquivo Excel",
            filetypes=[("Arquivos Excel", "*.xlsx *.xlsm"), ("Todos", "*.*")]
        )
        if path:
            self.path_var.set(os.path.basename(path))
            self._filepath = path
            self._btn_run.config(state="normal")
            self._stop_blink()
            self._log_clear()
            self._log_line(f"carregado  {path}", "info")

    def _log_clear(self):
        self._log.config(state="normal")
        self._log.delete("1.0", "end")
        self._log.config(state="disabled")
        self._row_counter = 0

    def _log_line(self, msg: str, tag: str = ""):
        self._row_counter += 1
        row_str = f"{self._row_counter:04d} │ "

        def _do():
            self._log.config(state="normal")
            self._log.insert("end", row_str, "dim")
            self._log.insert("end", msg + "\n", tag or "")
            self._log.see("end")
            self._log.config(state="disabled")
        self.after(0, _do)

    def _run(self):
        if not hasattr(self, "_filepath") or not os.path.exists(self._filepath):
            messagebox.showerror("Erro", "Arquivo nao encontrado.")
            return
        self._btn_run.config(state="disabled")
        self._prog.start(12)
        self._lbl_status.set("processando")
        self._log_clear()
        threading.Thread(target=process_file,
                         args=(self._filepath, self._smart_log, self._done),
                         daemon=True).start()

    def _smart_log(self, msg: str):
        if msg.startswith("  >>"):
            tag = "coord"
        elif msg.startswith("  !!") or "ERR" in msg[:6] or "FATAL" in msg[:6]:
            tag = "err"
        elif msg.startswith("ARQV") or msg.startswith("ABA") or msg.startswith("ROWS"):
            tag = "info"
        elif msg.startswith("COL") or msg.startswith("SCAN"):
            tag = "warn"
        elif msg.startswith("["):
            tag = "dim"
        else:
            tag = ""
        self._log_line(msg, tag)

    def _done(self, original_path, wb_out, ok_count, err_count):
        def _finish():
            self._prog.stop()
            self._btn_run.config(state="normal")
            self._lbl_ok.set(ok_count)
            self._lbl_err.set(err_count)
            self._lbl_status.set("concluido" if wb_out else "erro")

            if wb_out is None:
                messagebox.showerror("Erro", "Falha ao processar o arquivo.\nVeja o log para detalhes.")
                return

            base, _ = os.path.splitext(original_path)
            out_path = base + "_coordenadas.xlsx"
            try:
                wb_out.save(out_path)
                self._log_line(f"salvo   {out_path}", "ok")
                self._log_line(f"resultado  {ok_count} ok  /  {err_count} erro(s)", "info")
                messagebox.showinfo("Concluido",
                    f"Extracao concluida!\n\n"
                    f"{ok_count} coordenada(s) extraida(s)\n"
                    f"{err_count} erro(s)\n\n"
                    f"Arquivo salvo em:\n{out_path}")
            except Exception as e:
                messagebox.showerror("Erro ao salvar", str(e))
        self.after(0, _finish)


if __name__ == "__main__":
    app = App()
    app.mainloop()
