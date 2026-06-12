# -*- coding: utf-8 -*-
"""
BCP · Transformador de Cartas  —  GUI monocroma estilo Mac OS clásico
"""
import tkinter as tk
from tkinter import filedialog
import threading
import os
from pathlib import Path
from datetime import datetime
from collections import OrderedDict
import openpyxl
from openpyxl import Workbook

# ── Paleta & Tipografía ────────────────────────────────────────────────────────
BG  = "#FFFFFF"
FG  = "#000000"
DIM = "#AAAAAA"

F_TL = ("Helvetica", 11, "bold")
F_HD = ("Helvetica",  9, "bold")
F_BD = ("Helvetica",  9)
F_MN = ("Courier New", 8)

# ── Índices de columna del input (siempre en este orden) ──────────────────────
CI_IDC   = 2
CI_TIT   = 3
CI_CTA   = 4
CI_MON   = 6
CI_DIR   = 7
CI_DIST  = 8
CI_PROV  = 9
CI_FECHA = 13

MESES = {1:"enero",2:"febrero",3:"marzo",4:"abril",5:"mayo",6:"junio",
         7:"julio",8:"agosto",9:"septiembre",10:"octubre",
         11:"noviembre",12:"diciembre"}


# ── Lógica de transformación ───────────────────────────────────────────────────
def _fdate(v):
    if not v:
        return ""
    try:
        dt = v if isinstance(v, datetime) else datetime.strptime(str(v).strip(), "%d/%m/%Y")
        return f"{dt.day} de {MESES[dt.month]} de {dt.year}"
    except Exception:
        return str(v)


def transform(inp, out, on_progress):
    wb = openpyxl.load_workbook(inp)
    ws = wb.active
    groups = OrderedDict()
    for row in ws.iter_rows(min_row=2, values_only=True):
        idc = row[CI_IDC]
        if idc:
            groups.setdefault(idc, []).append(row)
    total = len(groups)

    wb_out = Workbook()
    ws_out = wb_out.active
    ws_out.title = "Hoja1"
    ws_out.append(["FileName","FECHA","Asunto","Ruta_Base","Ruta_Archivo",
                   "CARTA","TITULAR","NOMBRE","IDC","DIRECCION",
                   "PROVINCIA","DISTRITO","REQUERIMIENTO",
                   "cuenta_soles","cuenta_dolares","Mail","mail2"])

    for carta_n, (idc, rows) in enumerate(groups.items(), start=1):
        r0 = rows[0]
        n  = carta_n + 1
        soles, dolares, ss, sd = [], [], set(), set()
        for r in rows:
            c = r[CI_CTA]
            m = (r[CI_MON] or "").lower()
            if "sol" in m and c not in ss:
                soles.append(f"Nº{c}"); ss.add(c)
            elif "lar" in m and c not in sd:
                dolares.append(f"Nº{c}"); sd.add(c)

        ws_out.append([
            f"=G{n}",
            '=CONCATENATE(TEXT(TODAY(),"DD")," de ",LOWER(TEXT(TODAY(),"mmmm"))," del ",YEAR(TODAY()))',
            f'=CONCATENATE("ENVIO DE INFORMACION / ",G{n}," - IDC : ",I{n})',
            r"C:\BCP\APPS\G763\Resultado",
            f'=CONCATENATE(D{n},"\\",G{n},".pdf")',
            f"CARTA {carta_n}",
            r0[CI_TIT], r0[CI_TIT], idc, r0[CI_DIR],
            (r0[CI_PROV] or "").strip(),
            (r0[CI_DIST] or "").strip(),
            _fdate(r0[CI_FECHA]),
            ",".join(soles)   if soles   else "NO APLICA",
            ",".join(dolares) if dolares else "NO APLICA",
            f'=+Q{n}&";comitecuentas@bcp.com.pe"',
            "josuevives@bcp.com.pe",
        ])
        on_progress(carta_n, total, str(r0[CI_TIT] or ""))

    wb_out.save(out)
    return total


# ── Botón Mac (Frame + Label, sin Canvas) ─────────────────────────────────────
class MacBtn(tk.Frame):
    """Borde negro 1 px vía marco exterior; contenido blanco que invierte al hover."""
    H = 26

    def __init__(self, parent, text, cmd=None, w=100, active=True, **kw):
        super().__init__(parent, bg=FG if active else DIM, width=w, height=self.H, **kw)
        self.pack_propagate(False)

        self._body = tk.Frame(self, bg=BG)
        self._body.pack(padx=1, pady=1, fill="both", expand=True)

        self._lbl = tk.Label(self._body, text=text, font=F_HD,
                             bg=BG, fg=FG if active else DIM,
                             cursor="hand2" if active else "")
        self._lbl.pack(expand=True, fill="both")

        self._cmd    = cmd
        self._active = active
        if active:
            self._bind_hover()

    def _bind_hover(self):
        for w in (self, self._body, self._lbl):
            w.bind("<Enter>",           self._hi)
            w.bind("<Leave>",           self._lo)
            w.bind("<ButtonRelease-1>", self._click)

    def _hi(self, _=None):
        if self._active:
            self._body.configure(bg=FG)
            self._lbl.configure(bg=FG, fg=BG)

    def _lo(self, _=None):
        if self._active:
            self._body.configure(bg=BG)
            self._lbl.configure(bg=BG, fg=FG)

    def _click(self, _=None):
        if self._active:
            self._lo()
            if self._cmd:
                self._cmd()

    def set_active(self, val: bool):
        self._active = val
        if val:
            self.configure(bg=FG)
            self._body.configure(bg=BG)
            self._lbl.configure(fg=FG, bg=BG, cursor="hand2")
            self._bind_hover()
        else:
            for w in (self, self._body, self._lbl):
                for ev in ("<Enter>", "<Leave>", "<ButtonRelease-1>"):
                    w.unbind(ev)
            self.configure(bg=DIM)
            self._lbl.configure(fg=DIM, bg=BG, cursor="")


# ── Barra de progreso Mac (Frames anidados, sin Canvas) ───────────────────────
class MacBar(tk.Frame):
    """Marco exterior negro = borde; frame interior blanco; fill negro que crece."""
    H = 14

    def __init__(self, parent, w=480, **kw):
        super().__init__(parent, bg=FG, width=w, height=self.H, **kw)
        self.pack_propagate(False)

        self._bg   = tk.Frame(self, bg=BG)
        self._bg.place(x=1, y=1, width=w - 2, height=self.H - 2)

        self._fill = tk.Frame(self._bg, bg=FG)
        self._fill.place(x=0, y=0, width=0, height=self.H - 2)

        self._total_w = w
        self._v       = 0.0

    def set(self, v: float):
        self._v = max(0.0, min(100.0, float(v)))
        fill_w  = int((self._total_w - 2) * self._v / 100)
        self._fill.place(width=fill_w)


# ── Ventana principal ─────────────────────────────────────────────────────────
class App(tk.Tk):
    WIN_W = 560

    def __init__(self):
        super().__init__()
        self.title("BCP · Transformador de Cartas")
        self.resizable(False, False)
        self.configure(bg=FG)   # 1 px de borde negro visible alrededor del inner frame

        self._inp  = tk.StringVar()
        self._odir = tk.StringVar()
        self._onam = tk.StringVar(value="output")
        self._stat = tk.StringVar(value="En espera.")
        self._info = tk.StringVar(value="Sin archivo cargado.")
        self._res  = None

        self._build_ui()

        self.update_idletasks()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        ww, wh = self.winfo_width(), self.winfo_height()
        self.geometry(f"+{(sw - ww) // 2}+{(sh - wh) // 2}")

    # ── Construcción ──────────────────────────────────────────────────────────
    def _build_ui(self):
        inner = tk.Frame(self, bg=BG)
        inner.pack(padx=1, pady=1, fill="both", expand=True)

        self._build_header(inner)

        body = tk.Frame(inner, bg=BG, padx=16, pady=10)
        body.pack(fill="both", expand=True)

        self._build_input_section(body)
        self._build_output_section(body)
        self._build_progress_section(body)
        self._build_action_buttons(body)
        self._build_log(body)

    def _build_header(self, parent):
        hdr = tk.Frame(parent, bg=FG, height=30)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)

        dots = tk.Frame(hdr, bg=FG)
        dots.pack(side="left", padx=10, pady=9)

        # Dots via Label (sin Canvas — compatible con Python 3.14 + cualquier modo de ventana)
        self._dot_close = tk.Label(dots, text="●", font=("Helvetica", 8),
                                   bg=FG, fg=BG, cursor="hand2")
        self._dot_close.pack(side="left", padx=2)
        self._dot_close.bind("<Button-1>", lambda e: self.destroy())
        self._dot_close.bind("<Enter>",
            lambda e: self._dot_close.configure(text="×", font=("Helvetica", 9, "bold")))
        self._dot_close.bind("<Leave>",
            lambda e: self._dot_close.configure(text="●", font=("Helvetica", 8)))

        self._dot_min = tk.Label(dots, text="●", font=("Helvetica", 8),
                                 bg=FG, fg=BG, cursor="hand2")
        self._dot_min.pack(side="left", padx=2)
        self._dot_min.bind("<Button-1>", lambda e: self.iconify())
        self._dot_min.bind("<Enter>",
            lambda e: self._dot_min.configure(text="−", font=("Helvetica", 9, "bold")))
        self._dot_min.bind("<Leave>",
            lambda e: self._dot_min.configure(text="●", font=("Helvetica", 8)))

        tk.Label(hdr, text="BCP  ·  TRANSFORMADOR DE CARTAS",
                 font=F_TL, bg=FG, fg=BG).pack(expand=True)

    def _sec_hdr(self, parent, label):
        f = tk.Frame(parent, bg=BG)
        f.pack(fill="x", pady=(10, 3))
        tk.Label(f, text=f" {label} ", font=F_HD, bg=FG, fg=BG, padx=2).pack(side="left")
        tk.Frame(f, bg=DIM, height=1).pack(side="left", fill="x", expand=True, pady=6)

    def _divider(self, parent):
        tk.Frame(parent, bg=FG, height=1).pack(fill="x", pady=5)

    def _build_input_section(self, p):
        self._sec_hdr(p, "ARCHIVO DE ENTRADA")

        row = tk.Frame(p, bg=BG)
        row.pack(fill="x", pady=2)
        tk.Entry(row, textvariable=self._inp, font=F_BD, bg=BG, fg=FG,
                 relief="solid", bd=1, state="readonly",
                 readonlybackground=BG, width=47).pack(side="left", ipady=3)
        tk.Frame(row, bg=BG, width=6).pack(side="left")
        self._btn_abrir = MacBtn(row, "Abrir…", cmd=self._browse_input, w=72)
        self._btn_abrir.pack(side="left")

        self._info_lbl = tk.Label(p, textvariable=self._info,
                                  font=F_BD, bg=BG, fg=DIM, anchor="w")
        self._info_lbl.pack(fill="x", pady=(2, 0))

    def _build_output_section(self, p):
        self._sec_hdr(p, "ARCHIVO DE SALIDA")

        r1 = tk.Frame(p, bg=BG)
        r1.pack(fill="x", pady=2)
        tk.Label(r1, text="Nombre:", font=F_BD, bg=BG, fg=FG,
                 width=8, anchor="w").pack(side="left")
        tk.Entry(r1, textvariable=self._onam, font=F_BD, bg=BG, fg=FG,
                 relief="solid", bd=1, width=30).pack(side="left", ipady=3)
        tk.Label(r1, text=".xlsx", font=F_BD, bg=BG, fg=DIM).pack(side="left", padx=(3, 0))

        r2 = tk.Frame(p, bg=BG)
        r2.pack(fill="x", pady=2)
        tk.Label(r2, text="Destino:", font=F_BD, bg=BG, fg=FG,
                 width=8, anchor="w").pack(side="left")
        tk.Entry(r2, textvariable=self._odir, font=F_BD, bg=BG, fg=FG,
                 relief="solid", bd=1, state="readonly",
                 readonlybackground=BG, width=30).pack(side="left", ipady=3)
        tk.Frame(r2, bg=BG, width=6).pack(side="left")
        self._btn_carpeta = MacBtn(r2, "Carpeta…", cmd=self._browse_outdir, w=80)
        self._btn_carpeta.pack(side="left")

    def _build_progress_section(self, p):
        self._sec_hdr(p, "PROGRESO")
        self._bar = MacBar(p, w=self.WIN_W - 34)
        self._bar.pack(pady=(0, 4))
        tk.Label(p, textvariable=self._stat,
                 font=F_BD, bg=BG, fg=FG, anchor="w").pack(fill="x")

    def _build_action_buttons(self, p):
        self._divider(p)
        row = tk.Frame(p, bg=BG)
        row.pack(fill="x", pady=(0, 4))
        self._btn_run  = MacBtn(row, "▶  TRANSFORMAR",     cmd=self._run,   w=148)
        self._btn_open = MacBtn(row, "↗  Abrir resultado", cmd=self._open,  w=140, active=False)
        self._btn_clr  = MacBtn(row, "↺  Limpiar",         cmd=self._reset, w=90)
        for b in (self._btn_run, self._btn_open, self._btn_clr):
            b.pack(side="left", padx=(0, 8))

    def _build_log(self, p):
        self._divider(p)
        hdr = tk.Frame(p, bg=BG)
        hdr.pack(fill="x", pady=(0, 4))
        tk.Label(hdr, text=" REGISTRO ", font=F_HD,
                 bg=FG, fg=BG, padx=2).pack(side="left")
        self._btn_log_clr = MacBtn(hdr, "Limpiar", cmd=self._clear_log, w=66)
        self._btn_log_clr.pack(side="right")

        log_outer = tk.Frame(p, bg=FG)
        log_outer.pack(fill="x", pady=(0, 8))
        self._log = tk.Text(
            log_outer, height=5, font=F_MN, bg=BG, fg=FG,
            relief="flat", bd=0, state="disabled", wrap="word",
            insertbackground=FG, selectbackground=FG, selectforeground=BG,
        )
        self._log.pack(padx=1, pady=1, fill="x")

    # ── Acciones ──────────────────────────────────────────────────────────────
    def _browse_input(self):
        path = filedialog.askopenfilename(
            title="Seleccionar archivo de entrada",
            filetypes=[("Excel", "*.xlsx *.xls"), ("Todos los archivos", "*.*")]
        )
        if not path:
            return
        try:
            wb    = openpyxl.load_workbook(path)
            ws    = wb.active
            idcs  = {r[CI_IDC] for r in ws.iter_rows(min_row=2, values_only=True) if r[CI_IDC]}
            nrows = ws.max_row - 1
            wb.close()
            self._inp.set(path)
            self._info.set(f"✓  {nrows} filas detectadas  ·  {len(idcs)} titulares únicos")
            self._info_lbl.configure(fg=FG)
            if not self._odir.get():
                self._odir.set(str(Path(path).parent))
            self._log_write("INFO", f"Cargado: {Path(path).name}  ({nrows} filas, {len(idcs)} titulares)")
        except Exception as exc:
            self._log_write("ERROR", str(exc))
            self._info.set("No se pudo leer el archivo.")

    def _browse_outdir(self):
        d = filedialog.askdirectory(title="Seleccionar carpeta de destino")
        if d:
            self._odir.set(d)

    def _run(self):
        inp  = self._inp.get().strip()
        odir = self._odir.get().strip()
        onam = self._onam.get().strip()
        if not inp:
            return self._log_write("ERROR", "Selecciona el archivo de entrada.")
        if not odir:
            return self._log_write("ERROR", "Selecciona la carpeta de destino.")
        if not onam:
            return self._log_write("ERROR", "El nombre no puede estar vacío.")

        out = os.path.join(odir, onam + ".xlsx")
        self._res = out
        self._btn_run.set_active(False)
        self._btn_open.set_active(False)
        self._bar.set(0)
        self._stat.set("Iniciando…")

        def on_progress(cur, tot, tit):
            self.after(0, self._bar.set, int(cur / tot * 100))
            self.after(0, self._stat.set, f"Procesando {cur} de {tot}  —  {tit[:45]}")

        def worker():
            try:
                n = transform(inp, out, on_progress)
                self.after(0, self._on_done, n)
            except Exception as exc:
                self.after(0, self._on_error, str(exc))

        threading.Thread(target=worker, daemon=True).start()

    def _on_done(self, n):
        self._bar.set(100)
        self._stat.set(f"✓  Completado  —  {n} registros exportados.")
        self._btn_run.set_active(True)
        self._btn_open.set_active(True)
        self._log_write("INFO", f"Archivo guardado: {self._res}")

    def _on_error(self, msg):
        self._bar.set(0)
        self._stat.set("✗  Error durante la transformación.")
        self._btn_run.set_active(True)
        self._log_write("ERROR", msg)

    def _open(self):
        if self._res and os.path.exists(self._res):
            os.startfile(self._res)
        else:
            self._log_write("ERROR", "El archivo de resultado no existe.")

    def _reset(self):
        self._inp.set("")
        self._odir.set("")
        self._onam.set("output")
        self._info.set("Sin archivo cargado.")
        self._info_lbl.configure(fg=DIM)
        self._stat.set("En espera.")
        self._bar.set(0)
        self._res = None
        self._btn_open.set_active(False)

    def _clear_log(self):
        self._log.configure(state="normal")
        self._log.delete("1.0", "end")
        self._log.configure(state="disabled")

    def _log_write(self, level: str, msg: str):
        ts = datetime.now().strftime("%H:%M:%S")
        self._log.configure(state="normal")
        self._log.insert("end", f"[{ts}]  {level:<5}  {msg}\n")
        self._log.see("end")
        self._log.configure(state="disabled")


if __name__ == "__main__":
    App().mainloop()
