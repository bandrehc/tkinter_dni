"""
Buscador de DNI por apellidos y nombres - GUI
Pagina: https://buscardniperu.com/buscar-dni-por-nombres/
Estilo monocromo Macintosh clasico
"""

import re
import time
import threading
import tkinter as tk
from datetime import date
from typing import Optional
from tkinter import filedialog, messagebox

import pandas as pd
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import (
    TimeoutException,
    NoSuchElementException,
    WebDriverException,
)

TARGET_URL = "https://buscardniperu.com/buscar-dni-por-nombres/"

INPUT_PATERNO = '(/html/body/main/article/div/div/form/div/div/input)[1]'
INPUT_MATERNO = '(/html/body/main/article/div/div/form/div/div/input)[2]'
INPUT_NOMBRES = '(/html/body/main/article/div/div/form/div/div/input)[3]'
BOTON_BUSCAR  = '(/html/body/main/article/div/div/form/button)[1]'
TABLE_RESULT  = '(//table)[1]'

BG        = "#FFFFFF"
FG        = "#000000"
SEPARADOR = "#DDDDDD"
LOG_OK    = "#006600"
LOG_ERR   = "#CC0000"

FONT       = ("Courier New", 9)
FONT_BOLD  = ("Courier New", 9, "bold")
FONT_TITLE = ("Courier New", 10, "bold")
FONT_SMALL = ("Courier New", 8)

FORMATOS = ["xlsx", "csv", "txt", "parquet", "html"]

PLACEHOLDER = (
    "Formato: apellidopaterno,apellidomaterno,nombres\n"
    "Ejemplo: HERRERA,HERRERA,MARIA\n"
    "\n"
    "Pega multiples lineas:\n"
    "HERRERA,HERRERA,MARIA\n"
    "GOMEZ,GOMEZ,CARLOS\n"
    "LOPEZ,LOPEZ,ANA"
)


def _parse_linea(linea: str) -> Optional[tuple]:
    linea = linea.strip()
    if not linea:
        return None
    for sep in [",", "\t", ";"]:
        partes = linea.split(sep)
        if len(partes) == 3:
            return tuple(p.strip() for p in partes)
    return None


def _init_chrome() -> webdriver.Chrome:
    opts = Options()
    opts.add_argument("--headless=new")
    opts.add_argument("--no-sandbox")
    opts.add_argument("--disable-dev-shm-usage")
    opts.add_argument("--disable-gpu")
    opts.add_argument("--window-size=1280,720")
    opts.add_argument("--log-level=3")
    opts.add_experimental_option("excludeSwitches", ["enable-logging"])
    return webdriver.Chrome(options=opts)


class DNI_NombresBuscador:
    def __init__(self, delay: float = 0.15):
        self.driver = _init_chrome()
        self.delay_min = delay
        self._loaded = False

    def _load_page(self):
        self.driver.get(TARGET_URL)
        WebDriverWait(self.driver, 10).until(
            EC.presence_of_element_located((By.XPATH, INPUT_PATERNO))
        )
        self._loaded = True

    def _buscar_una_vez(self, paterno: str, materno: str, nombres: str, timeout: int) -> str:
        if not self._loaded:
            self._load_page()

        wait = WebDriverWait(self.driver, timeout)

        campo_p = wait.until(EC.element_to_be_clickable((By.XPATH, INPUT_PATERNO)))
        campo_p.clear()
        campo_p.send_keys(paterno.strip())

        campo_m = self.driver.find_element(By.XPATH, INPUT_MATERNO)
        campo_m.clear()
        campo_m.send_keys(materno.strip())

        campo_n = self.driver.find_element(By.XPATH, INPUT_NOMBRES)
        campo_n.clear()
        campo_n.send_keys(nombres.strip())

        boton = self.driver.find_element(By.XPATH, BOTON_BUSCAR)
        boton.click()

        try:
            WebDriverWait(self.driver, min(timeout, 2)).until(
                EC.staleness_of(boton)
            )
        except TimeoutException:
            pass

        wait.until(EC.presence_of_element_located((By.XPATH, INPUT_PATERNO)))

        try:
            tabla = WebDriverWait(self.driver, 1).until(
                EC.presence_of_element_located((By.XPATH, TABLE_RESULT))
            )
        except TimeoutException:
            return "Sin Datos"

        try:
            tbody = tabla.find_element(By.TAG_NAME, "tbody")
            filas = tbody.find_elements(By.TAG_NAME, "tr")
        except NoSuchElementException:
            return "Sin Datos"

        if len(filas) == 0:
            return "Sin Datos"
        if len(filas) > 1:
            return "Homonimia"

        try:
            return filas[0].find_element(By.TAG_NAME, "td").text.strip()
        except NoSuchElementException:
            return "Sin Datos"

    def buscar_nombres(self, paterno: str, materno: str, nombres: str) -> str:
        if not paterno.strip() or not nombres.strip():
            return "ERROR: apellido paterno y nombres son obligatorios"

        for intento, timeout in enumerate([2, 4, 6], start=1):
            try:
                return self._buscar_una_vez(paterno, materno, nombres, timeout)
            except (TimeoutException, NoSuchElementException, WebDriverException) as exc:
                if intento < 3:
                    self._loaded = False
                    time.sleep(0.05)
                else:
                    return f"ERROR: {str(exc)[:100]}"

        return "ERROR: Fallo desconocido"

    def close(self):
        try:
            self.driver.quit()
        except Exception:
            pass


def exportar_datos(datos: list, formato: str, ruta: str):
    df = pd.DataFrame(datos)
    fmt = formato.lower()
    if fmt == "xlsx":
        df.to_excel(ruta, index=False, engine="openpyxl")
    elif fmt == "csv":
        df.to_csv(ruta, index=False, encoding="utf-8-sig")
    elif fmt == "txt":
        df.to_csv(ruta, index=False, sep="\t", encoding="utf-8-sig")
    elif fmt == "parquet":
        df.to_parquet(ruta, index=False, engine="pyarrow")
    elif fmt == "html":
        df.to_html(ruta, index=False)
    else:
        raise ValueError(f"Formato desconocido: {formato}")


class MacProgressBar(tk.Canvas):
    def __init__(self, parent, height=12, **kwargs):
        super().__init__(parent, height=height, bg=BG,
                         highlightthickness=1, highlightbackground=FG, **kwargs)
        self._pct = 0.0
        self.bind("<Configure>", lambda e: self._draw())

    def set(self, value: float):
        self._pct = max(0.0, min(100.0, value))
        self._draw()

    def _draw(self):
        self.delete("all")
        w, h = self.winfo_width(), self.winfo_height()
        if w <= 2:
            return
        fw = int((self._pct / 100.0) * (w - 2))
        if fw > 0:
            self.create_rectangle(1, 1, 1 + fw, h - 1, fill=FG, outline="")


def _mac_btn(parent, text, command, inverted=True):
    bg_n, fg_n = (FG, BG) if inverted else (BG, FG)
    b = tk.Label(parent, text=text, bg=bg_n, fg=fg_n, font=FONT_BOLD,
                 cursor="hand2", padx=10, pady=4, relief=tk.FLAT,
                 highlightthickness=1, highlightbackground=FG)
    b._enabled = True

    def _click(e):
        if b._enabled:
            command()

    def _enter(e):
        if b._enabled:
            b.config(bg=BG if inverted else FG, fg=FG if inverted else BG)

    def _leave(e):
        if b._enabled:
            b.config(bg=bg_n, fg=fg_n)

    b.bind("<Button-1>", _click)
    b.bind("<Enter>", _enter)
    b.bind("<Leave>", _leave)
    return b


def _entry(parent, textvariable, width=18, **kwargs):
    return tk.Entry(parent, textvariable=textvariable, width=width, font=FONT,
                    bg=BG, fg=FG, insertbackground=FG, relief=tk.FLAT,
                    highlightthickness=1, highlightbackground=FG,
                    highlightcolor=FG, **kwargs)


def _lbl(parent, text, font=None, bg=BG, fg=FG, **kwargs):
    return tk.Label(parent, text=text, bg=bg, fg=fg, font=font or FONT, **kwargs)


class AppDNINombresGUI(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Buscador DNI por Nombres")
        self.configure(bg=BG)
        self.resizable(False, False)
        self.buscador: Optional[DNI_NombresBuscador] = None
        self._running = False
        self._resultados: list = []
        self._placeholder_activo = True
        self._tab_btns: dict = {}
        self._panels: dict = {}
        self._build_ui()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self._center_window()

    def _center_window(self):
        self.update_idletasks()
        w, h = self.winfo_width(), self.winfo_height()
        x = (self.winfo_screenwidth() - w) // 2
        y = (self.winfo_screenheight() - h) // 2
        self.geometry(f"+{x}+{y}")

    def _build_ui(self):
        self._build_header()
        self._build_tab_bar()
        self._content = tk.Frame(self, bg=BG, padx=12, pady=10)
        self._content.pack(fill=tk.BOTH)
        for tab_id, builder in [
            ("individual", self._build_panel_individual),
            ("masiva",     self._build_panel_masiva),
            ("guia",       self._build_panel_guia),
        ]:
            frame = tk.Frame(self._content, bg=BG)
            self._panels[tab_id] = frame
            builder(frame)
        self._show_tab("individual")
        self._build_log_bar()

    def _build_header(self):
        hdr = tk.Frame(self, bg=FG, padx=10, pady=6)
        hdr.pack(fill=tk.X)
        tk.Label(hdr, text="BUSCADOR DNI POR NOMBRES",
                 bg=FG, fg=BG, font=FONT_TITLE).pack(side=tk.LEFT)
        tk.Label(hdr, text="buscardniperu.com",
                 bg=FG, fg=BG, font=FONT_SMALL).pack(side=tk.RIGHT, pady=2)

    def _build_tab_bar(self):
        bar = tk.Frame(self, bg=FG)
        bar.pack(fill=tk.X)
        for tab_id, label in [
            ("individual", "  INDIVIDUAL  "),
            ("masiva",     "  MASIVA  "),
            ("guia",       "  GUIA  "),
        ]:
            btn = tk.Label(bar, text=label, bg=BG, fg=FG,
                           font=FONT_BOLD, cursor="hand2", pady=5)
            btn.pack(side=tk.LEFT)
            btn.bind("<Button-1>", lambda e, t=tab_id: self._show_tab(t))
            self._tab_btns[tab_id] = btn
        tk.Frame(bar, bg=BG).pack(side=tk.LEFT, fill=tk.X, expand=True)

    def _show_tab(self, tab: str):
        for t, frame in self._panels.items():
            if t == tab:
                frame.pack(fill=tk.BOTH)
            else:
                frame.pack_forget()
        for t, btn in self._tab_btns.items():
            btn.config(bg=FG if t == tab else BG, fg=BG if t == tab else FG)

    def _build_panel_individual(self, p: tk.Frame):
        # Tres campos de entrada
        campos = [
            ("Apellido Paterno:", "_var_paterno"),
            ("Apellido Materno:", "_var_materno"),
            ("Nombres:         ", "_var_nombres"),
        ]
        for etiqueta, var_attr in campos:
            row = tk.Frame(p, bg=BG)
            row.pack(fill=tk.X, pady=(0, 4))
            _lbl(row, etiqueta).pack(side=tk.LEFT)
            var = tk.StringVar()
            setattr(self, var_attr, var)
            _entry(row, var, width=24).pack(side=tk.LEFT, padx=(6, 0), ipady=4)

        # Boton buscar
        btn_row = tk.Frame(p, bg=BG)
        btn_row.pack(fill=tk.X, pady=(6, 0))
        tk.Frame(btn_row, bg=BG, width=128).pack(side=tk.LEFT)
        _mac_btn(btn_row, "BUSCAR", self._buscar_individual, inverted=True).pack(side=tk.LEFT)

        self._lbl_error_ind = tk.Label(p, text="", bg=BG, fg=FG,
                                       font=FONT_SMALL, anchor="w")
        self._lbl_error_ind.pack(fill=tk.X, pady=(4, 6))

        # Tabla resultado (4 columnas horizontales)
        tbl = tk.Frame(p, bg=BG, highlightthickness=1, highlightbackground=FG)
        tbl.pack(fill=tk.X)

        hdr_row = tk.Frame(tbl, bg=FG)
        hdr_row.pack(fill=tk.X)
        col_widths = [("DNI", 10), ("AP. PATERNO", 13), ("AP. MATERNO", 13), ("NOMBRES", 14)]
        for col, w in col_widths:
            tk.Label(hdr_row, text=col, bg=FG, fg=BG, font=FONT_BOLD,
                     width=w, anchor="w", padx=4, pady=3).pack(side=tk.LEFT)

        data_row = tk.Frame(tbl, bg=BG)
        data_row.pack(fill=tk.X)
        self._res_ind = {}
        for (col, w), key in zip(col_widths, ["dni", "paterno", "materno", "nombres"]):
            lbl = tk.Label(data_row, text="-", bg=BG, fg=FG, font=FONT,
                           width=w, anchor="w", padx=4, pady=4)
            lbl.pack(side=tk.LEFT)
            self._res_ind[key] = lbl

    def _build_panel_masiva(self, p: tk.Frame):
        # Seccion de input por texto
        _lbl(p, "Pegar consultas (paterno,materno,nombres por linea):").pack(anchor="w")

        txt_frame = tk.Frame(p, bg=BG, highlightthickness=1, highlightbackground=FG)
        txt_frame.pack(fill=tk.X, pady=(2, 4))
        self._text_input = tk.Text(
            txt_frame, height=6, bg=BG, fg=FG, insertbackground=FG,
            font=FONT, relief=tk.FLAT, wrap=tk.WORD, highlightthickness=0,
        )
        scr_txt = tk.Scrollbar(txt_frame, orient=tk.VERTICAL,
                               command=self._text_input.yview,
                               bg=BG, troughcolor=SEPARADOR, relief=tk.FLAT, width=10)
        self._text_input.configure(yscrollcommand=scr_txt.set)
        self._text_input.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scr_txt.pack(side=tk.RIGHT, fill=tk.Y)
        self._set_placeholder()
        self._text_input.bind("<FocusIn>", self._on_text_focus_in)
        self._text_input.bind("<FocusOut>", self._on_text_focus_out)

        # Boton cargar archivo
        file_row = tk.Frame(p, bg=BG)
        file_row.pack(fill=tk.X, pady=(0, 8))
        _mac_btn(file_row, "CARGAR ARCHIVO (Excel/CSV)", self._cargar_archivo,
                 inverted=False).pack(side=tk.LEFT)
        self._lbl_archivo = tk.Label(file_row, text="", bg=BG, fg=FG,
                                     font=FONT_SMALL, anchor="w")
        self._lbl_archivo.pack(side=tk.LEFT, padx=(8, 0))

        # Control de pausa
        ctrl_row = tk.Frame(p, bg=BG)
        ctrl_row.pack(fill=tk.X, pady=(0, 6))
        _lbl(ctrl_row, "Pausa (seg):").pack(side=tk.LEFT)
        self._delay_var = tk.DoubleVar(value=0.15)
        tk.Spinbox(ctrl_row, from_=0.10, to=0.20, increment=0.01,
                   textvariable=self._delay_var, width=5, format="%.2f",
                   bg=BG, fg=FG, insertbackground=FG, relief=tk.FLAT,
                   highlightthickness=1, highlightbackground=FG, font=FONT,
                   buttonbackground=BG).pack(side=tk.LEFT, padx=(6, 0), ipady=2)

        # Barra de progreso
        prog_row = tk.Frame(p, bg=BG)
        prog_row.pack(fill=tk.X, pady=(0, 8))
        self._progressbar = MacProgressBar(prog_row, height=14)
        self._progressbar.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self._lbl_pct = tk.Label(prog_row, text="0%", bg=BG, fg=FG,
                                 font=FONT_SMALL, width=5)
        self._lbl_pct.pack(side=tk.LEFT, padx=(6, 0))

        tk.Frame(p, bg=SEPARADOR, height=1).pack(fill=tk.X, pady=(0, 8))

        # Controles de exportacion
        exp_row = tk.Frame(p, bg=BG)
        exp_row.pack(fill=tk.X, pady=(0, 6))
        _lbl(exp_row, "Formato:").pack(side=tk.LEFT)
        self._formato_var = tk.StringVar(value="xlsx")
        om = tk.OptionMenu(exp_row, self._formato_var, *FORMATOS)
        om.config(bg=BG, fg=FG, font=FONT, relief=tk.FLAT,
                  highlightthickness=1, highlightbackground=FG,
                  activebackground=FG, activeforeground=BG, bd=0)
        om["menu"].config(bg=BG, fg=FG, font=FONT, relief=tk.FLAT, bd=0,
                          activebackground=FG, activeforeground=BG)
        om.pack(side=tk.LEFT, padx=(4, 10))
        _lbl(exp_row, "Nombre:").pack(side=tk.LEFT)
        self._nombre_var = tk.StringVar(
            value=f"consulta_dni_nombres_{date.today().isoformat()}")
        _entry(exp_row, self._nombre_var, width=20).pack(
            side=tk.LEFT, padx=(4, 0), ipady=2)

        # Botones de accion
        btn_row = tk.Frame(p, bg=BG)
        btn_row.pack(fill=tk.X, pady=(4, 0))
        self._btn_iniciar = _mac_btn(btn_row, "INICIAR", self._iniciar_masiva, inverted=True)
        self._btn_iniciar.pack(side=tk.LEFT)
        self._btn_cancelar = _mac_btn(btn_row, "CANCELAR", self._cancelar, inverted=False)
        self._btn_cancelar.pack(side=tk.LEFT, padx=(6, 0))
        self._btn_exportar = _mac_btn(btn_row, "EXPORTAR", self._exportar, inverted=False)
        self._btn_exportar.pack(side=tk.LEFT, padx=(6, 0))
        self._btn_cancelar._enabled = False
        self._btn_exportar._enabled = False
        self._btn_cancelar.config(cursor="")
        self._btn_exportar.config(cursor="")

        # Log inferior (debajo de TODOS los botones)
        tk.Frame(p, bg=SEPARADOR, height=1).pack(fill=tk.X, pady=(8, 2))
        log_frame = tk.Frame(p, bg=BG, highlightthickness=1, highlightbackground=SEPARADOR)
        log_frame.pack(fill=tk.X, pady=(0, 0))
        self._text_log = tk.Text(
            log_frame, height=4, bg=BG, fg=FG, insertbackground=FG,
            font=FONT_SMALL, relief=tk.FLAT, state=tk.DISABLED,
            wrap=tk.NONE, highlightthickness=0,
        )
        self._text_log.tag_config("ok", foreground=LOG_OK)
        self._text_log.tag_config("error", foreground=LOG_ERR)
        log_scr_y = tk.Scrollbar(log_frame, orient=tk.VERTICAL,
                                 command=self._text_log.yview,
                                 bg=BG, troughcolor=SEPARADOR, relief=tk.FLAT, width=10)
        log_scr_x = tk.Scrollbar(log_frame, orient=tk.HORIZONTAL,
                                 command=self._text_log.xview,
                                 bg=BG, troughcolor=SEPARADOR, relief=tk.FLAT)
        self._text_log.configure(yscrollcommand=log_scr_y.set,
                                 xscrollcommand=log_scr_x.set)
        self._text_log.grid(row=0, column=0, sticky="nsew")
        log_scr_y.grid(row=0, column=1, sticky="ns")
        log_scr_x.grid(row=1, column=0, sticky="ew")
        log_frame.grid_rowconfigure(0, weight=1)
        log_frame.grid_columnconfigure(0, weight=1)

    def _build_panel_guia(self, p: tk.Frame):
        guia = (
            "GUIA DE USO - BUSCADOR DNI POR NOMBRES\n"
            "\n"
            "Consulta Individual:\n"
            "  1. Ingresa apellido paterno, apellido materno y nombres.\n"
            "  2. Haz clic en BUSCAR.\n"
            "  3. El resultado muestra el DNI, 'Sin Datos' o 'Homonimia'.\n"
            "\n"
            "Consulta Masiva:\n"
            "  1. Pega lineas en formato: apellidopaterno,apellidomaterno,nombres\n"
            "     O selecciona archivo Excel/CSV con 3 columnas.\n"
            "  2. Elige formato de exportacion (xlsx, csv, txt, parquet, html).\n"
            "  3. Haz clic en INICIAR.\n"
            "  4. Al terminar, haz clic en EXPORTAR y elige la ubicacion.\n"
            "\n"
            "Resultados posibles:\n"
            "  DNI numerico  ->  resultado unico encontrado.\n"
            "  Sin Datos     ->  no se encontro informacion.\n"
            "  Homonimia     ->  multiples resultados (mas de 1 DNI).\n"
            "  ERROR: ...    ->  fallo tecnico (timeout, red, etc.).\n"
            "\n"
            "Formato de archivo Excel/CSV:\n"
            "  Columna A: Apellido Paterno\n"
            "  Columna B: Apellido Materno\n"
            "  Columna C: Nombres"
        )
        txt = tk.Text(p, height=22, bg=BG, fg=FG, font=FONT,
                      relief=tk.FLAT, wrap=tk.WORD, state=tk.NORMAL,
                      highlightthickness=1, highlightbackground=SEPARADOR,
                      padx=8, pady=6)
        txt.insert("1.0", guia)
        txt.configure(state=tk.DISABLED)
        txt.pack(fill=tk.BOTH)

    def _build_log_bar(self):
        tk.Frame(self, bg=SEPARADOR, height=1).pack(fill=tk.X, side=tk.BOTTOM)
        bar = tk.Frame(self, bg=BG, padx=8, pady=3)
        bar.pack(fill=tk.X, side=tk.BOTTOM)
        self._status_var = tk.StringVar(value="Listo.")
        tk.Label(bar, textvariable=self._status_var, bg=BG, fg=FG,
                 font=FONT_SMALL, anchor="w").pack(fill=tk.X)

    # ---- Placeholder logic ----

    def _set_placeholder(self):
        self._text_input.delete("1.0", tk.END)
        self._text_input.insert("1.0", PLACEHOLDER)
        self._placeholder_activo = True

    def _on_text_focus_in(self, e):
        if self._placeholder_activo:
            self._text_input.delete("1.0", tk.END)
            self._placeholder_activo = False

    def _on_text_focus_out(self, e):
        if not self._text_input.get("1.0", tk.END).strip():
            self._set_placeholder()

    def _get_text_content(self) -> str:
        if self._placeholder_activo:
            return ""
        return self._text_input.get("1.0", tk.END)

    # ---- Helpers ----

    def _status(self, msg: str):
        self.after(0, lambda: self._status_var.set(msg))

    def _log_append(self, texto: str, tag: str = ""):
        def _insert():
            self._text_log.configure(state=tk.NORMAL)
            self._text_log.insert(tk.END, texto + "\n", tag)
            self._text_log.see(tk.END)
            self._text_log.configure(state=tk.DISABLED)
        self.after(0, _insert)

    def _parse_inputs_texto(self) -> list:
        texto = self._get_text_content()
        inputs = []
        for linea in texto.splitlines():
            parsed = _parse_linea(linea)
            if parsed:
                inputs.append(parsed)
        return inputs

    # ---- Individual tab ----

    def _buscar_individual(self):
        paterno = self._var_paterno.get().strip()
        materno = self._var_materno.get().strip()
        nombres = self._var_nombres.get().strip()

        if not paterno or not nombres:
            self._lbl_error_ind.config(
                text="Apellido paterno y nombres son obligatorios.")
            return
        self._lbl_error_ind.config(text="")

        for key in self._res_ind:
            self._res_ind[key].config(text="...")
        self._status(f"Consultando: {paterno} {materno} {nombres}...")

        def _worker():
            try:
                if not self.buscador:
                    self.buscador = DNI_NombresBuscador(delay=0.15)
                resultado = self.buscador.buscar_nombres(paterno, materno, nombres)
            except Exception as exc:
                resultado = f"ERROR: {exc}"
            self.after(0, lambda: self._mostrar_individual(paterno, materno, nombres, resultado))

        threading.Thread(target=_worker, daemon=True).start()

    def _mostrar_individual(self, paterno, materno, nombres, resultado):
        es_dni = bool(re.fullmatch(r"\d+", resultado))
        es_error = resultado.startswith("ERROR")

        if es_error:
            self._lbl_error_ind.config(text=resultado)
            for key in self._res_ind:
                self._res_ind[key].config(text="-")
        else:
            self._lbl_error_ind.config(text="")
            self._res_ind["dni"].config(text=resultado)
            self._res_ind["paterno"].config(text=paterno)
            self._res_ind["materno"].config(text=materno)
            self._res_ind["nombres"].config(text=nombres)

        self._status(f"Resultado: {resultado}")

    # ---- Masiva tab ----

    def _cargar_archivo(self):
        ruta = filedialog.askopenfilename(
            filetypes=[("Excel y CSV", "*.xlsx *.xls *.csv"),
                       ("Excel", "*.xlsx *.xls"),
                       ("CSV", "*.csv")],
            title="Seleccionar archivo con nombres",
        )
        if not ruta:
            return
        try:
            if ruta.lower().endswith((".xlsx", ".xls")):
                df = pd.read_excel(ruta, header=0, dtype=str)
            else:
                df = pd.read_csv(ruta, header=0, dtype=str)

            df = df.iloc[:, :3].fillna("")
            if df.shape[1] < 3:
                messagebox.showerror(
                    "Formato incorrecto",
                    "El archivo debe tener al menos 3 columnas:\n"
                    "A: Apellido Paterno  B: Apellido Materno  C: Nombres",
                )
                return

            lineas = []
            for _, row in df.iterrows():
                partes = [str(v).strip() for v in row.iloc[:3]]
                lineas.append(",".join(partes))

            self._text_input.delete("1.0", tk.END)
            self._text_input.insert("1.0", "\n".join(lineas))
            self._placeholder_activo = False

            nombre_corto = ruta.split("/")[-1].split("\\")[-1]
            self._lbl_archivo.config(text=f"{nombre_corto} ({len(lineas)} registros)")
            self._status(f"Archivo cargado: {nombre_corto} ({len(lineas)} registros)")

        except Exception as exc:
            messagebox.showerror("Error al cargar archivo", str(exc))

    def _iniciar_masiva(self):
        inputs = self._parse_inputs_texto()
        if not inputs:
            messagebox.showwarning(
                "Sin datos",
                "Ingrese consultas en el campo de texto o cargue un archivo.",
            )
            return

        invalidos = [(i + 1, t) for i, t in enumerate(
            self._get_text_content().splitlines()
        ) if t.strip() and not _parse_linea(t)]

        if invalidos:
            muestra = "\n".join(
                f"  Linea {n}: {t}" for n, t in invalidos[:5]
            )
            if len(invalidos) > 5:
                muestra += f"\n  ... ({len(invalidos)} lineas invalidas total)"
            if not messagebox.askyesno(
                "Lineas invalidas",
                f"Las siguientes lineas no tienen 3 campos y seran omitidas:\n{muestra}\n\n"
                "Continuar con las lineas validas?",
            ):
                return

        self._resultados = []
        self._running = True
        self._progressbar.set(0)
        self._lbl_pct.config(text="0%")

        self._text_log.configure(state=tk.NORMAL)
        self._text_log.delete("1.0", tk.END)
        self._text_log.configure(state=tk.DISABLED)

        self._btn_iniciar._enabled = False
        self._btn_iniciar.config(cursor="")
        self._btn_cancelar._enabled = True
        self._btn_cancelar.config(cursor="hand2")
        self._btn_exportar._enabled = False
        self._btn_exportar.config(cursor="")

        delay = max(0.10, min(0.20, self._delay_var.get()))

        def _worker():
            try:
                if not self.buscador:
                    self.buscador = DNI_NombresBuscador(delay=delay)
                else:
                    self.buscador.delay_min = delay

                total = len(inputs)
                for idx, (paterno, materno, nombres) in enumerate(inputs, start=1):
                    if not self._running:
                        self._log_append(f"Cancelado en linea {idx}/{total}.", "error")
                        break

                    resultado = self.buscador.buscar_nombres(paterno, materno, nombres)
                    self._resultados.append({
                        "apellido_paterno": paterno,
                        "apellido_materno": materno,
                        "nombres": nombres,
                        "dni_resultado": resultado,
                    })

                    pct = (idx / total) * 100
                    self.after(0, lambda p=pct, i=idx, t=total: (
                        self._progressbar.set(p),
                        self._lbl_pct.config(text=f"{p:.0f}%"),
                        self._status_var.set(f"Procesando {i}/{t}..."),
                    ))

                    es_error = resultado.startswith("ERROR")
                    tag = "error" if es_error else "ok"
                    self._log_append(
                        f"Linea {idx}: {resultado}  ({paterno},{materno},{nombres})",
                        tag,
                    )

                    if idx < total:
                        time.sleep(delay)

            except Exception as exc:
                self._log_append(f"Error fatal: {exc}", "error")
            finally:
                self._running = False
                self.after(0, self._finalizar_masiva)

        threading.Thread(target=_worker, daemon=True).start()

    def _finalizar_masiva(self):
        self._btn_iniciar._enabled = True
        self._btn_iniciar.config(cursor="hand2")
        self._btn_cancelar._enabled = False
        self._btn_cancelar.config(cursor="")
        if self._resultados:
            self._btn_exportar._enabled = True
            self._btn_exportar.config(cursor="hand2")
        total = len(self._resultados)
        errores = sum(1 for r in self._resultados if r["dni_resultado"].startswith("ERROR"))
        sin_datos = sum(1 for r in self._resultados if r["dni_resultado"] == "Sin Datos")
        homonimia = sum(1 for r in self._resultados if r["dni_resultado"] == "Homonimia")
        self._progressbar.set(100)
        self._lbl_pct.config(text="100%")
        self._status(
            f"Completado: {total} consultas | {errores} errores | "
            f"{sin_datos} sin datos | {homonimia} homonimias"
        )

    def _cancelar(self):
        if self._running:
            self._running = False
            self._status("Cancelando...")

    def _exportar(self):
        if not self._resultados:
            messagebox.showwarning("Sin datos", "No hay resultados para exportar.")
            return
        fmt = self._formato_var.get()
        nombre = self._nombre_var.get().strip() or \
            f"consulta_dni_nombres_{date.today().isoformat()}"
        if not nombre.endswith(f".{fmt}"):
            nombre = f"{nombre}.{fmt}"
        ext_map = {
            "xlsx": [("Excel", "*.xlsx")],
            "csv":  [("CSV", "*.csv")],
            "txt":  [("Texto tabulado", "*.txt")],
            "parquet": [("Parquet", "*.parquet")],
            "html": [("HTML", "*.html")],
        }
        ruta = filedialog.asksaveasfilename(
            defaultextension=f".{fmt}",
            filetypes=ext_map.get(fmt, [("Todos", "*.*")]),
            initialfile=nombre,
            title="Guardar resultados",
        )
        if not ruta:
            return
        try:
            exportar_datos(self._resultados, fmt, ruta)
            self._status(f"Exportado: {ruta}")
            messagebox.showinfo("Exportacion exitosa", f"Guardado en:\n{ruta}")
        except Exception as exc:
            messagebox.showerror("Error al exportar", str(exc))

    def _on_close(self):
        if self._running:
            if not messagebox.askyesno(
                "En progreso", "Hay una consulta activa. Cerrar de todas formas?"
            ):
                return
        self._running = False
        if self.buscador:
            self.buscador.close()
        self.destroy()


def main():
    app = AppDNINombresGUI()
    app.mainloop()


if __name__ == "__main__":
    main()
