"""
Buscador de DNI por apellidos y nombres - Modo Consola
Pagina: https://buscardniperu.com/buscar-dni-por-nombres/
Uso: python consulta_dni_nombres_console.py [opciones]
"""

import argparse
import csv
import json
import re
import sys
import time
from typing import Optional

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

DELAY_DEFAULT = 0.15
COLS_SALIDA = ["linea", "apellido_paterno", "apellido_materno", "nombres", "dni_resultado"]


def _init_chrome(headless: bool = True) -> webdriver.Chrome:
    opts = Options()
    if headless:
        opts.add_argument("--headless=new")
    opts.add_argument("--no-sandbox")
    opts.add_argument("--disable-dev-shm-usage")
    opts.add_argument("--disable-gpu")
    opts.add_argument("--window-size=1280,720")
    opts.add_argument("--log-level=3")
    opts.add_experimental_option("excludeSwitches", ["enable-logging"])
    return webdriver.Chrome(options=opts)


def _parse_linea(linea: str) -> Optional[tuple]:
    """Parsea una linea con 3 campos: paterno,materno,nombres. Retorna None si es invalida."""
    linea = linea.strip()
    if not linea:
        return None
    for sep in [",", "\t", ";"]:
        partes = linea.split(sep)
        if len(partes) == 3:
            return tuple(p.strip() for p in partes)
    return None


class DNI_NombresBuscador:
    def __init__(self, headless: bool = True, delay: float = DELAY_DEFAULT):
        self.driver = _init_chrome(headless)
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

        # Esperar que el boton se vuelva stale (recarga de pagina)
        try:
            WebDriverWait(self.driver, min(timeout, 2)).until(
                EC.staleness_of(boton)
            )
        except TimeoutException:
            pass

        # Esperar que la pagina cargue (el input de paterno vuelve a aparecer)
        wait.until(EC.presence_of_element_located((By.XPATH, INPUT_PATERNO)))

        # Buscar la tabla de resultados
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
        """
        Devuelve:
        - "Sin Datos"   si tabla tbody vacia
        - "Homonimia"   si mas de 1 fila
        - DNI numerico  si exactamente 1 fila
        - "ERROR: ..."  si falla la consulta tecnica
        """
        if not paterno.strip() or not nombres.strip():
            return "ERROR: apellido paterno y nombres son obligatorios"

        for intento, timeout in enumerate([2, 4, 6], start=1):
            try:
                resultado = self._buscar_una_vez(paterno, materno, nombres, timeout)
                return resultado
            except (TimeoutException, NoSuchElementException, WebDriverException) as exc:
                if intento < 3:
                    self._loaded = False
                    time.sleep(0.05)
                else:
                    return f"ERROR: {str(exc)[:100]}"

        return "ERROR: Fallo desconocido"

    def buscar_masiva(
        self,
        inputs: list,
        verbose: bool = True,
        on_progress=None,
        on_log=None,
    ) -> list:
        """
        inputs: [(paterno, materno, nombres), ...]
        Retorna lista de strings con el resultado de cada consulta.
        """
        resultados = []
        total = len(inputs)

        for idx, (paterno, materno, nombres) in enumerate(inputs, start=1):
            resultado = self.buscar_nombres(paterno, materno, nombres)
            resultados.append(resultado)

            if verbose:
                es_error = resultado.startswith("ERROR")
                prefijo = "[ERROR]" if es_error else "[OK]   "
                print(
                    f"{prefijo} {idx}/{total}  {paterno},{materno},{nombres}  ->  {resultado}",
                    file=sys.stderr if es_error else sys.stdout,
                )

            if on_log:
                on_log(idx, paterno, materno, nombres, resultado)
            if on_progress:
                on_progress(idx, total)

            if idx < total:
                time.sleep(self.delay_min)

        return resultados

    def exportar(self, datos: list, formato: str, ruta: str):
        df = pd.DataFrame(datos)
        fmt = formato.lower().lstrip(".")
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
            raise ValueError(f"Formato no soportado: {formato}")

    def close(self):
        try:
            self.driver.quit()
        except Exception:
            pass


def _leer_inputs_de_archivo(ruta: str) -> list:
    """Lee un archivo CSV/Excel con 3 columnas: paterno, materno, nombres."""
    if ruta.lower().endswith(".xlsx") or ruta.lower().endswith(".xls"):
        df = pd.read_excel(ruta, header=0, dtype=str)
    else:
        df = pd.read_csv(ruta, header=0, dtype=str)

    df = df.iloc[:, :3]
    if df.shape[1] < 3:
        raise ValueError("El archivo debe tener al menos 3 columnas.")

    df = df.fillna("")
    return [(str(r[0]).strip(), str(r[1]).strip(), str(r[2]).strip()) for _, r in df.iterrows()]


def _leer_inputs_de_texto(texto: str) -> list:
    """Parsea texto con una consulta por linea (paterno,materno,nombres)."""
    inputs = []
    for linea in texto.splitlines():
        parsed = _parse_linea(linea)
        if parsed:
            inputs.append(parsed)
    return inputs


def main():
    parser = argparse.ArgumentParser(
        description="Buscador de DNI por apellidos y nombres (modo consola)"
    )
    parser.add_argument(
        "consulta", nargs="*",
        help="Consulta directa: paterno materno nombres (3 argumentos)",
    )
    parser.add_argument(
        "-f", "--archivo", metavar="ARCHIVO",
        help="Archivo CSV/Excel con 3 columnas: paterno, materno, nombres",
    )
    parser.add_argument(
        "-o", "--salida", metavar="SALIDA",
        help="Ruta del archivo de salida (ej: resultados.xlsx)",
    )
    parser.add_argument(
        "--formato",
        choices=["xlsx", "csv", "txt", "parquet", "html"],
        default="csv",
        help="Formato de exportacion (default: csv)",
    )
    parser.add_argument(
        "--delay", type=float, default=DELAY_DEFAULT, metavar="SEG",
        help=f"Pausa entre consultas en segundos (default: {DELAY_DEFAULT})",
    )
    parser.add_argument(
        "--no-headless", action="store_true",
        help="Mostrar ventana del navegador (util para depuracion)",
    )
    parser.add_argument(
        "--json", action="store_true", dest="salida_json",
        help="Imprimir resultados en formato JSON (stdout)",
    )

    args = parser.parse_args()

    inputs = []

    if len(args.consulta) == 3:
        inputs = [(args.consulta[0], args.consulta[1], args.consulta[2])]
    elif args.consulta:
        parser.error("Se necesitan exactamente 3 argumentos: paterno materno nombres")

    if args.archivo:
        inputs.extend(_leer_inputs_de_archivo(args.archivo))

    if not inputs:
        print("Ingrese consultas (formato: paterno,materno,nombres). ENTER vacio para terminar:", file=sys.stderr)
        while True:
            try:
                linea = input().strip()
            except EOFError:
                break
            if not linea:
                break
            parsed = _parse_linea(linea)
            if parsed:
                inputs.append(parsed)
            else:
                print(f"Linea invalida (necesita 3 campos separados por coma): {linea}", file=sys.stderr)

    if not inputs:
        print("No se proporcionaron consultas.", file=sys.stderr)
        sys.exit(1)

    delay = max(0.10, min(0.20, args.delay))
    buscador = DNI_NombresBuscador(headless=not args.no_headless, delay=delay)

    try:
        resultados_str = buscador.buscar_masiva(inputs, verbose=not args.salida_json)
    finally:
        buscador.close()

    datos = [
        {
            "linea": idx,
            "apellido_paterno": p,
            "apellido_materno": m,
            "nombres": n,
            "dni_resultado": r,
        }
        for idx, ((p, m, n), r) in enumerate(zip(inputs, resultados_str), start=1)
    ]

    if args.salida_json:
        print(json.dumps(datos, ensure_ascii=False, indent=2))
    elif args.salida:
        buscador_tmp = DNI_NombresBuscador.__new__(DNI_NombresBuscador)
        DNI_NombresBuscador.exportar(buscador_tmp, datos, args.formato, args.salida)
        print(f"Exportado: {args.salida}", file=sys.stderr)
    else:
        writer = csv.DictWriter(sys.stdout, fieldnames=COLS_SALIDA)
        writer.writeheader()
        for row in datos:
            writer.writerow(row)


if __name__ == "__main__":
    main()
