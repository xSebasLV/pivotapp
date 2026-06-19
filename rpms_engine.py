
from __future__ import annotations

import csv
import re
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


# ============================================================
# CONFIGURACION
# ============================================================

ARCHIVO_HC = "HC.csv"
ARCHIVO_COHORTE = "Cohorte PMS.xlsx"
ARCHIVO_REGLAS = "Matriz_Reglas_RPMS_Desde_CohortePMS.xlsx"

CARPETA_SALIDA = "Salidas"
ARCHIVO_SALIDA = f"{CARPETA_SALIDA}/Cohorte_PMS_Diligenciada.xlsx"

# Si tu CSV viene separado por ; normalmente en Colombia
SEP_POR_DEFECTO = None  # None = autodetectar

# Formato de fecha al escribir en Excel
FORMATO_FECHA_EXCEL = "dd/mm/yyyy"


# ============================================================
# UTILIDADES
# ============================================================

def norm_txt(x: object) -> str:
    """Normaliza texto para comparar nombres de columnas."""
    if x is None:
        return ""
    txt = str(x).replace("\n", " ").replace("\r", " ")
    txt = " ".join(txt.split()).strip()
    return txt.lower()


def clean_str(x: object) -> str:
    """Convierte a string limpio sin '.0' si el valor es numérico."""
    if x is None or (isinstance(x, float) and pd.isna(x)):
        return ""
    if pd.isna(x):
        return ""
    s = str(x).strip()
    if s.endswith(".0"):
        try:
            return str(int(float(s)))
        except Exception:
            return s[:-2]
    return s


def find_column(columns: List[str], candidates: List[str]) -> Optional[str]:
    """
    Busca una columna por coincidencia flexible.
    Devuelve el nombre real de la columna o None.
    """
    norm_map = {norm_txt(c): c for c in columns}

    # 1) coincidencia exacta normalizada
    for cand in candidates:
        nc = norm_txt(cand)
        if nc in norm_map:
            return norm_map[nc]

    # 2) coincidencia por contenido
    for cand in candidates:
        nc = norm_txt(cand)
        if not nc:
            continue
        for real in columns:
            nreal = norm_txt(real)
            if nc in nreal:
                return real

    return None


def parse_date_series(s: pd.Series) -> pd.Series:
    """Convierte series a datetime con intento inteligente."""
    dt = pd.to_datetime(s, errors="coerce")
    # Si quedó muy vacío, probar dayfirst
    if dt.notna().sum() == 0 and len(s) > 0:
        dt = pd.to_datetime(s, errors="coerce", dayfirst=True)
    return dt


def parse_age_months_from_text(text: str) -> Tuple[Optional[int], Optional[int], str]:
    """
    Extrae rango de edad en meses desde un texto.
    Retorna (edad_min, edad_max, ventana_texto)
    """
    txt = norm_txt(text).upper()

    # patrones explícitos en meses
    m = re.search(r"(\d+)\s*-\s*(\d+)\s*MESES?", txt)
    if m:
        a, b = map(int, m.groups())
        return a, b, f"{a}-{b} meses"

    # patrones en años
    m = re.search(r"(\d+)\s*-\s*(\d+)\s*AÑOS?", txt)
    if m:
        a, b = map(int, m.groups())
        return a * 12, b * 12, f"{a}-{b} años"

    m = re.search(r"(\d+)\s*-\s*(\d+)\s*ANOS?", txt)
    if m:
        a, b = map(int, m.groups())
        return a * 12, b * 12, f"{a}-{b} años"

    # hasta X años / meses
    m = re.search(r"HASTA\s+(\d+)\s*AÑOS?", txt)
    if m:
        a = int(m.group(1))
        return 0, a * 12, f"hasta {a} años"

    m = re.search(r"HASTA\s+(\d+)\s*MESES?", txt)
    if m:
        a = int(m.group(1))
        return 0, a, f"hasta {a} meses"

    # edad exacta
    m = re.search(r"\b(\d+)\s*MESES?\b", txt)
    if m:
        a = int(m.group(1))
        return a, a, f"{a} mes" if a == 1 else f"{a} meses"

    m = re.search(r"\b(\d+)\s*AÑOS?\b", txt)
    if m:
        a = int(m.group(1))
        return a * 12, a * 12, f"{a} años"

    m = re.search(r"\b(\d+)\s*ANOS?\b", txt)
    if m:
        a = int(m.group(1))
        return a * 12, a * 12, f"{a} años"

    if "RECIEN NACIDO" in txt or "RECIÉN NACIDO" in txt:
        return 0, 0, "recién nacido"

    return None, None, ""


def infer_window_from_header(header: str) -> Tuple[Optional[int], Optional[int], str]:
    """Intenta sacar edad min/max del encabezado de la cohorte o de la regla."""
    return parse_age_months_from_text(header)


def read_csv_robust(path: str) -> pd.DataFrame:
    """
    Lee CSV intentando detectar separador y encoding.
    """
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError(f"No existe el archivo: {path}")

    sample = p.read_bytes()[:20000]
    text_sample = sample.decode("utf-8", errors="ignore")
    sep = SEP_POR_DEFECTO

    if sep is None:
        try:
            dialect = csv.Sniffer().sniff(text_sample, delimiters=[",", ";", "|", "\t"])
            sep = dialect.delimiter
        except Exception:
            sep = ";" if text_sample.count(";") >= text_sample.count(",") else ","

    encodings = ["utf-8-sig", "utf-8", "latin1", "cp1252"]
    last_err = None
    for enc in encodings:
        try:
            return pd.read_csv(path, sep=sep, encoding=enc, low_memory=False)
        except Exception as e:
            last_err = e

    raise last_err


def detect_hc_columns(hc: pd.DataFrame) -> Dict[str, str]:
    """
    Detecta columnas del HC por nombre.
    Ajusta aquí si tu archivo usa nombres muy distintos.
    """
    cols = list(hc.columns)

    doc_col = find_column(cols, [
        "DOCUMENTOPACIENTE", "Documento", "NUMERO_DOCUMENTO", "NUM_DOC", "PAC_PAC_RUT",
        "identificacion", "identidad", "documento"
    ])

    cups_col = find_column(cols, [
        "CUPS", "PRE_PRE_CODIGO", "CODIGO_CUPS", "codigo procedimiento",
        "cod_procedimiento", "procedimiento", "codigo"
    ])

    date_col = find_column(cols, [
        "FECPRC", "FECHA_PROCEDIMIENTO", "FECHA_ATENCION", "FECHA", "fecha",
        "fec", "fecha procedimiento"
    ])

    age_col = find_column(cols, [
        "EdadMeses", "EDAD_MESES", "edad en meses", "edad_meses", "edad meses"
    ])

    birth_col = find_column(cols, [
        "FECHA_NACIMIENTO", "FNAC", "FEC_NAC", "fecha nacimiento", "nacimiento"
    ])

    if not doc_col:
        raise KeyError(
            "No pude detectar la columna de documento en HC. "
            f"Columnas disponibles: {list(hc.columns)[:50]}"
        )

    if not cups_col:
        raise KeyError(
            "No pude detectar la columna de CUPS en HC. "
            f"Columnas disponibles: {list(hc.columns)[:50]}"
        )

    if not date_col and not (birth_col and age_col):
        raise KeyError(
            "No pude detectar la fecha de atención ni los campos para calcular edad. "
            f"Columnas disponibles: {list(hc.columns)[:50]}"
        )

    return {
        "doc": doc_col,
        "cups": cups_col,
        "date": date_col or "",
        "age": age_col or "",
        "birth": birth_col or "",
    }


def load_rules(path: str) -> pd.DataFrame:
    """
    Carga la matriz de reglas y normaliza columnas.
    Debe traer al menos:
    - Hoja Curso de vida
    - CUPS
    - Nombre de la columna excel
    """
    rules = pd.read_excel(path, sheet_name="Reglas")
    rules.columns = [str(c).strip() for c in rules.columns]

    col_hoja = find_column(list(rules.columns), ["Hoja Curso de vida", "Hoja", "Curso de vida"])
    col_cups = find_column(list(rules.columns), ["CUPS", "cup", "codigo cup", "cod_cups"])
    col_colexcel = find_column(list(rules.columns), ["Nombre de la columna excel", "nombre de la columna excel", "NombreColumnaExcel"])
    col_emin = find_column(list(rules.columns), ["EdadMinMeses", "EdadMin", "edad_min_meses"])
    col_emax = find_column(list(rules.columns), ["EdadMaxMeses", "EdadMax", "edad_max_meses"])
    col_ventana = find_column(list(rules.columns), ["Ventana_Edad_en_meses", "Ventana", "ventana edad en meses"])
    col_interv = find_column(list(rules.columns), ["nombre Intervencion", "Intervencion", "nombre intervención"])
    col_freq = find_column(list(rules.columns), ["frecuencia", "Frecuencia"])
    col_criterio = find_column(list(rules.columns), ["criterio", "Criterio"])
    col_raw = find_column(list(rules.columns), ["CUPS_Raw", "cups_raw"])

    if not col_hoja or not col_cups or not col_colexcel:
        raise KeyError(
            "La matriz de reglas no tiene columnas mínimas suficientes. "
            f"Columnas encontradas: {list(rules.columns)}"
        )

    out = pd.DataFrame()
    out["Hoja"] = rules[col_hoja].astype(str).str.strip()
    out["CUPS"] = rules[col_cups].astype(str).map(clean_str).str.strip()
    out["NombreColumnaExcel"] = rules[col_colexcel].astype(str).str.strip()

    out["NombreIntervencion"] = rules[col_interv].astype(str).str.strip() if col_interv else ""
    out["Frecuencia"] = rules[col_freq].astype(str).str.strip() if col_freq else ""
    out["Criterio"] = rules[col_criterio].astype(str).str.strip() if col_criterio else ""
    out["CUPS_Raw"] = rules[col_raw].astype(str).str.strip() if col_raw else out["CUPS"]

    if col_emin:
        out["EdadMinMeses"] = pd.to_numeric(rules[col_emin], errors="coerce")
    else:
        out["EdadMinMeses"] = np.nan

    if col_emax:
        out["EdadMaxMeses"] = pd.to_numeric(rules[col_emax], errors="coerce")
    else:
        out["EdadMaxMeses"] = np.nan

    if col_ventana:
        out["Ventana_Edad_en_meses"] = rules[col_ventana].astype(str).str.strip()
    else:
        out["Ventana_Edad_en_meses"] = ""

    # Fallback por si faltan edades
    for idx, row in out.iterrows():
        if pd.isna(row["EdadMinMeses"]) or pd.isna(row["EdadMaxMeses"]):
            a, b, ventana = infer_window_from_header(
                f"{row['NombreColumnaExcel']} {row['Ventana_Edad_en_meses']}"
            )
            if pd.isna(out.at[idx, "EdadMinMeses"]):
                out.at[idx, "EdadMinMeses"] = a if a is not None else np.nan
            if pd.isna(out.at[idx, "EdadMaxMeses"]):
                out.at[idx, "EdadMaxMeses"] = b if b is not None else np.nan
            if not out.at[idx, "Ventana_Edad_en_meses"] and ventana:
                out.at[idx, "Ventana_Edad_en_meses"] = ventana

    out = out[(out["NombreColumnaExcel"].notna()) & (out["NombreColumnaExcel"].astype(str).str.len() > 0)]
    out = out[(out["CUPS"].notna()) & (out["CUPS"].astype(str).str.len() > 0)]
    out = out.drop_duplicates(subset=["Hoja", "CUPS", "NombreColumnaExcel", "EdadMinMeses", "EdadMaxMeses"])

    return out.reset_index(drop=True)


def detect_cohort_doc_col(ws) -> Optional[str]:
    """Detecta columna de documento en la primera fila de una hoja de cohorte."""
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    headers = ["" if h is None else str(h) for h in headers]
    return find_column(headers, [
        "DOCUMENTOPACIENTE", "Documento", "NUMERO_DOCUMENTO", "NUM_DOC", "PAC_PAC_RUT",
        "identificacion", "identidad", "documento"
    ])


def get_header_map(ws) -> Dict[str, int]:
    """
    Devuelve un mapa: encabezado normalizado -> índice de columna real.
    """
    mapping = {}
    for c in range(1, ws.max_column + 1):
        val = ws.cell(1, c).value
        if val is None:
            continue
        key = norm_txt(val)
        if key and key not in mapping:
            mapping[key] = c
    return mapping


def build_hc_index(hc: pd.DataFrame, hc_cols: Dict[str, str]) -> pd.DataFrame:
    """
    Normaliza HC:
    - documento a texto limpio
    - cups a texto limpio
    - fecha a datetime
    - edad meses a numérico; si no existe, intenta calcularla
    """
    hc = hc.copy()

    hc[hc_cols["doc"]] = hc[hc_cols["doc"]].astype(str).map(clean_str).str.strip()
    hc[hc_cols["cups"]] = hc[hc_cols["cups"]].astype(str).map(clean_str).str.strip()

    if hc_cols["date"]:
        hc[hc_cols["date"]] = parse_date_series(hc[hc_cols["date"]])

    if hc_cols["age"]:
        hc[hc_cols["age"]] = pd.to_numeric(hc[hc_cols["age"]], errors="coerce")
    else:
        if hc_cols["birth"] and hc_cols["date"]:
            birth = parse_date_series(hc[hc_cols["birth"]])
            atn = hc[hc_cols["date"]]
            hc["_EDAD_MESES_CALCULADA"] = (atn.dt.year - birth.dt.year) * 12 + (atn.dt.month - birth.dt.month)
            hc_cols["age"] = "_EDAD_MESES_CALCULADA"
        else:
            raise KeyError("No hay columna de edad en meses ni campos para calcularla.")

    hc = hc[(hc[hc_cols["doc"]] != "") & (hc[hc_cols["cups"]] != "")]
    if hc_cols["date"]:
        hc = hc[hc[hc_cols["date"]].notna()]

    return hc


def process_workbook(
    cohort_path: str,
    rules: pd.DataFrame,
    hc: pd.DataFrame,
    hc_cols: Dict[str, str],
) -> Tuple[str, pd.DataFrame, pd.DataFrame]:
    """
    Procesa cada hoja de la cohorte usando las reglas.
    """
    wb = load_workbook(cohort_path)

    # Indexar HC por CUPS para acelerar
    hc_by_cups = {cup: df_cup.copy() for cup, df_cup in hc.groupby(hc_cols["cups"], sort=False)}

    log_rows = []
    err_rows = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        if ws.max_row < 2 or ws.max_column < 2:
            continue

        doc_col = detect_cohort_doc_col(ws)
        if not doc_col:
            err_rows.append({
                "Hoja": sheet_name,
                "Tipo": "NO_SE_DETECTO_DOCUMENTO",
                "Detalle": "No encontré la columna de documento en la primera fila."
            })
            continue

        header_map = get_header_map(ws)
        headers_raw = ["" if ws.cell(1, c).value is None else str(ws.cell(1, c).value) for c in range(1, ws.max_column + 1)]
        doc_idx = None
        for c in range(1, ws.max_column + 1):
            if norm_txt(ws.cell(1, c).value) == norm_txt(doc_col):
                doc_idx = c
                break
        if doc_idx is None:
            err_rows.append({
                "Hoja": sheet_name,
                "Tipo": "NO_SE_ENCONTRO_INDICE_DOCUMENTO",
                "Detalle": f"No pude ubicar el índice de la columna documento: {doc_col}"
            })
            continue

        # Regla para esta hoja
        rr = rules[rules["Hoja"].astype(str).str.strip().str.upper() == sheet_name.strip().upper()].copy()
        if rr.empty:
            continue

        # Documento por fila
        cohort_docs: Dict[int, str] = {}
        for r in range(2, ws.max_row + 1):
            cohort_docs[r] = clean_str(ws.cell(r, doc_idx).value)

        # Procesar regla por regla
        for _, rule in rr.iterrows():
            cups = clean_str(rule["CUPS"])
            col_excel = str(rule["NombreColumnaExcel"]).strip()
            col_excel_norm = norm_txt(col_excel)

            edad_min = pd.to_numeric(rule.get("EdadMinMeses", np.nan), errors="coerce")
            edad_max = pd.to_numeric(rule.get("EdadMaxMeses", np.nan), errors="coerce")

            if pd.isna(edad_min) or pd.isna(edad_max):
                a, b, _ = infer_window_from_header(col_excel)
                if pd.isna(edad_min):
                    edad_min = a if a is not None else 0
                if pd.isna(edad_max):
                    edad_max = b if b is not None else 9999

            if col_excel_norm not in header_map:
                err_rows.append({
                    "Hoja": sheet_name,
                    "CUPS": cups,
                    "Columna": col_excel,
                    "Tipo": "COLUMNA_NO_EXISTE",
                    "Detalle": "La columna de Excel no existe en la hoja (comparación normalizada)."
                })
                continue

            if cups not in hc_by_cups:
                log_rows.append({
                    "Hoja": sheet_name,
                    "CUPS": cups,
                    "Columna": col_excel,
                    "EdadMinMeses": edad_min,
                    "EdadMaxMeses": edad_max,
                    "PacientesEncontrados": 0,
                    "FilasActualizadas": 0
                })
                continue

            hcup = hc_by_cups[cups].copy()

            # CORRECCIÓN: usar hc_cols, no "cols"
            hcup = hcup[
                (hcup[hc_cols["age"]] >= edad_min)
                & (hcup[hc_cols["age"]] <= edad_max)
            ]

            if hcup.empty:
                log_rows.append({
                    "Hoja": sheet_name,
                    "CUPS": cups,
                    "Columna": col_excel,
                    "EdadMinMeses": edad_min,
                    "EdadMaxMeses": edad_max,
                    "PacientesEncontrados": 0,
                    "FilasActualizadas": 0
                })
                continue

            # última fecha por documento
            grouped = (
                hcup.groupby(hc_cols["doc"], as_index=True)[hc_cols["date"]]
                .max()
            )

            updated = 0
            dest_idx = header_map[col_excel_norm]

            for row_num, doc in cohort_docs.items():
                if not doc or doc not in grouped.index:
                    continue

                new_date = grouped.loc[doc]
                if pd.isna(new_date):
                    continue

                current = ws.cell(row_num, dest_idx).value
                current_dt = pd.to_datetime(current, errors="coerce") if current not in [None, ""] else pd.NaT

                # conservar la última fecha
                if pd.isna(current_dt) or new_date > current_dt:
                    ws.cell(row_num, dest_idx).value = pd.Timestamp(new_date).to_pydatetime()
                    ws.cell(row_num, dest_idx).number_format = FORMATO_FECHA_EXCEL
                    updated += 1

            log_rows.append({
                "Hoja": sheet_name,
                "CUPS": cups,
                "Columna": col_excel,
                "EdadMinMeses": edad_min,
                "EdadMaxMeses": edad_max,
                "PacientesEncontrados": int(grouped.shape[0]),
                "FilasActualizadas": int(updated)
            })

    # Guardar workbook
    Path(CARPETA_SALIDA).mkdir(exist_ok=True)
    wb.save(ARCHIVO_SALIDA)

    log_df = pd.DataFrame(log_rows)
    err_df = pd.DataFrame(err_rows)
    return ARCHIVO_SALIDA, log_df, err_df


def main():
    print("Leyendo archivos...")

    # 1) HC
    hc = read_csv_robust(ARCHIVO_HC)
    hc_cols = detect_hc_columns(hc)
    hc = build_hc_index(hc, hc_cols)

    # 2) Reglas
    rules = load_rules(ARCHIVO_REGLAS)

    print(f"Reglas encontradas: {len(rules)}")
    print("Columnas HC detectadas:")
    print(hc_cols)

    # 3) Procesar cohorte
    out_path, log_df, err_df = process_workbook(
        ARCHIVO_COHORTE,
        rules,
        hc,
        hc_cols,
    )

    # 4) Guardar logs
    timestamp = pd.Timestamp.now().strftime("%Y%m%d_%H%M%S")
    Path(CARPETA_SALIDA).mkdir(exist_ok=True)

    log_file = f"{CARPETA_SALIDA}/Log_Reglas_{timestamp}.xlsx"
    err_file = f"{CARPETA_SALIDA}/Errores_{timestamp}.xlsx"

    log_df.to_excel(log_file, index=False)
    err_df.to_excel(err_file, index=False)

    print("\nPROCESO FINALIZADO")
    print("Archivo generado:", out_path)
    print("Log reglas:", log_file)
    print("Errores:", err_file)

    if not err_df.empty:
        print("\nPrimeros errores:")
        print(err_df.head(10).to_string(index=False))
    else:
        print("\nSin errores de mapeo.")


if __name__ == "__main__":
    main()
