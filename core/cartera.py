import hashlib
import json
import logging
import math
import numbers
import os
import pandas as pd
import pickle
import re
from concurrent.futures import ThreadPoolExecutor
from decimal import Decimal, InvalidOperation
from pathlib import Path
from config import BASE_DIR, DIR_CARTERA, DIR_SALIDAS
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

logger = logging.getLogger(__name__)
CACHE_DIR = BASE_DIR / "cache"
CACHE_DIR.mkdir(exist_ok=True)
SEPARATED_CACHE_VERSION = 1
MAX_EXCEL_WORKERS = 8

def cargar_config_municipio(municipio: str) -> dict:
    nombre_archivo = municipio.lower().replace(" ", "_") + ".json"
    ruta = BASE_DIR / "Configs" / "Configuraciones_cartera" / nombre_archivo
    with open(ruta, "r", encoding="utf-8") as f:
        return json.load(f)

def listar_comercializadores(municipio: str) -> list[str]:
    ruta = DIR_CARTERA / municipio
    if not ruta.exists():
        return []
    return [d.name for d in ruta.iterdir() if d.is_dir()]

def _normalizar_id_usuario(valor):
    if valor is None or pd.isna(valor):
        return pd.NA
    if isinstance(valor, bool):
        return pd.NA
    elif isinstance(valor, numbers.Real):
        if not math.isfinite(float(valor)):
            return pd.NA
        texto = str(int(valor)) if float(valor).is_integer() else format(valor, ".15g")
    else:
        texto = str(valor).replace("\x00", "").strip()

    texto = texto.strip()
    if not texto or texto.casefold() in {"sin_id", "nan", "none", "null", "n/a", "na"}:
        return pd.NA
    return re.sub(r"\.0+$", "", texto)


def _normalizar_identidad(valor):
    if valor is None or pd.isna(valor):
        return ""
    texto = re.sub(r"[\x00-\x1f\x7f]", "", str(valor)).strip()
    if texto.casefold() in {"nan", "none", "null", "n/a"}:
        return ""
    return texto


def _parsear_fecha_periodo(valor):
    if valor is None or pd.isna(valor):
        return pd.NaT
    if isinstance(valor, str):
        texto = valor.strip()
        dayfirst = not bool(re.match(r"^\d{4}[-/]\d{1,2}(?:[-/]|$)", texto))
        return pd.to_datetime(texto, errors="coerce", dayfirst=dayfirst)
    return pd.to_datetime(valor, errors="coerce")


def _parsear_periodos(periodos: pd.Series) -> pd.Series:
    return pd.to_datetime(periodos.map(_parsear_fecha_periodo), errors="coerce")


def _columna_configurada(columnas: dict, *nombres, requerida=True):
    por_nombre = {str(clave).strip().casefold(): valor for clave, valor in columnas.items()}
    for nombre in nombres:
        valor = por_nombre.get(nombre.casefold())
        if valor:
            return valor
    if requerida:
        raise KeyError(f"No se encontró columna configurada para {', '.join(nombres)}.")
    return None


def _leer_hoja_con_motor(ruta_archivo: Path, columnas_requeridas: list[str],
                         columnas_opcionales: list[str], engine: str):
    permitidas = {
        str(columna).strip().upper()
        for columna in columnas_requeridas + columnas_opcionales
        if columna
    }

    with pd.ExcelFile(ruta_archivo, engine=engine) as libro:
        for nombre_hoja in libro.sheet_names:
            try:
                df = pd.read_excel(
                    libro,
                    sheet_name=nombre_hoja,
                    usecols=lambda columna: str(columna).strip().upper() in permitidas,
                )
            except ValueError:
                continue

            mapa_columnas = {str(columna).strip().upper(): columna for columna in df.columns}
            requeridas_norm = [str(columna).strip().upper() for columna in columnas_requeridas]
            if not all(columna in mapa_columnas for columna in requeridas_norm):
                continue

            renombrar = {}
            for columna in columnas_requeridas + columnas_opcionales:
                if columna:
                    original = mapa_columnas.get(str(columna).strip().upper())
                    if original is not None:
                        renombrar[original] = columna
            return df.rename(columns=renombrar)
    return None


def leer_hoja_correcta(ruta_archivo: Path, columnas_requeridas: list[str],
                       columnas_opcionales: list[str] = None) -> pd.DataFrame:
    columnas_opcionales = columnas_opcionales or []
    try:
        return _leer_hoja_con_motor(
            ruta_archivo, columnas_requeridas, columnas_opcionales, "calamine"
        )
    except Exception as error_calamine:
        try:
            return _leer_hoja_con_motor(
                ruta_archivo, columnas_requeridas, columnas_opcionales, "openpyxl"
            )
        except Exception as error_openpyxl:
            raise ValueError(
                f"No se pudo leer '{ruta_archivo}' con calamine ni openpyxl: "
                f"{error_calamine}; {error_openpyxl}"
            ) from error_openpyxl


def limpiar_valor_monetario(x):
    if isinstance(x, bool) or x is None or pd.isna(x):
        raise ValueError(f"valor monetario vacío o inválido: {x!r}")
    if isinstance(x, Decimal):
        if not x.is_finite():
            raise ValueError(f"valor monetario no finito: {x!r}")
        return float(x)
    if isinstance(x, numbers.Real):
        valor = float(x)
        if not math.isfinite(valor):
            raise ValueError(f"valor monetario no finito: {x!r}")
        return valor

    texto = re.sub(r"\s+", "", str(x))
    if texto.count("$") > 1:
        raise ValueError(f"símbolo de moneda repetido: {x!r}")
    if texto.startswith("$"):
        texto = texto[1:]
    elif len(texto) > 1 and texto[0] in "+-" and texto[1] == "$":
        texto = texto[0] + texto[2:]
    elif "$" in texto:
        raise ValueError(f"posición inválida del símbolo de moneda: {x!r}")
    if texto and texto[0] in "+-":
        signo, texto = texto[0], texto[1:]
    else:
        signo = ""
    if not texto or not re.fullmatch(r"[0-9.,]+", texto):
        raise ValueError(f"formato monetario no reconocido: {x!r}")

    separadores = {separador for separador in ".," if separador in texto}
    if not separadores:
        entero, decimal = texto, ""
    elif len(separadores) == 2:
        decimal_sep = max(separadores, key=texto.rfind)
        miles_sep = "," if decimal_sep == "." else "."
        partes = texto.split(decimal_sep)
        grupos = partes[0].split(miles_sep)
        if (len(partes) != 2 or not 1 <= len(partes[1]) <= 2
                or not grupos[0].isdigit() or not 1 <= len(grupos[0]) <= 3
                or any(not grupo.isdigit() or len(grupo) != 3 for grupo in grupos[1:])):
            raise ValueError(f"formato monetario no reconocido: {x!r}")
        entero, decimal = "".join(grupos), partes[1]
    else:
        separador = next(iter(separadores))
        partes = texto.split(separador)
        if len(partes) == 2 and 1 <= len(partes[1]) <= 2 and partes[0].isdigit():
            entero, decimal = partes
        elif (len(partes) >= 2 and partes[0].isdigit() and 1 <= len(partes[0]) <= 3
              and all(grupo.isdigit() and len(grupo) == 3 for grupo in partes[1:])):
            entero, decimal = "".join(partes), ""
        else:
            raise ValueError(f"formato monetario no reconocido: {x!r}")

    try:
        valor = float(Decimal(f"{signo}{entero}" + (f".{decimal}" if decimal else "")))
        if not math.isfinite(valor):
            raise ValueError(f"valor monetario fuera de rango: {x!r}")
        return valor
    except InvalidOperation as error:
        raise ValueError(f"formato monetario no reconocido: {x!r}") from error


def _convertir_columna_monetaria(df: pd.DataFrame, columna: str, archivo: Path):
    valores = []
    for indice, valor in df[columna].items():
        try:
            valores.append(limpiar_valor_monetario(valor))
        except ValueError as error:
            raise ValueError(
                f"Valor inválido en '{archivo}', columna '{columna}', "
                f"fila {indice + 2}: {valor!r}. {error}"
            ) from error
    df[columna] = valores


def _firma_cache_separado(archivos: list[Path], config: dict):
    entradas = []
    for archivo in sorted(archivos, key=lambda ruta: str(ruta).casefold()):
        stat = archivo.stat()
        entradas.append((
            str(archivo.resolve()),
            stat.st_size,
            stat.st_mtime_ns,
            stat.st_ctime_ns,
        ))
    config_hash = hashlib.sha256(
        json.dumps(config, sort_keys=True, ensure_ascii=False, default=str).encode("utf-8")
    ).hexdigest()
    return SEPARATED_CACHE_VERSION, config_hash, tuple(entradas)


def _valor_de_identidad_por_id(frames: list[pd.DataFrame], columna: str):
    resultado = {}
    for frame in frames:
        if columna not in frame.columns:
            continue
        candidatos = frame.loc[frame["Codsus"].notna(), ["Codsus", columna]]
        for codsus, valor in candidatos.itertuples(index=False, name=None):
            identidad = _normalizar_identidad(valor)
            if identidad and codsus not in resultado:
                resultado[codsus] = identidad
    return resultado


def _consolidar_datos_separados(df_fact: pd.DataFrame, df_rec: pd.DataFrame) -> pd.DataFrame:
    for df in (df_fact, df_rec):
        df["Codsus"] = df["Codsus"].map(_normalizar_id_usuario)
        df["Periodo"] = _parsear_periodos(df["Periodo"])
        df["Periodo"] = df["Periodo"].dt.strftime("%Y-%m")
        for columna in ("Nombre", "Direccion"):
            if columna not in df.columns:
                df[columna] = ""
            else:
                df[columna] = df[columna].map(_normalizar_identidad)

    nombres = _valor_de_identidad_por_id([df_fact, df_rec], "Nombre")
    direcciones = _valor_de_identidad_por_id([df_fact, df_rec], "Direccion")
    fact_valid = df_fact.loc[df_fact["Codsus"].notna()]
    rec_valid = df_rec.loc[df_rec["Codsus"].notna()]
    fact_agrupada = fact_valid.groupby(["Periodo", "Codsus"], as_index=False).agg(
        Facturacion=("Facturacion", "sum")
    )
    rec_agrupada = rec_valid.groupby(["Periodo", "Codsus"], as_index=False).agg(
        Recaudo=("Recaudo", "sum")
    )
    resultado = pd.merge(
        fact_agrupada, rec_agrupada, on=["Periodo", "Codsus"], how="outer"
    )

    filas_sin_id = []
    for df, columna_monto in ((df_fact, "Facturacion"), (df_rec, "Recaudo")):
        sin_id = df.loc[df["Codsus"].isna()]
        if not sin_id.empty:
            agrupado = sin_id.groupby("Periodo", as_index=False)[columna_monto].sum()
            for registro in agrupado.to_dict("records"):
                registro.update({
                    "Codsus": pd.NA,
                    "Facturacion": registro.get("Facturacion", 0),
                    "Recaudo": registro.get("Recaudo", 0),
                })
                filas_sin_id.append(registro)
    if filas_sin_id:
        resultado = pd.concat([resultado, pd.DataFrame(filas_sin_id)], ignore_index=True)

    resultado["Facturacion"] = resultado["Facturacion"].fillna(0)
    resultado["Recaudo"] = resultado["Recaudo"].fillna(0)
    resultado["Comercializador"] = "EDEQ"
    resultado["Nombre"] = resultado["Codsus"].map(nombres)
    resultado["Direccion"] = resultado["Codsus"].map(direcciones)
    solo_recaudo = (
        resultado["Codsus"].notna()
        & ~resultado["Codsus"].isin(set(fact_valid["Codsus"]))
        & resultado["Nombre"].isna()
    )
    resultado.loc[solo_recaudo, "Nombre"] = "Solo Recaudo"
    resultado["Nombre"] = resultado["Nombre"].fillna("")
    resultado["Direccion"] = resultado["Direccion"].fillna("")
    return resultado

def cargar_todos_separado(municipio: str, config: dict) -> pd.DataFrame:
    ruta_base = DIR_CARTERA / municipio
    rutas_fact = list(ruta_base.rglob("Facturacion"))
    rutas_rec = list(ruta_base.rglob("Recaudo"))
    
    if not rutas_fact or not rutas_rec:
        return pd.DataFrame()

    columnas_fact = config["columnas_fact"]
    columnas_rec = config["columnas_rec"]
    periodo_fact = _columna_configurada(columnas_fact, "periodo")
    codsus_fact = _columna_configurada(columnas_fact, "codsus", "id_cliente")
    facturacion = _columna_configurada(columnas_fact, "facturacion")
    nombre_fact = _columna_configurada(columnas_fact, "nombre", requerida=False)
    direccion_fact = _columna_configurada(columnas_fact, "direccion", requerida=False)
    periodo_rec = _columna_configurada(columnas_rec, "periodo")
    codsus_rec = _columna_configurada(columnas_rec, "codsus", "id_cliente")
    recaudo = _columna_configurada(columnas_rec, "recaudo")
    nombre_rec = _columna_configurada(columnas_rec, "nombre", requerida=False)
    direccion_rec = _columna_configurada(columnas_rec, "direccion", requerida=False)

    archivos_fact = sorted(
        {archivo for ruta in rutas_fact for archivo in ruta.rglob("*.xlsx")},
        key=lambda archivo: str(archivo).casefold(),
    )
    archivos_rec = sorted(
        {archivo for ruta in rutas_rec for archivo in ruta.rglob("*.xlsx")},
        key=lambda archivo: str(archivo).casefold(),
    )
    if not archivos_fact or not archivos_rec:
        return pd.DataFrame()

    entradas = [(archivo, "facturacion") for archivo in archivos_fact]
    entradas.extend((archivo, "recaudo") for archivo in archivos_rec)
    firma = _firma_cache_separado([archivo for archivo, _ in entradas], config)
    cache_key = hashlib.sha256(municipio.casefold().encode("utf-8")).hexdigest()[:16]
    cache_file = CACHE_DIR / f"{cache_key}_separado.pkl"
    if cache_file.exists():
        try:
            cache = pd.read_pickle(cache_file)
            if (isinstance(cache, dict) and cache.get("firma") == firma
                    and isinstance(cache.get("dataframe"), pd.DataFrame)):
                return cache["dataframe"].copy()
        except (OSError, EOFError, pickle.PickleError, ValueError, AttributeError):
            logger.warning("Se ignoró caché separado inválido: %s", cache_file)

    def cargar_archivo(entrada):
        archivo, tipo = entrada
        if tipo == "facturacion":
            requeridas = [periodo_fact, codsus_fact, facturacion]
            opcionales = [nombre_fact, direccion_fact]
            df = leer_hoja_correcta(archivo, requeridas, opcionales)
            if df is None:
                return tipo, None
            df = df.rename(columns={
                origen: destino for origen, destino in (
                    (periodo_fact, "Periodo"),
                    (codsus_fact, "Codsus"),
                    (facturacion, "Facturacion"),
                    (nombre_fact, "Nombre"),
                    (direccion_fact, "Direccion"),
                ) if origen is not None
            })
            df = df.reindex(columns=["Periodo", "Codsus", "Nombre", "Direccion", "Facturacion"])
            df["Nombre"] = df["Nombre"].fillna("")
            df["Direccion"] = df["Direccion"].fillna("")
            _convertir_columna_monetaria(df, "Facturacion", archivo)
        else:
            requeridas = [periodo_rec, codsus_rec, recaudo]
            opcionales = [nombre_rec, direccion_rec]
            df = leer_hoja_correcta(archivo, requeridas, opcionales)
            if df is None:
                return tipo, None
            df = df.rename(columns={
                origen: destino for origen, destino in (
                    (periodo_rec, "Periodo"),
                    (codsus_rec, "Codsus"),
                    (recaudo, "Recaudo"),
                    (nombre_rec, "Nombre"),
                    (direccion_rec, "Direccion"),
                ) if origen is not None
            })
            df = df.reindex(columns=["Periodo", "Codsus", "Nombre", "Direccion", "Recaudo"])
            df["Nombre"] = df["Nombre"].fillna("")
            df["Direccion"] = df["Direccion"].fillna("")
            _convertir_columna_monetaria(df, "Recaudo", archivo)
        return tipo, df

    max_workers = min(MAX_EXCEL_WORKERS, os.cpu_count() or 1, len(entradas))
    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        resultados = list(executor.map(cargar_archivo, entradas))

    dfs_fact = [df for tipo, df in resultados if tipo == "facturacion" and df is not None]
    dfs_rec = [df for tipo, df in resultados if tipo == "recaudo" and df is not None]
    if not dfs_fact or not dfs_rec:
        return pd.DataFrame()

    df_consolidado = _consolidar_datos_separados(
        pd.concat(dfs_fact, ignore_index=True),
        pd.concat(dfs_rec, ignore_index=True),
    )
    try:
        cache_temporal = cache_file.with_suffix(".tmp")
        pd.to_pickle({"firma": firma, "dataframe": df_consolidado}, cache_temporal)
        os.replace(cache_temporal, cache_file)
    except OSError:
        logger.warning("No se pudo guardar caché separado: %s", cache_file, exc_info=True)
    return df_consolidado

def cargar_archivo_clasico(ruta: Path, config: dict, comercializador: str) -> pd.DataFrame:
    try:
        df = pd.read_excel(ruta, sheet_name=0, header=config.get("fila_encabezado", 1) - 1)
    except Exception:
        df = pd.read_excel(ruta, sheet_name=0)

    cols = config.get("columnas", {})
    rename_map = {
        cols.get("periodo", "periodo"): "Periodo",
        cols.get("facturacion", "Facturado_EEBP"): "Facturacion",
        cols.get("recaudo", "Recaudo"): "Recaudo",
        cols.get("codsus", "Codsus"): "Codsus",
        cols.get("nombre", "Nombre"): "Nombre",
        cols.get("direccion", "Direccion"): "Direccion"
    }
    rename_map = {k: v for k, v in rename_map.items() if k is not None}
    df = df.rename(columns=rename_map)
    df["Comercializador"] = comercializador
    
    if "Recaudo" in df.columns:
        _convertir_columna_monetaria(df, "Recaudo", ruta)
    if "Facturacion" in df.columns:
        _convertir_columna_monetaria(df, "Facturacion", ruta)
    
    if "Periodo" in df.columns:
        df["Periodo"] = _parsear_periodos(df["Periodo"])
        df = df.dropna(subset=["Periodo"])
        df["Periodo"] = df["Periodo"].dt.strftime("%Y-%m")
    else:
        return pd.DataFrame()
    
    for col in ["Codsus", "Nombre", "Direccion"]:
        if col not in df.columns:
            df[col] = pd.NA if col == "Codsus" else ""
        elif col == "Codsus":
            df[col] = df[col].map(_normalizar_id_usuario)
        else:
            df[col] = df[col].map(_normalizar_identidad)

    return df

def cargar_todos(municipio: str) -> pd.DataFrame:
    ruta_base = DIR_CARTERA / municipio
    if not ruta_base.exists():
        return pd.DataFrame()
        
    config = cargar_config_municipio(municipio)
    
    if config.get("esquema") == "separado":
        return cargar_todos_separado(municipio, config)
    
    archivos = list(ruta_base.rglob("*.xlsx"))
    if not archivos:
        return pd.DataFrame()

    nombre_cache = municipio.replace(" ", "_").lower()
    cache_file = CACHE_DIR / f"{nombre_cache}.pkl"
    sig_file = CACHE_DIR / f"{nombre_cache}.sig"

    firma_actual = tuple(sorted((str(a), a.stat().st_mtime) for a in archivos))

    if cache_file.exists() and sig_file.exists():
        try:
            with open(sig_file, "rb") as f:
                firma_guardada = pickle.load(f)
            if firma_guardada == firma_actual:
                return pd.read_pickle(cache_file)
        except Exception:
            pass  

    comercializadores = listar_comercializadores(municipio)
    frames = []
    
    for com in comercializadores:
        ruta_com = ruta_base / com
        for archivo in ruta_com.rglob("*.xlsx"):
            df_temp = cargar_archivo_clasico(archivo, config, com)
            if not df_temp.empty:
                frames.append(df_temp)
                
    if not frames:
        return pd.DataFrame()
        
    df_consolidado = pd.concat(frames, ignore_index=True)

    try:
        df_consolidado.to_pickle(cache_file)
        with open(sig_file, "wb") as f:
            pickle.dump(firma_actual, f)
    except Exception:
        pass

    return df_consolidado

def _agrupar_periodos(periodos: pd.Series, granularidad: str) -> pd.Series:
    fechas = _parsear_periodos(periodos)
    if granularidad == "mes":
        return fechas.dt.strftime("%Y-%m")
    if granularidad == "trimestre":
        return fechas.dt.year.astype("Int64").astype(str) + "-Q" + (
            ((fechas.dt.month - 1) // 3 + 1).astype("Int64").astype(str)
        )
    if granularidad == "semestre":
        return fechas.dt.year.astype("Int64").astype(str) + "-S" + (
            ((fechas.dt.month - 1) // 6 + 1).astype("Int64").astype(str)
        )
    if granularidad == "año":
        return fechas.dt.year.astype("Int64").astype(str)
    return pd.Series("Total", index=periodos.index)


def calcular_cartera(df: pd.DataFrame, granularidad: str = "mes", modo: str = "acumulada") -> pd.DataFrame:
    df = df.copy()
    if "Periodo" not in df.columns or df.empty:
        return pd.DataFrame()
    df["Periodo_Agrupado"] = _agrupar_periodos(df["Periodo"], granularidad)

    res = df.groupby(["Comercializador", "Periodo_Agrupado"]).agg(
        Facturacion=("Facturacion", "sum"),
        Recaudo=("Recaudo", "sum")
    ).reset_index()
    res["Cartera"] = res["Facturacion"] - res["Recaudo"]
    
    if modo == "acumulada":
        res = res.sort_values(["Comercializador", "Periodo_Agrupado"])
        res["Cartera"] = res.groupby("Comercializador")["Cartera"].cumsum()
        
    res = res.rename(columns={"Periodo_Agrupado": "Periodo"})
    return res[["Comercializador", "Periodo", "Facturacion", "Recaudo", "Cartera"]]

def cartera_por_usuario(df: pd.DataFrame, granularidad: str = "mes", modo: str = "periodo") -> pd.DataFrame:
    df = df.copy()
    if df.empty or "Codsus" not in df.columns:
        return pd.DataFrame()
    df["Periodo_Agrupado"] = _agrupar_periodos(df["Periodo"], granularidad)

    res = df.groupby(["Codsus", "Nombre", "Comercializador", "Periodo_Agrupado"]).agg(
        Facturacion=("Facturacion", "sum"),
        Recaudo=("Recaudo", "sum")
    ).reset_index()
    res["Cartera"] = res["Facturacion"] - res["Recaudo"]
    
    if modo == "acumulada":
        res = res.sort_values(["Codsus", "Periodo_Agrupado"])
        res["Cartera"] = res.groupby("Codsus")["Cartera"].cumsum()
        
    res = res.rename(columns={"Periodo_Agrupado": "Periodo"})
    return res[["Codsus", "Nombre", "Comercializador", "Periodo", "Facturacion", "Recaudo", "Cartera"]]

def filtrar_usuario(df: pd.DataFrame, codsus=None, nombre=None) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame()
    res = df
    if codsus is not None:
        if "Codsus" in res.columns:
            res = res[res["Codsus"] == str(codsus).strip()]
        else:
            return pd.DataFrame()
    if nombre is not None:
        if "Nombre" in res.columns:
            res = res[res["Nombre"].str.contains(nombre, case=False, na=False)]
    return res

def resumen_usuario(df: pd.DataFrame, codsus) -> dict:
    df_user = filtrar_usuario(df, codsus=codsus)
    if df_user.empty:
        return {}
    res = df_user.groupby(["Codsus", "Nombre", "Comercializador"]).agg(
        Total_Facturado=("Facturacion", "sum"),
        Total_Recaudado=("Recaudo", "sum")
    ).reset_index()
    row = res.iloc[0]
    deudas = df_user[df_user["Recaudo"] < df_user["Facturacion"]]["Periodo"].unique().tolist()
    return {
        "Nombre": row["Nombre"],
        "Comercializador": row["Comercializador"],
        "Total_Facturado": row["Total_Facturado"],
        "Total_Recaudado": row["Total_Recaudado"],
        "Cartera_Total": row["Total_Facturado"] - row["Total_Recaudado"],
        "Primer_Periodo": str(df_user["Periodo"].min()),
        "Ultimo_Periodo": str(df_user["Periodo"].max()),
        "Num_Periodos": len(df_user),
        "Periodos_Con_Deuda": deudas
    }

def _aplicar_estilos_hoja(ws):
    header_fill = PatternFill(start_color="2B6CB0", end_color="2B6CB0", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border
    ws.row_dimensions[1].height = 25

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for cell in row:
            cell.border = thin_border
            if isinstance(cell.value, (int, float)) and cell.column_letter in ['B', 'C', 'D', 'E', 'F', 'G']:
                cell.number_format = '"$"#,##0'
                cell.alignment = Alignment(horizontal="right")


def _contar_periodos_adeudados(grupo: pd.DataFrame, periodos_completos: list[str]) -> int:
    meses = grupo.set_index("Periodo")[["Fact", "Rec"]].reindex(
        periodos_completos, fill_value=0
    )
    saldo_acumulado = (meses["Fact"] - meses["Rec"]).cumsum()
    cantidad = 0
    for saldo in saldo_acumulado.iloc[::-1]:
        if saldo <= 0:
            break
        cantidad += 1
    return cantidad


def exportar_reporte_cartera_usuarios(df_consolidado: pd.DataFrame, ruta_salida: Path, contexto_periodo: str):
    df = df_consolidado.copy()
    fechas = _parsear_periodos(df["Periodo"])
    if fechas.isna().any():
        raise ValueError("Hay periodos vacíos o inválidos en los datos de cartera.")
    df["Periodo"] = fechas.dt.strftime("%Y-%m")
    periodo_inicio = fechas.dt.to_period("M").min()
    periodo_fin = fechas.dt.to_period("M").max()
    periodos_completos = [
        periodo.strftime("%Y-%m")
        for periodo in pd.period_range(periodo_inicio, periodo_fin, freq="M")
    ]
    df = df.sort_values(["Codsus", "Periodo"])
    
    df_usr_periodo = df.groupby(["Codsus", "Nombre", "Direccion", "Periodo"]).agg(
        Fact=("Facturacion", "sum"),
        Rec=("Recaudo", "sum")
    ).reset_index()
    
    def calcular_periodos(grupo):
        return _contar_periodos_adeudados(grupo, periodos_completos)

    resumen_usuarios = df_usr_periodo.groupby(["Codsus", "Nombre", "Direccion"]).apply(
        lambda g: pd.Series({
            "VR_FACT": g["Fact"].sum(),
            "VR_RECAUDO": g["Rec"].sum(),
            "CARTERA_TOTAL": g["Fact"].sum() - g["Rec"].sum(),
            "PERIODOS_ADEUDADOS": calcular_periodos(g)
        })
    ).reset_index()

    resumen_usuarios = resumen_usuarios.sort_values(by="CARTERA_TOTAL", ascending=False)
    resumen_usuarios.insert(0, "ITEM", range(1, len(resumen_usuarios) + 1))
    resumen_usuarios = resumen_usuarios.rename(columns={
        "Codsus": "COD CONTRIBUYENTE",
        "Nombre": "CONTRIBUYENTE",
        "Direccion": "DIRECCION"
    })

    consolidado = df.groupby("Periodo").agg(
        Facturacion=("Facturacion", "sum"),
        Recaudo=("Recaudo", "sum")
    ).reset_index()
    consolidado = (
        consolidado.set_index("Periodo")
        .reindex(periodos_completos, fill_value=0)
        .rename_axis("Periodo")
        .reset_index()
    )
    
    consolidado["Cartera"] = consolidado["Facturacion"] - consolidado["Recaudo"]
    consolidado = consolidado.rename(columns={
        "Facturacion": "Facturación",
        "Recaudo": "Recaudo",
        "Cartera": "Cartera"
    })

    with pd.ExcelWriter(ruta_salida, engine="openpyxl") as writer:
        resumen_usuarios.to_excel(writer, sheet_name="Reporte_Usuarios", startrow=2, index=False)
        ws_usr = writer.sheets["Reporte_Usuarios"]
        
        ws_usr.merge_cells('A1:H1')
        title_cell = ws_usr['A1']
        title_cell.value = f"REPORTE DE CARTERA POR USUARIO - PERIODO: {contexto_periodo}"
        title_cell.font = Font(bold=True, size=14, color="FFFFFF")
        title_cell.fill = PatternFill(start_color="1A365D", end_color="1A365D", fill_type="solid")
        title_cell.alignment = Alignment(horizontal="center", vertical="center")
        ws_usr.row_dimensions[1].height = 30

        ws_usr.row_dimensions[3].height = 25
        header_fill = PatternFill(start_color="2B6CB0", end_color="2B6CB0", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF")
        thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
        
        for cell in ws_usr[3]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin_border

        red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        red_font = Font(color="9C0006")
        
        for row in ws_usr.iter_rows(min_row=4, max_row=ws_usr.max_row):
            for cell in row:
                cell.border = thin_border
            for col_idx in [5, 6, 7]:
                cell = row[col_idx - 1]
                if isinstance(cell.value, (int, float)):
                    cell.number_format = '"$"#,##0'
                    cell.alignment = Alignment(horizontal="right")
            cell_periodos = row[7]
            if isinstance(cell_periodos.value, (int, float)):
                cell_periodos.number_format = '0'
                cell_periodos.alignment = Alignment(horizontal="center")
                if cell_periodos.value > 2:
                    cell_periodos.fill = red_fill
                    cell_periodos.font = red_font

        ws_usr.column_dimensions['A'].width = 6
        ws_usr.column_dimensions['B'].width = 18
        ws_usr.column_dimensions['C'].width = 40
        ws_usr.column_dimensions['D'].width = 45
        ws_usr.column_dimensions['E'].width = 20
        ws_usr.column_dimensions['F'].width = 20
        ws_usr.column_dimensions['G'].width = 20
        ws_usr.column_dimensions['H'].width = 20

        consolidado.to_excel(writer, sheet_name="Consolidado", index=False)
        ws_cons = writer.sheets["Consolidado"]
        _aplicar_estilos_hoja(ws_cons)
        ws_cons.column_dimensions['A'].width = 20
        ws_cons.column_dimensions['B'].width = 25
        ws_cons.column_dimensions['C'].width = 25
        ws_cons.column_dimensions['D'].width = 25

def exportar_excel(df_consolidado: pd.DataFrame, df_resultado: pd.DataFrame, ruta_salida: Path, contexto_periodo: str = "TODOS"):
    exportar_reporte_cartera_usuarios(df_consolidado, ruta_salida, contexto_periodo)

def exportar_excel_detallado(df: pd.DataFrame, ruta_salida: Path, codsus=None):
    with pd.ExcelWriter(ruta_salida, engine="openpyxl") as writer:
        if codsus:
            df_user = filtrar_usuario(df, codsus=codsus)
            df_user = df_user.copy()
            df_user.to_excel(writer, sheet_name="Historial_Usuario", index=False)
            res = resumen_usuario(df, codsus)
            pd.DataFrame([res]).to_excel(writer, sheet_name="Resumen_Usuario", index=False)