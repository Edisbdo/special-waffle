import pandas as pd
import numpy as np
import json
import re
import math
import time
from pathlib import Path
from typing import Optional

from config import BASE_DIR, DIR_SALIDAS, DIR_PARAMETROS
from utils.helpers import (
    cargar_uvt,
    normalizar_nombre_columna,
    tiene_encabezado,
    aplicar_formato_excel,
)

# ============================================================
# CARPETA BASE (RAÍZ DEL PROYECTO) - PORTABLE
# ============================================================
SALIDAS_DIR = DIR_SALIDAS
SALIDAS_DIR.mkdir(parents=True, exist_ok=True)


# ============================================================
# CARGA DE USUARIOS – ESQUEMA CLÁSICO (Santa Bárbara y similares)
# ============================================================
def cargar_usuarios_clasico(ruta: Path, mapeo_posicion: dict) -> pd.DataFrame:
    df_raw = pd.read_excel(ruta, header=None, nrows=3)

    if tiene_encabezado(df_raw):
        df = pd.read_excel(ruta)
        df.columns = df.columns.str.strip()
        cols_norm = {normalizar_nombre_columna(c): c for c in df.columns}
        columnas_requeridas = [
            "Tipo de Zona", "Nombre Uso", "Nombre Estrato",
            "Unidades Cobradas", "Valor Tarifa/Consumo", "Producto",
        ]
        for req in columnas_requeridas:
            req_n = normalizar_nombre_columna(req)
            if req_n in cols_norm and cols_norm[req_n] != req:
                df = df.rename(columns={cols_norm[req_n]: req})
    else:
        df = pd.read_excel(ruta, header=None, skiprows=1)
        rename_map = {pos: nombre for pos, nombre in mapeo_posicion.items() if pos in df.columns}
        df = df.rename(columns=rename_map)

    if "Valor Tarifa/Consumo" in df.columns:
        if df["Valor Tarifa/Consumo"].dtype == object:
            df["Valor Tarifa/Consumo"] = (
                df["Valor Tarifa/Consumo"]
                .astype(str)
                .str.replace(",", ".", regex=False)
                .str.replace(r"[^0-9.]", "", regex=True)
            )
        df["Valor Tarifa/Consumo"] = (
            pd.to_numeric(df["Valor Tarifa/Consumo"], errors="coerce").fillna(0.0)
        )

    if "Producto" in df.columns:
        df["Producto"] = pd.to_numeric(df["Producto"], errors="coerce").astype("Int64")

    return df


# ============================================================
# CARGA DE USUARIOS – ESQUEMA QUIMBAYA (columnas con nombres propios)
# ============================================================
def cargar_usuarios_quimbaya(ruta: Path, cfg: dict) -> pd.DataFrame:
    mc = cfg["mapeo_columnas"]           # alias de columnas del municipio
    nom_tarifa_map = cfg["mapeo_nom_tarifa"]  # NOM TARIFA -> uso + estrato

    df = pd.read_excel(ruta)
    df.columns = df.columns.str.strip()

    # Renombrar a nombres internos estándar
    rename = {
        mc["zona"]:           "Tipo de Zona",
        mc["producto"]:       "Producto",
        mc["consumo"]:        "Unidades Cobradas",
        mc["valor_energia"]:  "Valor Tarifa/Consumo",   # base para 3-%VLR_CE
        mc["valor_cobrado"]:  "Valor",                   # lo que cobra el municipio (diferencia)
        mc["uso"]:            "_nom_tarifa_raw",
    }
    df = df.rename(columns=rename)

    # Limpiar numéricos
    df["Valor Tarifa/Consumo"] = pd.to_numeric(df["Valor Tarifa/Consumo"], errors="coerce").fillna(0.0)
    df["Valor"]                = pd.to_numeric(df["Valor"],                errors="coerce").fillna(0.0)
    df["Unidades Cobradas"]    = pd.to_numeric(df["Unidades Cobradas"],    errors="coerce").fillna(0.0)
    df["Producto"]             = pd.to_numeric(df["Producto"],             errors="coerce").astype("Int64")

    # Derivar Nombre Uso y Nombre Estrato a partir de NOM TARIFA
    def _uso(nom):
        nom_upper = str(nom).strip().upper()
        info = nom_tarifa_map.get(nom_upper)
        if info:
            return info["uso"]
        return nom_upper

    def _estrato(nom):
        nom_upper = str(nom).strip().upper()
        info = nom_tarifa_map.get(nom_upper)
        if info:
            return str(info["estrato"])
        return "-1"

    df["Nombre Uso"]     = df["_nom_tarifa_raw"].apply(_uso)
    df["Nombre Estrato"] = df["_nom_tarifa_raw"].apply(_estrato)

    return df


# ============================================================
# FUNCION PRINCIPAL
# ============================================================
def ejecutar_calculo_con_detalle(
    ruta_config: Path,
    ruta_tarifas: Path,
    ruta_especiales: Path,
    ruta_usuarios: Path,
    progress_callback=None,
    uvt_override: Optional[float] = None,
):
    def emit(pct, msg):
        if progress_callback:
            progress_callback(pct, msg)

    emit(2, "Leyendo parametros UVT...")
    if uvt_override is not None:
        UVT = float(uvt_override)
    else:
        ruta_params = DIR_PARAMETROS / "parametros.json"
        UVT = cargar_uvt(ruta_params)

    emit(5, "Leyendo configuracion del municipio...")
    with open(ruta_config, "r", encoding="utf-8") as f:
        CFG = json.load(f)

    MUNICIPIO  = CFG["municipio"]
    TIENE_ESP  = CFG.get("tiene_especiales", False)
    ESQUEMA    = CFG.get("esquema", "clasico")   # "clasico" | "quimbaya"
    COL_ESP    = CFG.get("columnas_especiales", {})

    # ---- Parámetros según esquema ----
    if ESQUEMA == "clasico":
        MAPEO_POSICION = {int(k): v for k, v in CFG.get("mapeo_posicion", {}).items()}
        MAPEO_USOS     = {k.upper(): v for k, v in CFG.get("mapeo_usos", {}).items()}
        PREFIJOS_ZONA  = CFG.get("prefijos_zona", [])
        USO_RESIDENCIAL = next(
            (v for k, v in MAPEO_USOS.items() if "RESIDENCIAL" in k), "RESIDENCIAL"
        )
    else:
        USO_RESIDENCIAL = "1-RESIDENCIAL"

    emit(10, "Cargando tarifas...")
    df_tarifas = pd.read_excel(ruta_tarifas)
    df_tarifas.columns = df_tarifas.columns.str.strip()
    df_tarifas["Tarifa"] = pd.to_numeric(df_tarifas["Tarifa"], errors="coerce").fillna(0.0)

    # Renombrar columnas de tarifas si el municipio usa nombres distintos
    mapeo_col_tarifas = CFG.get("mapeo_columnas_tarifas", {})
    if mapeo_col_tarifas:
        df_tarifas = df_tarifas.rename(columns=mapeo_col_tarifas)

    especiales_dict = {}
    if TIENE_ESP and ruta_especiales.exists():
        emit(15, "Cargando usuarios especiales...")
        df_esp = pd.read_excel(ruta_especiales)
        df_esp.columns = df_esp.columns.str.strip()
        col_prod = COL_ESP.get("producto", "PRODUCTO")
        col_grup = COL_ESP.get("grupo",    "GRUPO")
        df_esp[col_prod] = pd.to_numeric(df_esp[col_prod], errors="coerce").astype("Int64")
        especiales_dict = dict(
            zip(df_esp[col_prod], df_esp[col_grup].astype(str).str.strip())
        )

    emit(20, "Cargando base de usuarios...")
    if ESQUEMA == "clasico":
        df_user = cargar_usuarios_clasico(ruta_usuarios, MAPEO_POSICION)
    else:
        df_user = cargar_usuarios_quimbaya(ruta_usuarios, CFG)

    df_user["Grupo_Especial"] = (
        df_user["Producto"].map(especiales_dict) if TIENE_ESP else pd.NA
    )

    emit(30, "Normalizando datos...")

    if ESQUEMA == "clasico":
        def normalizar_zona(serie):
            resultado = serie.astype(str).str.upper()
            for prefijo in PREFIJOS_ZONA:
                resultado = resultado.str.replace(prefijo, "", regex=False)
            return resultado

        def normalizar_uso(serie):
            return (
                serie.astype(str)
                .str.upper()
                .map(MAPEO_USOS)
                .fillna(serie.astype(str).str.upper())
            )

        def extraer_estrato(serie_uso, serie_estrato):
            def _ext(row):
                if str(row["uso"]).strip().upper() == USO_RESIDENCIAL.upper():
                    m = re.search(r"\d+", str(row["estrato"]))
                    return int(m.group()) if m else -1
                return -1
            return pd.DataFrame({"uso": serie_uso, "estrato": serie_estrato}).apply(_ext, axis=1)

        zona_unica = CFG.get("zona_unica")
        if zona_unica:
            df_user["zona_norm"] = zona_unica
        else:
            df_user["zona_norm"] = normalizar_zona(df_user["Tipo de Zona"])
        df_user["uso_norm"]    = normalizar_uso(df_user["Nombre Uso"])
        df_user["estrato_num"] = extraer_estrato(df_user["uso_norm"], df_user["Nombre Estrato"])

    else:
        df_user["zona_norm"] = "NO APLICA"
        df_user["uso_norm"]  = df_user["Nombre Uso"]

        def _estrato_num(s):
            m = re.search(r"\d+", str(s))
            return int(m.group()) if m else -1

        df_user["estrato_num"] = df_user["Nombre Estrato"].apply(_estrato_num)

    # Aplicar grupo especial (sobreescribe uso_norm)
    df_user.loc[df_user["Grupo_Especial"].notna(), "uso_norm"] = df_user["Grupo_Especial"]

    emit(40, "Indexando tarifas...")

    emit(45, "Calculando impuesto...")

    # ------------------------------------------------------------------
    # CALCULO VECTORIZADO (equivalente 1:1 al bucle por filas anterior)
    # ------------------------------------------------------------------
    # 1) Clave candidata de cada usuario (mismo orden de fallbacks):
    #    especial -> "NO APLICA|{grupo}|-1"
    #    directa  -> "{zona}|{uso}|{estrato}"
    #    alt 1    -> "NO APLICA|{uso}|{estrato}"   (solo no-residencial)
    #    alt 2    -> "NO APLICA|{uso}|-1"
    zona_s = df_user["zona_norm"].astype(str)
    uso_s  = df_user["uso_norm"].astype(str)
    estr_s = df_user["estrato_num"].astype(str)
    grp    = df_user["Grupo_Especial"]

    es_esp     = grp.notna()
    clave_base = zona_s + "|" + uso_s + "|" + estr_s
    clave_alt1 = "NO APLICA|" + uso_s + "|" + estr_s
    clave_alt2 = "NO APLICA|" + uso_s + "|-1"
    clave_esp  = "NO APLICA|" + grp.astype(str) + "|-1"

    # 2) Tarifas indexadas por clave (tabla plana para el merge)
    df_tar_idx = df_tarifas.copy()
    df_tar_idx["clave"] = (
        df_tar_idx["zona"].astype(str) + "|" +
        df_tar_idx["USO"].astype(str) + "|" +
        df_tar_idx["ESTRATO"].astype(str)
    )
    claves_existentes = set(df_tar_idx["clave"])

    # 3) Resolución vectorizada de la clave final (mismo orden de prioridad)
    tiene_directa = clave_base.isin(claves_existentes)
    usa_alt1 = (
        ~es_esp
        & ~tiene_directa
        & (uso_s != USO_RESIDENCIAL)
        & clave_alt1.isin(claves_existentes)
    )
    resto = ~es_esp & ~tiene_directa & ~usa_alt1

    clave_final = clave_base.where(~es_esp, clave_esp)
    clave_final = clave_final.mask(usa_alt1, clave_alt1[usa_alt1])
    clave_final = clave_final.mask(resto, clave_alt2[resto])

    # 4) Merge usuarios-tarifas y filtro por rango de kWh
    df_calc = pd.DataFrame({
        "_idx": df_user.index,
        "_kwh": df_user["Unidades Cobradas"].round().astype("int64"),
        "_valor_energia": pd.to_numeric(df_user["Valor Tarifa/Consumo"], errors="coerce").fillna(0.0),
        "clave": clave_final,
    })
    mergeado = df_calc.merge(
        df_tar_idx[["clave", "Rango_Inicial_KWH", "Rango_Final_KWH", "Tipo_Tarifa", "Tarifa"]],
        on="clave",
        how="left",
    )
    en_rango = mergeado[
        mergeado["Rango_Inicial_KWH"].notna()
        & (mergeado["_kwh"] >= mergeado["Rango_Inicial_KWH"])
        & ((mergeado["Rango_Final_KWH"] == -1) | (mergeado["_kwh"] <= mergeado["Rango_Final_KWH"]))
    ]
    # Si varias tarifas coincidieran, conservar la primera en orden de archivo
    # (idéntico a como lo hacía el bucle con su `for t in candidatos`)
    en_rango = en_rango.sort_values("_idx").drop_duplicates("_idx", keep="first")

    # 5) Valor del impuesto: %UVT -> Tarifa*UVT ; resto -> Tarifa*valor energía
    es_uvt = en_rango["Tipo_Tarifa"] == "2-%UVT"
    valores = np.where(
        es_uvt,
        en_rango["Tarifa"].to_numpy() * float(UVT),
        en_rango["Tarifa"].to_numpy() * en_rango["_valor_energia"].to_numpy(),
    )
    impuestos_calc = pd.Series(np.floor(valores + 0.5), index=en_rango["_idx"].to_numpy())

    total_filas = len(df_user)
    df_user["Impuesto_AP"] = (
        impuestos_calc.reindex(df_user.index).fillna(0).astype("int64")
    )
    emit(88, f"Procesados {total_filas:,} / {total_filas:,} registros...")

    columna_valor = "Valor" if "Valor" in df_user.columns else "Valor Tarifa/Consumo"
    df_user["Diferencia"] = df_user[columna_valor] - df_user["Impuesto_AP"]

    total_valor      = df_user[columna_valor].sum()
    total_impuesto   = df_user["Impuesto_AP"].sum()
    total_diferencia = df_user["Diferencia"].sum()
    total_unidades   = df_user["Unidades Cobradas"].sum()

    emit(92, "Guardando archivo Excel...")
    fecha_hora    = time.strftime("%Y%m%d_%H%M%S")
    nombre_salida = f"resultado_{MUNICIPIO}_{fecha_hora}.xlsx"
    
    # --- NUEVO: Crear carpeta por municipio y guardar ahí ---
    carpeta_municipio = SALIDAS_DIR / MUNICIPIO
    carpeta_municipio.mkdir(parents=True, exist_ok=True)
    ruta_salida = carpeta_municipio / nombre_salida
    # -------------------------------------------------------
    
    df_user.to_excel(ruta_salida, index=False, engine="openpyxl")

    emit(96, "Aplicando formato y colores al Excel...")
    aplicar_formato_excel(ruta_salida)

    ordinarios = df_user[df_user["Grupo_Especial"].isna()]
    especiales = df_user[df_user["Grupo_Especial"].notna()]
    sin_tarifa = int((df_user["Impuesto_AP"] == 0).sum())

    resumen = {
        "municipio":        MUNICIPIO,
        "ordinarios":       len(ordinarios),
        "especiales":       len(especiales),
        "sin_tarifa":       sin_tarifa,
        "total_valor":      float(total_valor),
        "total_impuesto":   float(total_impuesto),
        "total_diferencia": float(total_diferencia),
        "total_unidades":   float(total_unidades),
        "ruta_salida":      str(ruta_salida),
    }

    emit(100, "Proceso completado!")
    return resumen, df_user, str(ruta_salida)


def ejecutar_calculo(ruta_config, ruta_tarifas, ruta_especiales, ruta_usuarios):
    resumen, _, _ = ejecutar_calculo_con_detalle(
        ruta_config, ruta_tarifas, ruta_especiales, ruta_usuarios
    )
    return resumen


# ============================================================
# EJEMPLO DE EJECUCIÓN DIRECTA
# ============================================================
if __name__ == "__main__":
    ruta_config     = BASE_DIR / "Configs" / "Configuraciones" / "config.json"
    ruta_tarifas    = BASE_DIR / "Datos" / "tarifas" / "tarifas.xlsx"
    ruta_especiales = BASE_DIR / "Datos" / "Usuarios especiales" / "especiales.xlsx"
    ruta_usuarios   = BASE_DIR / "Datos" / "usuarios" / "usuarios.xlsx"

    resumen, _, ruta = ejecutar_calculo_con_detalle(
        ruta_config, ruta_tarifas, ruta_especiales, ruta_usuarios,
        progress_callback=lambda p, m: print(f"  [{p:3d}%] {m}"),
    )
    print("\n=== RESUMEN ===")
    for k, v in resumen.items():
        print(f"  {k}: {v}")
    print(f"\nArchivo guardado en: {ruta}")