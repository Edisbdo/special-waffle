import pandas as pd
import json
import re
import math
import time
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ============================================================
# CARPETA BASE (RAÍZ DEL PROYECTO) - PORTABLE
# ============================================================
BASE_DIR = Path(__file__).parent.parent
SALIDAS_DIR = BASE_DIR / "Salidas"
SALIDAS_DIR.mkdir(parents=True, exist_ok=True)


# ============================================================
# UTILIDADES
# ============================================================
def cargar_uvt(ruta_params: Path) -> float:
    if not ruta_params.exists():
        raise FileNotFoundError(f"No se encuentra el archivo de parametros: {ruta_params}")
    with open(ruta_params, "r", encoding="utf-8") as f:
        return json.load(f)["uvt"]


def normalizar_nombre_columna(nombre: str) -> str:
    nombre = str(nombre).lower().strip()
    for src, dst in [
        ("\u00e1", "a"), ("\u00e4", "a"),
        ("\u00e9", "e"), ("\u00eb", "e"),
        ("\u00ed", "i"), ("\u00ef", "i"),
        ("\u00f3", "o"), ("\u00f6", "o"),
        ("\u00fa", "u"), ("\u00fc", "u"),
    ]:
        nombre = nombre.replace(src, dst)
    return re.sub(r"[^a-z0-9_]", "_", nombre)


def tiene_encabezado(df: pd.DataFrame) -> bool:
    primera_fila = df.iloc[0]
    valores_numericos = sum(
        1 for v in primera_fila if isinstance(v, (int, float)) and not pd.isna(v)
    )
    return valores_numericos < len(primera_fila) * 0.5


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
    nom_tarifa_map = cfg["mapeo_nom_tarifa"]  # NOM TARIFA → uso + estrato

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
# FORMATO EXCEL
# ============================================================
def aplicar_formato_excel(ruta_archivo: Path):
    wb = load_workbook(ruta_archivo)
    ws = wb.active

    COLOR_HEADER_BG = "1E3A5F"
    COLOR_HEADER_FG = "FFFFFF"
    COLOR_VERDE     = "C6EFCE"
    COLOR_NARANJA   = "FFCC99"
    COLOR_ROJO      = "FFC7CE"

    header_fill  = PatternFill("solid", fgColor=COLOR_HEADER_BG)
    header_font  = Font(bold=True, color=COLOR_HEADER_FG, name="Calibri", size=11)
    center_align = Alignment(horizontal="center", vertical="center")
    left_align   = Alignment(horizontal="left",   vertical="center")
    thin_border  = Border(
        bottom=Side(style="thin", color="C9D6E3"),
        right=Side(style="thin",  color="C9D6E3"),
    )

    max_row = ws.max_row
    max_col = ws.max_column

    ws.row_dimensions[1].height = 28
    for col in range(1, max_col + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill      = header_fill
        cell.font      = header_font
        cell.alignment = center_align
        cell.border    = thin_border

    for row in range(2, max_row + 1):
        for col in range(1, max_col + 1):
            cell = ws.cell(row=row, column=col)
            cell.font      = Font(name="Calibri", size=10)
            cell.alignment = center_align if col != 2 else left_align
            cell.border    = thin_border

    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            try:
                val_len = len(str(cell.value)) if cell.value is not None else 0
                max_len = max(max_len, val_len)
            except Exception:
                pass
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 40)

    ws.freeze_panes = "A2"

    col_diff_idx = None
    for idx, cell in enumerate(ws[1], start=1):
        if cell.value == "Diferencia":
            col_diff_idx = idx
            break

    if col_diff_idx:
        for row in range(2, max_row + 1):
            cell = ws.cell(row=row, column=col_diff_idx)
            valor = cell.value
            if isinstance(valor, (int, float)):
                if valor == 0:
                    cell.fill = PatternFill("solid", fgColor=COLOR_VERDE)
                elif 1 <= valor <= 999:
                    cell.fill = PatternFill("solid", fgColor=COLOR_NARANJA)
                elif valor >= 1000 or valor < 0:
                    cell.fill = PatternFill("solid", fgColor=COLOR_ROJO)

    wb.save(ruta_archivo)
    wb.close()


# ============================================================
# FUNCION PRINCIPAL
# ============================================================
def ejecutar_calculo_con_detalle(
    ruta_config: Path,
    ruta_tarifas: Path,
    ruta_especiales: Path,
    ruta_usuarios: Path,
    progress_callback=None,
):
    def emit(pct, msg):
        if progress_callback:
            progress_callback(pct, msg)

    emit(2, "Leyendo parametros UVT...")
    ruta_params = BASE_DIR / "Configs" / "Parametros" / "parametros.json"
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

    emit(40, "Construyendo indice de tarifas...")
    tarifas_dict: dict[str, list] = {}
    for _, row in df_tarifas.iterrows():
        clave = f"{row['zona']}|{row['USO']}|{row['ESTRATO']}"
        tarifas_dict.setdefault(clave, []).append(row.to_dict())

    emit(45, "Calculando impuesto...")

    def calcular_impuesto(row):
        kwh           = round(float(row["Unidades Cobradas"]))
        valor_energia = float(row["Valor Tarifa/Consumo"])
        grupo_esp     = row["Grupo_Especial"]

        if pd.notna(grupo_esp):
            candidatos = tarifas_dict.get(f"NO APLICA|{grupo_esp}|-1", [])
        else:
            clave      = f"{row['zona_norm']}|{row['uso_norm']}|{row['estrato_num']}"
            candidatos = tarifas_dict.get(clave, [])
            if not candidatos and row["uso_norm"] != USO_RESIDENCIAL:
                candidatos = tarifas_dict.get(
                    f"NO APLICA|{row['uso_norm']}|{row['estrato_num']}", []
                )
            if not candidatos:
                candidatos = tarifas_dict.get(f"NO APLICA|{row['uso_norm']}|-1", [])

        if not candidatos:
            return 0

        for t in candidatos:
            ini, fin = t["Rango_Inicial_KWH"], t["Rango_Final_KWH"]
            if kwh >= ini and (fin == -1 or kwh <= fin):
                if t["Tipo_Tarifa"] == "2-%UVT":
                    valor_calculado = float(t["Tarifa"]) * UVT
                else:
                    valor_calculado = float(t["Tarifa"]) * valor_energia
                return math.floor(valor_calculado + 0.5)
        return 0

    total_filas = len(df_user)
    impuestos   = []
    for i, (_, row) in enumerate(df_user.iterrows()):
        impuestos.append(calcular_impuesto(row))
        if (i + 1) % 500 == 0 or (i + 1) == total_filas:
            pct = 45 + int(45 * (i + 1) / total_filas)
            emit(pct, f"Procesados {i + 1:,} / {total_filas:,} registros...")

    df_user["Impuesto_AP"] = impuestos

    columna_valor = "Valor" if "Valor" in df_user.columns else "Valor Tarifa/Consumo"
    df_user["Diferencia"] = df_user[columna_valor] - df_user["Impuesto_AP"]

    total_valor      = df_user[columna_valor].sum()
    total_impuesto   = df_user["Impuesto_AP"].sum()
    total_diferencia = df_user["Diferencia"].sum()
    total_unidades   = df_user["Unidades Cobradas"].sum()

    emit(92, "Guardando archivo Excel...")
    fecha_hora    = time.strftime("%Y%m%d_%H%M%S")
    nombre_salida = f"resultado_{MUNICIPIO}_{fecha_hora}.xlsx"
    ruta_salida   = SALIDAS_DIR / nombre_salida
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
