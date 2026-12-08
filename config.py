from pathlib import Path

# RAÍZ del proyecto (donde está este archivo)
BASE_DIR = Path(__file__).parent

# Carpetas de configuración/datos (todas relativas a BASE_DIR)
DIR_CONFIGS = BASE_DIR / "Configs" / "Configuraciones"
DIR_TARIFAS = BASE_DIR / "Datos" / "tarifas"
DIR_ESP     = BASE_DIR / "Datos" / "Usuarios especiales"
DIR_USERS   = BASE_DIR / "Datos" / "usuarios"
DIR_LOGO    = BASE_DIR / "Scripts" / "assets"   # Mantener donde está
DIR_SALIDAS = BASE_DIR / "Salidas"
DIR_PARAMETROS = BASE_DIR / "Configs" / "Parametros"
DIR_LOGS = BASE_DIR / "logs"
DIR_CARTERA = BASE_DIR / "Datos" / "cartera"

# Nombre de la app para QSettings (persistencia)
APP_NAME = "ImpuestoAP"
