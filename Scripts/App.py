import os
import sys
import subprocess
import platform
import json
import calcular_impuesto
from pathlib import Path
from typing import Optional

from PyQt5.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout,
    QComboBox, QPushButton, QLabel, QFrame, QProgressBar,
    QMessageBox, QDialog, QGridLayout, QTabWidget,
)
from PyQt5.QtCore import QThread, pyqtSignal, Qt
from PyQt5.QtGui import QPixmap


# ============================================================
# RUTAS BASE – PORTABLES
# ============================================================
# El script está en: proyecto_impuesto_app/Scripts/App.py
SCRIPT_DIR = Path(__file__).parent                     # Carpeta donde está App.py (Scripts)
PROJECT_ROOT = SCRIPT_DIR.parent                       # Raíz del proyecto (proyecto_impuesto_app)

# Carpetas de configuración/datos (dentro de la raíz del proyecto)
DIR_CONFIGS = PROJECT_ROOT / "Configs" / "Configuraciones"
DIR_TARIFAS = PROJECT_ROOT / "Datos" / "tarifas"
DIR_ESP     = PROJECT_ROOT / "Datos" / "Usuarios especiales"
DIR_USERS   = PROJECT_ROOT / "Datos" / "usuarios"

# Carpeta del logo (dentro de la carpeta del script)
DIR_LOGO = SCRIPT_DIR / "assets"

if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from ui.tab_cartera import TabCartera


# ============================================================
# HILO DE CALCULO
# ============================================================
class WorkerThread(QThread):
    progress = pyqtSignal(int, str)
    finished = pyqtSignal(dict, str)
    error    = pyqtSignal(str)

    def __init__(self, rutas):
        super().__init__()
        self.rutas = rutas

    def run(self):
        try:
            resumen, _, ruta_salida = calcular_impuesto.ejecutar_calculo_con_detalle(
                *self.rutas,
                progress_callback=lambda p, m: self.progress.emit(p, m),
            )
            self.finished.emit(resumen, ruta_salida)
        except Exception as e:
            self.error.emit(str(e))


# ============================================================
# WIDGET: selector de archivo con filtro (sin opción "Ninguno")
# ============================================================
class FileSelector(QFrame):
    def __init__(self, label: str, directorio: Path, extensions=None, parent=None):
        super().__init__(parent)
        self.setObjectName("FileSelector")
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(4)

        lbl = QLabel(label)
        lbl.setObjectName("SelectorLabel")
        layout.addWidget(lbl)

        self.combo = QComboBox()
        self.combo.setObjectName("FileCombo")
        self.directorio = directorio
        self.extensions = extensions if extensions is not None else [".xlsx", ".xls", ".json"]

        self._cargar_archivos()
        layout.addWidget(self.combo)

    def _cargar_archivos(self):
        self.combo.clear()
        try:
            archivos = [
                f for f in sorted(self.directorio.iterdir())
                if f.suffix.lower() in self.extensions
            ]
            for f in archivos:
                self.combo.addItem(f.name)
        except FileNotFoundError:
            self.combo.addItem(f"Carpeta no encontrada: {self.directorio}")

    def ruta_seleccionada(self) -> Optional[Path]:
        # Si no hay archivos seleccionables (combo vacío), retorna None
        if self.combo.count() == 0:
            return None
        return self.directorio / self.combo.currentText()


# ============================================================
# DIALOGO DE RESUMEN
# ============================================================
class ResumenDialog(QDialog):
    def __init__(self, resumen: dict, ruta_salida: str, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Resumen del Calculo")
        self.setWindowFlags(Qt.Dialog | Qt.WindowTitleHint | Qt.WindowCloseButtonHint)
        self.setFixedSize(520, 460)
        self.setObjectName("ResumenDialog")
        self.ruta_salida = ruta_salida
        self._setup(resumen)
        self._apply_styles()

    def _setup(self, r: dict):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(28, 24, 28, 20)
        layout.setSpacing(14)

        titulo = QLabel(f"Calculo completado  -  {r['municipio']}")
        titulo.setObjectName("ResTitle")
        layout.addWidget(titulo)

        sep = QFrame()
        sep.setFrameShape(QFrame.HLine)
        sep.setObjectName("ResSep")
        layout.addWidget(sep)

        grid_frame = QFrame()
        grid_frame.setObjectName("ResGrid")
        grid_layout = QGridLayout(grid_frame)
        grid_layout.setContentsMargins(16, 12, 16, 12)
        grid_layout.setVerticalSpacing(0)
        grid_layout.setHorizontalSpacing(16)

        filas = [
            ("Usuarios ordinarios facturados",  f"{r['ordinarios']:,}"),
            ("Usuarios especiales facturados",  f"{r['especiales']:,}"),
            ("Usuarios facturados en cero",     f"{r['sin_tarifa']:,}"),
            ("Total unidades cobradas (kWh)",   f"{r['total_unidades']:,.0f}"),
            ("Total valor facturado",           f"$ {r['total_valor']:,.2f}"),
            ("Total Impuesto AP calculado",     f"$ {r['total_impuesto']:,.2f}"),
            ("Total diferencia",                f"$ {r['total_diferencia']:,.2f}"),
        ]

        for idx, (etiqueta, valor) in enumerate(filas):
            row_frame = QFrame()
            row_frame.setObjectName("ResRowPar" if idx % 2 == 0 else "ResRowImpar")
            row_inner = QHBoxLayout(row_frame)
            row_inner.setContentsMargins(10, 7, 10, 7)

            lbl_key = QLabel(etiqueta)
            lbl_key.setObjectName("ResKey")
            lbl_val = QLabel(valor)
            lbl_val.setObjectName("ResVal")
            lbl_val.setAlignment(Qt.AlignRight | Qt.AlignVCenter)

            row_inner.addWidget(lbl_key)
            row_inner.addStretch()
            row_inner.addWidget(lbl_val)

            grid_layout.addWidget(row_frame, idx, 0)

        layout.addWidget(grid_frame)

        lbl_ruta = QLabel(f"Guardado en:\n{self.ruta_salida}")
        lbl_ruta.setObjectName("ResPath")
        lbl_ruta.setWordWrap(True)
        layout.addWidget(lbl_ruta)

        layout.addStretch()

        btn_row = QHBoxLayout()
        btn_row.setSpacing(10)

        self.btn_abrir = QPushButton("Abrir archivo Excel")
        self.btn_abrir.setObjectName("BtnAbrir")
        self.btn_abrir.setFixedHeight(38)
        self.btn_abrir.setCursor(Qt.PointingHandCursor)
        self.btn_abrir.clicked.connect(self._abrir_archivo)

        self.btn_cerrar = QPushButton("Cerrar")
        self.btn_cerrar.setObjectName("BtnCerrar")
        self.btn_cerrar.setFixedHeight(38)
        self.btn_cerrar.setCursor(Qt.PointingHandCursor)
        self.btn_cerrar.clicked.connect(self.accept)

        btn_row.addWidget(self.btn_abrir)
        btn_row.addWidget(self.btn_cerrar)
        layout.addLayout(btn_row)

    def _abrir_archivo(self):
        try:
            if platform.system() == "Windows":
                os.startfile(self.ruta_salida)
            elif platform.system() == "Darwin":
                subprocess.call(["open", self.ruta_salida])
            else:
                subprocess.call(["xdg-open", self.ruta_salida])
        except Exception as e:
            QMessageBox.warning(self, "No se pudo abrir el archivo", str(e))

    def _apply_styles(self):
        self.setStyleSheet("""
            QDialog#ResumenDialog {
                background-color: #F7FAFC;
                font-family: 'Segoe UI', sans-serif;
            }
            QLabel#ResTitle {
                font-size: 16px;
                font-weight: 700;
                color: #1A365D;
            }
            QFrame#ResSep {
                background-color: #CBD5E0;
                max-height: 1px;
                margin: 2px 0;
            }
            QFrame#ResGrid {
                background-color: #FFFFFF;
                border: 1px solid #E2E8F0;
                border-radius: 8px;
            }
            QFrame#ResRowPar {
                background-color: #F7FAFC;
                border-radius: 4px;
            }
            QFrame#ResRowImpar {
                background-color: #FFFFFF;
                border-radius: 4px;
            }
            QLabel#ResKey {
                font-size: 12px;
                color: #4A5568;
            }
            QLabel#ResVal {
                font-size: 12px;
                font-weight: 700;
                color: #1A365D;
            }
            QLabel#ResPath {
                font-size: 10px;
                color: #718096;
                background: #EDF2F7;
                border-radius: 4px;
                padding: 6px 10px;
            }
            QPushButton#BtnAbrir {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                    stop:0 #276749, stop:1 #38A169);
                color: #FFFFFF;
                font-size: 12px;
                font-weight: 600;
                border: none;
                border-radius: 6px;
                padding: 0 18px;
            }
            QPushButton#BtnAbrir:hover {
                background: #276749;
            }
            QPushButton#BtnCerrar {
                background: #E2E8F0;
                color: #4A5568;
                font-size: 12px;
                font-weight: 600;
                border: none;
                border-radius: 6px;
                padding: 0 18px;
            }
            QPushButton#BtnCerrar:hover {
                background: #CBD5E0;
            }
        """)


# ============================================================
# VENTANA PRINCIPAL
# ============================================================
class VentanaPrincipal(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Impuesto AP - Calculadora de Facturacion")
        self.setMinimumSize(680, 540)
        self.setObjectName("MainWindow")
        self._worker = None
        self._setup_ui()
        self._apply_stylesheet()

    def _cargar_logo(self):
        """Carga el logo desde la carpeta 'assets' ubicada junto al script."""
        ruta_logo = DIR_LOGO / "logo.png"
        if not ruta_logo.exists():
            # Si no existe, intentar en la carpeta de trabajo actual (por si acaso)
            ruta_logo = Path.cwd() / "assets" / "logo.png"
            if not ruta_logo.exists():
                return None
        pixmap = QPixmap(str(ruta_logo))
        if pixmap.isNull():
            return None
        altura_deseada = 50
        pixmap = pixmap.scaledToHeight(altura_deseada, Qt.SmoothTransformation)
        label = QLabel()
        label.setPixmap(pixmap)
        label.setFixedSize(pixmap.size())
        return label

    def _setup_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        header = QFrame()
        header.setObjectName("Header")
        header.setFixedHeight(80)
        h_layout = QHBoxLayout(header)
        h_layout.setContentsMargins(28, 0, 28, 0)

        # ----- LOGO (se añade a la izquierda del título) -----
        logo_label = self._cargar_logo()
        if logo_label:
            h_layout.addWidget(logo_label)
            h_layout.addSpacing(8)   # separación entre logo y título

        title = QLabel("Impuesto AP")
        title.setObjectName("Title")
        subtitle = QLabel("Calculadora de Facturacion Municipal")
        subtitle.setObjectName("Subtitle")
        h_layout.addWidget(title)
        h_layout.addSpacing(14)
        h_layout.addWidget(subtitle)
        h_layout.addStretch()
        root.addWidget(header)

        sep = QFrame()
        sep.setFrameShape(QFrame.HLine)
        sep.setObjectName("Separator")
        root.addWidget(sep)

        content = QFrame()
        content.setObjectName("Content")
        c_layout = QVBoxLayout(content)
        c_layout.setContentsMargins(32, 24, 32, 24)
        c_layout.setSpacing(14)

        # Selectores con filtros de extensión (ninguno permite "Ninguno")
        self.sel_config     = FileSelector("Municipio Seleccionado", DIR_CONFIGS, extensions=[".json"])
        self.sel_tarifas    = FileSelector("Tarifas Vigentes", DIR_TARIFAS, extensions=[".xlsx"])
        self.sel_especiales = FileSelector("Contribuyentes Especiales", DIR_ESP, extensions=[".xlsx"])
        self.sel_usuarios   = FileSelector("Base de datos de usuarios", DIR_USERS, extensions=[".xlsx"])

        for sel in [self.sel_config, self.sel_tarifas, self.sel_especiales, self.sel_usuarios]:
            c_layout.addWidget(sel)

        c_layout.addSpacing(10)

        self.lbl_estado = QLabel("Listo para procesar")
        self.lbl_estado.setObjectName("StatusLabel")
        self.lbl_estado.setAlignment(Qt.AlignCenter)
        c_layout.addWidget(self.lbl_estado)

        self.progress_bar = QProgressBar()
        self.progress_bar.setObjectName("ProgressBar")
        self.progress_bar.setValue(0)
        self.progress_bar.setFixedHeight(10)
        self.progress_bar.setTextVisible(False)
        c_layout.addWidget(self.progress_bar)

        c_layout.addSpacing(6)

        self.btn_calcular = QPushButton("Calcular Impuesto")
        self.btn_calcular.setObjectName("BtnCalcular")
        self.btn_calcular.setFixedHeight(48)
        self.btn_calcular.setCursor(Qt.PointingHandCursor)
        self.btn_calcular.clicked.connect(self._iniciar_calculo)
        c_layout.addWidget(self.btn_calcular)

        tabs = QTabWidget()
        tabs.setObjectName("MainTabs")
        tabs.addTab(content, "Impuesto AP")
        tabs.addTab(TabCartera(), "Cartera")
        root.addWidget(tabs)

        footer = QFrame()
        footer.setObjectName("Footer")
        f_layout = QHBoxLayout(footer)
        f_layout.setContentsMargins(28, 6, 28, 6)
        lbl_footer = QLabel("Proyecto Impuesto AP")
        lbl_footer.setObjectName("FooterLabel")
        f_layout.addWidget(lbl_footer)
        f_layout.addStretch()
        root.addWidget(footer)

    def _iniciar_calculo(self):
        # Obtener ruta de configuración
        ruta_config = self.sel_config.ruta_seleccionada()
        if not ruta_config or not ruta_config.exists():
            QMessageBox.critical(self, "Archivo no encontrado", f"Falta el archivo de configuración:\n{ruta_config}")
            return

        # Ahora todos los municipios tienen especiales, así que se requiere el archivo
        ruta_especiales = self.sel_especiales.ruta_seleccionada()
        if not ruta_especiales or not ruta_especiales.exists():
            QMessageBox.critical(
                self,
                "Archivo requerido",
                "Debe seleccionar un archivo válido en 'Contribuyentes Especiales'."
            )
            return

        # Validar archivos obligatorios
        ruta_tarifas = self.sel_tarifas.ruta_seleccionada()
        ruta_usuarios = self.sel_usuarios.ruta_seleccionada()

        if not ruta_tarifas or not ruta_tarifas.exists():
            QMessageBox.critical(self, "Archivo no encontrado", f"Falta el archivo de tarifas:\n{ruta_tarifas}")
            return
        if not ruta_usuarios or not ruta_usuarios.exists():
            QMessageBox.critical(self, "Archivo no encontrado", f"Falta la base de usuarios:\n{ruta_usuarios}")
            return

        # Preparar rutas para el worker
        rutas = [ruta_config, ruta_tarifas, ruta_especiales, ruta_usuarios]

        self.btn_calcular.setEnabled(False)
        self.btn_calcular.setText("Procesando...")
        self.progress_bar.setValue(0)
        self.lbl_estado.setText("Iniciando cálculo...")

        self._worker = WorkerThread(rutas)
        self._worker.progress.connect(self._on_progress)
        self._worker.finished.connect(self._on_finished)
        self._worker.error.connect(self._on_error)
        self._worker.start()

    def _on_progress(self, pct: int, msg: str):
        self.progress_bar.setValue(pct)
        self.lbl_estado.setText(msg)

    def _on_finished(self, resumen: dict, ruta_salida: str):
        self.progress_bar.setValue(100)
        self.lbl_estado.setText("Proceso completado con éxito")
        self.btn_calcular.setEnabled(True)
        self.btn_calcular.setText("Calcular Impuesto")

        dialogo = ResumenDialog(resumen, ruta_salida, self)
        dialogo.exec_()

    def _on_error(self, mensaje: str):
        self.progress_bar.setValue(0)
        self.lbl_estado.setText("Error en el proceso")
        self.btn_calcular.setEnabled(True)
        self.btn_calcular.setText("Calcular Impuesto")
        QMessageBox.critical(self, "Error en el cálculo", f"Ocurrió un error:\n\n{mensaje}")

    def _apply_stylesheet(self):
        self.setStyleSheet("""
            QWidget#MainWindow {
                background-color: #F0F4F8;
            }
            QFrame#Header {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                    stop:0 #1A2F4B, stop:1 #2C5282);
            }
            QLabel#Title {
                font-family: 'Segoe UI', sans-serif;
                font-size: 22px;
                font-weight: 700;
                color: #FFFFFF;
                letter-spacing: 1px;
            }
            QLabel#Subtitle {
                font-family: 'Segoe UI', sans-serif;
                font-size: 11px;
                color: #90B4D4;
                padding-top: 6px;
            }
            QFrame#Separator {
                background-color: #2C5282;
                max-height: 2px;
            }
            QFrame#Content {
                background-color: #F0F4F8;
            }
            QLabel#SelectorLabel {
                font-family: 'Segoe UI', sans-serif;
                font-size: 11px;
                font-weight: 600;
                color: #2D3748;
                letter-spacing: 0.5px;
            }
            QComboBox#FileCombo {
                background-color: #FFFFFF;
                border: 1.5px solid #CBD5E0;
                border-radius: 6px;
                padding: 7px 12px;
                font-family: 'Segoe UI', sans-serif;
                font-size: 12px;
                color: #2D3748;
                min-height: 32px;
            }
            QComboBox#FileCombo:hover {
                border-color: #4299E1;
            }
            QComboBox#FileCombo:focus {
                border-color: #2B6CB0;
                outline: none;
            }
            QComboBox#FileCombo::drop-down {
                border: none;
                width: 28px;
            }
            QComboBox#FileCombo::down-arrow {
                image: none;
                border-left: 4px solid transparent;
                border-right: 4px solid transparent;
                border-top: 6px solid #718096;
                margin-right: 8px;
            }
            QComboBox QAbstractItemView {
                background-color: #FFFFFF;
                border: 1px solid #CBD5E0;
                border-radius: 4px;
                selection-background-color: #EBF8FF;
                selection-color: #2B6CB0;
                font-size: 12px;
            }
            QLabel#StatusLabel {
                font-family: 'Segoe UI', sans-serif;
                font-size: 11px;
                color: #718096;
                padding: 2px 0;
            }
            QProgressBar#ProgressBar {
                background-color: #E2E8F0;
                border-radius: 5px;
                border: none;
            }
            QProgressBar#ProgressBar::chunk {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                    stop:0 #3182CE, stop:1 #63B3ED);
                border-radius: 5px;
            }
            QPushButton#BtnCalcular {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                    stop:0 #2B6CB0, stop:1 #3182CE);
                color: #FFFFFF;
                font-family: 'Segoe UI', sans-serif;
                font-size: 14px;
                font-weight: 600;
                border: none;
                border-radius: 8px;
                letter-spacing: 0.5px;
            }
            QPushButton#BtnCalcular:hover {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                    stop:0 #2C5282, stop:1 #2B6CB0);
            }
            QPushButton#BtnCalcular:pressed {
                background: #2A4365;
            }
            QPushButton#BtnCalcular:disabled {
                background: #A0AEC0;
                color: #EDF2F7;
            }
            QFrame#Footer {
                background-color: #E2E8F0;
                max-height: 32px;
            }
            QLabel#FooterLabel {
                font-family: 'Segoe UI', sans-serif;
                font-size: 10px;
                color: #718096;
            }
        """)


if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    ventana = VentanaPrincipal()
    ventana.show()
    sys.exit(app.exec_())