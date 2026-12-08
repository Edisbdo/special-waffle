import os
import subprocess
import platform
import logging
from pathlib import Path
from typing import Optional

from PyQt5.QtWidgets import (
    QWidget, QLabel, QLineEdit, QPushButton, QFrame, QVBoxLayout, QDialog, QGridLayout, QHBoxLayout, QFrame,
    QComboBox, QMessageBox
)
from PyQt5.QtCore import Qt, QSettings

from config import (
    DIR_CONFIGS, DIR_TARIFAS, DIR_ESP, DIR_USERS, DIR_LOGO,
    APP_NAME, DIR_CARTERA, DIR_SALIDAS, BASE_DIR
)

logger = logging.getLogger(__name__)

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
            if self.directorio.exists():
                archivos = [
                    f for f in sorted(self.directorio.iterdir())
                    if f.suffix.lower() in self.extensions
                ]
                for f in archivos:
                    self.combo.addItem(f.name)
        except Exception as e:
            logger.error(f"Error cargando archivos de {self.directorio}: {e}")
            self.combo.addItem(f"Error al leer carpeta")

    def ruta_seleccionada(self) -> Optional[Path]:
        if self.combo.count() == 0 or self.combo.currentText() == "Error al leer carpeta":
            return None
        return self.directorio / self.combo.currentText()


class ResumenDialog(QDialog):
    def __init__(self, resumen: dict, ruta_salida: str, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Resumen del Cálculo")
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

        titulo = QLabel(f"Cálculo completado  -  {r['municipio']}")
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
            ("Usuarios ordinarios facturados", f"{r['ordinarios']:,}"),
            ("Usuarios especiales facturados", f"{r['especiales']:,}"),
            ("Usuarios facturados en cero", f"{r['sin_tarifa']:,}"),
            ("Total unidades cobradas (kWh)", f"{r['total_unidades']:,.0f}"),
            ("Total valor facturado", f"$ {r['total_valor']:,.2f}"),
            ("Total Impuesto AP calculado", f"$ {r['total_impuesto']:,.2f}"),
            ("Total diferencia", f"$ {r['total_diferencia']:,.2f}"),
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

        # LA CORRECCIÓN ESTÁ AQUÍ (usando self.ruta_salida)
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
            QDialog#ResumenDialog { background-color: #F7FAFC; font-family: 'Segoe UI', sans-serif; }
            QLabel#ResTitle { font-size: 16px; font-weight: 700; color: #1A365D; }
            QFrame#ResSep { background-color: #CBD5E0; max-height: 1px; margin: 2px 0; }
            QFrame#ResGrid { background-color: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 8px; }
            QFrame#ResRowPar { background-color: #F7FAFC; border-radius: 4px; }
            QFrame#ResRowImpar { background-color: #FFFFFF; border-radius: 4px; }
            QLabel#ResKey { font-size: 12px; color: #4A5568; }
            QLabel#ResVal { font-size: 12px; font-weight: 700; color: #1A365D; }
            QLabel#ResPath { font-size: 10px; color: #718096; background: #EDF2F7; border-radius: 4px; padding: 6px 10px; }
            QPushButton#BtnAbrir { background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #276749, stop:1 #38A169); color: #FFFFFF; font-size: 12px; font-weight: 600; border: none; border-radius: 6px; padding: 0 18px; }
            QPushButton#BtnAbrir:hover { background: #276749; }
            QPushButton#BtnCerrar { background: #E2E8F0; color: #4A5568; font-size: 12px; font-weight: 600; border: none; border-radius: 6px; padding: 0 18px; }
            QPushButton#BtnCerrar:hover { background: #CBD5E0; }
        """)