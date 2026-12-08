import sys
import os
import shutil
import uuid
import time
import pandas as pd
from pathlib import Path
from PyQt5.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout, QComboBox, QLabel, 
    QFrame, QPushButton, QDialog, QGridLayout, QMessageBox, 
    QScrollArea, QTableWidget, QTableWidgetItem, QHeaderView, 
    QGroupBox, QLineEdit, QFileDialog, QProgressBar, QListWidget,
    QProgressDialog, QApplication
)
from PyQt5.QtCore import Qt

from ui.widgets import FileSelector
from config import DIR_CARTERA, DIR_SALIDAS, BASE_DIR
from core.workers import WorkerCartera, WorkerExportar
from core.cartera import filtrar_usuario, resumen_usuario

class TabCartera(QWidget):
    def __init__(self):
        super().__init__()
        self.ruta_municipio_cartera = None
        self.df_cartera_consolidado = None
        self.df_cartera_master = None
        self.df_cartera_resultado = None
        self.codsus_buscado = None
        self._worker_cartera = None
        self.worker_export = None
        self._active_analysis_workers = set()
        self._active_export_workers = set()
        self._analysis_generation = 0
        self.progress_dialog = None
        self.meses_filtrados_cartera = None
        self._setup_ui()

    def _setup_ui(self):
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        content = QWidget()
        layout = QVBoxLayout(content)
        layout.setContentsMargins(24, 20, 24, 20)
        layout.setSpacing(14)

        # Sección Carga
        group_carga = QGroupBox("Seleccionar Municipio")
        v_carga = QVBoxLayout(group_carga)
        self.combo_municipio_cartera = QComboBox()
        self.combo_municipio_cartera.setObjectName("FileCombo")
        self.btn_refresh_cartera = QPushButton("Actualizar lista")
        self.btn_refresh_cartera.setObjectName("BtnRefresh")
        self.btn_refresh_cartera.setCursor(Qt.PointingHandCursor)
        self.lbl_municipio_cartera = QLabel("Municipio: --")
        
        v_carga.addWidget(self.combo_municipio_cartera)
        v_carga.addWidget(self.btn_refresh_cartera)
        v_carga.addWidget(self.lbl_municipio_cartera)
        layout.addWidget(group_carga)

        # Sección Filtros
        group_filtros = QGroupBox("Filtros de Análisis")
        h_filtros = QHBoxLayout(group_filtros)
        self.combo_granularidad_cartera = QComboBox()
        self.combo_granularidad_cartera.setObjectName("FileCombo")
        self.combo_granularidad_cartera.addItems(["mes", "trimestre", "semestre", "año", "total"])
        
        self.combo_modo_cartera = QComboBox()
        self.combo_modo_cartera.setObjectName("FileCombo")
        self.combo_modo_cartera.addItems(["periodo", "acumulada"])
        
        self.btn_seleccionar_meses_cartera = QPushButton("Filtrar Meses (Todos)")
        self.btn_seleccionar_meses_cartera.setObjectName("BtnRefresh")
        self.btn_seleccionar_meses_cartera.setCursor(Qt.PointingHandCursor)
        self.btn_seleccionar_meses_cartera.clicked.connect(self._abrir_filtro_meses)
        
        self.btn_quitar_filtro_cartera = QPushButton("Quitar Filtro")
        self.btn_quitar_filtro_cartera.setObjectName("BtnCerrar")
        self.btn_quitar_filtro_cartera.setCursor(Qt.PointingHandCursor)
        self.btn_quitar_filtro_cartera.setEnabled(False)
        self.btn_quitar_filtro_cartera.clicked.connect(self._quitar_filtro)
        
        self.btn_analizar_cartera = QPushButton("Analizar Cartera")
        self.btn_analizar_cartera.setObjectName("BtnCalcular")
        self.btn_analizar_cartera.setCursor(Qt.PointingHandCursor)
        
        h_filtros.addWidget(QLabel("Granularidad:"))
        h_filtros.addWidget(self.combo_granularidad_cartera)
        h_filtros.addWidget(QLabel("Modo:"))
        h_filtros.addWidget(self.combo_modo_cartera)
        h_filtros.addWidget(self.btn_seleccionar_meses_cartera)
        h_filtros.addWidget(self.btn_quitar_filtro_cartera)
        h_filtros.addWidget(self.btn_analizar_cartera)
        layout.addWidget(group_filtros)
        self.btn_analizar_cartera.clicked.connect(self._iniciar_analisis_cartera)

        self.progress_bar_cartera = QProgressBar()
        self.progress_bar_cartera.setObjectName("ProgressBar")
        self.progress_bar_cartera.setFixedHeight(10)
        self.progress_bar_cartera.setTextVisible(False)
        layout.addWidget(self.progress_bar_cartera)

        # Tarjetas
        group_tarjetas = QGroupBox("Resumen Financiero")
        h_tarjetas = QHBoxLayout(group_tarjetas)
        self.lbl_total_facturado_cartera = QLabel("$ 0")
        self.lbl_total_recaudado_cartera = QLabel("$ 0")
        self.lbl_cartera_total_cartera = QLabel("$ 0")
        for lbl in [self.lbl_total_facturado_cartera, self.lbl_total_recaudado_cartera, self.lbl_cartera_total_cartera]:
            lbl.setObjectName("CardLabel")
            lbl.setAlignment(Qt.AlignCenter)
            h_tarjetas.addWidget(lbl)
        layout.addWidget(group_tarjetas)

        # Tabla Pivote
        group_pivote = QGroupBox("Tabla Pivote de Cartera")
        v_pivote = QVBoxLayout(group_pivote)
        self.tabla_pivote_cartera = QTableWidget()
        self.tabla_pivote_cartera.setMinimumHeight(300)
        v_pivote.addWidget(self.tabla_pivote_cartera)
        layout.addWidget(group_pivote)

        # Buscador
        group_buscar = QGroupBox("Buscar Usuario por ID (Codsus)")
        h_buscar = QHBoxLayout(group_buscar)
        self.line_buscar_usuario_cartera = QLineEdit()
        self.line_buscar_usuario_cartera.setObjectName("FileCombo")
        self.line_buscar_usuario_cartera.setPlaceholderText("Ingrese el ID del usuario (Codsus)...")
        self.btn_buscar_usuario_cartera = QPushButton("Buscar")
        self.btn_buscar_usuario_cartera.setObjectName("BtnCerrar")
        self.btn_buscar_usuario_cartera.setCursor(Qt.PointingHandCursor)
        h_buscar.addWidget(self.line_buscar_usuario_cartera)
        h_buscar.addWidget(self.btn_buscar_usuario_cartera)
        layout.addWidget(group_buscar)
        self.btn_buscar_usuario_cartera.clicked.connect(self._buscar_usuario_cartera)

        # Exportar
        group_export = QGroupBox("Exportar")
        h_export = QHBoxLayout(group_export)
        self.btn_exportar_cartera = QPushButton("Exportar Cartera a Excel")
        self.btn_exportar_cartera.setObjectName("BtnAbrir")
        self.btn_exportar_cartera.setCursor(Qt.PointingHandCursor)
        self.btn_exportar_cartera.setEnabled(False)
        
        self.btn_exportar_historial_cartera = QPushButton("Exportar Historial de Usuario")
        self.btn_exportar_historial_cartera.setObjectName("BtnCerrar")
        self.btn_exportar_historial_cartera.setCursor(Qt.PointingHandCursor)
        self.btn_exportar_historial_cartera.setEnabled(False)
        
        h_export.addWidget(self.btn_exportar_cartera)
        h_export.addWidget(self.btn_exportar_historial_cartera)
        layout.addWidget(group_export)
        self.btn_exportar_cartera.clicked.connect(self._exportar_cartera_excel)
        self.btn_exportar_historial_cartera.clicked.connect(self._exportar_historial_usuario_cartera)

        layout.addStretch()
        scroll.setWidget(content)
        tab_layout = QVBoxLayout(self)
        tab_layout.setContentsMargins(0, 0, 0, 0)
        tab_layout.addWidget(scroll)

        # --- CARGAR MUNICIPIOS AL FINAL ---
        self._cargar_lista_municipios_cartera()
        self.combo_municipio_cartera.currentTextChanged.connect(self._on_municipio_cartera_cambiado)
        self.btn_refresh_cartera.clicked.connect(self._cargar_lista_municipios_cartera)

    def _cargar_lista_municipios_cartera(self):
        self.combo_municipio_cartera.clear()
        if DIR_CARTERA.exists():
            carpetas = [d.name for d in DIR_CARTERA.iterdir() if d.is_dir()]
            self.combo_municipio_cartera.addItems(sorted(carpetas))
            
            if self.combo_municipio_cartera.count() > 0:
                self._on_municipio_cartera_cambiado(self.combo_municipio_cartera.currentText())

    def _on_municipio_cartera_cambiado(self, nombre):
        self._analysis_generation += 1
        for worker in tuple(self._active_analysis_workers):
            if worker.isRunning():
                worker.requestInterruption()
        self._worker_cartera = None
        self.df_cartera_master = None
        self.df_cartera_consolidado = None
        self.df_cartera_resultado = None
        self.codsus_buscado = None
        self._quitar_filtro()
        
        self.lbl_total_facturado_cartera.setText("$ 0")
        self.lbl_total_recaudado_cartera.setText("$ 0")
        self.lbl_cartera_total_cartera.setText("$ 0")
        self.progress_bar_cartera.setValue(0)
        self.tabla_pivote_cartera.setRowCount(0)
        self.tabla_pivote_cartera.setColumnCount(0)
        self.line_buscar_usuario_cartera.clear()
        self.btn_exportar_historial_cartera.setEnabled(False)
        self._actualizar_estado_exportacion()

        if nombre:
            self.ruta_municipio_cartera = DIR_CARTERA / nombre
            self.lbl_municipio_cartera.setText(f"Municipio: {nombre}")
            self.btn_analizar_cartera.setEnabled(True)
        else:
            self.ruta_municipio_cartera = None
            self.lbl_municipio_cartera.setText("Municipio: --")
            self.btn_analizar_cartera.setEnabled(False)

    def _quitar_filtro(self):
        self.meses_filtrados_cartera = None
        if hasattr(self, 'btn_seleccionar_meses_cartera'):
            self.btn_seleccionar_meses_cartera.setText("Filtrar Meses (Todos)")
        if hasattr(self, 'btn_quitar_filtro_cartera'):
            self.btn_quitar_filtro_cartera.setEnabled(False)

    def _abrir_filtro_meses(self):
        if self.df_cartera_master is None:
            QMessageBox.warning(self, "Aviso", "Primero debes analizar la cartera.")
            return

        try:
            periodos = pd.to_datetime(self.df_cartera_master['Periodo'], errors='coerce').dropna()
            meses = sorted(periodos.dt.strftime('%Y-%m').unique().tolist())
        except Exception as e:
            QMessageBox.warning(self, "Error", f"No se pudieron leer los meses: {e}")
            return

        dialog = QDialog(self)
        dialog.setWindowTitle("Seleccionar Meses")
        dialog.resize(300, 400)
        layout = QVBoxLayout(dialog)
        list_widget = QListWidget()
        list_widget.setSelectionMode(QListWidget.MultiSelection)
        list_widget.addItems(meses)
        
        if self.meses_filtrados_cartera:
            for i in range(list_widget.count()):
                if list_widget.item(i).text() in self.meses_filtrados_cartera:
                    list_widget.item(i).setSelected(True)
                    
        layout.addWidget(list_widget)
        btn_ok = QPushButton("Aplicar Filtro")
        btn_ok.setObjectName("BtnCalcular")
        btn_ok.setCursor(Qt.PointingHandCursor)
        btn_ok.clicked.connect(dialog.accept)
        layout.addWidget(btn_ok)
        
        if dialog.exec_() == QDialog.Accepted:
            sel = [item.text() for item in list_widget.selectedItems()]
            if len(sel) == len(meses) or len(sel) == 0:
                self._quitar_filtro()
            else:
                self.meses_filtrados_cartera = sel
                self.btn_seleccionar_meses_cartera.setText(f"Filtrar Meses ({len(sel)})")
                self.btn_quitar_filtro_cartera.setEnabled(True)

    def _iniciar_analisis_cartera(self):
        if not self.ruta_municipio_cartera:
            QMessageBox.warning(self, "Error", "Seleccione un municipio.")
            return
        if self._worker_cartera is not None and self._worker_cartera.isRunning():
            return
        self.btn_analizar_cartera.setEnabled(False)
        self.progress_bar_cartera.setValue(0)
        
        self._worker_cartera = WorkerCartera(
            self.ruta_municipio_cartera, 
            self.combo_granularidad_cartera.currentText(), 
            self.combo_modo_cartera.currentText(), 
            self.meses_filtrados_cartera, 
            self.df_cartera_master 
        )
        worker = self._worker_cartera
        generation = self._analysis_generation
        self._active_analysis_workers.add(worker)
        worker.progress.connect(
            lambda p, m, generation=generation: self._on_progress_cartera(p, generation)
        )
        worker.completed.connect(
            lambda data, generation=generation: self._on_finished_cartera(data, generation)
        )
        worker.error.connect(
            lambda error, generation=generation: self._on_error_cartera(error, generation)
        )
        worker.finished.connect(
            lambda worker=worker: self._active_analysis_workers.discard(worker)
        )
        worker.start()

    def _on_progress_cartera(self, progress: int, generation: int):
        if generation == self._analysis_generation:
            self.progress_bar_cartera.setValue(progress)

    def _on_error_cartera(self, error: str, generation: int):
        if generation != self._analysis_generation:
            return
        self.btn_analizar_cartera.setEnabled(self.ruta_municipio_cartera is not None)
        QMessageBox.critical(self, "Error", error)

    def _on_finished_cartera(self, data: dict, generation: int):
        if generation != self._analysis_generation:
            return
        self.progress_bar_cartera.setValue(100)
        self.btn_analizar_cartera.setEnabled(True)
        
        self.df_cartera_master = data['df_consolidado_full']
        self.df_cartera_consolidado = data['df_consolidado']
        self.df_cartera_resultado = data['df_resultado']
        self._actualizar_estado_exportacion()
        
        resumen = data['resumen_totales']
        
        aviso = data.get('aviso_automatico')
        if aviso:
            QMessageBox.warning(self, "Aviso de Datos", aviso)

        self.lbl_total_facturado_cartera.setText(f"Facturado:\n${resumen['Total_Facturado']:,.0f}")
        self.lbl_total_recaudado_cartera.setText(f"Recaudado:\n${resumen['Total_Recaudado']:,.0f}")
        self.lbl_cartera_total_cartera.setText(f"Cartera:\n${resumen['Cartera_Total']:,.0f}")

        df = self.df_cartera_resultado.copy()
        self.tabla_pivote_cartera.setRowCount(0)
        self.tabla_pivote_cartera.setColumnCount(0)
        if not df.empty:
            df["Periodo"] = df["Periodo"].astype(str)
            pivot = df.pivot_table(index="Comercializador", columns="Periodo", values="Cartera", aggfunc="sum", fill_value=0)
            
            self.tabla_pivote_cartera.setRowCount(len(pivot.index))
            self.tabla_pivote_cartera.setColumnCount(len(pivot.columns) + 1)
            
            headers = ["Comercializador"] + [str(c) for c in pivot.columns]
            self.tabla_pivote_cartera.setHorizontalHeaderLabels(headers)
            self.tabla_pivote_cartera.setVerticalHeaderLabels(pivot.index)
            
            for r, com in enumerate(pivot.index):
                self.tabla_pivote_cartera.setItem(r, 0, QTableWidgetItem(str(com)))
                for c, per in enumerate(pivot.columns):
                    item = QTableWidgetItem(f"${pivot.loc[com, per]:,.0f}")
                    item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                    self.tabla_pivote_cartera.setItem(r, c+1, item)
            self.tabla_pivote_cartera.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeToContents)

    def _buscar_usuario_cartera(self):
        try:
            self.codsus_buscado = None
            self._actualizar_estado_exportacion()
            texto = self.line_buscar_usuario_cartera.text().strip()
            if not texto or self.df_cartera_consolidado is None:
                return
            df_res = filtrar_usuario(self.df_cartera_consolidado, codsus=texto)
            if df_res.empty:
                QMessageBox.warning(self, "Sin resultados", "No se encontró el usuario.")
                return
            self.codsus_buscado = df_res['Codsus'].iloc[0]
            self._actualizar_estado_exportacion()
            dialog = QDialog(self)
            dialog.setWindowTitle(f"Historial: {texto}")
            dialog.resize(600, 400)
            d_layout = QVBoxLayout(dialog)
            res = resumen_usuario(self.df_cartera_consolidado, self.codsus_buscado)
            d_layout.addWidget(QLabel(f"Nombre: {res.get('Nombre', 'N/A')}\nTotal Cartera: ${res.get('Cartera_Total', 0):,.0f}"))
            tabla = QTableWidget()
            df_show = df_res[['Periodo', 'Facturacion', 'Recaudo']].copy()
            df_show['Cartera'] = df_show['Facturacion'] - df_show['Recaudo']
            df_show['Periodo'] = pd.to_datetime(df_show['Periodo']).dt.strftime('%Y-%m')
            tabla.setRowCount(len(df_show))
            tabla.setColumnCount(4)
            tabla.setHorizontalHeaderLabels(["Periodo", "Facturación", "Recaudo", "Cartera"])
            for r in range(len(df_show)):
                for c, col in enumerate(df_show.columns):
                    val = df_show.iloc[r][col]
                    item = QTableWidgetItem(f"${val:,.0f}" if col != 'Periodo' else str(val))
                    if col != 'Periodo': item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                    tabla.setItem(r, c, item)
            d_layout.addWidget(tabla)
            dialog.exec_()
        except Exception as e:
            QMessageBox.critical(self, "Error", f"Ocurrió un error: {e}")

    # --- NUEVA LÓGICA DE EXPORTACIÓN ASÍNCRONA ---
    def _exportar_con_progreso(self, df_consolidado, df_resultado, ruta_destino, codsus=None):
        if any(worker.isRunning() for worker in self._active_export_workers):
            QMessageBox.warning(self, "Exportación en curso", "Espera a que termine la exportación actual.")
            return

        contexto = "TODOS"
        if not codsus:
            if self.meses_filtrados_cartera:
                contexto = ", ".join(self.meses_filtrados_cartera)
            else:
                anios = pd.to_datetime(df_consolidado['Periodo']).dt.year.unique().tolist()
                contexto = f"Años: {', '.join(map(str, anios))}" if anios else "TODOS"

        temp_path = BASE_DIR / f"temp_export_{uuid.uuid4().hex[:8]}.xlsx"
        
        self.progress_dialog = QProgressDialog("Generando archivo Excel...\nPor favor espere.", None, 0, 0, self)
        self.progress_dialog.setWindowTitle("Exportando")
        self.progress_dialog.setWindowModality(Qt.WindowModal)
        self.progress_dialog.setCancelButton(None)
        self.progress_dialog.setMinimumDuration(0)
        self.progress_dialog.show()

        self.worker_export = WorkerExportar(df_consolidado, df_resultado, temp_path, codsus, contexto)
        worker = self.worker_export
        self._active_export_workers.add(worker)
        
        def on_finished():
            try:
                if os.path.exists(ruta_destino): 
                    os.remove(ruta_destino)
                shutil.move(str(temp_path), str(ruta_destino))
                self.progress_dialog.close()
                QMessageBox.information(self, "Éxito", f"Archivo exportado a:\n{ruta_destino}")
            except Exception as e:
                self.progress_dialog.close()
                QMessageBox.critical(self, "Error", f"Error al mover el archivo: {e}")
            finally:
                if os.path.exists(temp_path): os.remove(temp_path)

        def on_error(msg):
            self.progress_dialog.close()
            QMessageBox.critical(self, "Error", f"Error al exportar: {msg}")
            if os.path.exists(temp_path): os.remove(temp_path)

        worker.exported.connect(on_finished)
        worker.error.connect(on_error)
        worker.finished.connect(lambda worker=worker: self._on_export_worker_finished(worker))
        self._actualizar_estado_exportacion()
        worker.start()

    def _on_export_worker_finished(self, worker):
        self._active_export_workers.discard(worker)
        if self.worker_export is worker:
            self.worker_export = None
        self._actualizar_estado_exportacion()

    def _actualizar_estado_exportacion(self):
        exportando = bool(self._active_export_workers)
        tiene_datos = self.df_cartera_consolidado is not None
        self.btn_exportar_cartera.setEnabled(tiene_datos and not exportando)
        self.btn_exportar_historial_cartera.setEnabled(
            tiene_datos and bool(self.codsus_buscado) and not exportando
        )

    def _exportar_cartera_excel(self):
        if self.df_cartera_consolidado is None: 
            QMessageBox.warning(self, "Sin datos", "Primero debes analizar la cartera.")
            return
        
        municipio = self.ruta_municipio_cartera.name if self.ruta_municipio_cartera else "General"
        carpeta_destino = DIR_SALIDAS / municipio
        carpeta_destino.mkdir(parents=True, exist_ok=True)
        
        fecha_hora = time.strftime("%Y%m%d_%H%M%S")
        nombre_sugerido = f"Reporte_Cartera_{municipio}_{fecha_hora}.xlsx"
        
        ruta, _ = QFileDialog.getSaveFileName(
            self, "Guardar Excel", str(carpeta_destino / nombre_sugerido), "Excel (*.xlsx)"
        )
        if ruta:
            if not ruta.lower().endswith(".xlsx"): ruta += ".xlsx"
            self._exportar_con_progreso(self.df_cartera_consolidado, self.df_cartera_resultado, Path(ruta))

    def _exportar_historial_usuario_cartera(self):
        if not self.codsus_buscado: return
        
        municipio = self.ruta_municipio_cartera.name if self.ruta_municipio_cartera else "General"
        carpeta_destino = DIR_SALIDAS / municipio
        carpeta_destino.mkdir(parents=True, exist_ok=True)
        
        fecha_hora = time.strftime("%Y%m%d_%H%M%S")
        nombre_sugerido = f"Historial_Usuario_{self.codsus_buscado}_{municipio}_{fecha_hora}.xlsx"
        
        ruta, _ = QFileDialog.getSaveFileName(
            self, "Guardar Excel", str(carpeta_destino / nombre_sugerido), "Excel (*.xlsx)"
        )
        if ruta:
            if not ruta.lower().endswith(".xlsx"): ruta += ".xlsx"
            self._exportar_con_progreso(self.df_cartera_consolidado, None, Path(ruta), codsus=self.codsus_buscado)