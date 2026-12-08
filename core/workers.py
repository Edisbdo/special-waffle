import logging
import pandas as pd
from PyQt5.QtCore import QThread, pyqtSignal
from core.calculadora import ejecutar_calculo_con_detalle
from core.cartera import (
    cargar_todos,
    calcular_cartera,
    cartera_por_usuario,
    exportar_excel,
    exportar_excel_detallado,
)

logger = logging.getLogger(__name__)

class WorkerThread(QThread):
    progress = pyqtSignal(int, str)
    finished = pyqtSignal(dict, str)
    error = pyqtSignal(str)

    def __init__(self, rutas, uvt_valor=None):
        super().__init__()
        self.rutas = rutas
        self.uvt_valor = uvt_valor

    def run(self):
        try:
            resumen, _, ruta_salida = ejecutar_calculo_con_detalle(
                *self.rutas,
                progress_callback=lambda p, m: self.progress.emit(p, m),
                uvt_override=self.uvt_valor
            )
            self.finished.emit(resumen, ruta_salida)
        except Exception as e:
            logger.error(f"Error en WorkerThread: {e}")
            self.error.emit(str(e))

class WorkerCartera(QThread):
    progress = pyqtSignal(int, str)
    completed = pyqtSignal(dict)
    error = pyqtSignal(str)

    def __init__(self, ruta_municipio, granularidad, modo, meses_filtrados=None, df_pre_cargado=None):
        super().__init__()
        self.ruta_municipio = ruta_municipio
        self.granularidad = granularidad
        self.modo = modo
        self.meses_filtrados = meses_filtrados
        self.df_pre_cargado = df_pre_cargado

    def run(self):
        try:
            if self.isInterruptionRequested():
                return
            municipio = self.ruta_municipio.name
            
            if self.df_pre_cargado is not None:
                df_consolidado = self.df_pre_cargado.copy()
                self.progress.emit(30, "Usando datos en memoria...")
            else:
                self.progress.emit(10, "Cargando datos del municipio desde Excel...")
                df_consolidado = cargar_todos(municipio)

            if self.isInterruptionRequested():
                return
            if df_consolidado is None or df_consolidado.empty:
                raise ValueError("No se encontraron archivos de facturación para este municipio.")

            # GUARDAMOS UNA COPIA INTACTA ANTES DE FILTRAR
            df_consolidado_full = df_consolidado.copy()

            aviso_automatico = None
            if "Periodo" in df_consolidado.columns:
                df_consolidado['Periodo_Str'] = pd.to_datetime(df_consolidado['Periodo']).dt.strftime('%Y-%m')
                periodos_detectados = sorted(df_consolidado['Periodo_Str'].unique().tolist())
                
                if not self.meses_filtrados:
                    anios = set([p.split('-')[0] for p in periodos_detectados])
                    if len(anios) > 1 or len(periodos_detectados) > 12:
                        aviso_automatico = "Se han detectado datos de múltiples periodos o años en los archivos.\n\nEsto suele ocurrir porque se incluyen saldos o cuotas de meses anteriores. Puedes usar el botón 'Filtrar Meses' si deseas excluirlos del análisis."
            else:
                periodos_detectados = []

            # APLICAMOS FILTROS (si existen)
            if self.meses_filtrados:
                df_consolidado = df_consolidado[df_consolidado['Periodo_Str'].isin(self.meses_filtrados)]
                if df_consolidado.empty:
                    raise ValueError("No hay datos para los meses seleccionados.")

            if self.isInterruptionRequested():
                return
            self.progress.emit(60, "Calculando cartera agregada...")
            df_resultado = calcular_cartera(df_consolidado, self.granularidad, self.modo)

            if self.isInterruptionRequested():
                return
            self.progress.emit(80, "Calculando vista por usuario...")
            df_usuario = cartera_por_usuario(df_consolidado, self.granularidad, self.modo)

            if self.isInterruptionRequested():
                return
            total_facturado = df_consolidado['Facturacion'].sum()
            total_recaudado = df_consolidado['Recaudo'].sum()
            cartera_total = total_facturado - total_recaudado

            resumen_totales = {
                'Total_Facturado': total_facturado,
                'Total_Recaudado': total_recaudado,
                'Cartera_Total': cartera_total
            }

            self.progress.emit(100, "Completado")
            self.completed.emit({
                'df_consolidado': df_consolidado,           # Filtrado (para mostrar)
                'df_consolidado_full': df_consolidado_full, # Completo (para guardar en memoria)
                'df_resultado': df_resultado,
                'df_usuario': df_usuario,
                'resumen_totales': resumen_totales,
                'municipio': municipio,
                'periodos_detectados': periodos_detectados,
                'aviso_automatico': aviso_automatico
            })

        except Exception as e:
            logger.error(f"Error en WorkerCartera: {e}")
            self.error.emit(str(e))


class WorkerExportar(QThread):
    exported = pyqtSignal()
    error = pyqtSignal(str)

    def __init__(self, df_consolidado, df_resultado, temp_path, codsus=None, contexto_periodo="TODOS"):
        super().__init__()
        self.df_consolidado = df_consolidado
        self.df_resultado = df_resultado
        self.temp_path = temp_path
        self.codsus = codsus
        self.contexto_periodo = contexto_periodo

    def run(self):
        try:
            if self.codsus:
                exportar_excel_detallado(
                    self.df_consolidado, self.temp_path, codsus=self.codsus
                )
            else:
                exportar_excel(
                    self.df_consolidado,
                    self.df_resultado,
                    self.temp_path,
                    contexto_periodo=self.contexto_periodo,
                )
            self.exported.emit()
        except Exception as error:
            logger.exception("Error al exportar la cartera")
            self.error.emit(str(error))