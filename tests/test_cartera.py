import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import pandas as pd

from core import cartera


class CarteraTests(unittest.TestCase):
    def test_limpia_formatos_monetarios_colombianos_y_us(self):
        formatos = {
            "1234": 1234.0,
            "1.234": 1234.0,
            "1.234.567": 1234567.0,
            "1.234,56": 1234.56,
            "1,234.56": 1234.56,
            "$ 1.234,56": 1234.56,
        }
        for texto, esperado in formatos.items():
            with self.subTest(texto=texto):
                self.assertEqual(cartera.limpiar_valor_monetario(texto), esperado)

    def test_rechaza_monedas_invalidas_sin_convertirlas_a_cero(self):
        for valor in ("", "abc", "1.23.456", "1,23,456", "12$3", None, float("nan")):
            with self.subTest(valor=valor):
                with self.assertRaises(ValueError):
                    cartera.limpiar_valor_monetario(valor)

    def test_consolida_ids_y_prioriza_identidad_real_de_facturacion_y_recaudo(self):
        facturacion = pd.DataFrame(
            [
                ("2024-01-01", 1234.0, "", "", 100),
                ("2024-02-01", "1234", "Ana Ruiz", "Calle 1", 50),
                ("2024-01-01", "SIN_ID", "No asociar", "Sin dirección", 7),
                ("2024-01-01", None, "No asociar", "Sin dirección", 8),
            ],
            columns=["Periodo", "Codsus", "Nombre", "Direccion", "Facturacion"],
        )
        recaudo = pd.DataFrame(
            [
                ("2024-01-01", "1234", "Nombre alternativo", "Dirección alternativa", 20),
                ("2024-01-01", "7.0", "Luis Pérez", "Carrera 2", 30),
                ("2024-01-01", "99", "", "", 10),
                ("2024-01-01", "SIN_ID", "No asociar", "Sin dirección", 9),
            ],
            columns=["Periodo", "Codsus", "Nombre", "Direccion", "Recaudo"],
        )

        resultado = cartera._consolidar_datos_separados(facturacion, recaudo)

        ana = resultado.loc[resultado["Codsus"] == "1234"]
        self.assertEqual(len(ana), 2)
        self.assertEqual(set(ana["Nombre"]), {"Ana Ruiz"})
        self.assertEqual(set(ana["Direccion"]), {"Calle 1"})

        luis = resultado.loc[resultado["Codsus"] == "7"]
        self.assertEqual(luis["Nombre"].tolist(), ["Luis Pérez"])
        self.assertEqual(
            resultado.loc[resultado["Codsus"] == "99", "Nombre"].tolist(),
            ["Solo Recaudo"],
        )

        sin_id = resultado.loc[resultado["Codsus"].isna()]
        self.assertEqual(len(sin_id), 2)
        self.assertTrue(sin_id["Nombre"].eq("").all())
        self.assertEqual(sin_id["Facturacion"].sum(), 15)
        self.assertEqual(sin_id["Recaudo"].sum(), 9)

    def test_periodos_adeudados_rellena_meses_y_se_detiene_con_saldo_no_positivo(self):
        periodos = ["2024-01", "2024-02", "2024-03", "2024-04"]
        saldo_pendiente = pd.DataFrame(
            [("2024-01", 100, 0), ("2024-03", 0, 0)],
            columns=["Periodo", "Fact", "Rec"],
        )
        deuda_pagada = pd.DataFrame(
            [("2024-01", 100, 0), ("2024-02", 0, 100)],
            columns=["Periodo", "Fact", "Rec"],
        )
        self.assertEqual(
            cartera._contar_periodos_adeudados(saldo_pendiente, periodos), 4
        )
        self.assertEqual(cartera._contar_periodos_adeudados(deuda_pagada, periodos), 0)

    def test_exporta_racha_acumulada_usando_todo_el_calendario(self):
        datos = pd.DataFrame(
            [
                ("2024-01", "1", "Usuario con saldo", "A", 100, 0),
                ("2024-01", "3", "Usuario pagado", "C", 100, 0),
                ("2024-02", "3", "Usuario pagado", "C", 0, 100),
                ("2024-04", "2", "Extiende calendario", "B", 0, 0),
                ("2024-01", pd.NA, "", "", 50, 0),
            ],
            columns=[
                "Periodo", "Codsus", "Nombre", "Direccion", "Facturacion", "Recaudo"
            ],
        )
        with tempfile.TemporaryDirectory() as directorio:
            ruta = Path(directorio) / "cartera.xlsx"
            cartera.exportar_reporte_cartera_usuarios(datos, ruta, "TODOS")
            usuarios = pd.read_excel(ruta, sheet_name="Reporte_Usuarios", header=2)
            consolidado = pd.read_excel(ruta, sheet_name="Consolidado")

        usuarios = usuarios.set_index(usuarios["COD CONTRIBUYENTE"].astype(str))
        self.assertEqual(usuarios.loc["1", "PERIODOS_ADEUDADOS"], 4)
        self.assertEqual(usuarios.loc["3", "PERIODOS_ADEUDADOS"], 0)
        enero = consolidado.loc[consolidado["Periodo"] == "2024-01"].iloc[0]
        self.assertEqual(enero["Facturación"], 250)
        self.assertEqual(consolidado["Periodo"].tolist(), [
            "2024-01", "2024-02", "2024-03", "2024-04"
        ])
        marzo = consolidado.loc[consolidado["Periodo"] == "2024-03"].iloc[0]
        self.assertEqual(marzo["Facturación"], 0)
        self.assertEqual(marzo["Recaudo"], 0)

    def test_cache_separado_invalida_por_archivos_y_configuracion(self):
        with tempfile.TemporaryDirectory() as directorio:
            raiz = Path(directorio)
            ruta_fact = raiz / "Muni" / "Comercializador" / "Facturacion" / "fact.xlsx"
            ruta_rec = raiz / "Muni" / "Comercializador" / "Recaudo" / "rec.xlsx"
            ruta_fact.parent.mkdir(parents=True)
            ruta_rec.parent.mkdir(parents=True)
            ruta_fact.write_bytes(b"fact")
            ruta_rec.write_bytes(b"rec")
            cache_dir = raiz / "cache"
            cache_dir.mkdir()
            config = {
                "columnas_fact": {
                    "periodo": "Periodo",
                    "codsus": "ID_CLIENTE",
                    "facturacion": "Factura",
                    "nombre": "Nombre",
                    "direccion": "Direccion",
                },
                "columnas_rec": {
                    "periodo": "Periodo",
                    "codsus": "ID_CLIENTE",
                    "recaudo": "Pago",
                    "nombre": "Nombre",
                    "direccion": "Direccion",
                },
            }

            def leer_archivo(ruta, requeridas, opcionales=None):
                if "Facturacion" in ruta.parts:
                    return pd.DataFrame(
                        {
                            "Periodo": ["2024-01"],
                            "ID_CLIENTE": [1.0],
                            "Factura": ["1.234,56"],
                            "Nombre": ["Ana"],
                            "Direccion": ["Calle 1"],
                        }
                    )
                return pd.DataFrame(
                    {
                        "Periodo": ["2024-01"],
                        "ID_CLIENTE": ["1"],
                        "Pago": ["1.000,00"],
                        "Nombre": [""],
                        "Direccion": [""],
                    }
                )

            with (
                patch.object(cartera, "DIR_CARTERA", raiz),
                patch.object(cartera, "CACHE_DIR", cache_dir),
                patch.object(cartera, "leer_hoja_correcta", side_effect=leer_archivo) as lector,
            ):
                primero = cartera.cargar_todos_separado("Muni", config)
                self.assertEqual(lector.call_count, 2)
                self.assertEqual(primero["Facturacion"].sum(), 1234.56)

                cartera.cargar_todos_separado("Muni", config)
                self.assertEqual(lector.call_count, 2)

                ruta_fact.write_bytes(b"fact-data-changed")
                cartera.cargar_todos_separado("Muni", config)
                self.assertEqual(lector.call_count, 4)

                config["columnas_fact"]["esquema"] = "actualizado"
                cartera.cargar_todos_separado("Muni", config)
                self.assertEqual(lector.call_count, 6)

    def test_lee_libro_con_columnas_seleccionadas(self):
        with tempfile.TemporaryDirectory() as directorio:
            ruta = Path(directorio) / "entrada.xlsx"
            pd.DataFrame(
                {"Periodo": ["2024-01"], "ID_CLIENTE": [10], "Extra": ["ignorar"]}
            ).to_excel(ruta, index=False)
            leido = cartera.leer_hoja_correcta(
                ruta, ["Periodo", "ID_CLIENTE"], ["Nombre"]
            )
        self.assertEqual(list(leido.columns), ["Periodo", "ID_CLIENTE"])
        self.assertEqual(leido.loc[0, "ID_CLIENTE"], 10)


if __name__ == "__main__":
    unittest.main()
