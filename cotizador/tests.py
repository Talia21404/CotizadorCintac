from decimal import Decimal
import io

from django.contrib.auth import get_user_model
from django.test import TestCase
from django.urls import reverse
from openpyxl import Workbook

from .models import Carga, Cotizacion, Tarifa
from .services import (
    ErrorDeCalculo,
    PlanillaError,
    calcular_cotizacion,
    cotizar_por_contenedores,
    cotizar_por_peso,
    impuestos,
    leer_planilla,
    validar_fila,
)

User = get_user_model()


class MotorCalculoTests(TestCase):
    def setUp(self):
        self.carga = Carga.objects.create(archivo="tarifas_test.xlsx", vigente=True)
        self.tarifa = Tarifa.objects.create(
            carga=self.carga,
            origen="Shanghai",
            pais="China",
            destino="Valparaíso",
            tipo="Directo",
            t20min=Decimal("1650.00"),
            t20max=Decimal("2850.00"),
            t40min=Decimal("2400.00"),
            t40max=Decimal("4100.00"),
            tmin=32,
            tmax=38,
            fuente="Prueba",
            manual=False,
        )

    def test_cotizar_por_peso_genera_escenarios_ordenados(self):
        escenarios = cotizar_por_peso(Decimal("48000"), self.tarifa)
        self.assertGreater(len(escenarios), 0)
        for esc in escenarios:
            self.assertGreaterEqual(esc["capacidad"], 48000)
            self.assertLessEqual(esc["min"], esc["max"])

    def test_cotizar_por_peso_invalido(self):
        with self.assertRaises(ErrorDeCalculo):
            cotizar_por_peso(Decimal("0"), self.tarifa)

    def test_cotizar_por_contenedores(self):
        esc = cotizar_por_contenedores("20", 2, self.tarifa)
        self.assertEqual(len(esc), 1)
        self.assertEqual(esc[0]["c20"], 2)
        self.assertEqual(esc[0]["c40"], 0)
        self.assertEqual(esc[0]["min"], Decimal("3300.00"))
        self.assertEqual(esc[0]["max"], Decimal("5700.00"))

    def test_impuestos_con_y_sin_tlc(self):
        sin_tlc = impuestos(Decimal("2000"), Decimal("10000"), tlc=False)
        self.assertEqual(sin_tlc["cif"], Decimal("12000"))
        self.assertEqual(sin_tlc["arancel"], Decimal("720.00"))
        self.assertEqual(sin_tlc["iva"], Decimal("2416.80"))

        con_tlc = impuestos(Decimal("2000"), Decimal("10000"), tlc=True)
        self.assertEqual(con_tlc["arancel"], Decimal("0"))
        self.assertEqual(con_tlc["iva"], Decimal("2280.00"))

    def test_calcular_cotizacion_con_datos_validos(self):
        res, err = calcular_cotizacion(
            self.carga,
            {
                "origen": "Shanghai",
                "destino": "Valparaíso",
                "modo": "peso",
                "peso": "25000",
                "tc": "950,00",
                "valor_merc": "10000",
                "tlc": "1",
            },
        )
        self.assertEqual(err, {})
        self.assertIsNotNone(res)
        self.assertIn("mejor", res)


class PlanillasYPermisosTests(TestCase):
    def setUp(self):
        self.admin = User.objects.create_superuser("admin_test", "admin@test.cl", "ClaveSegura#123")
        self.usuario = User.objects.create_user("op_test", "op@test.cl", "ClaveSegura#123")

    def _crear_xlsx_en_memoria(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "Tarifas"
        ws.append([
            "Clave", "Puerto origen", "País origen", "Puerto destino", "Tipo de ruta",
            "Tarifa 20' mín", "Tarifa 20' máx", "Tarifa 40' mín", "Tarifa 40' máx",
            "Tránsito mín", "Tránsito máx", "Fuente",
        ])
        ws.append([
            "Shanghai|Valparaíso", "Shanghai", "China", "Valparaíso", "Directo",
            1600, 2500, 2400, 3900, 30, 36, "Base",
        ])
        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        return buf

    def test_leer_y_validar_fila_excel(self):
        filas = leer_planilla(self._crear_xlsx_en_memoria())
        self.assertEqual(len(filas), 1)
        limpia, errores = validar_fila(filas[0])
        self.assertEqual(errores, {})
        self.assertEqual(limpia["origen"], "Shanghai")

    def test_leer_planilla_sin_hoja_tarifas_lanza_error(self):
        wb = Workbook()
        wb.active.title = "Hoja1"
        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        with self.assertRaises(PlanillaError):
            leer_planilla(buf)

    def test_usuario_no_admin_no_puede_ver_planillas(self):
        self.client.force_login(self.usuario)
        resp = self.client.get(reverse("planillas"))
        self.assertEqual(resp.status_code, 403)

    def test_admin_puede_ver_planillas_e_historial_filtra_por_rol(self):
        carga = Carga.objects.create(archivo="c1.xlsx", subido_por=self.admin, vigente=True)
        Cotizacion.objects.create(
            numero=1,
            usuario=self.admin,
            carga=carga,
            origen="Shanghai",
            destino="Valparaíso",
            modo="peso",
            resumen="20.000 kg",
            tc=Decimal("950.00"),
            total_min=Decimal("1650.00"),
            total_max=Decimal("2850.00"),
            detalle={"c20": 1, "c40": 0, "ref": ""},
        )
        Cotizacion.objects.create(
            numero=2,
            usuario=self.usuario,
            carga=carga,
            origen="Shanghai",
            destino="Valparaíso",
            modo="peso",
            resumen="20.000 kg",
            tc=Decimal("950.00"),
            total_min=Decimal("1650.00"),
            total_max=Decimal("2850.00"),
            detalle={"c20": 1, "c40": 0, "ref": ""},
        )

        self.client.force_login(self.usuario)
        resp_op = self.client.get(reverse("historial"))
        self.assertEqual(resp_op.status_code, 200)
        self.assertEqual(len(resp_op.context["filas"]), 1)

        self.client