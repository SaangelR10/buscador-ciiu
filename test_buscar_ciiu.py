"""Pruebas: py -m unittest -v   (las de la clase EnLinea consultan datos.gov.co)"""

import ast
import sys
import unittest

import buscar_ciiu as b


class SinInternet(unittest.TestCase):
    @unittest.skipIf(sys.version_info < (3, 10), "requiere Python 3.10")
    def test_solo_libreria_estandar(self):
        with open(b.__file__, encoding="utf-8") as f:
            nodos = list(ast.walk(ast.parse(f.read())))
        modulos = {a.name for n in nodos if isinstance(n, ast.Import) for a in n.names}
        modulos |= {n.module for n in nodos if isinstance(n, ast.ImportFrom)}
        externas = {m.split(".")[0] for m in modulos} - sys.stdlib_module_names
        self.assertEqual(externas, set())

    def test_limpiar_nit(self):
        for texto in ("890.903.938-8", "8909039388", "890903938.0", "890903938:8"):
            self.assertEqual(b.limpiar_nit(texto), "890903938")
        self.assertEqual(b.limpiar_nit("52.000.000"), "52000000")
        self.assertEqual(b.limpiar_nit("1001093457"), "1001093457")  # cédula de 10 dígitos

    def test_digito_verificacion(self):
        self.assertEqual(b.digito_verificacion("890903938"), "8")
        self.assertEqual(b.digito_verificacion("800197268"), "4")

    def test_limpiar_ciiu(self):
        self.assertEqual(b.limpiar_ciiu("G4773 ** Comercio"), "4773")
        self.assertEqual(b.limpiar_ciiu("610"), "0610")
        self.assertEqual(b.limpiar_ciiu("9999"), "")

    def test_tabla_sfc(self):
        tabla = b.cargar_catalogo()
        for codigo in ("0010", "0020", "0081", "0082", "0090", "6412", "7112"):
            self.assertIn(codigo, tabla)
        self.assertNotIn("7110", tabla)   # eliminado en la actualización 2022

    def test_mismo_nombre(self):
        self.assertTrue(b.mismo_nombre("Juan Perez", "PEREZ JUAN"))
        self.assertFalse(b.mismo_nombre("Ecopetrol", "Bancolombia"))


class EnLinea(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.filas, cls.errores = b.resolver([
            ("890903938-8", "Bancolombia"), ("890903938", "Ecopetrol"),
            ("800197268", ""), ("123", "")])

    def test_fuentes_responden(self):
        self.assertEqual(self.errores, [])

    def test_empresa_directa(self):
        self.assertEqual(self.filas[0]["ciiu"], "6412")
        self.assertEqual(self.filas[0]["requiere_revision"], "NO")

    def test_nombre_distinto_va_a_revision(self):
        self.assertEqual(self.filas[1]["requiere_revision"], "SI")

    def test_nit_dian_no_devuelve_un_comerciante(self):
        self.assertIn("IMPUESTOS", self.filas[2]["razon_social"])
        self.assertEqual(self.filas[2]["ciiu"], "8412")

    def test_identificacion_invalida(self):
        self.assertEqual(self.filas[3]["ciiu"], "")


class TiposDeIdentificacion(unittest.TestCase):
    def test_limpieza_por_tipo(self):
        self.assertEqual(b.limpiar_documento("ab-12345", "PAS"), "AB12345")
        self.assertEqual(b.limpiar_documento("52.000.000", "CC"), "52000000")

    def test_reglas_sin_consulta(self):
        filas, _ = b.resolver([("1234", "Fideicomiso X", "FID"), ("", "", "Fideicomiso"),
                               ("", "Ana", "CC"), ("", "", "EXT")])
        self.assertEqual([f["ciiu"] for f in filas], ["6431", "6431", "", ""])
        self.assertEqual({f["requiere_revision"] for f in filas}, {"SI"})

    def test_documentos_de_persona(self):
        """Toma del RUES una persona por tipo (no se guardan cédulas en el repositorio)."""
        entradas, nombres = [], []
        for tipo, clases in b.CLASES_PERSONA.items():
            if tipo == "TI":
                continue
            f = b.consultar(b.RUES, select="numero_identificacion,razon_social", limit=1, where=(
                f"codigo_clase_identificacion='{clases[0]}' and estado_matricula='ACTIVA' and "
                "codigo_organizacion_juridica='01' and cod_ciiu_act_econ_pri='4711'"))[0]
            entradas.append((f["numero_identificacion"], "", tipo))
            nombres.append(f["razon_social"])
        filas, errores = b.resolver(entradas)
        self.assertEqual(errores, [])
        for fila, nombre in zip(filas, nombres):
            with self.subTest(tipo=fila["tipo"]):
                self.assertTrue(fila["ciiu"])
                self.assertTrue(b.mismo_nombre(fila["razon_social"], nombre))
        # El mismo número con otro tipo no debe devolver a esa persona
        cruzada = b.resolver([(entradas[1][0], "", "PAS")])[0][0]
        self.assertNotEqual(cruzada["razon_social"], nombres[1])

    def test_sociedad_extranjera(self):
        filas, errores = b.resolver([("X-99", "PAE Government Services Inc", "EXT"),
                                     ("", "Zzyqx Holdings Unlimited", "EXT")])
        self.assertEqual(errores, [])
        self.assertEqual((filas[0]["nit"], filas[0]["requiere_revision"]), ("900173773", "SI"))
        self.assertTrue(filas[0]["ciiu"])
        self.assertEqual(filas[1]["ciiu"], "")

    def test_patrimonio_autonomo_con_nit(self):
        fila = b.resolver([("830054539", "Patrimonio Autonomo Bancolombia", "NIT")])[0][0]
        self.assertEqual((fila["ciiu"], fila["requiere_revision"]), ("6431", "SI"))


if __name__ == "__main__":
    unittest.main()
