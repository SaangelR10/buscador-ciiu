"""Pruebas del modo Excel: py -m unittest -v"""

import contextlib
import csv
import io
import os
import re
import shutil
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from unittest import mock

import buscar_ciiu as b

NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
TEXTOS = ["SOLICITUD", "TIPO_IDENTIFICACION_CLIENTE", "CIIU", "Numero_Identificacion_Cliente",
          "Monto", "NIT", "890903938-8", "Cédula de ciudadanía", "Ñandú & Cía"]

# Fila 1: adorno. Fila 2: títulos. CIIU (columna C) está ANTES del número (columna D).
HOJA = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet {NS}><sheetViews><sheetView workbookViewId="0"><pane ySplit="2" state="frozen"/></sheetView></sheetViews>
<cols><col min="1" max="1" width="33" customWidth="1"/></cols><sheetData>
<row r="1" ht="40" customHeight="1"><c r="A1" s="1" t="s"><v>8</v></c></row>
<row r="2" spans="1:5"><c r="A2" s="1" t="s"><v>0</v></c><c r="B2" s="1" t="s"><v>1</v></c><c r="C2" s="1" t="s"><v>2</v></c><c r="D2" s="1" t="s"><v>3</v></c><c r="E2" s="1" t="s"><v>4</v></c></row>
<row r="3" spans="1:5"><c r="A3"><v>1</v></c><c r="B3"><v>3</v></c><c r="C3" s="2"/><c r="D3"><v>8.90903938E8</v></c><c r="E3" s="3"><v>1500.5</v></c></row>
<row r="4" spans="1:5"><c r="A4"><v>2</v></c><c r="B4" t="s"><v>5</v></c><c r="D4"><v>899999068</v></c><c r="E4" s="3"><v>20</v></c></row>
<row r="5" spans="1:5"><c r="A5"><v>3</v></c><c r="B5"><v>3</v></c><c r="C5" s="2" t="str"><f>""</f><v></v></c><c r="D5" t="s"><v>6</v></c><c r="E5" s="3"><v>30</v></c></row>
<row r="6" spans="1:5"><c r="A6"><v>4</v></c><c r="B6"><v>1</v></c>CIIU_LLENO<c r="D6"><v>123456789</v></c><c r="E6" s="3"><f>E3+E4</f><v>1520.5</v></c></row>
<row r="7" spans="1:5"><c r="A7"><v>5</v></c><c r="B7"><v>8</v></c><c r="C7" s="2"/><c r="D7"><v>55</v></c></row>
<row r="8" spans="1:5"><c r="A8"><v>6</v></c><c r="B8"><v>7</v></c><c r="C8" s="2"/><c r="D8"><v>777777</v></c></row>
<row r="9" spans="1:5"><c r="A9"><v>7</v></c><c r="B9" t="s"><v>7</v></c><c r="C9" s="2"/></row>
</sheetData><autoFilter ref="A2:E9"/><mergeCells count="1"><mergeCell ref="A1:E1"/></mergeCells></worksheet>'''


def crear_libro(ruta, lleno):
    partes = {
        "[Content_Types].xml": '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/calcChain.xml" ContentType="application/x-calc"/></Types>',
        "xl/workbook.xml": f'<workbook {NS} xmlns:r="{REL}"><sheets><sheet name="Portada" sheetId="1" r:id="rId1"/>'
            '<sheet name="Datos" sheetId="2" r:id="rId2"/></sheets><calcPr calcId="191029"/></workbook>',
        "xl/_rels/workbook.xml.rels": '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="t" Target="worksheets/sheet1.xml"/>'
            '<Relationship Id="rId2" Type="t" Target="/xl/worksheets/sheet2.xml"/>'
            '<Relationship Id="rId3" Type="t" Target="calcChain.xml"/></Relationships>',
        "xl/sharedStrings.xml": f"<sst {NS}>" + "".join(
            f"<si><t>{t.replace('&', '&amp;')}</t></si>" for t in TEXTOS) + "</sst>",
        "xl/worksheets/sheet1.xml": f'<worksheet {NS}><sheetData/></worksheet>',
        "xl/worksheets/sheet2.xml": HOJA.replace("CIIU_LLENO", lleno),
        "xl/styles.xml": f'<styleSheet {NS}/>',
        "xl/calcChain.xml": f'<calcChain {NS}><c r="C5" i="2"/><c r="E6"/></calcChain>',
        "xl/media/image1.png": "bytes de una imagen",
    }
    with zipfile.ZipFile(ruta, "w", zipfile.ZIP_DEFLATED) as z:
        for nombre, texto in partes.items():
            z.writestr(nombre, texto)


def leer(ruta):
    with zipfile.ZipFile(ruta) as z:
        return {n: z.read(n) for n in z.namelist()}


NUMERICO = '<c r="C6" s="2"><v>4711</v></c>'
TEXTO = '<c r="C6" s="2" t="inlineStr"><is><t>4711</t></is></c>'


def bytes_de(ruta):
    with open(ruta, "rb") as f:
        return f.read()


class ModoExcel(unittest.TestCase):
    def procesar(self, lleno=NUMERICO, simulado=None):
        carpeta = tempfile.TemporaryDirectory()
        self.addCleanup(carpeta.cleanup)
        origen = os.path.join(carpeta.name, "solicitudes.xlsx")
        crear_libro(origen, lleno)
        antes = bytes_de(origen)
        parche = mock.patch.object(b, "buscar_nits", simulado) if simulado else contextlib.nullcontext()
        with parche, contextlib.redirect_stdout(io.StringIO()):
            copia, reporte, conteo, errores = b.completar_excel(origen)
        self.assertEqual(bytes_de(origen), antes, "el original no debe cambiar")
        with open(reporte, encoding="utf-8-sig", newline="") as f:
            filas = {int(r["fila_excel"]): r for r in csv.DictReader(f, delimiter=";")}
        partes = leer(copia)
        hoja = b.HojaExcel(partes["xl/worksheets/sheet2.xml"].decode(), TEXTOS)
        ciiu = {n: hoja.valor(hoja.celdas(x).get(3, ("", "", ""))[2])[0] for n, _, x in hoja.filas()}
        return leer(origen), partes, ciiu, filas, conteo, errores

    @staticmethod
    def falso(ciiu, confianza="ALTA"):
        return lambda nums, cat, tipo="", solo=False: (
            {n: b.hallazgo(ciiu, "X", confianza, "RUES") for n in nums}, [])

    def test_con_rues_real(self):
        _, _, ciiu, reporte, conteo, errores = self.procesar()
        self.assertEqual(errores, [])
        self.assertEqual([ciiu[n] for n in range(3, 10)],
                         ["6412", "610", "6412", "4711", "6431", "", ""])
        self.assertNotIn(6, reporte)                          # ya tenía CIIU
        self.assertEqual(reporte[3]["resultado"], "COMPLETADO")
        self.assertEqual(reporte[7]["resultado"], "COMPLETADO - REVISAR")
        self.assertEqual(conteo["SIN COMPLETAR"], 2)

    def test_archivo_de_ejemplo(self):
        """Debe dar lo que promete la tabla del README."""
        with tempfile.TemporaryDirectory() as carpeta:
            origen = shutil.copy(os.path.join(os.path.dirname(b.__file__), "ejemplo_solicitudes.xlsx"), carpeta)
            with contextlib.redirect_stdout(io.StringIO()):
                copia, _, conteo, errores = b.completar_excel(origen)
            hoja = b.HojaExcel(leer(copia)["xl/worksheets/sheet1.xml"].decode(), [])
        self.assertEqual(errores, [])
        ciiu = [hoja.valor(hoja.celdas(x)[6][2])[0] for _, _, x in hoja.filas()]
        self.assertEqual(ciiu, ["CIIU", "6412", "0610", "1040", "4711", "7490", "", "6431", "", ""])
        self.assertEqual(conteo, {"COMPLETADO": 3, "COMPLETADO - REVISAR": 2, "SIN COMPLETAR": 3})

    def test_solo_cambian_las_celdas_ciiu(self):
        antes, despues, _, _, _, _ = self.procesar(simulado=self.falso("0610"))
        self.assertEqual(set(antes) - set(despues), {"xl/calcChain.xml"})
        for parte in ("xl/styles.xml", "xl/media/image1.png", "xl/sharedStrings.xml",
                      "xl/worksheets/sheet1.xml"):
            self.assertEqual(antes[parte], despues[parte])
        sin_c = lambda x: re.sub(rb'<c r="C[3-9]"[^>]*?(/>|>.*?</c>)', b"", x)
        self.assertEqual(sin_c(antes["xl/worksheets/sheet2.xml"]), sin_c(despues["xl/worksheets/sheet2.xml"]))
        for nombre, datos in despues.items():
            if nombre.endswith((".xml", ".rels")):
                ET.fromstring(datos)                          # XML bien formado
        # Conserva el estilo y queda en orden (B4, C4, D4) aunque la celda no existiera
        self.assertIn(b'<c r="C3" s="2"><v>610</v></c>', despues["xl/worksheets/sheet2.xml"])
        self.assertRegex(despues["xl/worksheets/sheet2.xml"], rb'r="B4".*?r="C4" s="2".*?r="D4"')
        self.assertNotIn(b"calcChain", despues["[Content_Types].xml"] + despues["xl/_rels/workbook.xml.rels"])

    def test_columna_de_texto_conserva_el_cero(self):
        _, _, ciiu, _, _, _ = self.procesar(TEXTO, self.falso("0610"))
        self.assertEqual(ciiu[3], "0610")

    def test_no_escribe_lo_dudoso(self):
        _, _, ciiu, reporte, _, _ = self.procesar(simulado=self.falso("7110", "BAJA"))
        self.assertEqual(ciiu[3], "")
        self.assertEqual(reporte[3]["ciiu"], "7110")

    def test_tipos_de_identificacion(self):
        for dado, tipo in (("1", "CC"), ("01", "CC"), ("3.0", "NIT"), ("8", "FID"), ("7", "EXT"),
                           ("Sociedad extranjera sin NIT en Colombia", "EXT"), ("cédula", "CC"), ("CEDULA", "CC"), ("NIT", "NIT"), ("Fideicomiso", "FID"),
                           ("SOCIEDAD DE EXTRANJERIA SIN NIT EN COLOMBIA", "EXT"), ("Cédula de extranjería", "CE"),
                           ("Permiso por protección temporal (PPT)", "PPT"),
                           ("Número de identificación tributaria (NIT)", "NIT")):
            self.assertEqual(b.identificar(dado, "52000000")[0], tipo, dado)
        self.assertTrue(b.identificar("6", "52000000")[2])    # carné diplomático: no se busca
        dv = b.digito_verificacion("1010101010")
        self.assertEqual(b.identificar("3", "1010101010" + dv)[1], "1010101010")


if __name__ == "__main__":
    unittest.main()
