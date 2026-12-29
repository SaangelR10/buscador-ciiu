"""Completa los CIIU vacíos de un Excel de solicitudes buscándolos en el RUES.

Completar el Excel: escriba su ruta en ARCHIVO_EXCEL (más abajo) y ejecute
  py buscar_ciiu.py
Genera, junto al original, una copia con los CIIU hallados y un reporte. El original no cambia.

Consultar uno solo:
  py buscar_ciiu.py 890903938 --tipo nit
  py buscar_ciiu.py 52000000 --tipo cedula
  py buscar_ciiu.py --tipo fideicomiso
  py buscar_ciiu.py --tipo extranjera --nombre "PAE Government Services Inc"

No requiere instalar librerías: todas las que importa vienen incluidas con Python.
Única conexión: HTTPS a www.datos.gov.co. La variable de entorno SOCRATA_APP_TOKEN es
opcional y da más cupo de consultas.

MAPA DEL CÓDIGO (de arriba hacia abajo)
  1. CONFIGURACIÓN      lo único que normalmente hay que cambiar
  2. Constantes         direcciones de los datos y reglas de tipos de identificación
  3. Utilidades         conexión a internet y limpieza de NIT, CIIU y nombres
  4. Fuentes            una función por cada base de datos consultada
  5. Búsqueda           recorre las fuentes y se queda con el mejor resultado
  6. Excel              lee el archivo, escribe los CIIU en una copia y crea el reporte
  7. Línea de comandos  interpreta lo que se escribe en la terminal

QUÉ SIGNIFICA LA CONFIANZA DE UN RESULTADO
  ALTA   matrícula activa en el RUES y código vigente en la tabla de la SFC
  MEDIA  matrícula no activa, otra fuente, o regla (fideicomisos): se escribe, pero hay que revisar
  BAJA   dudoso: nunca se escribe en el Excel, solo se informa en el reporte
"""

import argparse
import csv
import json
import os
import re
import sys
import time
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter, defaultdict, namedtuple
from concurrent.futures import ThreadPoolExecutor
from difflib import SequenceMatcher
from html import unescape

# ==================================================================== CONFIGURACIÓN
# 1. Ruta del Excel (.xlsx o .xlsm). Deje la r antes de las comillas.
#    Ejemplo: r"C:\Users\usuario\Documents\solicitudes.xlsx"
#    Viene apuntando al archivo de ejemplo, para poder probar sin cambiar nada.
ARCHIVO_EXCEL = r"ejemplo_solicitudes.xlsx"

# 2. Nombre de la hoja. Vacío = la primera que tenga las tres columnas.
HOJA = ""

# 3. Nombres de las columnas (no importan su posición, las mayúsculas ni las tildes).
COLUMNA_TIPO = "TIPO_IDENTIFICACION_CLIENTE"
COLUMNA_NUMERO = "NUMERO_IDENTIFICACION_CLIENTE"
COLUMNA_CIIU = "CIIU"

# 4. True = buscar solo en el RUES. False = para los NIT, probar además las otras fuentes.
SOLO_RUES = True

# 5. True = poner 6431 a los fideicomisos (tipo 8), que no se matriculan en el RUES.
FIDEICOMISO_6431 = True
# ==================================================================================

# Además de la celda en blanco, estos textos cuentan como CIIU vacío
VACIOS = {"", "NULL", "NAN", "N/A", "#N/A"}

# ---------------------------------------------------------------- constantes
# Cada base de datos.gov.co se identifica con un código. Para verla en el navegador:
# https://www.datos.gov.co/d/c82u-588k
BASE = "https://www.datos.gov.co/resource/{}.json"
RUES, RNBD, GRANDES = "c82u-588k", "7j4w-cujn", "6cat-2gcs"
TVEC, ESTABLECIMIENTOS, CHIP = "rgxm-mmea", "nb3d-v3n7", "5c7g-ptic"
TABLA_CIIU = os.path.join(os.path.dirname(os.path.abspath(__file__)), "tabla_ciiu_sfc.csv")

TAM_LOTE = 80          # identificaciones por consulta
HILOS = 4              # consultas simultáneas (no subir mucho: es un servicio público)
LIMITE = 5000          # máximo de filas que se piden por consulta
UMBRAL_NOMBRE = 0.90   # similitud mínima para aceptar un nombre automáticamente

NIVEL = {"ALTA": 3, "MEDIA": 2, "BAJA": 1}
SIN_ACTIVIDAD = {"0000", "9999"}   # rellenos del RUES, no son actividades

# Estimación para entidades públicas del CHIP. Orden importa: gana la primera.
REGLAS_PUBLICAS = [
    (r"\b(HOSPITAL|E S E|ESE|EMPRESA SOCIAL DEL ESTADO)\b", "8610"),
    (r"\bUNIVERSIDAD\b", "8544"),
    (r"\b(CONCEJO|ASAMBLEA|CONGRESO|SENADO|CAMARA DE REPRESENTANTES)\b", "8411"),
    (r"\b(MUNICIPIO|DEPARTAMENTO|GOBERNACION|ALCALDIA|DISTRITO|MINISTERIO)\b", "8412"),
]

# Documentos de persona natural -> códigos de clase de identificación en el RUES.
# '02' (NIT) entra en CC porque muchos comerciantes se matricularon con NIT = cédula.
CLASES_PERSONA = {"CC": ("01", "02"), "CE": ("03",), "TI": ("04",), "PAS": ("05",),
                  "PEP": ("09",), "PPT": ("10",)}
# Tipos que maneja el programa: CC cédula, CE cédula de extranjería, TI tarjeta de identidad,
# PAS pasaporte, PEP y PPT permisos de migrantes, NIT, FID fideicomiso y
# EXT sociedad extranjera sin NIT. Las tres tablas siguientes traducen lo que venga a esas siglas.
SIGLAS = {"CC": "CC", "CE": "CE", "TI": "TI", "PA": "PAS", "PAS": "PAS", "PEP": "PEP",
          "PPT": "PPT", "NI": "NIT", "NIT": "NIT", "FID": "FID", "EXT": "EXT"}
# "Tabla tipo de identificación" de la SFC. El NUIP (9) es el mismo número de la cédula.
CODIGOS_SFC = {"1": "CC", "2": "CE", "3": "NIT", "4": "TI", "5": "PAS", "7": "EXT", "8": "FID",
               "9": "CC", "10": "PPT", "11": "PEP", "17": "EXT", "18": "EXT"}
# Nombres completos, en cualquier redacción. El orden importa: gana el primero.
NOMBRES_TIPO = [
    (r"SOCIEDAD.*EXTRANJER|^EXTRANJERA|NIT EXTRANJERO|TAX ID", "EXT"),
    (r"FIDEICOMISO|PATRIMONIO AUTONOMO", "FID"),
    (r"^CEDULA.*EXTRANJER", "CE"),
    (r"^CEDULA|NUIP", "CC"),
    (r"TARJETA DE IDENTIDAD", "TI"),
    (r"^PASAPORTE", "PAS"),
    (r"PROTECCION TEMPORAL", "PPT"),
    (r"ESPECIAL DE PERMANENCIA", "PEP"),
    (r"\bNIT\b|IDENTIFICACION TRIBUTARIA", "NIT"),
]
CIIU_FIDEICOMISO = "6431"          # 'Fideicomisos, fondos y entidades financieras similares'
PATRON_FIDEICOMISO = r"\b(FIDEICOMISOS?|PATRIMONIOS? AUTONOMOS?)\b"

# Datos que se muestran en una consulta suelta
COLUMNAS = ["entrada", "tipo", "nit", "dv", "razon_social", "ciiu", "actividad", "ciiu_secundarios",
            "confianza", "requiere_revision", "fuente", "estado", "observacion"]


# ---------------------------------------------------------------- utilidades

def reconocer_tipo(texto):
    """'Cédula', 'NIT', 'Fideicomiso', '3'... -> CC, NIT, FID... ('' si no se reconoce)"""
    clave = re.sub(r"\.0+$", "", str(texto or "").strip())
    if clave.isdigit():
        return CODIGOS_SFC.get(clave.lstrip("0"), "")
    clave = normalizar(clave)
    return (SIGLAS.get(clave.replace(" ", ""))
            or next((tipo for patron, tipo in NOMBRES_TIPO if re.search(patron, clave)), ""))


def unir(*frases):
    """Junta las observaciones que no estén vacías."""
    return ". ".join(f for f in frases if f)


def consultar(dataset, **params):
    """GET a la API con reintentos. Lanza RuntimeError si la fuente no responde."""
    # consultar(RUES, where="...") -> https://www.datos.gov.co/resource/c82u-588k.json?$where=...
    params = {"$" + k: v for k, v in params.items()}
    params.setdefault("$limit", LIMITE)
    url = BASE.format(dataset) + "?" + urllib.parse.urlencode(params)
    cabeceras = {"Accept": "application/json", "User-Agent": "buscador-ciiu/1.0"}
    if os.environ.get("SOCRATA_APP_TOKEN"):
        cabeceras["X-App-Token"] = os.environ["SOCRATA_APP_TOKEN"]
    error = None
    for intento in range(4):
        try:
            peticion = urllib.request.Request(url, headers=cabeceras)
            with urllib.request.urlopen(peticion, timeout=40) as r:
                return json.load(r)
        except urllib.error.HTTPError as e:
            error = e
            if e.code != 429 and e.code < 500:
                break                       # consulta inválida: reintentar no sirve
        except (OSError, ValueError) as e:
            error = e
        time.sleep(2 ** intento)            # espera 1, 2, 4 y 8 segundos entre intentos
    raise RuntimeError(f"{dataset}: {error}")


def digito_verificacion(nit):
    """Último dígito del NIT, con la fórmula de la DIAN: '890903938' -> '8'."""
    pesos = (3, 7, 13, 17, 19, 23, 29, 37, 41, 43, 47, 53, 59, 67, 71)
    resto = sum(int(d) * p for d, p in zip(reversed(nit), pesos)) % 11
    return str(resto if resto < 2 else 11 - resto)


def limpiar_nit(texto):
    """'890.903.938-8', '8909039388' y '890903938.0' -> '890903938'."""
    texto = re.sub(r"\.0{1,2}$", "", str(texto or "").strip())
    # Quita el dígito de verificación cuando viene separado: '890903938-8'
    if re.search(r"[-:]\s*\d$", texto):
        texto = re.split(r"[-:]", texto)[0]
    nit = re.sub(r"\D", "", texto).lstrip("0")
    # NIT de persona jurídica con el DV pegado (las cédulas de 10 dígitos empiezan por 1)
    if len(nit) == 10 and nit[0] in "89" and digito_verificacion(nit[:9]) == nit[9]:
        nit = nit[:9]
    return nit


def limpiar_documento(texto, tipo):
    """Documento de persona: sin quitar DV (una cédula no lo trae). El pasaporte lleva letras."""
    texto = re.sub(r"\.0{1,2}$", "", str(texto or "").strip().upper())
    return re.sub(r"[^A-Z0-9]" if tipo == "PAS" else r"\D", "", texto).lstrip("0")


def limpiar_ciiu(valor):
    """'G4773 ** Comercio...' -> '4773'; '610' -> '0610'; vacío o relleno -> ''."""
    m = re.match(r"\s*[A-Za-z]?\s*(\d{3,7})", str(valor or ""))
    if not m:
        return ""
    codigo = m.group(1).zfill(4)
    return "" if codigo in SIN_ACTIVIDAD else codigo


def normalizar(nombre):
    """Mayúsculas, sin tildes ni signos: 'Cédula_de  Ciudadanía' -> 'CEDULA DE CIUDADANIA'."""
    s = unicodedata.normalize("NFKD", str(nombre or "").upper())
    s = "".join(c for c in s if not unicodedata.combining(c))
    s = re.sub(r"[^A-Z0-9 ]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def nucleo(nombre):
    """Nombre sin tipo societario, para comparar."""
    s = normalizar(nombre)
    s = re.sub(r"\b(S A S|SAS|S A|SA|LTDA|LIMITADA|S EN C|E U|BIC|E S P|ESP)\b", " ", s)
    return re.sub(r"\s+", " ", s).strip() or normalizar(nombre)


def similitud(a, b):
    """Parecido entre dos nombres, de 0 (nada) a 1 (iguales)."""
    a, b = nucleo(a), nucleo(b)
    ordenado = lambda s: " ".join(sorted(s.split()))   # 'PEREZ JUAN' = 'JUAN PEREZ'
    return max(SequenceMatcher(None, a, b).ratio(),
               SequenceMatcher(None, ordenado(a), ordenado(b)).ratio())


def mismo_nombre(a, b):
    """Parecido suficiente, o uno contenido en el otro ('Bancolombia' / 'Bancolombia S.A...')."""
    ta, tb = set(nucleo(a).split()), set(nucleo(b).split())
    return bool(ta and tb) and (ta <= tb or tb <= ta or similitud(a, b) >= 0.7)


def lista_soql(valores):
    """['1', '2'] -> "'1','2'", para usar dentro de in(...) en la consulta."""
    return ",".join("'" + v.replace("'", "''") + "'" for v in valores)


def cargar_catalogo():
    """Tabla CIIU de la SFC (Rev. 4 A.C. 2022, transmisiones desde el corte 31-ene-2023).
    Si la SFC publica otra, basta con reemplazar el CSV."""
    with open(TABLA_CIIU, encoding="utf-8-sig", newline="") as f:
        return {r["codigo"]: r["descripcion"] for r in csv.DictReader(f, delimiter=";")}


# ------------------------------------------------------------------- fuentes
# Cada función recibe un lote de NIT y devuelve {nit: hallazgo} con lo que encontró.
# El RUES es la principal. Las demás solo se usan para NIT si SOLO_RUES = False,
# o en las consultas sueltas por NIT o nombre.

def hallazgo(ciiu, nombre, confianza, fuente, estado="", obs="", secundarios=()):
    """Formato común del resultado, venga de la fuente que venga."""
    return {"ciiu": ciiu, "razon_social": nombre, "confianza": confianza, "fuente": fuente,
            "estado": estado, "observacion": obs,
            "ciiu_secundarios": ", ".join(dict.fromkeys(c for c in secundarios if c and c != ciiu))}


def fuente_rues(nits, catalogo, tipo=""):
    """Registro mercantil de las cámaras de comercio: empresas y comerciantes."""
    lista = lista_soql(nits)
    # PASO 1. Armar el filtro según el tipo de documento.
    # En personas naturales el campo nit no es fiable: hay comerciantes con el NIT de
    # la DIAN digitado ahí. Para ellas solo vale su número de identificación.
    if tipo in CLASES_PERSONA:
        filtro = (f"numero_identificacion in({lista}) and codigo_organizacion_juridica = '01' "
                  f"and codigo_clase_identificacion in({lista_soql(CLASES_PERSONA[tipo])})")
    elif tipo == "NIT":
        filtro = (f"(numero_identificacion in({lista}) and codigo_clase_identificacion in('01','02')) or "
                  f"(nit in({lista}) and codigo_organizacion_juridica != '01')")
    else:
        filtro = (f"numero_identificacion in({lista}) or "
                  f"(nit in({lista}) and codigo_organizacion_juridica != '01')")
    filas = consultar(
        RUES,
        select="numero_identificacion,nit,razon_social,estado_matricula,ultimo_ano_renovado,"
               "cod_ciiu_act_econ_pri,cod_ciiu_act_econ_sec,ciiu3,ciiu4",
        where=filtro)
    # PASO 2. Agrupar: un mismo NIT puede tener varias matrículas (activas, canceladas...)
    pedidos, grupos = set(nits), defaultdict(list)
    for f in filas:
        clave = next((f.get(c) for c in ("numero_identificacion", "nit")
                      if f.get(c) in pedidos), None)
        if clave:
            grupos[clave].append(f)

    # PASO 3. Elegir la mejor matrícula de cada NIT y calificar qué tan confiable es
    res = {}
    for nit, grupo in grupos.items():
        def puntaje(f):
            """Prefiere: código válido, luego matrícula activa, luego la renovada más reciente."""
            anio = f.get("ultimo_ano_renovado", "0")
            return (limpiar_ciiu(f.get("cod_ciiu_act_econ_pri")) in catalogo,
                    f.get("estado_matricula") == "ACTIVA",
                    int(anio) if anio.isdigit() else 0)
        f = max(grupo, key=puntaje)
        vigente, activa, anio = puntaje(f)
        ciiu = limpiar_ciiu(f.get("cod_ciiu_act_econ_pri"))
        estado = f"{f.get('estado_matricula', '')} (renovó {anio or 'sin dato'})"
        if not ciiu:
            res[nit] = hallazgo("", f.get("razon_social", ""), "", "RUES", estado,
                                "Está en el RUES pero sin actividad económica")
            continue
        if not vigente:
            confianza, obs = "BAJA", "Código que no está en la tabla CIIU de la SFC: homologar"
        elif activa:
            confianza, obs = "ALTA", ""
        else:
            confianza, obs = "MEDIA", "Matrícula no activa: puede ser una actividad antigua"
        # Si el número aparece con nombres distintos no se sabe de quién es: no se arriesga
        otros = {g.get("razon_social", "") for g in grupo
                 if not mismo_nombre(f.get("razon_social", ""), g.get("razon_social", ""))}
        if otros and confianza != "BAJA":
            confianza = "BAJA"
            obs = "El mismo número figura con otro titular: " + "; ".join(sorted(otros)[:3])
        res[nit] = hallazgo(ciiu, f.get("razon_social", ""), confianza, "RUES", estado, obs,
                            [limpiar_ciiu(f.get(c)) for c in
                             ("cod_ciiu_act_econ_sec", "ciiu3", "ciiu4")])
    return res


def por_mayoria(filas, campo_nit, campo_ciiu, campo_nombre, catalogo):
    """Agrupa filas por NIT -> (ciiu más frecuente, códigos ordenados, nombre)."""
    cuentas, nombres = defaultdict(Counter), {}
    for f in filas:
        nit, ciiu = limpiar_nit(f.get(campo_nit)), limpiar_ciiu(f.get(campo_ciiu))
        if ciiu in catalogo:
            cuentas[nit][ciiu] += int(f.get("n", 1))
            nombres.setdefault(nit, f.get(campo_nombre, ""))
    return {n: ([c for c, _ in cta.most_common()], nombres[n]) for n, cta in cuentas.items()}


def fuente_rnbd(nits, catalogo):
    """Registro de bases de datos de la SIC: trae entidades públicas, cajas y universidades."""
    filas = consultar(RNBD, select="numero_documento,nombre,ciiu_nivel4_codigo",
                      where=f"numero_documento in({lista_soql(nits)})")
    res = {}
    for nit, (codigos, nombre) in por_mayoria(
            filas, "numero_documento", "ciiu_nivel4_codigo", "nombre", catalogo).items():
        unico = len(codigos) == 1
        res[nit] = hallazgo(codigos[0], nombre, "MEDIA", "RNBD (SIC)",
                            obs="Autodeclarado ante la SIC" if unico else
                            "Varias dependencias: se tomó el más frecuente",
                            secundarios=codigos)
    return res


def fuente_grandes(nits, catalogo):
    """Las 10.000 empresas más grandes, de Supersociedades."""
    # En este conjunto el NIT viene como '899999068.00'
    lista = lista_soql([n + s for n in nits for s in ("", ".00")])
    filas = consultar(GRANDES, select="nit,raz_n_social,ciiu,a_o_de_corte",
                      where=f"nit in({lista})", order="a_o_de_corte desc")
    res = {}
    for f in filas:
        nit, ciiu = limpiar_nit(f["nit"]), limpiar_ciiu(f.get("ciiu"))
        if nit not in res and ciiu in catalogo:
            res[nit] = hallazgo(ciiu, f.get("raz_n_social", ""), "MEDIA", "10.000 empresas",
                                f"Corte {f.get('a_o_de_corte', '')[:4]}")
    return res


def fuente_tvec(nits, catalogo):
    """Proveedores de la Tienda Virtual del Estado Colombiano."""
    filas = consultar(
        TVEC, select="nit_proveedor,proveedor,actividad_economica_proveedor,count(*) as n",
        where=f"nit_proveedor in({lista_soql(nits)})",
        group="nit_proveedor,proveedor,actividad_economica_proveedor")
    return {nit: hallazgo(cods[0], nombre, "MEDIA", "Tienda Virtual del Estado", secundarios=cods)
            for nit, (cods, nombre) in por_mayoria(
                filas, "nit_proveedor", "actividad_economica_proveedor", "proveedor",
                catalogo).items()}


def fuente_establecimientos(nits, catalogo):
    """Locales comerciales de ese dueño: es solo un indicio de su actividad."""
    filas = consultar(
        ESTABLECIMIENTOS, select="nit_propietario,cod_ciiu_act_econ_pri,count(*) as n",
        where=f"nit_propietario in({lista_soql(nits)})",
        group="nit_propietario,cod_ciiu_act_econ_pri")
    return {nit: hallazgo(cods[0], "", "BAJA", "Establecimientos RUES", secundarios=cods[:5],
                          obs="Actividad de sus locales, no necesariamente la principal")
            for nit, (cods, _) in por_mayoria(
                filas, "nit_propietario", "cod_ciiu_act_econ_pri", "", catalogo).items()}


def fuente_chip(nits, catalogo):
    """Entidades públicas de la Contaduría. No publica CIIU: se estima por el nombre."""
    # El NIT viene como '899999061:9'
    lista = lista_soql([f"{n}:{digito_verificacion(n)}" for n in nits])
    filas = consultar(CHIP, select="nit,razon_social,max(a_o) as anio",
                      where=f"nit in({lista})", group="nit,razon_social", order="anio desc")
    res = {}
    for f in filas:
        nit = limpiar_nit(f["nit"])
        if nit in res:
            continue
        nombre = normalizar(f["razon_social"])
        ciiu = next((c for patron, c in REGLAS_PUBLICAS if re.search(patron, nombre)), "")
        obs = ("ESTIMADO por el nombre de la entidad pública: verificar en su RUT" if ciiu
               else "Entidad pública sin CIIU publicado: verificar en su RUT")
        res[nit] = hallazgo(ciiu, f["razon_social"], "BAJA" if ciiu else "",
                            "CHIP (Contaduría)", obs=obs)
    return res


# Orden en que se consultan
FUENTES = [fuente_rues, fuente_rnbd, fuente_grandes, fuente_tvec,
           fuente_establecimientos, fuente_chip]


# ------------------------------------------------------------------- búsqueda

def buscar_nits(nits, catalogo, tipo="", solo_rues=False):
    """Devuelve ({nit: mejor hallazgo}, [errores]). Pasa a la fuente siguiente
    solo lo que aún no tiene confianza ALTA."""
    # Con documento de persona solo se usa el RUES: es la única fuente que guarda el
    # tipo, y en las demás el mismo número podría ser de otro titular.
    if solo_rues or tipo in CLASES_PERSONA:
        fuentes = [lambda lote, cat: fuente_rues(lote, cat, tipo)]
    else:
        fuentes = FUENTES
    mejores, errores = {}, []
    # Sin repetidos: un cliente con diez solicitudes se consulta una sola vez
    nits = list(dict.fromkeys(n for n in nits if n))
    with ThreadPoolExecutor(HILOS) as pool:
        for fuente in fuentes:
            faltan = [n for n in nits if mejores.get(n, {}).get("confianza") != "ALTA"]
            if not faltan:
                break
            # Se pregunta por grupos de 80 y con 4 consultas a la vez, para que sea rápido
            lotes = [faltan[i:i + TAM_LOTE] for i in range(0, len(faltan), TAM_LOTE)]
            tareas = [pool.submit(fuente, lote, catalogo) for lote in lotes]
            for tarea in tareas:
                try:
                    encontrados = tarea.result()
                except RuntimeError as e:
                    errores.append(str(e))
                    continue
                for nit, nuevo in encontrados.items():
                    # Se queda con el de mayor confianza. Si otra fuente discrepa, lo anota.
                    previo = mejores.get(nit)
                    if previo is None:
                        mejores[nit] = nuevo
                    elif NIVEL.get(nuevo["confianza"], 0) > NIVEL.get(previo["confianza"], 0):
                        nuevo["razon_social"] = nuevo["razon_social"] or previo["razon_social"]
                        nuevo["estado"] = nuevo["estado"] or previo["estado"]
                        mejores[nit] = nuevo
                    elif nuevo["ciiu"] and nuevo["ciiu"] != previo["ciiu"] and nuevo["confianza"] != "BAJA":
                        previo["observacion"] = unir(
                            previo["observacion"], f"{nuevo['fuente']} indica {nuevo['ciiu']}")
    return mejores, errores


def buscar_nombre(nombre):
    """Devuelve (nit, observación). Si hay duda no elige: lista los candidatos."""
    # RUES, RNBD y CHIP usan nombres de columna distintos
    origenes = [(RUES, "numero_identificacion", "razon_social"),
                (RNBD, "numero_documento", "nombre"),
                (CHIP, "nit", "razon_social")]
    candidatos = {}
    for dataset, col_nit, col_nombre in origenes:
        filas = consultar(dataset, select=f"{col_nit},{col_nombre}", q=nucleo(nombre), limit=1000)
        for f in filas:
            nit, hallado = limpiar_nit(f.get(col_nit)), f.get(col_nombre, "")
            if nit:
                puntos = similitud(nombre, hallado)
                if puntos > candidatos.get(nit, (0, ""))[0]:
                    candidatos[nit] = (puntos, hallado)
    orden = sorted(candidatos.items(), key=lambda x: -x[1][0])
    if not orden:
        return "", "Nombre no encontrado: pruebe con el NIT o la cédula"
    # Solo se acepta si se parece mucho y ningún otro se parece igual
    mejor = orden[0][1][0]
    empatados = [n for n, (p, _) in orden if p >= mejor - 0.02]
    if mejor >= UMBRAL_NOMBRE and len(empatados) == 1:
        return empatados[0], f"NIT hallado por nombre (similitud {mejor:.0%})"
    muestra = "; ".join(f"{n} {h}" for n, (_, h) in orden[:5])
    return "", f"Nombre ambiguo, indique el NIT. Candidatos: {muestra}"


def buscar_sucursal(nombre):
    """Sociedad extranjera sin NIT: busca su sucursal matriculada en Colombia.
    Devuelve (nit, observación)."""
    def base(s):
        """'PAE Government Services Inc. Sucursal Colombia' -> 'PAE GOVERNMENT SERVICES'"""
        s = re.sub(r"\b(SUCURSAL|SUC|DE|EN|COLOMBIA|COLOMBIANA|INC|CORP|CORPORATION|LLC|LTD|"
                   r"LIMITED|GMBH|S R L|SRL|S L|SL|B V|BV|N V|NV|PLC|LIQUIDACION)\b", " ", nucleo(s))
        return re.sub(r"\s+", " ", s).strip()
    if not base(nombre):
        return "", "Indique el nombre de la sociedad extranjera"
    # 08 = sociedad extranjera, 43 = organización extranjera no gubernamental
    filas = consultar(RUES, select="numero_identificacion,razon_social", q=base(nombre),
                      where="codigo_organizacion_juridica in('08','43')", limit=1000)
    candidatos = {}
    for f in filas:
        nit = limpiar_nit(f.get("numero_identificacion"))
        if nit:
            puntos = SequenceMatcher(None, base(nombre), base(f.get("razon_social"))).ratio()
            candidatos[nit] = (puntos, f.get("razon_social", ""))
    orden = sorted(candidatos.items(), key=lambda x: -x[1][0])
    seguros = [n for n, (p, _) in orden if p >= UMBRAL_NOMBRE]
    if len(seguros) == 1:
        return seguros[0], "CIIU de su sucursal en Colombia, hallada por nombre: confirme que es la misma"
    if orden:
        muestra = "; ".join(f"{n} {h}" for n, (_, h) in orden[:5])
        return "", f"Posibles sucursales en Colombia, indique el NIT: {muestra}"
    return "", ("Sin sucursal registrada en Colombia: tome la actividad de los documentos "
                "del cliente (no use 9900, que es para embajadas y organismos)")


def resolver(entradas):
    """Consultas sueltas de la terminal (el Excel usa buscar_solicitudes).
    entradas: lista de (nit, nombre) o (nit, nombre, tipo).
    Devuelve (filas de resultado, errores)."""
    catalogo = cargar_catalogo()
    errores = []
    entradas = [(e[0], str(e[1] or "").strip(), normalizar(e[2]) if len(e) > 2 else "")
                for e in entradas]

    def preparar(entrada):
        """-> (identificación limpia, observación, tipo)"""
        doc, nombre, tipo_dado = entrada
        tipo = reconocer_tipo(tipo_dado)
        nota = f"Tipo de identificación no reconocido: {tipo_dado}" if tipo_dado and not tipo else ""
        if tipo == "FID":
            return "", "", tipo
        try:
            if tipo == "EXT":
                return (*buscar_sucursal(nombre), tipo)
            nit = limpiar_documento(doc, tipo) if tipo in CLASES_PERSONA else limpiar_nit(doc)
            if nit and len(nit) < 5:
                return "", "Identificación inválida", tipo
            if nit or not nombre:
                return nit, nota, tipo
            if tipo in CLASES_PERSONA:
                return "", "Falta el número de documento: por nombre hay homónimos", tipo
            return (*buscar_nombre(nombre), tipo)
        except RuntimeError as e:
            errores.append(f"búsqueda por nombre: {e}")
            return "", "No se pudo consultar el nombre: reintente", tipo

    with ThreadPoolExecutor(HILOS) as pool:
        preparados = list(pool.map(preparar, entradas))

    # El mismo número puede ser de titulares distintos según el tipo: se busca por separado
    grupo_de = lambda tipo: tipo if tipo in CLASES_PERSONA else ""
    grupos = defaultdict(list)
    for nit, _, tipo in preparados:
        grupos[grupo_de(tipo)].append(nit)
    mejores = {}
    for grupo, nits in grupos.items():
        mejores[grupo], errores_grupo = buscar_nits(nits, catalogo, grupo)
        errores += errores_grupo

    filas = []
    for (doc, nombre, tipo_dado), (nit, nota, tipo) in zip(entradas, preparados):
        fila = dict.fromkeys(COLUMNAS, "")
        fila.update(entrada=doc or nombre, tipo=tipo or tipo_dado, nit=nit,
                    dv=digito_verificacion(nit) if nit and tipo not in ("CE", "TI", "PAS", "PEP", "PPT") else "")
        dato = mejores[grupo_de(tipo)].get(nit)
        # Los fideicomisos de una fiduciaria comparten NIT: lo que digan otras fuentes
        # distintas de su propia matrícula puede ser de otro fideicomiso.
        propio = dato and dato["ciiu"] and dato["fuente"] == "RUES"
        if tipo == "FID" or (nit and not propio
                             and re.search(PATRON_FIDEICOMISO, normalizar(nombre))):
            dato = hallazgo(CIIU_FIDEICOMISO, nombre, "MEDIA", "Regla por tipo", obs=
                            "Asignado por ser fideicomiso, sin consultar fuentes: verifique la "
                            "actividad principal en el RUT")
        if dato:
            fila.update(dato)
            fila["actividad"] = catalogo.get(dato["ciiu"], "")
            distinto = (nit and doc and nombre and dato["razon_social"]
                        and not mismo_nombre(nombre, dato["razon_social"]))
            aviso = f"El nombre no coincide con '{nombre}'" if distinto else ""
            nota = unir(nota, aviso, dato["observacion"])
        elif nit:
            sin = ("Sin matrícula mercantil con ese documento: use la ocupación (0010 asalariado, "
                   "0020 pensionado, 0090 rentista) o el RUT" if tipo in CLASES_PERSONA else
                   "No está en ninguna fuente abierta: solicitar el RUT (casilla 46)")
            nota = unir(nota, sin)
        elif not nota:
            nota = "Fila sin identificación ni nombre"
        fila["observacion"] = nota
        # Solo pasa directo lo hallado por documento, con confianza ALTA y sin observaciones
        directo = fila["ciiu"] and fila["confianza"] == "ALTA" and not nota
        fila["requiere_revision"] = "NO" if directo else "SI"
        filas.append(fila)
    return filas, errores


# --------------------------------------------------------------- Excel del usuario
# Un .xlsx es un zip con archivos XML. Se cambian solo las celdas CIIU vacías y lo demás
# se copia tal cual: así se conservan formatos, fórmulas, filtros, imágenes y otras hojas.
#
# Así se ve una fila por dentro (s = estilo de la celda, t="s" = texto guardado aparte):
#   <row r="5"><c r="A5" s="2"><v>890903938</v></c><c r="B5" t="s"><v>12</v></c></row>
#
# Recorrido: completar_excel -> ubicar_columnas -> leer_solicitudes -> buscar_solicitudes
#            -> escribir_ciiu -> guardar_copia -> guardar_reporte

def atributo(etiqueta, nombre):
    """atributo('<c r="B5" s="2"', 'r') -> 'B5'"""
    m = re.search(rf"""(?<![\w:]){nombre}=(["'])(.*?)\1""", etiqueta)
    return m.group(2) if m else ""


def numero_columna(ref):
    """'B5' -> 2, 'AA1' -> 27"""
    n = 0
    for letra in re.match(r"[A-Z]*", ref).group():
        n = n * 26 + ord(letra) - 64
    return n


def letras_columna(n):
    """2 -> 'B', 27 -> 'AA'"""
    s = ""
    while n:
        n, resto = divmod(n - 1, 26)
        s = chr(65 + resto) + s
    return s


# Una fila del Excel sin CIIU. "motivo" explica por qué no se puede buscar (vacío = sí se puede).
Solicitud = namedtuple("Solicitud", "fila tipo_dado numero tipo documento motivo")


class HojaExcel:
    """Lee y modifica el XML de una hoja sin alterar lo que no se toca."""

    def __init__(self, xml, textos):
        self.xml, self.textos = xml, textos
        # Algunos programas escriben <x:row> en vez de <row>
        self.p = re.search(r"<(\w+:)?worksheet\b", xml).group(1) or ""
        p = self.p
        self.re_fila = re.compile(rf"<{p}row\b(?:[^>]*/>|[^>]*>.*?</{p}row>)", re.S)
        self.re_celda = re.compile(rf"<{p}c\b(?:[^>]*/>|[^>]*>.*?</{p}c>)", re.S)
        self.re_v = re.compile(rf"<{p}v\b[^>]*>(.*?)</{p}v>", re.S)
        self.re_t = re.compile(rf"<{p}t\b[^>]*>(.*?)</{p}t>", re.S)
        datos = re.search(rf"<{p}sheetData\b[^>]*>(.*)</{p}sheetData>", xml, re.S)
        self.inicio, self.fin = datos.span(1) if datos else (0, 0)

    def filas(self):
        """-> (número de fila, posición en el XML, texto XML)"""
        n = 0
        for m in self.re_fila.finditer(self.xml, self.inicio, self.fin):
            n = int(atributo(m.group().split(">", 1)[0], "r") or n + 1)
            yield n, m.span(), m.group()

    def celdas(self, fila):
        """-> {número de columna: (inicio, fin, texto XML)}"""
        res, col = {}, 0
        for m in self.re_celda.finditer(fila):
            col = numero_columna(atributo(m.group().split(">", 1)[0], "r")) or col + 1
            res[col] = (m.start(), m.end(), m.group())
        return res

    def valor(self, celda):
        """-> (texto, ¿es número?)"""
        if not celda:
            return "", False
        tipo = atributo(celda.split(">", 1)[0], "t")
        if tipo == "inlineStr":
            return unescape("".join(self.re_t.findall(celda))).strip(), False
        v = self.re_v.search(celda)
        if not v:
            return "", False
        v = unescape(v.group(1)).strip()
        if tipo == "s":
            return self.textos[int(v)].strip(), False
        if tipo in ("", "n"):
            try:                                # '1.110507788E9' -> '1110507788'
                d = float(v)
                return (str(int(d)) if d.is_integer() else v), True
            except ValueError:
                pass
        return v, False

    def nueva_celda(self, ref, estilo, ciiu, como_numero):
        """XML de la celda con el CIIU, conservando su estilo."""
        p, s = self.p, f' s="{estilo}"' if estilo else ""
        if como_numero:
            return f'<{p}c r="{ref}"{s}><{p}v>{int(ciiu)}</{p}v></{p}c>'
        return f'<{p}c r="{ref}"{s} t="inlineStr"><{p}is><{p}t>{ciiu}</{p}t></{p}is></{p}c>'


def abrir_libro(z):
    """-> (textos compartidos, [(nombre de hoja, ruta interna)])"""
    # Excel guarda los textos una sola vez en una lista y las celdas apuntan a su posición
    textos = []
    if "xl/sharedStrings.xml" in z.namelist():
        for si in ET.fromstring(z.read("xl/sharedStrings.xml")):
            ns = si.tag.rsplit("}", 1)[0] + "}"
            partes = si.findall(f"{ns}t") + si.findall(f"{ns}r/{ns}t")
            textos.append("".join(t.text or "" for t in partes))
    rutas = {r.get("Id"): r.get("Target")
             for r in ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
    hojas = []
    for e in ET.fromstring(z.read("xl/workbook.xml")).iter():
        if e.tag.endswith("}sheet"):
            destino = rutas[next(v for k, v in e.attrib.items() if k.endswith("}id"))]
            hojas.append((e.get("name"), destino.lstrip("/") if destino.startswith("/")
                          else "xl/" + destino))
    return textos, hojas


def ubicar_columnas(z, textos, hojas, nombre_hoja):
    """Busca la hoja y la fila de títulos -> (ruta, hoja, fila de títulos, columnas)."""
    buscadas = [normalizar(c) for c in (COLUMNA_TIPO, COLUMNA_NUMERO, COLUMNA_CIIU)]
    if nombre_hoja and nombre_hoja not in [n for n, _ in hojas]:
        sys.exit(f"No existe la hoja '{nombre_hoja}'. Hojas del archivo: "
                 + ", ".join(n for n, _ in hojas))
    for nombre, ruta in hojas:
        if (nombre_hoja and nombre != nombre_hoja) or "worksheets/" not in ruta:
            continue
        hoja = HojaExcel(z.read(ruta).decode("utf-8"), textos)
        for i, (n, _, fila) in enumerate(hoja.filas()):
            if i >= 30:                         # los títulos deben estar en las primeras 30 filas
                break
            titulos = {}
            for col, (_, _, celda) in hoja.celdas(fila).items():
                titulos.setdefault(normalizar(hoja.valor(celda)[0]), col)
            if all(b in titulos for b in buscadas):
                return ruta, hoja, n, [titulos[b] for b in buscadas]
    sys.exit("No encontré una hoja que tenga juntas las columnas "
             f"{COLUMNA_TIPO}, {COLUMNA_NUMERO} y {COLUMNA_CIIU}")


def identificar(tipo_dado, numero):
    """-> (tipo, número limpio, motivo por el que no se puede buscar)"""
    tipo = reconocer_tipo(tipo_dado)
    if not tipo_dado.strip():
        return "", "", "Tipo de identificación vacío"
    if not tipo:
        return "", "", f"Tipo de identificación sin búsqueda en el RUES: {tipo_dado}"
    if tipo == "FID":
        return tipo, numero, "" if FIDEICOMISO_6431 else "Los fideicomisos no se matriculan en el RUES"
    if tipo == "EXT":
        return tipo, numero, ("Sociedad extranjera sin NIT: el RUES no guarda ese documento. "
                              "Busque su sucursal por nombre: --tipo EXT --nombre")
    if tipo == "NIT":
        limpio = limpiar_nit(numero)
        # NIT de persona natural con el DV pegado: cédula de 10 dígitos + 1
        if len(limpio) == 11 and digito_verificacion(limpio[:10]) == limpio[10]:
            limpio = limpio[:10]
    else:
        limpio = limpiar_documento(numero, tipo)
    if len(limpio) < 5:
        return tipo, "", "Número de identificación vacío o inválido"
    return tipo, limpio, ""


def leer_solicitudes(hoja, fila_titulos, columnas):
    """-> (solicitudes sin CIIU, total, estilo usual de la columna, ¿CIIU como número?)"""
    c_ciiu = columnas[2]
    vacias, total, estilos, formatos = [], 0, Counter(), Counter()
    for n, _, fila in hoja.filas():
        if n <= fila_titulos:
            continue
        celdas = {c: xml for c, (_, _, xml) in hoja.celdas(fila).items() if c in columnas}
        if c_ciiu in celdas:
            estilos[atributo(celdas[c_ciiu].split(">", 1)[0], "s")] += 1
        (tipo_dado, _), (numero, _), (ciiu, es_numero) = (
            hoja.valor(celdas.get(c)) for c in columnas)
        if not (tipo_dado or numero or ciiu):
            continue
        total += 1
        if ciiu.upper() in VACIOS:
            vacias.append(Solicitud(n, tipo_dado, numero, *identificar(tipo_dado, numero)))
        else:
            formatos[es_numero] += 1
    estilo = estilos.most_common(1)[0][0] if estilos else ""
    # Se escribirá como venga el resto de la columna: número (111) o texto ('0111')
    return vacias, total, estilo, formatos[True] > formatos[False]


def buscar_solicitudes(vacias, catalogo, solo_rues):
    """-> ([(solicitud, hallazgo o None, observación)], errores)"""
    # Se busca por separado cada tipo: el mismo número puede ser de titulares distintos
    por_tipo = defaultdict(list)
    for s in vacias:
        if not s.motivo and s.tipo != "FID":
            por_tipo[s.tipo].append(s.documento)
    hallados, errores = {}, []
    for tipo, documentos in por_tipo.items():
        hallados[tipo], errores_tipo = buscar_nits(documentos, catalogo, tipo, solo_rues)
        errores += errores_tipo

    if errores:
        no_hallado = "La consulta falló: ejecute de nuevo"
    elif solo_rues:
        no_hallado = "No está en el RUES con ese documento"
    else:
        no_hallado = "No está en ninguna fuente"
    resultados = []
    for s in vacias:
        if s.motivo:
            dato = None
        elif s.tipo == "FID":
            dato = hallazgo(CIIU_FIDEICOMISO, "", "MEDIA", "Regla por tipo",
                            obs="Asignado por ser fideicomiso, no viene del RUES")
        else:
            dato = hallados[s.tipo].get(s.documento)
        resultados.append((s, dato, s.motivo or (dato["observacion"] if dato else no_hallado)))
    return resultados, errores


def es_confiable(dato):
    """¿Se puede escribir en el Excel? BAJA = código fuera de la tabla SFC, titulares
    distintos o simple indicio: no se escribe."""
    return bool(dato and dato["ciiu"] and dato["confianza"] != "BAJA")


def escribir_ciiu(hoja, columna, cambios, estilo_usual, como_numero):
    """cambios: {fila: ciiu} -> (XML nuevo, filas escritas, ¿se reemplazó alguna fórmula?)"""
    # Se arma el XML nuevo por pedazos: lo que no cambia se copia igual, carácter por carácter
    partes, cursor, escritas, hubo_formulas = [], 0, set(), False
    for n, (inicio, fin), fila in hoja.filas():
        if n not in cambios:
            continue
        celdas, estilo = hoja.celdas(fila), estilo_usual
        if columna in celdas:
            a, b, vieja = celdas[columna]
            formula = re.search(rf"<{hoja.p}f\b[^>]*>", vieja)
            if formula and atributo(formula.group(), "ref"):
                continue        # de ella dependen otras celdas: reemplazarla dañaría el archivo
            hubo_formulas = hubo_formulas or bool(formula)
            estilo = atributo(vieja.split(">", 1)[0], "s")
        else:
            # La celda vacía no existe en el archivo: se crea en su lugar, en orden de columnas
            siguientes = [x[0] for c, x in celdas.items() if c > columna]
            a = b = min(siguientes) if siguientes else fila.rindex(f"</{hoja.p}row>")
        nueva = hoja.nueva_celda(f"{letras_columna(columna)}{n}", estilo, cambios[n], como_numero)
        partes += [hoja.xml[cursor:inicio], fila[:a], nueva, fila[b:]]
        cursor = fin
        escritas.add(n)
    partes.append(hoja.xml[cursor:])
    return "".join(partes), escritas, hubo_formulas


def guardar_copia(z, destino, ruta_hoja, xml_hoja, hubo_formulas):
    """Copia el libro cambiando solo la hoja y la orden de recalcular al abrir."""
    libro = z.read("xl/workbook.xml").decode("utf-8")
    if "fullCalcOnLoad" not in libro:
        libro = re.sub(r"<((?:\w+:)?calcPr)\b", r'<\1 fullCalcOnLoad="1"', libro, count=1)
    nuevos = {ruta_hoja: xml_hoja, "xl/workbook.xml": libro}

    # Al reemplazar una fórmula, el índice de cálculo queda obsoleto: Excel lo rehace
    indice = "xl/calcChain.xml" if hubo_formulas else None
    if indice in z.namelist():
        for parte in ("[Content_Types].xml", "xl/_rels/workbook.xml.rels"):
            nuevos[parte] = re.sub(r"<(?:Override|Relationship)\b[^>]*calcChain[^>]*/>", "",
                                   z.read(parte).decode("utf-8"))
    with zipfile.ZipFile(destino, "w", zipfile.ZIP_DEFLATED) as salida:
        for info in z.infolist():
            if info.filename != indice:
                nuevo = nuevos.get(info.filename)
                salida.writestr(info, z.read(info) if nuevo is None else nuevo.encode("utf-8"))


def guardar_reporte(destino, resultados, escritas, catalogo):
    """CSV con el origen de cada código, o por qué falta -> conteo por resultado"""
    conteo = Counter()
    # ';' y BOM: Excel en español lo abre bien con doble clic
    with open(destino, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["fila_excel", "resultado", "tipo_identificacion", "numero_identificacion",
                    "ciiu", "actividad", "razon_social", "fuente", "estado_matricula", "observacion"])
        for s, dato, obs in resultados:
            if s.fila in escritas:
                resultado = "COMPLETADO - REVISAR" if obs else "COMPLETADO"
            else:
                resultado = "SIN COMPLETAR"
                if es_confiable(dato):
                    obs = "La celda tiene una fórmula de la que dependen otras: escriba el código a mano"
            conteo[resultado] += 1
            d = dato or hallazgo("", "", "", "")
            w.writerow([s.fila, resultado, s.tipo_dado, s.numero, d["ciiu"],
                        catalogo.get(d["ciiu"], ""), d["razon_social"], d["fuente"], d["estado"], obs])
    return conteo


def completar_excel(ruta, nombre_hoja="", solo_rues=True):
    """Proceso completo del Excel -> (ruta copia, ruta reporte, conteo, errores)."""
    if not zipfile.is_zipfile(ruta):
        sys.exit("El archivo no es un .xlsx/.xlsm válido, o tiene contraseña. "
                 "Ábralo en Excel y guárdelo como 'Libro de Excel (.xlsx)' sin contraseña.")
    catalogo = cargar_catalogo()
    base, extension = os.path.splitext(ruta)
    base += "_con_ciiu_" + time.strftime("%Y%m%d_%H%M%S")
    copia, reporte = base + extension, base + "_reporte.csv"

    with zipfile.ZipFile(ruta) as z:
        ruta_hoja, hoja, fila_titulos, columnas = ubicar_columnas(z, *abrir_libro(z), nombre_hoja)
        vacias, total, estilo, como_numero = leer_solicitudes(hoja, fila_titulos, columnas)
        print(f"{total} solicitudes, {len(vacias)} sin CIIU. Consultando...")
        resultados, errores = buscar_solicitudes(vacias, catalogo, solo_rues)
        cambios = {s.fila: dato["ciiu"] for s, dato, _ in resultados if es_confiable(dato)}
        xml, escritas, hubo_formulas = escribir_ciiu(hoja, columnas[2], cambios, estilo, como_numero)
        guardar_copia(z, copia, ruta_hoja, xml, hubo_formulas)
    conteo = guardar_reporte(reporte, resultados, escritas, catalogo)
    return copia, reporte, conteo, errores


def ejecutar_excel(ruta):
    """Completa el Excel y muestra el resumen en la terminal."""
    if not os.path.isfile(ruta):
        sys.exit(f"No encuentro el archivo: {ruta}\n"
                 "Escriba la ruta de su Excel en ARCHIVO_EXCEL, al inicio de buscar_ciiu.py")
    try:
        copia, reporte, conteo, errores = completar_excel(ruta, HOJA, SOLO_RUES)
    except PermissionError as e:
        sys.exit(f"Sin acceso a {e.filename}. Si está abierto en Excel, ciérrelo e intente de nuevo.")
    print("\nResultado de las solicitudes sin CIIU:")
    for k in ("COMPLETADO", "COMPLETADO - REVISAR", "SIN COMPLETAR"):
        print(f"  {k}: {conteo[k]}")
    print(f"\nCopia:   {copia}\nReporte: {reporte}")
    if errores:
        print("\nATENCIÓN: fallaron consultas al RUES, faltan datos. Ejecute de nuevo.\n  - "
              + "\n  - ".join(dict.fromkeys(errores)), file=sys.stderr)
        sys.exit(2)


# --------------------------------------------------------------- línea de comandos

def mostrar(fila):
    """Imprime el resultado de una consulta suelta."""
    print(f"\n{fila['entrada']}  ->  CIIU {fila['ciiu'] or '(no hallado)'}  {fila['actividad']}")
    for campo in ("tipo", "razon_social", "nit", "ciiu_secundarios", "confianza",
                  "requiere_revision", "fuente", "estado", "observacion"):
        if fila[campo]:
            print(f"   {campo}: {fila[campo]}")


def consultar_sueltas(documentos, nombres, tipo):
    """Busca lo que se escribió en la terminal, sin usar el Excel."""
    entradas = [(d, "", tipo) for d in documentos] + [("", n, tipo) for n in nombres]
    filas, errores = resolver(entradas)
    for fila in filas:
        mostrar(fila)
    if errores:
        print("\nATENCIÓN: hubo fuentes que no respondieron; el resultado puede estar incompleto:\n  - "
              + "\n  - ".join(dict.fromkeys(errores)), file=sys.stderr)
        sys.exit(2)


def main():
    """Decide qué hacer: con un documento lo consulta; sin nada, completa el Excel."""
    for salida in (sys.stdout, sys.stderr):
        salida.reconfigure(encoding="utf-8", errors="replace")
    p = argparse.ArgumentParser(
        description="Sin argumentos completa el Excel de ARCHIVO_EXCEL. Con un documento, busca solo ese.")
    p.add_argument("documentos", nargs="*", help="NIT, cédula u otro documento")
    p.add_argument("--tipo", default="",
                   help="cedula, nit, fideicomiso, extranjera... o " + ", ".join(sorted(set(SIGLAS.values()))))
    p.add_argument("--nombre", action="append", default=[], help="buscar por nombre")
    a = p.parse_args()

    tipo = reconocer_tipo(a.tipo)
    if a.tipo and not tipo:
        p.error(f"no reconozco el tipo '{a.tipo}'. Use: cedula, nit, fideicomiso o extranjera")
    if tipo == "FID" and not (a.documentos or a.nombre):
        a.documentos = ["fideicomiso"]
    if a.documentos or a.nombre:
        consultar_sueltas(a.documentos, a.nombre, tipo)
    elif tipo:
        p.error("falta el número de documento o --nombre")
    else:
        ejecutar_excel(ARCHIVO_EXCEL)


if __name__ == "__main__":
    main()
