# Buscador de CIIU

Completa los CIIU vacíos de un Excel de solicitudes, buscándolos en el RUES (registro mercantil)
por tipo y número de identificación. También permite consultar un solo cliente desde la terminal.

**El Excel original nunca se modifica**: el resultado queda en una copia con el mismo formato.

## 1. Qué se necesita

- Python 3.9 o superior. **No usa librerías externas**, no hay que ejecutar `pip install`.
- Salida a internet por HTTPS hacia `www.datos.gov.co`.
- Estos dos archivos en la misma carpeta: `buscar_ciiu.py` y `tabla_ciiu_sfc.csv`.

Para comprobar que Python está instalado (debe responder con la versión):

```powershell
py --version
```

## 2. Prueba rápida, sin cambiar nada

El programa viene apuntando a `ejemplo_solicitudes.xlsx`, que tiene 9 solicitudes inventadas con
empresas y entidades públicas.

**Paso 1.** Abra una terminal en la carpeta del proyecto:

```powershell
cd "C:\Users\sergi\OneDrive\Documents\GitHub\buscador ciiu"
```

**Paso 2.** Ejecute el programa:

```powershell
py buscar_ciiu.py
```

**Paso 3.** Debe aparecer esto:

```text
9 solicitudes, 8 sin CIIU. Consultando...

Resultado de las solicitudes sin CIIU:
  COMPLETADO: 3
  COMPLETADO - REVISAR: 2
  SIN COMPLETAR: 3
```

**Paso 4.** Abra los dos archivos nuevos que quedaron en la carpeta y compare con esta tabla:

| Fila | Solicitud | CIIU esperado | Por qué |
|---|---|---|---|
| 2 | NIT de Bancolombia | 6412 | Está activa en el RUES |
| 3 | NIT de Ecopetrol | 0610 | Está activa en el RUES |
| 4 | NIT de Alpina | 1040 | Está activa en el RUES |
| 5 | NIT de Almacenes Éxito | 4711 | Ya lo tenía: no se toca |
| 6 | NIT de una empresa cancelada | 7490 | Matrícula cancelada: queda para revisar |
| 7 | NIT de la DIAN | vacío | Las entidades públicas no están en el RUES |
| 8 | Fideicomiso | 6431 | Regla fija, no viene del RUES: queda para revisar |
| 9 | Sociedad extranjera sin NIT | vacío | El RUES no guarda ese número |
| 10 | Cédula de relleno 99999999 | vacío | Figura con varios titulares: es dudoso y solo se informa en el reporte |

Los datos del RUES cambian con el tiempo; si una empresa actualiza su matrícula, su resultado
puede variar.

## 3. Usarlo con su Excel

**Paso 1.** Abra `buscar_ciiu.py` y, en la sección CONFIGURACIÓN, escriba la ruta de su archivo:

```python
ARCHIVO_EXCEL = r"C:\Users\usuario\Documents\solicitudes.xlsx"
```

**Paso 2.** Revise que el Excel:

- sea `.xlsx` o `.xlsm`, sin contraseña;
- tenga las columnas `TIPO_IDENTIFICACION_CLIENTE`, `NUMERO_IDENTIFICACION_CLIENTE` y `CIIU`.
  Pueden estar en cualquier posición y haber más columnas. Si se llaman distinto, cambie el
  nombre en CONFIGURACIÓN.

**Paso 3.** Ejecute `py buscar_ciiu.py`. Junto a su archivo aparecerán:

| Archivo | Contenido |
|---|---|
| `solicitudes_con_ciiu_FECHA.xlsx` | Copia de su Excel con los CIIU encontrados |
| `solicitudes_con_ciiu_FECHA_reporte.csv` | Una línea por cada fila que no tenía CIIU, con el origen del código o el motivo por el que falta |

**Paso 4.** En el reporte, filtre la columna `resultado`:

| Resultado | Qué hacer |
|---|---|
| `COMPLETADO` | Matrícula activa. En personas naturales, confirme que ese negocio sea su actividad principal |
| `COMPLETADO - REVISAR` | Se escribió, pero lea `observacion` antes de usarlo |
| `SIN COMPLETAR` | La celda sigue vacía; `observacion` dice por qué |

**Prueba recomendada:** tome 20 o 30 solicitudes **cuyo CIIU ya conoce**, borre el CIIU en una
copia del archivo, ejecute el programa y compare. Así sabrá cuántas encuentra y cuántas acierta.

### Qué hace con cada tipo de identificación

| `TIPO_IDENTIFICACION_CLIENTE` | Código SFC | Qué hace |
|---|---|---|
| NIT | 3 | Busca en el RUES |
| Cédula y otros documentos de persona | 1, 2, 4, 5, 9, 10, 11 | Busca en el RUES, exigiendo ese tipo de documento |
| Fideicomiso | 8 | Escribe 6431, marcado para revisar. Se apaga con `FIDEICOMISO_6431 = False` |
| Sociedad extranjera sin NIT en Colombia | 7, 17, 18 | No se puede por número: queda en el reporte |

Acepta el nombre o el código, con o sin tildes y mayúsculas.

## 4. Consultar uno solo

| Quiero consultar por | Escribo |
|---|---|
| NIT | `py buscar_ciiu.py 890903938 --tipo nit` |
| Cédula | `py buscar_ciiu.py 52000000 --tipo cedula` |
| Fideicomiso | `py buscar_ciiu.py --tipo fideicomiso` |
| Sociedad extranjera sin NIT | `py buscar_ciiu.py --tipo extranjera --nombre "PAE Government Services Inc"` |

Por ejemplo, el NIT de Bancolombia responde:

```text
890903938  ->  CIIU 6412  Bancos comerciales
   confianza: ALTA
   requiere_revision: NO
   fuente: RUES
```

A diferencia del Excel, la consulta suelta por NIT o nombre usa también otras fuentes de
datos.gov.co, por eso puede encontrar entidades como la DIAN.

## 5. Pruebas automáticas

Sirven para confirmar que nada se dañó después de cambiar el código. Necesitan internet:

```powershell
py -m unittest
```

Al final debe decir `OK`. Si dice `FAILED`, el texto de arriba indica qué falló.

## 6. Si algo sale mal

| Mensaje | Solución |
|---|---|
| `py` no se reconoce | Instale Python o abra una terminal nueva |
| `can't open file ... buscar_ciiu.py` | La terminal está en otra carpeta: use `cd` (sección 2, paso 1) |
| `No encuentro el archivo` | Revise la ruta en `ARCHIVO_EXCEL` y que conserve la `r` antes de las comillas |
| `No encontré una hoja que tenga juntas las columnas` | Los títulos no coinciden: ajuste `COLUMNA_TIPO`, `COLUMNA_NUMERO` o `COLUMNA_CIIU` |
| `Sin acceso a ...` | Cierre el archivo en Excel y repita |
| `no es un .xlsx/.xlsm válido, o tiene contraseña` | Guárdelo desde Excel como "Libro de Excel (.xlsx)", sin contraseña |
| `ATENCIÓN: fallaron consultas` | Falló la conexión o el servicio: ejecute de nuevo. Si persiste, pida que permitan `www.datos.gov.co` |

## 7. Límites que conviene conocer

- Empleados, pensionados e independientes sin matrícula mercantil no están en el RUES. Sus códigos
  (0010 asalariado, 0020 pensionado, 0090 rentista) dependen de la ocupación, que el programa no usa.
- Un empleado que además tiene un negocio saldrá con el CIIU del negocio, aunque no sea su
  actividad principal.
- Los números consultados se envían a datos.gov.co. Confirme que su entidad lo permite.
- No suba archivos con datos de clientes al repositorio. `.gitignore` excluye los Excel y CSV,
  salvo los propios del proyecto.
- El DANE adoptó la CIIU Rev. 5 en agosto de 2026. Cuando la SFC publique su nueva tabla, reemplace
  `tabla_ciiu_sfc.csv`; los códigos hallados en Rev. 4 habrá que homologarlos.

## 8. Archivos del proyecto

| Archivo | Para qué sirve |
|---|---|
| `buscar_ciiu.py` | El programa. Al inicio tiene la configuración y un mapa del código |
| `tabla_ciiu_sfc.csv` | Códigos CIIU que acepta la SFC (Rev. 4 A.C., actualización 2022) |
| `ejemplo_solicitudes.xlsx` | Excel de prueba, sin datos de clientes |
| `test_buscar_ciiu.py`, `test_excel.py` | Pruebas automáticas; no se necesitan para usar el programa |
