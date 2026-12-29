#!/usr/bin/env python3
"""Comprueba las plantillas, las peticiones, las prácticas y los enlaces de este repositorio.

Desde la raíz del repositorio: python3 comprobar.py
Necesita las bibliotecas python-docx y openpyxl. Sale con código 1 si encuentra errores.
"""

import re
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree

from docx import Document
from docx.oxml.ns import qn
from openpyxl import load_workbook

RAIZ = Path(__file__).resolve().parent
PLANTILLAS = RAIZ / "plantillas"
URL_BRUJULA = "https://files.certidevs.com/downloads/5f34b6db02b27b68/brujula-equipos.zip"

PLANTILLAS_ESPERADAS = {
    "inventario-de-usos": "xlsx",
    "primer-caso": "xlsx",
    "acta-reunion": "docx",
    "politica-de-uso": "docx",
    "tarjeta-revision": "docx",
    "incidente-datos": "docx",
    "cribado-legal": "docx",
    "permisos-agente": "docx",
    "registro-piloto": "xlsx",
    "anuncio-equipo": "docx",
    "taller-45-minutos": "docx",
    "plan-adopcion": "docx",
    "revision-trimestral": "xlsx",
}

# Documentos que abre cada práctica.
PRACTICAS = {
    "01-inventario-y-coste": {"inventario-almendra.xlsx", "precios-2025.txt", "precios-2026.txt"},
    "02-primer-caso": {"casos-almendra.xlsx"},
    "03-politica-y-consultas": {"borrador-politica-almendra.docx", "consultas-equipo.txt"},
    "04-registro-de-incidencias": {"incidencias-semana.xlsx"},
    "05-que-dice-la-ley": {"propuestas-almendra.docx"},
    "06-comparar-ofertas": {"oferta-proveedor-a.pdf", "correo-proveedor-b.txt"},
    "07-medir-el-piloto": {"piloto-recepcion.xlsx", "coste-anual-piloto.xlsx"},
    "08-anuncio-al-equipo": {
        "borrador-anuncio.docx",
        "condiciones-plan-gratuito.txt",
        "preguntas-equipo.txt",
        "puestos-taller.txt",
    },
    "09-plan-a-tres-meses": {"medidas-trimestre.xlsx", "plan-borrador.docx"},
}

# Raya larga, comillas angulares y puntos suspensivos: no se usan en ningún texto del repositorio.
PROHIBIDOS = ("\u2014", "\u00ab", "\u00bb", "\u2026")
# Las casillas de la lista de comprobación (U+2610 a U+2612) no son emojis.
EMOJIS = re.compile("[\U0001f000-\U0001faff\u2600-\u27bf]")
CASILLAS = {0x2610, 0x2611, 0x2612}
# Palabras de programación: quien rellena una plantilla no necesita verlas.
PALABRAS_DE_PROGRAMA = re.compile(r"\b(API|JSON|Python|script|commit|clonar|git|bash|pip)\b", re.IGNORECASE)
NUMERO_DE_VERSION = re.compile(r"\b[vV]\d+(\.\d+)+\b|[Vv]ersión \d")

ERRORES_EXCEL = {"#DIV/0!", "#VALUE!", "#NAME?", "#REF!", "#N/A", "#NUM!", "#NULL!"}
# Funciones que también existen en Google Sheets: las hojas tienen que valer allí.
FUNCIONES_PERMITIDAS = {
    "IF",
    "AND",
    "OR",
    "NOT",
    "ISNUMBER",
    "SUM",
    "SUMPRODUCT",
    "COUNTIF",
    "COUNTIFS",
    "COUNTA",
    "AVERAGEIFS",
    "LEN",
    "ROUND",
    "MIN",
    "MAX",
}
# 17 cm, el ancho útil de un A4 con márgenes de 2 cm, en twips (y un poco de margen por el redondeo).
ANCHO_UTIL = round(17 / 2.54 * 1440) + 10

# Cifras de los ejemplos, con las de su lección. Hoja, celda y valor que tiene que salir.
CIFRAS = {
    "inventario-de-usos-ejemplo.xlsx": [
        ("Inventario", "I5", 4.8),
        ("Inventario", "J5", 48),
        ("Inventario", "J26", 48),
    ],
    "primer-caso-ejemplo.xlsx": [
        ("Casos", "K5", 120),
        ("Casos", "L5", 1),
        ("Casos", "J10", "Parar y consultar"),
        ("Decisión", "B10", 3),
        ("Decisión", "B11", 1),
        ("Decisión", "B12", 4),
    ],
    "registro-piloto-ejemplo.xlsx": [
        ("Cuadro de mando", "B8", 12),
        ("Cuadro de mando", "C8", 7.2),
        ("Cuadro de mando", "D8", 7),
        ("Cuadro de mando", "F8", "Ámbar"),
        ("Cuadro de mando", "B14", 10),
        ("Cuadro de mando", "B15", 10),
        ("Cuadro de mando", "B16", 8),
        ("Cuadro de mando", "B17", 5 / 3),
        ("Cuadro de mando", "B18", "Seguir"),
        ("Cuadro de mando", "B19", "No se cumple"),
        ("Coste", "B17", 1200),
        ("Coste", "B18", 480),
        ("Coste", "B19", 92),
        ("Coste", "C19", 153.33),
        ("Coste", "B20", 1840),
        ("Coste", "B21", 3520),
        ("Coste", "C21", 4746.67),
        ("Retorno", "B13", -1),
        ("Retorno", "C13", 0.6),
        ("Retorno", "D13", 2.2),
        ("Retorno", "B14", "nunca"),
        ("Retorno", "C14", 22.5),
        ("Retorno", "D14", 11.25),
    ],
    "revision-trimestral-ejemplo.xlsx": [
        ("Revisión", "B6", 10),
        ("Revisión", "B7", 10),
        ("Revisión", "B8", 6),
        ("Revisión", "B9", 4),
        ("Revisión", "B10", 0),
        ("Revisión", "B11", 5),
    ],
}

# Lo que enseñan las hojas de las prácticas tal como se entregan, con sus errores puestos a propósito.
CIFRAS_PRACTICAS = {
    "02-primer-caso/casos-almendra.xlsx": [
        ("Casos", "I3", 40),
        ("Casos", "I8", 313),
    ],
    "07-medir-el-piloto/piloto-recepcion.xlsx": [
        ("Borradores", "C8", 60),
        ("Borradores", "D8", 11.75),
        ("Borradores", "E8", 6.83),
        ("Borradores", "F8", 36),
        ("Borradores", "G8", 24),
    ],
    "07-medir-el-piloto/coste-anual-piloto.xlsx": [
        ("Coste", "E2", 1080),
        ("Coste", "E3", 360),
        ("Coste", "E4", 720),
        ("Coste", "E5", 350),
        ("Coste", "E6", 2160),
        ("Ahorro", "B7", 147.6),
        ("Ahorro", "B9", 123.6),
        ("Ahorro", "B10", 3708),
        ("Ahorro", "B11", 1548),
    ],
    "09-plan-a-tres-meses/medidas-trimestre.xlsx": [
        ("Medidas", "H2", "No"),
        ("Medidas", "H3", "Sí"),
        ("Medidas", "H4", "Sí"),
    ],
}

# Cifras que tiene que dar la solución de cada práctica que lleva cuentas.
CIFRAS_SOLUCIONES = {
    "01-inventario-y-coste": ["155 €", "1.860 €", "144 €", "1.728 €", "132 €"],
    "02-primer-caso": ["200", "473", "313"],
    "06-comparar-ofertas": ["1.480,00 €", "1.390,00 €", "1.435,60 €", "1.362,20 €", "73,40 €"],
    "07-medir-el-piloto": ["11,75", "6,83", "36 de 60", "147,6", "4.428 €", "2.510 €", "1.918 €", "1.548 €"],
    "09-plan-a-tres-meses": ["7,2", "64 %", "0,4"],
}


def revisar_texto(nombre, textos, errores):
    """Busca en los textos caracteres prohibidos, emojis, palabras de programación y números de versión."""
    texto = "\n".join(textos)
    for car in PROHIBIDOS:
        if car in texto:
            errores.append(f"{nombre}: contiene el carácter U+{ord(car):04X}")
    if any(ord(emoji) not in CASILLAS for emoji in EMOJIS.findall(texto)):
        errores.append(f"{nombre}: contiene emojis")
    encontrada = PALABRAS_DE_PROGRAMA.search(texto)
    if encontrada:
        errores.append(f"{nombre}: palabra de programación ({encontrada.group(0)})")
    version = NUMERO_DE_VERSION.search(texto)
    if version:
        errores.append(f"{nombre}: parece un número de versión ({version.group(0)})")


def textos_docx(documento):
    """Devuelve los párrafos, las celdas, los encabezados y los pies de un documento de Word."""
    partes = [p.text for p in documento.paragraphs]
    for tabla in documento.tables:
        for fila in tabla.rows:
            for celda in fila.cells:
                partes.append(celda.text)
    for seccion in documento.sections:
        for parrafo in seccion.header.paragraphs + seccion.footer.paragraphs:
            partes.append(parrafo.text)
    return partes


def comprobar_enlaces(ruta, errores):
    """Comprueba que los enlaces de un Markdown a otros ficheros del repositorio llevan a algo que existe."""
    for destino in re.findall(r"\]\(([^)\s]+)\)", ruta.read_text(encoding="utf-8")):
        if destino.startswith(("http://", "https://", "#")):
            continue
        if not (ruta.parent / destino).exists():
            errores.append(f"{ruta.relative_to(RAIZ)}: enlace roto a {destino}")


def comprobar_valores(nombre, valores, esperados, errores):
    """Compara celdas de una hoja con el resultado que tienen que dar."""
    for hoja, celda, esperado in esperados:
        real = valores[hoja][celda].value
        if isinstance(esperado, (int, float)):
            correcto = isinstance(real, (int, float)) and abs(real - esperado) < 0.01
        else:
            correcto = real == esperado
        if not correcto:
            errores.append(f"{nombre}, {hoja} {celda}: sale {real!r} y tiene que salir {esperado!r}")


def comprobar_docx(ruta, ejemplo, errores):
    nombre = ruta.name
    documento = Document(ruta)
    estilos = {p.style.name for p in documento.paragraphs}
    if not any(estilo.startswith("Heading") for estilo in estilos):
        errores.append(f"{nombre}: no usa estilos de título de Word")
    for tabla in documento.tables:
        anchos = [int(g.get(qn("w:w"))) for g in tabla._tbl.tblGrid.findall(qn("w:gridCol"))]
        if sum(anchos) > ANCHO_UTIL:
            errores.append(f"{nombre}: una tabla es más ancha que la página ({sum(anchos)} de {ANCHO_UTIL})")
    textos = textos_docx(documento)
    revisar_texto(nombre, textos, errores)
    if not any(p.text.startswith("Para qué sirve") for p in documento.paragraphs[:3]):
        errores.append(f"{nombre}: falta la línea de para qué sirve al principio")
    pie = " ".join(p.text for seccion in documento.sections for p in seccion.footer.paragraphs)
    esperado = "Ejemplo con datos de Brújula." if ejemplo else "Plantilla de CertiDevs."
    if esperado not in pie:
        errores.append(f"{nombre}: el pie de página no dice '{esperado}'")
    texto = "\n".join(textos)
    if ejemplo and "[" in texto:
        errores.append(f"{nombre}: quedan huecos entre corchetes en el ejemplo")
    if not ejemplo and "[" not in texto:
        errores.append(f"{nombre}: la plantilla vacía no tiene huecos entre corchetes")


def celdas_sin_resultado(ruta):
    """Devuelve las celdas con fórmula que no llevan su resultado guardado en el fichero.

    Un resultado vacío (una cadena vacía) se guarda como texto de tipo str; un número sin valor guardado
    significa que la hoja no se recalculó (openpyxl guarda así las fórmulas).
    """
    espacio = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    relacion = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    faltan = []
    with zipfile.ZipFile(ruta) as zf:
        libro = ElementTree.fromstring(zf.read("xl/workbook.xml"))
        rels = ElementTree.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        destinos = {rel.get("Id"): rel.get("Target") for rel in rels}
        for hoja in libro.iter(espacio + "sheet"):
            destino = destinos[hoja.get(relacion)]
            ruta_hoja = destino[1:] if destino.startswith("/") else "xl/" + destino
            for celda in ElementTree.fromstring(zf.read(ruta_hoja)).iter(espacio + "c"):
                if celda.find(espacio + "f") is None:
                    continue
                valor = celda.find(espacio + "v")
                sin_valor = valor is None or (valor.text is None and celda.get("t") != "str")
                if sin_valor:
                    faltan.append((hoja.get("name"), celda.get("r")))
    return faltan


def comprobar_xlsx(ruta, ejemplo, errores):
    nombre = ruta.name
    libro = load_workbook(ruta)  # con las fórmulas
    valores = load_workbook(ruta, data_only=True)  # con los resultados guardados
    for hoja, celda in celdas_sin_resultado(ruta):
        errores.append(f"{nombre}, hoja {hoja}, celda {celda}: fórmula sin resultado guardado")
    if libro.sheetnames[-1] != "Cómo se rellena":
        errores.append(f"{nombre}: la última hoja tiene que ser Cómo se rellena")
    if not any(ws.data_validations.dataValidation for ws in libro.worksheets):
        errores.append(f"{nombre}: no tiene listas desplegables")
    textos = []
    for ws in valores.worksheets:
        for fila in ws.iter_rows():
            for celda in fila:
                if isinstance(celda.value, str):
                    textos.append(celda.value)
                    if celda.value in ERRORES_EXCEL:
                        errores.append(f"{nombre}, hoja {ws.title}, celda {celda.coordinate}: {celda.value}")
    for ws in libro.worksheets:
        for fila in ws.iter_rows():
            for celda in fila:
                formula = celda.value
                if not (isinstance(formula, str) and formula.startswith("=")):
                    continue
                sin_textos = re.sub(r'"[^"]*"', '""', formula)
                if "_xlfn" in formula:
                    errores.append(f"{nombre}, hoja {ws.title}, celda {celda.coordinate}: función solo de Excel")
                for funcion in re.findall(r"([A-Za-z_][A-Za-z0-9_.]*)\(", sin_textos):
                    if funcion.upper() not in FUNCIONES_PERMITIDAS:
                        errores.append(
                            f"{nombre}, hoja {ws.title}, celda {celda.coordinate}: "
                            f"función {funcion} sin comprobar en Google Sheets"
                        )
    revisar_texto(nombre, textos, errores)
    if ejemplo and any("[" in texto for texto in textos):
        errores.append(f"{nombre}: quedan huecos entre corchetes en el ejemplo")
    comprobar_valores(nombre, valores, CIFRAS.get(nombre, []), errores)


def comprobar_repositorio(errores):
    readme = (RAIZ / "README.md").read_text(encoding="utf-8")
    if URL_BRUJULA not in readme:
        errores.append("README.md: falta el enlace al ZIP de materiales de Brújula")
    enlazados = set(re.findall(r"\]\(([^)\s]+)\)", readme))
    obligatorios = {f"plantillas/{nombre}.{formato}" for nombre, formato in PLANTILLAS_ESPERADAS.items()}
    for destino in sorted((obligatorios | {"peticiones/README.md", "practicas/README.md"}) - enlazados):
        errores.append(f"README.md: no enlaza {destino}")
    for ruta in sorted(RAIZ.rglob("*.md")):
        revisar_texto(ruta.relative_to(RAIZ), [ruta.read_text(encoding="utf-8")], errores)
        comprobar_enlaces(ruta, errores)

    licencia = (RAIZ / "LICENSE").read_text(encoding="utf-8")
    if "MIT" not in licencia or "CertiDevs" not in licencia:
        errores.append("LICENSE: no es la licencia MIT de CertiDevs")


def comprobar_peticiones(errores):
    """Cada petición está en el índice y lleva un bloque de texto para copiar."""
    indice = (RAIZ / "peticiones" / "README.md").read_text(encoding="utf-8")
    for ruta in sorted((RAIZ / "peticiones").glob("*.md")):
        if ruta.name == "README.md":
            continue
        if f"({ruta.name})" not in indice:
            errores.append(f"peticiones/README.md: no enlaza {ruta.name}")
        if "```" not in ruta.read_text(encoding="utf-8"):
            errores.append(f"peticiones/{ruta.name}: no tiene un bloque de texto para copiar")


def comprobar_practicas(errores):
    """Cada práctica tiene sus documentos, su solución y las cifras que dice la solución."""
    carpeta = RAIZ / "practicas"
    indice = (carpeta / "README.md").read_text(encoding="utf-8")
    for carpeta_extra in sorted({p.name for p in carpeta.iterdir() if p.is_dir()} - set(PRACTICAS)):
        errores.append(f"sobra practicas/{carpeta_extra}")
    revisados = 0
    for numero, (nombre, documentos) in enumerate(PRACTICAS.items(), 1):
        practica = carpeta / nombre
        enunciado = (practica / "README.md").read_text(encoding="utf-8")
        solucion = (practica / "soluciones" / "README.md").read_text(encoding="utf-8")
        if f"({nombre}/README.md)" not in indice:
            errores.append(f"practicas/README.md: no enlaza {nombre}")
        if not enunciado.startswith(f"# Práctica {numero}: "):
            errores.append(f"practicas/{nombre}: el título no es el de la práctica {numero}")
        if not solucion.startswith(f"# Solución de la práctica {numero}\n"):
            errores.append(f"practicas/{nombre}: el título de la solución no es el de la práctica {numero}")
        if "(soluciones/README.md)" not in enunciado:
            errores.append(f"practicas/{nombre}: el enunciado no enlaza su solución")
        for cifra in CIFRAS_SOLUCIONES.get(nombre, []):
            if cifra not in solucion:
                errores.append(f"practicas/{nombre}: la solución no da la cifra {cifra}")
        presentes = {p.name for p in practica.iterdir() if p.is_file()} - {"README.md"}
        for documento in sorted(documentos ^ presentes):
            errores.append(f"practicas/{nombre}: falta o sobra {documento}")
        for documento in sorted(documentos & presentes):
            revisados += 1
            if f"`{documento}`" not in enunciado:
                errores.append(f"practicas/{nombre}: el enunciado no nombra {documento}")
            comprobar_documento_de_practica(practica / documento, errores)
    return revisados


def comprobar_documento_de_practica(ruta, errores):
    """Abre un documento de una práctica y mira su texto y, si es una hoja, sus resultados."""
    nombre = str(ruta.relative_to(RAIZ / "practicas"))
    if ruta.suffix == ".txt":
        revisar_texto(nombre, [ruta.read_text(encoding="utf-8")], errores)
    elif ruta.suffix == ".docx":
        revisar_texto(nombre, textos_docx(Document(ruta)), errores)
    elif ruta.suffix == ".pdf":
        if not ruta.read_bytes().startswith(b"%PDF-"):
            errores.append(f"{nombre}: no es un PDF")
    elif ruta.suffix == ".xlsx":
        for hoja, celda in celdas_sin_resultado(ruta):
            errores.append(f"{nombre}, hoja {hoja}, celda {celda}: fórmula sin resultado guardado")
        valores = load_workbook(ruta, data_only=True)
        textos = [c.value for ws in valores.worksheets for f in ws.iter_rows() for c in f if isinstance(c.value, str)]
        for texto in ERRORES_EXCEL & set(textos):
            errores.append(f"{nombre}: hay una celda con {texto}")
        revisar_texto(nombre, textos, errores)
        comprobar_valores(nombre, valores, CIFRAS_PRACTICAS.get(nombre, []), errores)


def comprobar_ficheros(errores):
    for ruta in RAIZ.rglob("*"):
        if ".git" in ruta.parts:
            continue
        if ruta.name.startswith(".~lock") or "__pycache__" in ruta.parts:
            errores.append(f"sobra {ruta.relative_to(RAIZ)}")
    esperados = {f"{n}.{f}" for n, f in PLANTILLAS_ESPERADAS.items()} | {
        f"{n}-ejemplo.{f}" for n, f in PLANTILLAS_ESPERADAS.items()
    }
    presentes = {p.name for p in PLANTILLAS.iterdir()} if PLANTILLAS.exists() else set()
    for archivo in sorted(esperados - presentes):
        errores.append(f"falta plantillas/{archivo}")
    for archivo in sorted(presentes - esperados):
        errores.append(f"sobra plantillas/{archivo}")


def main():
    errores = []
    comprobar_repositorio(errores)
    comprobar_ficheros(errores)
    comprobar_peticiones(errores)
    revisados = comprobar_practicas(errores)
    for nombre, formato in PLANTILLAS_ESPERADAS.items():
        for ejemplo in (False, True):
            archivo = PLANTILLAS / (f"{nombre}-ejemplo.{formato}" if ejemplo else f"{nombre}.{formato}")
            if not archivo.exists():
                continue
            revisados += 1
            try:
                if formato == "docx":
                    comprobar_docx(archivo, ejemplo, errores)
                else:
                    comprobar_xlsx(archivo, ejemplo, errores)
            except Exception as fallo:  # un documento que no se abre cuenta como error
                errores.append(f"{archivo.name}: no se puede abrir ({fallo})")
    for error in errores:
        print(f"ERROR {error}")
    print(f"{revisados} documentos revisados, {len(errores)} errores")
    return 1 if errores else 0


if __name__ == "__main__":
    sys.exit(main())
