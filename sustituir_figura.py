#!/usr/bin/env python3
"""
Sustituye una figura de un documento .docx por una imagen nueva.

Uso:
    python sustituir_figura.py documento.docx imagen_nueva.png --figura 3
    python sustituir_figura.py documento.docx imagen_nueva.png --pie "Figura 3"
    python sustituir_figura.py documento.docx --lote cambios.csv
    python sustituir_figura.py documento.docx --listar

- --figura N : sustituye la N-ésima imagen del documento (1 = primera).
- --pie TEXTO: sustituye la imagen cuyo pie de figura contenga TEXTO.
- --lote CSV : sustituye varias figuras de una vez. El CSV lleva las
               columnas figura,pie,imagen; en cada fila se rellena figura
               o pie (no ambos) y la ruta de la imagen nueva. Las rutas
               relativas se buscan junto al CSV. Se acepta coma o punto
               y coma como separador. Todo se valida antes de escribir:
               si una fila falla, no se genera documento.
- --listar   : lista las imágenes del documento con su pie, sin cambiar nada.
- --salida   : nombre del docx resultante (por defecto, <documento>_figura.docx).

Trabaja sobre una copia: el documento original no se toca.
La imagen nueva ocupa el mismo tamaño y posición que la anterior.
Solo usa la biblioteca estándar de Python (zipfile, xml); no necesita
instalar nada. Un .docx es un ZIP: se reemplaza el fichero de imagen
interno (word/media/...) y, si el formato cambia (p. ej. PNG por JPG),
se ajusta la extensión y el tipo de contenido.
"""

import argparse
import csv
import re
import shutil
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
}

EXT_A_TIPO = {
    "png": "image/png",
    "jpg": "image/jpeg",
    "jpeg": "image/jpeg",
    "gif": "image/gif",
    "bmp": "image/bmp",
    "tif": "image/tiff",
    "tiff": "image/tiff",
    "webp": "image/webp",
    "emf": "image/x-emf",
    "wmf": "image/x-wmf",
}


def texto_parrafo(p):
    return "".join(t.text or "" for t in p.iter(f"{{{NS['w']}}}t"))


def imagenes_documento(zf):
    """Devuelve [(rId, ruta_interna, pie)] en orden de aparición."""
    doc = ET.fromstring(zf.read("word/document.xml"))
    rels = ET.fromstring(zf.read("word/_rels/document.xml.rels"))
    destino = {
        rel.get("Id"): rel.get("Target")
        for rel in rels
        if rel.get("Type", "").endswith("/image")
    }
    parrafos = list(doc.iter(f"{{{NS['w']}}}p"))
    resultado = []
    for i, p in enumerate(parrafos):
        for blip in p.iter(f"{{{NS['a']}}}blip"):
            rid = blip.get(f"{{{NS['r']}}}embed")
            if rid not in destino:
                continue
            ruta = destino[rid].lstrip("/")
            if not ruta.startswith("word/"):
                ruta = "word/" + ruta
            pie = ""
            for j in (i + 1, i - 1):  # pie suele ir debajo; si no, encima
                if 0 <= j < len(parrafos):
                    t = texto_parrafo(parrafos[j]).strip()
                    if re.match(r"(?i)figura\b", t):
                        pie = t
                        break
            resultado.append((rid, ruta, pie))
    return resultado



def resolver(imagenes, figura=None, pie=None, donde=""):
    """Localiza una imagen por número o por pie; sale con error si no es única."""
    prefijo = f"{donde}: " if donde else ""
    if figura:
        if not 1 <= figura <= len(imagenes):
            sys.exit(f"{prefijo}el documento tiene {len(imagenes)} imágenes; no hay figura {figura}.")
        return imagenes[figura - 1]
    coincidencias = [im for im in imagenes if pie.lower() in im[2].lower()]
    if len(coincidencias) != 1:
        sys.exit(f"{prefijo}el pie «{pie}» coincide con {len(coincidencias)} figuras; usa figura.")
    return coincidencias[0]


def leer_lote(ruta_csv, imagenes):
    """Lee el CSV de lote y devuelve [(rid, ruta_vieja, pie, imagen_nueva)]."""
    ruta_csv = Path(ruta_csv)
    if not ruta_csv.is_file():
        sys.exit(f"No existe el CSV de lote: {ruta_csv}")
    texto = ruta_csv.read_text(encoding="utf-8-sig")
    primera = texto.splitlines()[0] if texto.splitlines() else ""
    delimitador = ";" if ";" in primera else ","
    lector = csv.DictReader(texto.splitlines(), delimiter=delimitador)
    campos = {(c or "").strip().lower(): c for c in (lector.fieldnames or [])}
    if "imagen" not in campos or not ({"figura", "pie"} & set(campos)):
        sys.exit("El CSV debe llevar las columnas figura,pie,imagen.")
    cambios = []
    for n, fila in enumerate(lector, 2):
        def valor(nombre):
            clave = campos.get(nombre)
            return (fila.get(clave) or "").strip() if clave else ""
        figura_txt, pie, imagen_txt = valor("figura"), valor("pie"), valor("imagen")
        if not (figura_txt or pie or imagen_txt):
            continue
        donde = f"Fila {n} del CSV"
        if bool(figura_txt) == bool(pie):
            sys.exit(f"{donde}: rellena figura o pie, pero no ambos.")
        if not imagen_txt:
            sys.exit(f"{donde}: falta la imagen nueva.")
        figura = None
        if figura_txt:
            try:
                figura = int(figura_txt)
            except ValueError:
                sys.exit(f"{donde}: figura debe ser un número, no «{figura_txt}».")
        rid, ruta_vieja, pie_doc = resolver(imagenes, figura, pie or None, donde)
        nueva = Path(imagen_txt)
        if not nueva.is_absolute():
            nueva = ruta_csv.parent / nueva
        cambios.append((rid, ruta_vieja, pie_doc, nueva, donde))
    if not cambios:
        sys.exit("El CSV de lote no trae ninguna fila de cambio.")
    return cambios


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[1])
    ap.add_argument("documento", help="documento .docx")
    ap.add_argument("imagen", nargs="?", help="imagen nueva (png, jpg, ...)")
    ap.add_argument("--figura", type=int, help="número de imagen a sustituir (1 = primera)")
    ap.add_argument("--pie", help="texto que contiene el pie de la figura")
    ap.add_argument("--lote", help="CSV con varias sustituciones (figura,pie,imagen)")
    ap.add_argument("--listar", action="store_true", help="solo listar las imágenes")
    ap.add_argument("--salida", help="docx resultante")
    args = ap.parse_args()

    docx = Path(args.documento)
    if not docx.is_file():
        sys.exit(f"No existe el documento: {docx}")

    with zipfile.ZipFile(docx) as zf:
        imagenes = imagenes_documento(zf)

    if args.listar:
        if not imagenes:
            print("El documento no tiene imágenes.")
        for n, (rid, ruta, pie) in enumerate(imagenes, 1):
            print(f"{n}. {ruta}" + (f"  —  {pie}" if pie else ""))
        return

    if args.lote:
        if args.imagen or args.figura or args.pie:
            sys.exit("Con --lote no uses imagen, --figura ni --pie: todo va en el CSV.")
        cambios = leer_lote(args.lote, imagenes)
    else:
        if not args.imagen:
            sys.exit("Falta la imagen nueva (o usa --listar / --lote).")
        if bool(args.figura) == bool(args.pie):
            sys.exit("Di qué figura sustituir: --figura N o --pie TEXTO (mira --listar).")
        rid, ruta_vieja, pie = resolver(imagenes, args.figura, args.pie)
        cambios = [(rid, ruta_vieja, pie, Path(args.imagen), "")]

    # Validar todo antes de escribir nada.
    por_ruta = {}      # ruta_vieja -> dict con la sustitución
    rutas_nuevas = {}  # ruta_nueva -> ruta_vieja (detectar colisiones)
    for rid, ruta_vieja, pie, nueva, donde in cambios:
        prefijo = f"{donde}: " if donde else ""
        if not nueva.is_file():
            sys.exit(f"{prefijo}no existe la imagen: {nueva}")
        ext_nueva = nueva.suffix.lower().lstrip(".")
        if ext_nueva not in EXT_A_TIPO:
            sys.exit(f"{prefijo}formato de imagen no admitido: .{ext_nueva}")
        datos = nueva.read_bytes()
        ext_vieja = ruta_vieja.rsplit(".", 1)[-1].lower()
        ruta_nueva = ruta_vieja[: -len(ext_vieja)] + ext_nueva
        if ruta_vieja in por_ruta:
            previo = por_ruta[ruta_vieja]
            if previo["ruta_nueva"] != ruta_nueva or previo["datos"] != datos:
                sys.exit(f"{prefijo}la misma imagen interna ({ruta_vieja}) se "
                         "sustituye por dos imágenes distintas; deja una sola fila.")
            previo["rids"].add(rid)
            continue
        if ruta_nueva in rutas_nuevas:
            sys.exit(f"{prefijo}dos figuras acabarían en el mismo fichero interno "
                     f"({ruta_nueva}); revisa los formatos.")
        rutas_nuevas[ruta_nueva] = ruta_vieja
        por_ruta[ruta_vieja] = {
            "ruta_nueva": ruta_nueva, "ext_nueva": ext_nueva, "datos": datos,
            "rids": {rid}, "pie": pie, "nombre": nueva.name,
        }

    if args.salida:
        salida = Path(args.salida)
    elif args.lote:
        salida = docx.with_name(docx.stem + "_figuras.docx")
    else:
        salida = docx.with_name(docx.stem + "_figura.docx")
    if salida.resolve() == docx.resolve():
        sys.exit("La salida no puede ser el documento original.")

    with zipfile.ZipFile(docx) as zin, zipfile.ZipFile(salida, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            datos = zin.read(item.filename)
            if item.filename in por_ruta:
                cambio = por_ruta[item.filename]
                zout.writestr(cambio["ruta_nueva"], cambio["datos"])
                continue
            if item.filename == "word/_rels/document.xml.rels":
                rels = ET.fromstring(datos)
                for rel in rels:
                    for ruta_vieja, cambio in por_ruta.items():
                        if rel.get("Id") in cambio["rids"] and cambio["ruta_nueva"] != ruta_vieja:
                            rel.set("Target", cambio["ruta_nueva"][len("word/"):])
                datos = ET.tostring(rels, xml_declaration=True, encoding="UTF-8")
            if item.filename == "[Content_Types].xml":
                ct = ET.fromstring(datos)
                for cambio in por_ruta.values():
                    if not any(d.get("Extension") == cambio["ext_nueva"] for d in ct):
                        ET.SubElement(ct, f"{{{NS['ct']}}}Default",
                                      {"Extension": cambio["ext_nueva"],
                                       "ContentType": EXT_A_TIPO[cambio["ext_nueva"]]})
                datos = ET.tostring(ct, xml_declaration=True, encoding="UTF-8")
            zout.writestr(item, datos)

    for ruta_vieja, cambio in por_ruta.items():
        print(f"Sustituida {ruta_vieja} por {cambio['nombre']}"
              + (f" ({cambio['pie']})" if cambio['pie'] else ""))
    print(f"Documento nuevo: {salida}  (el original no se ha tocado)")

if __name__ == "__main__":
    main()
