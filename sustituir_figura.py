#!/usr/bin/env python3
"""
Sustituye una figura de un documento .docx por una imagen nueva.

Uso:
    python sustituir_figura.py documento.docx imagen_nueva.png --figura 3
    python sustituir_figura.py documento.docx imagen_nueva.png --pie "Figura 3"
    python sustituir_figura.py documento.docx --listar

- --figura N : sustituye la N-ésima imagen del documento (1 = primera).
- --pie TEXTO: sustituye la imagen cuyo pie de figura contenga TEXTO.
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


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[1])
    ap.add_argument("documento", help="documento .docx")
    ap.add_argument("imagen", nargs="?", help="imagen nueva (png, jpg, ...)")
    ap.add_argument("--figura", type=int, help="número de imagen a sustituir (1 = primera)")
    ap.add_argument("--pie", help="texto que contiene el pie de la figura")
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

    if not args.imagen:
        sys.exit("Falta la imagen nueva (o usa --listar).")
    nueva = Path(args.imagen)
    if not nueva.is_file():
        sys.exit(f"No existe la imagen: {nueva}")
    ext_nueva = nueva.suffix.lower().lstrip(".")
    if ext_nueva not in EXT_A_TIPO:
        sys.exit(f"Formato de imagen no admitido: .{ext_nueva}")

    if args.figura:
        if not 1 <= args.figura <= len(imagenes):
            sys.exit(f"El documento tiene {len(imagenes)} imágenes; no hay figura {args.figura}.")
        rid, ruta_vieja, pie = imagenes[args.figura - 1]
    elif args.pie:
        coincidencias = [im for im in imagenes if args.pie.lower() in im[2].lower()]
        if len(coincidencias) != 1:
            sys.exit(f"El pie «{args.pie}» coincide con {len(coincidencias)} figuras; usa --figura.")
        rid, ruta_vieja, pie = coincidencias[0]
    else:
        sys.exit("Di qué figura sustituir: --figura N o --pie TEXTO (mira --listar).")

    ext_vieja = ruta_vieja.rsplit(".", 1)[-1].lower()
    ruta_nueva = ruta_vieja[: -len(ext_vieja)] + ext_nueva
    salida = Path(args.salida) if args.salida else docx.with_name(docx.stem + "_figura.docx")
    datos_imagen = nueva.read_bytes()

    with zipfile.ZipFile(docx) as zin, zipfile.ZipFile(salida, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            datos = zin.read(item.filename)
            if item.filename == ruta_vieja:
                # La imagen nueva ocupa el sitio de la vieja (con su extensión).
                zout.writestr(ruta_nueva, datos_imagen)
                continue
            if ruta_nueva != ruta_vieja and item.filename == "word/_rels/document.xml.rels":
                rels = ET.fromstring(datos)
                for rel in rels:
                    if rel.get("Id") == rid:
                        rel.set("Target", ruta_nueva[len("word/"):])
                datos = ET.tostring(rels, xml_declaration=True, encoding="UTF-8")
            if ruta_nueva != ruta_vieja and item.filename == "[Content_Types].xml":
                ct = ET.fromstring(datos)
                if not any(d.get("Extension") == ext_nueva for d in ct):
                    ET.SubElement(ct, f"{{{NS['ct']}}}Default",
                                  {"Extension": ext_nueva, "ContentType": EXT_A_TIPO[ext_nueva]})
                    datos = ET.tostring(ct, xml_declaration=True, encoding="UTF-8")
            zout.writestr(item, datos)

    print(f"Sustituida {ruta_vieja} por {nueva.name}" + (f" ({pie})" if pie else ""))
    print(f"Documento nuevo: {salida}  (el original no se ha tocado)")


if __name__ == "__main__":
    main()
