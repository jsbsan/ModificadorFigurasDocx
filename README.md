# Sustituir figura en un documento DOCX

Script en Python que sustituye una figura de un documento `.docx` por una
imagen nueva, manteniendo el tamaño y la posición de la figura original.
Trabaja sobre una copia: el documento original no se toca.

Solo usa la biblioteca estándar de Python (3.8+); no hay que instalar nada.
Un `.docx` es un ZIP: el script reemplaza el fichero de imagen interno
(`word/media/...`) y, si el formato cambia (p. ej. PNG por JPG), ajusta la
extensión, la relación y el tipo de contenido.

## Uso

Listar las imágenes del documento con su pie de figura:

```bash
python sustituir_figura.py memoria.docx --listar
```

Sustituir por número de imagen (1 = primera):

```bash
python sustituir_figura.py memoria.docx nueva.png --figura 3
```

Sustituir por el texto del pie de figura:

```bash
python sustituir_figura.py memoria.docx nueva.jpg --pie "Figura 3"
```

El resultado se guarda como `<documento>_figura.docx`; con `--salida`
puedes elegir otro nombre.

## Notas

- Formatos de imagen admitidos: PNG, JPG, GIF, BMP, TIFF, WEBP, EMF, WMF.
- La imagen nueva ocupa el mismo marco que la anterior. Si su proporción
  es distinta, se deformará: conviene preparar la imagen con la misma
  proporción que la figura original.
- Si la misma imagen aparece varias veces en el documento, se sustituyen
  todas sus apariciones, porque comparten el mismo fichero interno.
- El pie de figura se busca en el párrafo siguiente a la imagen (o el
  anterior) cuando empieza por «Figura».
