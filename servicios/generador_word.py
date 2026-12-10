"""Utilidades OOXML para generar documentos Word conservando la estructura original."""
import copy
import re
from pathlib import Path
from docx import Document
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

_DOCPR_COUNTER = 1000


def _limpiar_prooferr(p_elm):
    for pe in list(p_elm.findall(qn("w:proofErr"))):
        p_elm.remove(pe)


def _texto_de_run(r_elm):
    return "".join(t.text or "" for t in r_elm.findall(qn("w:t")))


def _establecer_texto_run(r_elm, texto):
    ts = r_elm.findall(qn("w:t"))
    if not ts:
        t = OxmlElement("w:t")
        r_elm.append(t)
        ts = [t]
    ts[0].text = texto
    if texto.startswith(" ") or texto.endswith(" "):
        ts[0].set(qn("xml:space"), "preserve")
    elif qn("xml:space") in ts[0].attrib:
        del ts[0].attrib[qn("xml:space")]
    for extra in ts[1:]:
        r_elm.remove(extra)


def _iterar_parrafos_doc(doc):
    for p in doc.paragraphs:
        yield p
    for tabla in doc.tables:
        for fila in tabla.rows:
            for celda in fila.cells:
                for p in celda.paragraphs:
                    yield p


def actualizar_mergefields(doc, valores):
    """Actualiza el texto visible de campos MERGEFIELD conservando sus propiedades y formato."""
    if not valores:
        return
    valores_ci = {k.casefold(): str(v) for k, v in valores.items()}

    for p in _iterar_parrafos_doc(doc):
        p_elm = p._p
        runs = list(p_elm.findall(qn("w:r")))
        estado = "fuera"
        campo_actual = None
        runs_visibles = []

        for r in runs:
            fld = r.find(qn("w:fldChar"))
            if fld is not None:
                tipo = fld.get(qn("w:fldCharType"))
                if tipo == "begin":
                    estado = "instr"
                    campo_actual = ""
                    runs_visibles = []
                    continue
                if tipo == "separate":
                    estado = "valor"
                    continue
                if tipo == "end":
                    if campo_actual:
                        m = re.search(r"MERGEFIELD\s+([^\s\\]+)", campo_actual, re.IGNORECASE)
                        if m:
                            clave = m.group(1).strip().strip('"').casefold()
                            if clave in valores_ci and runs_visibles:
                                _establecer_texto_run(runs_visibles[0], valores_ci[clave])
                                for extra in runs_visibles[1:]:
                                    _establecer_texto_run(extra, "")
                    estado = "fuera"
                    campo_actual = None
                    runs_visibles = []
                    continue

            if estado == "instr":
                instr = r.find(qn("w:instrText"))
                if instr is not None and instr.text:
                    campo_actual += instr.text
            elif estado == "valor":
                if r.find(qn("w:t")) is not None:
                    runs_visibles.append(r)


def reemplazar_en_parrafo(parrafo, reemplazos):
    """Reemplaza texto en un párrafo preservando el formato individual de cada run."""
    if not reemplazos:
        return
    p_elm = parrafo._p
    _limpiar_prooferr(p_elm)

    for viejo, nuevo in reemplazos.items():
        nuevo_str = str(nuevo)
        if not viejo:
            continue

        # 1. Reemplazo directo dentro de un único run.
        hecho = False
        for r in p_elm.findall(qn("w:r")):
            if r.find(qn("w:instrText")) is not None:
                continue
            txt = _texto_de_run(r)
            if viejo in txt:
                _establecer_texto_run(r, txt.replace(viejo, nuevo_str))
                hecho = True
        if hecho:
            continue

        # 2. Si el texto abarca varios runs contiguos, reemplazar solo ese rango de runs.
        while True:
            runs_texto = [
                r
                for r in p_elm.findall(qn("w:r"))
                if r.find(qn("w:instrText")) is None
                and r.find(qn("w:fldChar")) is None
                and r.find(qn("w:t")) is not None
            ]
            fragmentos = [_texto_de_run(r) for r in runs_texto]
            completo = "".join(fragmentos)
            idx = completo.find(viejo)
            if idx == -1:
                break

            fin = idx + len(viejo)
            pos = 0
            primer_afectado = True
            for r, frag in zip(runs_texto, fragmentos):
                r_ini = pos
                r_fin = pos + len(frag)
                pos = r_fin
                if r_fin <= idx or r_ini >= fin:
                    continue
                prefijo = frag[: max(0, idx - r_ini)]
                sufijo = frag[max(0, fin - r_ini) :]
                if primer_afectado:
                    _establecer_texto_run(r, prefijo + nuevo_str + sufijo)
                    primer_afectado = False
                else:
                    _establecer_texto_run(r, prefijo + sufijo)


def reemplazar_en_documento(doc, reemplazos):
    """Aplica reemplazos preservando formato en todos los párrafos y tablas del documento."""
    for p in _iterar_parrafos_doc(doc):
        reemplazar_en_parrafo(p, reemplazos)


def _escribir_celda_preservando_formato(tc_elm, texto):
    lineas = str(texto).split("\n") if texto is not None else [""]
    if not lineas:
        lineas = [""]
    parrafos = list(tc_elm.findall(qn("w:p")))
    if not parrafos:
        return

    while len(parrafos) < len(lineas):
        copia_p = copy.deepcopy(parrafos[-1])
        tc_elm.append(copia_p)
        parrafos.append(copia_p)

    for sobrante in parrafos[len(lineas) :]:
        tc_elm.remove(sobrante)
    parrafos = parrafos[: len(lineas)]

    for p_elm, linea in zip(parrafos, lineas):
        _limpiar_prooferr(p_elm)
        runs = list(p_elm.findall(qn("w:r")))
        if not runs:
            r = OxmlElement("w:r")
            p_elm.append(r)
            _establecer_texto_run(r, linea)
        else:
            _establecer_texto_run(runs[0], linea)
            for extra in runs[1:]:
                p_elm.remove(extra)


def poblar_tabla(tabla, filas, indice_fila_plantilla=1):
    """Puebla una tabla clonando la fila plantilla para mantener bordes, anchos y estilos."""
    tbl = tabla._tbl
    trs = list(tbl.findall(qn("w:tr")))
    if indice_fila_plantilla >= len(trs):
        return

    tr_plantilla = copy.deepcopy(trs[indice_fila_plantilla])
    for tr in trs[indice_fila_plantilla:]:
        tbl.remove(tr)

    datos_filas = filas if filas else [[""] * len(tr_plantilla.findall(qn("w:tc")))]
    for fila in datos_filas:
        nuevo_tr = copy.deepcopy(tr_plantilla)
        celdas = nuevo_tr.findall(qn("w:tc"))
        for tc, valor in zip(celdas, fila):
            _escribir_celda_preservando_formato(tc, valor)
        tbl.append(nuevo_tr)


def insertar_imagen_en_documento(doc, imagen_cfg):
    """Inserta la imagen en el encabezado detrás del texto con tamaño y posición elegidos."""
    global _DOCPR_COUNTER
    if not imagen_cfg:
        return
    if isinstance(imagen_cfg, (str, Path)):
        ruta = Path(imagen_cfg)
        width_ratio = 1.0
        x_ratio = 0.0
        y_ratio = 0.0
    else:
        ruta = Path(imagen_cfg.get("ruta", ""))
        width_ratio = float(imagen_cfg.get("width_ratio", 1.0) or 1.0)
        x_ratio = float(imagen_cfg.get("x_ratio", 0.0) or 0.0)
        y_ratio = float(imagen_cfg.get("y_ratio", 0.0) or 0.0)

    if not ruta.is_file():
        return

    width_ratio = max(0.05, min(width_ratio, 1.0))

    section = doc.sections[0]
    page_w = int(section.page_width)
    page_h = int(section.page_height)
    target_w = max(1, int(round(page_w * width_ratio)))

    header = section.header
    p = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
    run = p.add_run()
    inline = run.add_picture(str(ruta), width=target_w)

    inline_elm = inline._inline
    extent = inline_elm.find(qn("wp:extent"))
    cx = int(extent.get("cx", target_w))
    cy = int(extent.get("cy", 0))

    max_x = max(0, page_w - cx)
    max_y = max(0, page_h - cy)
    x_emu = max(0, min(int(round(x_ratio * page_w)), max_x))
    y_emu = max(0, min(int(round(y_ratio * page_h)), max_y))

    _DOCPR_COUNTER += 1
    docpr_id = _DOCPR_COUNTER
    c_nv = inline_elm.find(qn("wp:cNvGraphicFramePr"))
    graphic = inline_elm.find(qn("a:graphic"))

    anchor_xml = (
        f'<wp:anchor {nsdecls("wp", "a")} '
        f'distT="0" distB="0" distL="0" distR="0" simplePos="0" '
        f'relativeHeight="251658240" behindDoc="1" locked="0" '
        f'layoutInCell="1" allowOverlap="1">'
        f'<wp:simplePos x="0" y="0"/>'
        f'<wp:positionH relativeFrom="page"><wp:posOffset>{x_emu}</wp:posOffset></wp:positionH>'
        f'<wp:positionV relativeFrom="page"><wp:posOffset>{y_emu}</wp:posOffset></wp:positionV>'
        f'<wp:extent cx="{cx}" cy="{cy}"/>'
        f'<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        f'<wp:wrapNone/>'
        f'<wp:docPr id="{docpr_id}" name="ImagenFondo{docpr_id}"/>'
        f'</wp:anchor>'
    )
    anchor = parse_xml(anchor_xml)
    if c_nv is not None:
        anchor.append(copy.deepcopy(c_nv))
    if graphic is not None:
        anchor.append(copy.deepcopy(graphic))

    drawing = inline_elm.getparent()
    drawing.replace(inline_elm, anchor)


# Alias para compatibilidad con llamadas anteriores.
insertar_imagen_ancho_documento = insertar_imagen_en_documento


class GeneradorWord:
    """Wrapper compatible con llamadas simples usando una plantilla DOCX."""

    def __init__(self, plantilla):
        self.plantilla = Path(plantilla)

    def abrir(self):
        return Document(self.plantilla)

    def guardar(self, doc, destino, imagen_cfg=None):
        insertar_imagen_en_documento(doc, imagen_cfg)
        doc.save(destino)
