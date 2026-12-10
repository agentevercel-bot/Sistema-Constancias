"""Exportación individual, ZIP y documento combinado preservando la estructura original."""
import copy
import re
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


def _combinar_documentos(archivos, destino):
    """Combina documentos que comparten plantilla usando salto de página antes de cada copia."""
    master = Document(archivos[0])
    body_master = master.element.body
    sect_pr_master = body_master.find(qn("w:sectPr"))

    for ruta in archivos[1:]:
        doc = Document(ruta)
        elementos = [
            copy.deepcopy(el)
            for el in doc.element.body
            if el.tag != qn("w:sectPr")
        ]
        # Aplicar pageBreakBefore al primer párrafo del documento agregado
        # para evitar páginas en blanco adicionales.
        primer_p = next((el for el in elementos if el.tag == qn("w:p")), None)
        if primer_p is not None:
            p_pr = primer_p.find(qn("w:pPr"))
            if p_pr is None:
                p_pr = OxmlElement("w:pPr")
                primer_p.insert(0, p_pr)
            if p_pr.find(qn("w:pageBreakBefore")) is None:
                p_pr.append(OxmlElement("w:pageBreakBefore"))

        for el in elementos:
            if sect_pr_master is not None:
                sect_pr_master.addprevious(el)
            else:
                body_master.append(el)

    master.save(destino)


class Exportador:
    def __init__(self, plantilla, carpeta_salida):
        self.plantilla = Path(plantilla)
        self.salida = Path(carpeta_salida)

    def generar(
        self,
        constancia,
        destinatarios,
        params,
        detalles_por_destinatario,
        imagen_cfg,
        excel_dir,
    ):
        self.salida.mkdir(parents=True, exist_ok=True)
        archivos = []

        for dest in destinatarios:
            nombre = self._nombre(dest) + ".docx"
            ruta = self.salida / nombre
            detalle = (detalles_por_destinatario or {}).get(dest)
            constancia.generar(
                plantilla=constancia.ruta_plantilla(self.plantilla.parent),
                destino=ruta,
                destinatario=dest,
                params=params,
                detalle_editado=detalle,
                imagen_cfg=imagen_cfg,
                excel_dir=excel_dir,
            )
            archivos.append(ruta)

        combinado = self.salida / f"{self._nombre(constancia.id)}_Todas.docx"
        _combinar_documentos(archivos, combinado)

        zip_path = self.salida / f"{self._nombre(constancia.id)}_Individuales.zip"
        with ZipFile(zip_path, "w", ZIP_DEFLATED) as z:
            for ruta in archivos:
                z.write(ruta, ruta.name)
        return combinado, zip_path

    @staticmethod
    def _nombre(texto):
        return re.sub(r"[^A-Za-z0-9_-]+", "_", str(texto)).strip("_") or "constancia"
