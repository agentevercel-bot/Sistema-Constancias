"""Constancia de Asignación de Unidades de Aprendizaje usando AsignacionMateria sin modificar."""
import math
import re
from pathlib import Path
import pandas as pd
from docx import Document
from docx.oxml.ns import qn

from config import ROOT
from constancias.base import CampoParametro, ColumnaDetalle, ConstanciaBase
from servicios.bridge import PuenteAsignacion
from servicios.generador_word import (
    actualizar_mergefields,
    poblar_tabla,
    reemplazar_en_documento,
)

_PREFIJOS_PROGRAMA = {
    "DCIN": "Doctorado en Ciencias de la Ingeniería",
    "DCT": "Doctorado en Ciencias, Tecnología Biomédica y Control",
    "MIAA": "Maestría en Inteligencia Artificial Aplicada",
    "MSC": "Maestría en Ciencias de la Ingeniería",
    "MSU": "Maestría en Ingeniería de la Cadena de Suministro",
    "MVT": "Maestría en Movilidad y Transporte",
}


def _es_femenino(genero) -> bool:
    return str(genero or "").strip().lower() in ("m", "f", "mujer", "femenino", "femenina")


def _nombre_programa(clave_materia: str, codigo_programa: str = "") -> str:
    referencia = str(clave_materia or codigo_programa or "").strip().upper()
    m = re.match(r"^[A-Z]+", referencia)
    if m and m.group(0) in _PREFIJOS_PROGRAMA:
        return _PREFIJOS_PROGRAMA[m.group(0)]
    return str(codigo_programa or "").strip()


def _compactar_espacios_si_crece_tabla(doc, filas_tabla):
    """Mantiene la constancia en una sola página cuando hay 2+ materias sin alterar el diseño."""
    # Eliminar siempre los párrafos vacíos finales tras 'c.c.p. Archivo.' para evitar hoja extra.
    while doc.paragraphs and not doc.paragraphs[-1].text.strip():
        p_elm = doc.paragraphs[-1]._p
        p_elm.getparent().remove(p_elm)

    if len(filas_tabla) <= 1:
        return

    # Calcular líneas extra que añade la tabla por encima de 1 fila estándar (~3 líneas).
    lineas_tabla = sum(
        max(
            2,
            math.ceil(len(str(f[0])) / 12),
            math.ceil(len(str(f[2])) / 30),
            len(str(f[3]).splitlines()),
        )
        for f in filas_tabla
    )
    lineas_extra = max(0, lineas_tabla - 3)
    if lineas_extra == 0:
        return

    # Recorrer el cuerpo XML para que las tablas separen los grupos de párrafos vacíos.
    grupos_vacio = []
    actual = []
    for child in doc.element.body:
        if child.tag == qn("w:p"):
            txt = "".join(t.text or "" for t in child.iter(qn("w:t"))).strip()
            if not txt:
                actual.append(child)
            else:
                if actual:
                    grupos_vacio.append(actual)
                    actual = []
        elif child.tag == qn("w:tbl"):
            if actual:
                grupos_vacio.append(actual)
                actual = []
    if actual:
        grupos_vacio.append(actual)

    # Grupos esperados: [P1(1), P3-4(2), P9-10(2), P12-13(2), P14-16(3), P21-24(4 firma), P27-29(3)]
    por_eliminar = []
    if len(grupos_vacio) >= 7:
        por_eliminar.extend(grupos_vacio[-1][1:])  # P27-29 -> dejar 1
        por_eliminar.extend(grupos_vacio[-3][1:])  # P14-16 -> dejar 1
        por_eliminar.extend(grupos_vacio[-4][1:])  # P12-13 -> dejar 1
        por_eliminar.extend(grupos_vacio[-5][1:])  # P9-10  -> dejar 1
        por_eliminar.extend(grupos_vacio[-6][1:])  # P3-4   -> dejar 1
        por_eliminar.extend(grupos_vacio[-2][2:])  # P21-24 -> dejar 2 primero
        por_eliminar.extend(grupos_vacio[0])       # P1     -> solo si faltan más líneas
        por_eliminar.extend(grupos_vacio[-2][1:2]) # P22    -> dejar 1 de firma si hay 5+ materias
        por_eliminar.extend(grupos_vacio[-1][:1])  # P27    -> solo en casos extremos
        por_eliminar.extend(grupos_vacio[-3][:1])  # P14    -> solo en casos extremos
    else:
        for grp in reversed(grupos_vacio):
            por_eliminar.extend(grp[1:])

    meta = lineas_extra + 2
    for p_elm in por_eliminar[:meta]:
        parent = p_elm.getparent()
        if parent is not None:
            parent.remove(p_elm)


class ConstanciaAsignacionMateria(ConstanciaBase):
    id = "asignacion_materia"
    nombre = "Asignación de materia"
    archivo_plantilla = "constancia ASIGNACION MATERIA.docx"
    titulo_destinatarios = "Profesores"

    def __init__(self):
        self._puente = None

    def _obtener_puente(self) -> PuenteAsignacion:
        if self._puente is None:
            self._puente = PuenteAsignacion(ROOT / "AsignacionMateria.py", ROOT)
        return self._puente

    def _leer_profesores(self, excel_dir: Path) -> list[str]:
        ruta = Path(excel_dir) / "profesores.xlsx"
        if not ruta.exists():
            return []
        df = pd.read_excel(ruta, sheet_name="Profesores_Posgrado")
        return sorted(df["nombre"].dropna().astype(str).unique().tolist())

    def cargar_destinatarios(self, excel_dir: Path) -> list[str]:
        return self._leer_profesores(excel_dir)

    def campos_parametros(self, excel_dir: Path) -> list[CampoParametro]:
        nombres = self._leer_profesores(excel_dir)
        coord_defecto = (
            "LOZA HERNANDEZ LOURDES"
            if "LOZA HERNANDEZ LOURDES" in nombres
            else (nombres[0] if nombres else "")
        )
        return [
            CampoParametro(
                clave="coordinador",
                etiqueta="Coordinador(a) de Estudios Avanzados",
                tipo="profesor_combo",
                valor_defecto=coord_defecto,
                opciones=nombres,
            ),
            CampoParametro(
                clave="periodo",
                etiqueta="Periodo (ej. 2026B)",
                tipo="texto",
                valor_defecto="2026B",
            ),
            CampoParametro(
                clave="fecha",
                etiqueta="Fecha del oficio",
                tipo="fecha",
                valor_defecto="11 de agosto de 2026",
            ),
        ]

    def columnas_detalle(self) -> list[ColumnaDetalle]:
        return [
            ColumnaDetalle("clave", "Clave", ancho=9, editable=False),
            ColumnaDetalle("unidad", "Unidad de aprendizaje", ancho=22, editable=False),
            ColumnaDetalle("programa", "Programa", ancho=22, editable=True),
            ColumnaDetalle("horario", "Horario", ancho=14, editable=True),
        ]

    def cargar_detalle(self, destinatario: str, params: dict, excel_dir: Path) -> list[dict]:
        if not destinatario:
            return []
        coordinador = params.get("coordinador", "") or destinatario
        periodo = (params.get("periodo", "2026B") or "2026B").strip()
        datos = self._obtener_puente().obtener(destinatario, coordinador, periodo)
        filas = []
        for i in range(len(datos.nombres_materia)):
            clave = str(datos.claves_programa[i]) if i < len(datos.claves_programa) else ""
            prog_raw = str(datos.programa[i]) if i < len(datos.programa) else ""
            unidad = str(datos.nombres_materia[i])
            filas.append(
                {
                    "programa": _nombre_programa(clave, prog_raw),
                    "clave": clave,
                    "unidad": unidad,
                    "horario": "",
                }
            )
        return filas

    def construir_documento(
        self,
        plantilla: Path,
        destinatario: str,
        params: dict,
        detalle_editado: list[dict] | None,
        excel_dir: Path,
    ) -> Document:
        coordinador = (params.get("coordinador") or "").strip()
        periodo = (params.get("periodo") or "2026B").strip()
        fecha = (params.get("fecha") or "11 de agosto de 2026").strip()

        datos = self._obtener_puente().obtener(destinatario, coordinador, periodo)

        prof_fem = _es_femenino(datos.genero_profesor)
        coord_fem = _es_femenino(datos.genero_coordinador)

        prefijo_prof = "DRA. " if prof_fem else "DR. "
        rol_prof = "PROFESORA" if prof_fem else "PROFESOR"
        prefijo_suscribe = "La" if coord_fem else "El"
        titulo_coord = "Dra." if coord_fem else "Dr."
        nombre_coord = f"{titulo_coord} {coordinador.title()}"
        cargo_coord = (
            "Coordinadora de Estudios Avanzados"
            if coord_fem
            else "Coordinador de Estudios Avanzados"
        )

        doc = Document(plantilla)

        actualizar_mergefields(
            doc,
            {
                "genero": rol_prof,
                "Prefijo": prefijo_suscribe,
                "Coordinador": nombre_coord,
                "Cargo": cargo_coord,
            },
        )

        reemplazar_en_documento(
            doc,
            {
                "11 de agosto de 2026": fecha,
                "DR. ": prefijo_prof,
                "JOSÉ ANTONIO HERNÁNDEZ SERVIN": str(destinatario).strip(),
                "Dra. Lourdes Loza Hernández": nombre_coord,
                "Coordinadora de Estudios Avanzados": cargo_coord,
                "2026B": periodo,
            },
        )

        if detalle_editado is not None:
            filas_tabla = [
                [
                    item.get("programa", ""),
                    item.get("clave", ""),
                    item.get("unidad", ""),
                    item.get("horario", ""),
                ]
                for item in detalle_editado
            ]
        else:
            filas_tabla = []
            for i in range(len(datos.nombres_materia)):
                clave = str(datos.claves_programa[i]) if i < len(datos.claves_programa) else ""
                prog_raw = str(datos.programa[i]) if i < len(datos.programa) else ""
                unidad = str(datos.nombres_materia[i])
                filas_tabla.append(
                    [_nombre_programa(clave, prog_raw), clave, unidad, ""]
                )

        if doc.tables:
            poblar_tabla(doc.tables[0], filas_tabla, indice_fila_plantilla=1)

        _compactar_espacios_si_crece_tabla(doc, filas_tabla)
        return doc
