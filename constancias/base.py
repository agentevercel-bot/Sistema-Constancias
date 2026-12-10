"""Base extensible para acoplar distintos tipos de constancias."""
from dataclasses import dataclass, field
from pathlib import Path
import pandas as pd
from docx import Document
from servicios.generador_word import (
    actualizar_mergefields,
    insertar_imagen_en_documento,
    reemplazar_en_documento,
)


@dataclass
class CampoParametro:
    clave: str
    etiqueta: str
    tipo: str = "texto"  # "texto", "profesor_combo", "combo"
    valor_defecto: str = ""
    opciones: list[str] = field(default_factory=list)


@dataclass
class ColumnaDetalle:
    clave: str
    etiqueta: str
    ancho: int = 18
    editable: bool = True


class ConstanciaBase:
    """Contrato común para cualquier tipo de constancia del sistema.

    Para acoplar una nueva constancia:
    1. Coloca la plantilla .docx en Formatos_Constancias/.
    2. Crea una subclase de ConstanciaBase (o ConstanciaPlantillaSimple) en constancias/.
    3. Regístrala en REGISTRO_CONSTANCIAS dentro de constancias/__init__.py.
    """

    id: str = ""
    nombre: str = ""
    archivo_plantilla: str = ""
    titulo_destinatarios: str = "Destinatarios"

    def ruta_plantilla(self, formatos_dir: Path) -> Path:
        return Path(formatos_dir) / self.archivo_plantilla

    def cargar_destinatarios(self, excel_dir: Path) -> list[str]:
        return []

    def campos_parametros(self, excel_dir: Path) -> list[CampoParametro]:
        return []

    def columnas_detalle(self) -> list[ColumnaDetalle]:
        return []

    def cargar_detalle(self, destinatario: str, params: dict, excel_dir: Path) -> list[dict]:
        return []

    def construir_documento(
        self,
        plantilla: Path,
        destinatario: str,
        params: dict,
        detalle_editado: list[dict] | None,
        excel_dir: Path,
    ) -> Document:
        raise NotImplementedError

    def generar(
        self,
        plantilla: Path,
        destino: Path,
        destinatario: str,
        params: dict,
        detalle_editado: list[dict] | None,
        imagen_cfg: dict | None,
        excel_dir: Path,
    ):
        doc = self.construir_documento(plantilla, destinatario, params, detalle_editado, excel_dir)
        insertar_imagen_en_documento(doc, imagen_cfg)
        doc.save(destino)


class ConstanciaPlantillaSimple(ConstanciaBase):
    """Atajo declarativo para nuevas constancias basadas en Excel + marcadores o MERGEFIELD."""

    excel_archivo: str = ""
    hoja_excel: str = ""
    columna_destinatario: str = "nombre"
    mapa_columnas: dict[str, str] = {}
    mapa_parametros: dict[str, str] = {}
    mergefields_desde_excel: dict[str, str] = {}

    def _leer_df(self, excel_dir: Path) -> pd.DataFrame:
        ruta = Path(excel_dir) / self.excel_archivo
        if not ruta.exists():
            return pd.DataFrame()
        hoja = self.hoja_excel or 0
        return pd.read_excel(ruta, sheet_name=hoja)

    def cargar_destinatarios(self, excel_dir: Path) -> list[str]:
        df = self._leer_df(excel_dir)
        if df.empty or self.columna_destinatario not in df.columns:
            return []
        return sorted(df[self.columna_destinatario].dropna().astype(str).unique().tolist())

    def construir_documento(
        self,
        plantilla: Path,
        destinatario: str,
        params: dict,
        detalle_editado: list[dict] | None,
        excel_dir: Path,
    ) -> Document:
        doc = Document(plantilla)
        df = self._leer_df(excel_dir)
        fila = {}
        if not df.empty and self.columna_destinatario in df.columns:
            coincidencias = df[df[self.columna_destinatario].astype(str) == str(destinatario)]
            if not coincidencias.empty:
                fila = coincidencias.iloc[0].to_dict()

        reemplazos = {}
        for marcador, col in self.mapa_columnas.items():
            val = fila.get(col, "")
            reemplazos[marcador] = "" if pd.isna(val) else str(val)
        for marcador, clave_param in self.mapa_parametros.items():
            reemplazos[marcador] = str(params.get(clave_param, ""))

        mf = {}
        for campo_mf, col in self.mergefields_desde_excel.items():
            val = fila.get(col, "")
            mf[campo_mf] = "" if pd.isna(val) else str(val)

        actualizar_mergefields(doc, mf)
        reemplazar_en_documento(doc, reemplazos)
        return doc


class ConstanciaDocxGenerica(ConstanciaBase):
    """Permite usar automáticamente cualquier .docx nuevo colocado en Formatos_Constancias."""

    def __init__(self, archivo_plantilla: str):
        self.archivo_plantilla = archivo_plantilla
        stem = Path(archivo_plantilla).stem
        self.id = f"plantilla_{stem.lower().replace(' ', '_')}"
        self.nombre = f"{stem} (plantilla libre)"
        self.titulo_destinatarios = "Destinatarios (profesores)"

    def cargar_destinatarios(self, excel_dir: Path) -> list[str]:
        ruta = Path(excel_dir) / "profesores.xlsx"
        if not ruta.exists():
            return []
        df = pd.read_excel(ruta, sheet_name="Profesores_Posgrado")
        return sorted(df["nombre"].dropna().astype(str).unique().tolist())

    def campos_parametros(self, excel_dir: Path) -> list[CampoParametro]:
        return [
            CampoParametro("fecha", "Fecha", "fecha", "11 de agosto de 2026"),
            CampoParametro("periodo", "Periodo (ej. 2026B)", "texto", "2026B"),
        ]

    def construir_documento(
        self,
        plantilla: Path,
        destinatario: str,
        params: dict,
        detalle_editado: list[dict] | None,
        excel_dir: Path,
    ) -> Document:
        doc = Document(plantilla)
        reemplazos = {
            "{{nombre}}": destinatario,
            "{{fecha}}": params.get("fecha", ""),
            "{{periodo}}": params.get("periodo", ""),
        }
        actualizar_mergefields(
            doc,
            {
                "nombre": destinatario,
                "fecha": params.get("fecha", ""),
                "periodo": params.get("periodo", ""),
            },
        )
        reemplazar_en_documento(doc, reemplazos)
        return doc
