"""Registro central de constancias disponibles.

Para agregar una nueva constancia:
1. Coloca su formato .docx en Formatos_Constancias/.
2. Crea su clase en constancias/<nombre>.py heredando de ConstanciaBase o ConstanciaPlantillaSimple.
3. Agrégala a REGISTRO_CONSTANCIAS abajo.

Cualquier archivo .docx adicional en Formatos_Constancias/ que aún no tenga clase
propia se detectará automáticamente como plantilla libre.
"""
from pathlib import Path
from constancias.asignacion_materia import ConstanciaAsignacionMateria
from constancias.base import ConstanciaBase, ConstanciaDocxGenerica

REGISTRO_CONSTANCIAS: list[ConstanciaBase] = [
    ConstanciaAsignacionMateria(),
]


def obtener_constancias(formatos_dir: Path | None = None) -> list[ConstanciaBase]:
    lista = list(REGISTRO_CONSTANCIAS)
    if formatos_dir and Path(formatos_dir).is_dir():
        registradas = {c.archivo_plantilla.casefold() for c in lista}
        for archivo in sorted(Path(formatos_dir).glob("*.docx")):
            if archivo.name.startswith("~$"):
                continue
            if archivo.name.casefold() not in registradas:
                lista.append(ConstanciaDocxGenerica(archivo.name))
    return lista
