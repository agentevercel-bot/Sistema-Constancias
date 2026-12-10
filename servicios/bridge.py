"""Puente para usar AsignacionMateria.py sin modificar el archivo original."""
import ast
import json
from pathlib import Path
import pandas as pd


class _Rutas(ast.NodeTransformer):
    def __init__(self, raiz):
        self.excel_dir = Path(raiz) / "exceles"

    def visit_Constant(self, node):
        if isinstance(node.value, str) and node.value.lower().endswith(".xlsx"):
            nombre = Path(node.value.replace("\\", "/")).name
            candidato = self.excel_dir / nombre
            if candidato.exists():
                node.value = str(candidato)
        return node


class PuenteAsignacion:
    def __init__(self, ruta_codigo, raiz):
        self.ruta_codigo = Path(ruta_codigo)
        self.raiz = Path(raiz)
        self.excel_dir = self.raiz / "exceles"
        self.clase = self._cargar_clase()

    def _cargar_clase(self):
        fuente = self.ruta_codigo.read_text(encoding="utf-8-sig")
        arbol = ast.parse(fuente, filename=str(self.ruta_codigo))
        # Conservar imports y definición de clase; omitir el bloque de prueba al final.
        cuerpo = [
            n
            for n in arbol.body
            if isinstance(n, (ast.Import, ast.ImportFrom, ast.ClassDef))
        ]
        arbol = ast.Module(body=cuerpo, type_ignores=[])
        arbol = _Rutas(self.raiz).visit(arbol)
        ast.fix_missing_locations(arbol)
        espacio = {}
        exec(compile(arbol, str(self.ruta_codigo), "exec"), espacio)
        return espacio["AsignacionMateria"]

    @staticmethod
    def _parsear_materias(raw):
        if raw is None or (isinstance(raw, float) and pd.isna(raw)):
            return {}
        if isinstance(raw, dict):
            return raw
        if isinstance(raw, str):
            texto = raw.strip()
            if not texto:
                return {}
            try:
                val = json.loads(texto)
            except json.JSONDecodeError:
                val = ast.literal_eval(texto)
            return val if isinstance(val, dict) else {}
        return {}

    def _completar_desde_excel(self, obj, periodo):
        """Respaldo seguro cuando AsignacionMateria.datos_programa falla por formato o fila."""
        ruta_mat = self.excel_dir / f"Profesores_Materias_{periodo}.xlsx"
        if not ruta_mat.exists():
            ruta_mat = self.excel_dir / "Profesores_Materias_2026B.xlsx"

        hoja = f"Materias_{periodo}"
        with pd.ExcelFile(ruta_mat) as xls:
            nombre_hoja = hoja if hoja in xls.sheet_names else xls.sheet_names[0]
            df_mat = pd.read_excel(xls, sheet_name=nombre_hoja)

        materias = {}
        columna = periodo if periodo in df_mat.columns else df_mat.columns[-1]
        for fila in df_mat.to_dict(orient="records"):
            if str(fila.get("RFC", "")).strip() == str(obj.rfc_profesor or "").strip():
                materias = self._parsear_materias(fila.get(columna))
                break

        obj.programa = list(materias.values())
        obj.indices_materia = list(materias.keys())
        obj.numero_materias = len(obj.programa)
        obj.nombres_materia = []
        obj.claves_programa = []

        if not obj.indices_materia:
            return

        with pd.ExcelFile(self.excel_dir / "Asignaturas.xlsx") as xls:
            df_asig = pd.read_excel(xls, sheet_name="Asignaturas")

        por_id = {
            fila.get("id"): fila
            for fila in df_asig.to_dict(orient="records")
        }
        for idx in obj.indices_materia:
            fila = por_id.get(idx)
            if fila is not None:
                obj.nombres_materia.append(fila.get("nombre_asignatura", ""))
                obj.claves_programa.append(fila.get("clave_asignatura", ""))
            else:
                obj.nombres_materia.append("")
                obj.claves_programa.append("")

    def obtener(self, profesor, coordinador, periodo):
        obj = self.clase(profesor, coordinador, periodo)
        obj.datos_profesor()
        try:
            obj.datos_materias()
        except Exception:
            self._completar_desde_excel(obj, periodo)
        else:
            if not obj.indices_materia and obj.rfc_profesor:
                self._completar_desde_excel(obj, periodo)
        return obj
