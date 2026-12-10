import ast
import pandas as pd
import json
class AsignacionMateria:
    def __init__(self,profesor,coordinador_avanzado,periodo):
        self.profesor = profesor
        self.coordinador_avanzado = coordinador_avanzado
        self.periodo = periodo
        self.genero_profesor = None
        self.genero_coordinador = None
        self.rfc_profesor = None
        self.numero_materias = None
        self.programa = []
        self.nombres_materia = []
        self.indices_materia = []
        self.claves_programa = []
       
    def datos_profesor(self):
        with pd.ExcelFile(
            r'C:\Users\ebany\Desktop\5\ServicioSocial\sistemaConstancias\exceles\profesores.xlsx'
        ) as xls:
            df = pd.read_excel(xls, sheet_name='Profesores_Posgrado')

            for fila in df.to_dict(orient='records'):
            # Compara el valor de la columna 'profesor' con el atributo de la clase
                if fila.get('nombre') == self.profesor:
                    self.genero_profesor = fila.get('genero')
                    self.rfc_profesor = fila.get('claveProfesor')

                if fila.get('nombre') == self.coordinador_avanzado:
                    self.genero_coordinador = fila.get('genero')

                # Detiene la búsqueda si ya encontró los datos del profesor y del coordinador
                if (
                    self.genero_profesor is not None
                    and self.rfc_profesor is not None
                    and self.genero_coordinador is not None
                ):
                    break
    def datos_programa(self):
        ruta1 = r'C:\Users\ebany\Desktop\5\ServicioSocial\sistemaConstancias\exceles\Profesores_Materias_2026B.xlsx'
        with pd.ExcelFile(ruta1) as xls:
            df = pd.read_excel(xls, sheet_name='Materias_2026B')

            for fila in df.to_dict(orient='records'):
                if fila.get('RFC') == self.rfc_profesor:
                    raw = fila.get(self.periodo)

                if raw is None or (isinstance(raw, float) and pd.isna(raw)):
                    materias = None
                elif isinstance(raw, (dict, list)):
                    materias = raw
                elif isinstance(raw, str):
                    texto = raw.strip()
                try:
                    materias = json.loads(texto)
                except json.JSONDecodeError:
                    materias = ast.literal_eval(texto)
                else:
                    materias = raw

                if isinstance(materias, dict):
                    self.programa.extend(materias.values())
                    self.indices_materia.extend(materias.keys())

                break

        self.numero_materias = len(self.programa)

    def datos_materias(self):
        self.datos_programa()
        with pd.ExcelFile(
            r'C:\Users\ebany\Desktop\5\ServicioSocial\sistemaConstancias\exceles\Asignaturas.xlsx'
        ) as xls:
            df = pd.read_excel(xls, sheet_name='Asignaturas')

            for fila in df.to_dict(orient='records'):
                if fila.get('id') in self.indices_materia:
                    self.nombres_materia.append(fila.get('nombre_asignatura'))
                    self.claves_programa.append(fila.get('clave_asignatura'))


x = AsignacionMateria('AVILA VILCHIS JUAN CARLOS','LOZA HERNANDEZ LOURDES', '2026B')
x.datos_profesor()
print(x.genero_profesor,x.rfc_profesor)
print(x.genero_coordinador)
x.datos_materias()
print(x.indices_materia,x.nombres_materia,x.claves_programa)
            