SISTEMA DE CONSTANCIAS

1) Conserva en la raíz:
   - exceles/ con los archivos Excel
   - Formatos_Constancias/ con las plantillas .docx originales (sin modificar)
   - AsignacionMateria.py (sin modificar)
2) Instala Python 3.10+ y ejecuta: pip install -r requirements.txt
3) Ejecuta: python main.py

CARACTERÍSTICAS:
- Modifica una copia de las plantillas en Formatos_Constancias/ conservando intacta su estructura original (márgenes, fuentes, negritas, tablas y campos MERGEFIELD).
- Usa AsignacionMateria.py sin modificarlo mediante servicios/bridge.py, respetando sus atributos de género y materias.
- Permite ajustar el tamaño de la imagen de fondo (10% a 100% del ancho del documento) y arrastrarla libremente sobre la hoja detrás del texto.
- Permite generar en salida/ o descargar directamente el Word (.docx) o el ZIP (.zip) en la carpeta que elijas.

CÓMO ACOPLAR UNA NUEVA CONSTANCIA:
1. Coloca la plantilla .docx en Formatos_Constancias/.
2. Crea un módulo en constancias/ heredando de ConstanciaBase o ConstanciaPlantillaSimple (ver constancias/base.py y constancias/asignacion_materia.py).
3. Registra la nueva instancia en REGISTRO_CONSTANCIAS dentro de constancias/__init__.py.
   (Si solo agregas un .docx nuevo en Formatos_Constancias/, aparecerá automáticamente como plantilla libre en el selector).
