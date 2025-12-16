import pandas as pd
from docx import Document
from datetime import datetime

# 1. Crear un Excel de prueba
data = {
    'Nombre': ['Juan Pérez', 'Maria Garcia', 'Carlos Lopez'],
    'Fecha': ['2023-10-01', '2023-10-02', '2023-10-03'],
    'Cargo': ['Gerente', 'Analista', 'Desarrollador'],
    'Descripcion': [
        'Responsable de la estrategia general.',
        'Encargada del análisis de datos mensuales.',
        'Desarrollo de nuevas funcionalidades en el backend.'
    ]
}

df = pd.DataFrame(data)
df.to_excel('datos_ejemplo.xlsx', index=False)
print("Excel de prueba 'datos_ejemplo.xlsx' creado.")

# 2. Crear un documento Word de prueba con MARCADORES
doc = Document()
doc.add_heading('Contrato de Trabajo', 0)
doc.add_paragraph('Fecha: {{Fecha}}')
doc.add_paragraph('A quien corresponda:')
doc.add_paragraph('Por medio de la presente se certifica que {{Nombre}} trabaja en la empresa ocupando el cargo de {{Cargo}}.')
doc.add_paragraph('Descripción de funciones: {{Descripcion}}')
doc.add_paragraph('Atentamente,\nLa Empresa')
doc.save('plantilla_ejemplo.docx')
print("Plantilla Word 'plantilla_ejemplo.docx' creada (con marcadores {{Nombre}}, etc).")
