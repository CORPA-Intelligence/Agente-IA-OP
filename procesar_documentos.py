import pandas as pd
from docx import Document
import os

def procesar_archivos(excel_path, template_path, output_dir='Resultados'):
    # 1. Cargar datos
    try:
        df = pd.read_excel(excel_path)
        # Convertir fechas y otros datos a string para evitar errores
        df = df.astype(str)
        print(f"Excel cargado. {len(df)} filas encontradas.")
    except Exception as e:
        print(f"Error al leer el Excel: {e}")
        return

    # Verificar que existe la plantilla
    if not os.path.exists(template_path):
        print(f"Error: No se encuentra la plantilla {template_path}")
        return

    # Crear carpeta de salida si no existe
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)

    # 2. Procesar cada fila
    for index, row in df.iterrows():
        try:
            doc = Document(template_path)
            
            # Iterar sobre las columnas y reemplazar en el doc
            for col_name in df.columns:
                placeholder = f"{{{{{col_name}}}}}" # Busca {{Nombre}}, {{Cargo}}, etc.
                valor = row[col_name]
                
                # Reemplazo en párrafos
                for paragraph in doc.paragraphs:
                    if placeholder in paragraph.text:
                        # Reemplazo simple (puede perder formato si hay varios estilos en la misma línea)
                        # Para uso básico funciona bien.
                        paragraph.text = paragraph.text.replace(placeholder, valor)

                # Reemplazo en tablas (por si acaso)
                for table in doc.tables:
                    for r in table.rows:
                        for cell in r.cells:
                            for paragraph in cell.paragraphs:
                                if placeholder in paragraph.text:
                                    paragraph.text = paragraph.text.replace(placeholder, valor)

            # 3. Guardar el archivo generado
            # Usamos la primera columna como parte del nombre del archivo (ej. Nombre)
            nombre_archivo = f"Contrato_{row.iloc[0]}.docx".replace(" ", "_") 
            output_path = os.path.join(output_dir, nombre_archivo)
            doc.save(output_path)
            print(f"Generado: {output_path}")

        except Exception as e:
            print(f"Error procesando la fila {index}: {e}")

if __name__ == "__main__":
    # Configuración de archivos
    ARCHIVO_EXCEL = 'datos_ejemplo.xlsx'
    PLANTILLA_WORD = 'plantilla_ejemplo.docx'
    
    print("Iniciando agente generador de documentos...")
    procesar_archivos(ARCHIVO_EXCEL, PLANTILLA_WORD)
    print("¡Proceso terminado!")
