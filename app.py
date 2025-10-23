from flask import Flask, request, render_template, send_file
import pandas as pd
from docx import Document
import io
from datetime import datetime
import os
import zipfile
import shutil
import tempfile
import re

app = Flask(__name__)

def clean_filename(filename):
    """Limpia el nombre de archivo de caracteres inválidos"""
    return re.sub(r'[<>:"/\\|?*]', '', filename)

@app.route('/')
def home():
    return render_template('index.html')

@app.route('/process', methods=['POST'])
def process_files():
    temp_dir = None

    try:
        print("📥 Recibiendo archivos...")

        # Obtener archivos del formulario
        excel_file = request.files.get('excel_file')
        word_file = request.files.get('word_file')

        if not excel_file or not word_file:
            return "❌ Error: Debes subir ambos archivos", 400

        # Crear directorio temporal
        temp_dir = tempfile.mkdtemp()
        print(f"📁 Directorio temporal: {temp_dir}")

        # Guardar archivos temporalmente
        excel_path = os.path.join(temp_dir, "temp_excel.xlsx")
        word_path = os.path.join(temp_dir, "temp_template.docx")
        final_path = os.path.join(temp_dir, "temp_final.docx")

        excel_file.save(excel_path)
        word_file.save(word_path)

        # Leer Excel
        print("📊 Leyendo Excel...")
        xl_file = pd.ExcelFile(excel_path)
        sheet_names = xl_file.sheet_names

        if len(sheet_names) < 3:
            return f"❌ Error: El Excel debe tener al menos 3 hojas. Hojas encontradas: {sheet_names}", 400

        df = pd.read_excel(excel_path, sheet_name=sheet_names[2])
        df = df.fillna('')  # Limpiar valores NaN

        # DEBUG DETALLADO DE COLUMNAS
        print("=" * 70)
        print("🔍 DETALLES DE COLUMNAS DEL EXCEL")
        print("=" * 70)
        print("📋 Columnas encontradas:")
        for i, col in enumerate(df.columns.tolist()):
            print(f"   {i}: '{col}'")
        print(f"📊 Total de filas: {len(df)}")
        print("=" * 70)

        # MAPEO MEJORADO DE COLUMNAS
        column_mapping = {}

        for col_name in df.columns:
            col_str = str(col_name).strip().lower()
            clean_col = col_str.replace('"', '').replace('\n', ' ').replace('\r', ' ').strip()

            if 'cod. proyecto' in clean_col or 'cod proyecto' in clean_col:
                column_mapping['cod_proyecto'] = col_name
            elif 'responsable de la ejecución' in clean_col or 'responsable ejecucion' in clean_col:
                column_mapping['ejecutado_por'] = col_name
            elif 'aplicación' in clean_col or 'aplicacion' in clean_col:
                column_mapping['sistema'] = col_name
            elif 'id test cases' in clean_col or ('id' in clean_col and 'test' in clean_col):
                column_mapping['id_test'] = col_name
            elif 'nombre del test cases' in clean_col or 'nombre test cases' in clean_col:
                column_mapping['cp'] = col_name
            elif 'step by step' in clean_col or 'pasos' in clean_col:
                column_mapping['pasos'] = col_name
            elif 'estado' in clean_col:
                column_mapping['estado'] = col_name
            elif 'etapa' in clean_col:
                column_mapping['etapa'] = col_name

        print(f"🎯 MAPEO FINAL: {column_mapping}")

        # VERIFICAR COLUMNAS ESENCIALES
        essential_columns = ['id_test', 'cp']
        missing_columns = [col for col in essential_columns if col not in column_mapping]

        if missing_columns:
            return f"❌ Error: No se encontraron las columnas esenciales: {missing_columns}", 400

        # OBTENER CÓDIGO DEL PROYECTO
        cod_proyecto_value = ""
        if 'cod_proyecto' in column_mapping:
            cod_proyecto_value = str(df.iloc[0][column_mapping['cod_proyecto']])
            print(f"📋 Código de proyecto: '{cod_proyecto_value}'")
        else:
            cod_proyecto_value = "SIN-CODIGO"

        # **ENFOQUE HÍBRIDO MEJORADO: TODO CON python-docx PERO PRESERVANDO FORMATO**
        print("🔧 INICIANDO PROCESAMIENTO HÍBRIDO...")

        # Cargar el documento original
        doc = Document(word_path)

        # CREAR REEMPLAZOS GENERALES
        fecha_actual = datetime.now().strftime("%Y-%m-%d")
        general_replacements = {
            '[FECHA_ACTUAL]': fecha_actual,
            '[COD_PROYECTO]': cod_proyecto_value,
        }

        # **FUNCIÓN MEJORADA PARA PRESERVAR FORMATO**
        def replace_preserving_format(paragraph, old, new):
            """Reemplaza texto preservando el formato original"""
            if old not in paragraph.text:
                return False

            # Guardar el formato de todos los runs
            original_runs = []
            for run in paragraph.runs:
                original_runs.append({
                    'text': run.text,
                    'bold': run.bold,
                    'italic': run.italic,
                    'underline': run.underline,
                    'font': {
                        'name': run.font.name,
                        'size': run.font.size,
                        'color': run.font.color.rgb if run.font.color else None
                    }
                })

            # Reemplazar el texto
            full_text = paragraph.text
            new_text = full_text.replace(old, new)
            paragraph.text = new_text

            # Reconstruir el formato basado en los runs originales
            if original_runs and paragraph.runs:
                # Si había runs, intentar mantener el formato
                first_run_format = original_runs[0]
                for run in paragraph.runs:
                    run.bold = first_run_format['bold']
                    run.italic = first_run_format['italic']
                    run.underline = first_run_format['underline']
                    if first_run_format['font']['name']:
                        run.font.name = first_run_format['font']['name']
                    if first_run_format['font']['size']:
                        run.font.size = first_run_format['font']['size']
                    if first_run_format['font']['color']:
                        run.font.color.rgb = first_run_format['font']['color']

            print(f"✅ Párrafo: {old} → {new}")
            return True

        def replace_in_table_cell(cell, old, new):
            """Reemplaza texto en celdas de tabla preservando formato"""
            if old not in cell.text:
                return False

            # Para celdas, hacemos un reemplazo simple pero efectivo
            for paragraph in cell.paragraphs:
                if old in paragraph.text:
                    replace_preserving_format(paragraph, old, new)
                    return True
            return False

        # **PASO 1: REEMPLAZAR CONTENIDO GENERAL (párrafos)**
        print("🔄 Reemplazando contenido general...")
        general_replacements_count = 0

        for paragraph in doc.paragraphs:
            for old, new in general_replacements.items():
                if replace_preserving_format(paragraph, old, new):
                    general_replacements_count += 1

        # **PASO 2: REEMPLAZAR ÍNDICE Y CONTENIDO EN TABLAS**
        print("📊 Reemplazando en tablas e índice...")
        table_replacements_count = 0
        processed_tables = 0

        # Determinar número de tablas a procesar
        table_count = len(doc.tables)
        max_tables_to_process = min(table_count, len(df), 1000)

        print(f"🔢 Procesando {max_tables_to_process} de {table_count} tablas encontradas")

        # **PRIMERO: Procesar todas las tablas para índice y contenido**
        for table_index, table in enumerate(doc.tables):
            if table_index >= max_tables_to_process:
                break

            print(f"🔍 Procesando tabla {table_index + 1}...")
            excel_row = df.iloc[table_index]

            # **CREAR TODOS LOS REEMPLAZOS PARA ESTA TABLA**
            table_number = table_index + 1
            table_replacements = {}

            # Reemplazos generales
            table_replacements.update(general_replacements)

            # Reemplazos específicos del índice [N_X] y [CP_X]
            if 'id_test' in column_mapping:
                n_value = str(df.iloc[table_index][column_mapping['id_test']])
                table_replacements[f'[N_{table_number}]'] = n_value
                print(f"📝 [N_{table_number}] → '{n_value}'")

            if 'cp' in column_mapping:
                cp_value = str(df.iloc[table_index][column_mapping['cp']])
                table_replacements[f'[CP_{table_number}]'] = cp_value
                print(f"📝 [CP_{table_number}] → '{cp_value}'")

            # Reemplazos específicos de contenido de tabla
            specific_markers = {
                f'[EJECUTADO_POR_{table_number}]': column_mapping.get('ejecutado_por'),
                f'[SISTEMA_{table_number}]': column_mapping.get('sistema'),
                f'[P_{table_number}]': column_mapping.get('pasos'),
                f'[ESTADO_{table_number}]': column_mapping.get('estado'),
                f'[ETAPA_{table_number}]': column_mapping.get('etapa'),
            }

            for marker, col_name in specific_markers.items():
                if col_name and col_name in df.columns:
                    value = str(excel_row[col_name])
                    table_replacements[marker] = value
                    print(f"📝 {marker} → '{value}'")

            # **APLICAR TODOS LOS REEMPLAZOS EN LA TABLA ACTUAL**
            table_replaced_count = 0
            for row in table.rows:
                for cell in row.cells:
                    for old, new in table_replacements.items():
                        if replace_in_table_cell(cell, old, new):
                            table_replaced_count += 1
                            table_replacements_count += 1

            processed_tables += 1
            print(f"✅ Tabla {table_number} procesada ({table_replaced_count} reemplazos)")

        # **PASO 3: REEMPLAZAR EN PÁRRAFOS QUE PUEDAN CONTENER EL ÍNDICE**
        print("📑 Buscando y reemplazando índice en párrafos...")
        paragraph_replacements_count = 0

        # Crear reemplazos específicos para el índice
        index_replacements = {}
        for i in range(min(1000, len(df))):
            table_num = i + 1
            if 'id_test' in column_mapping:
                n_value = str(df.iloc[i][column_mapping['id_test']])
                index_replacements[f'[N_{table_num}]'] = n_value
            if 'cp' in column_mapping:
                cp_value = str(df.iloc[i][column_mapping['cp']])
                index_replacements[f'[CP_{table_num}]'] = cp_value

        # Buscar en todos los párrafos (incluyendo posible índice)
        for paragraph in doc.paragraphs:
            # Reemplazos generales (por si acaso)
            for old, new in general_replacements.items():
                if replace_preserving_format(paragraph, old, new):
                    paragraph_replacements_count += 1

            # Reemplazos de índice
            for old, new in index_replacements.items():
                if replace_preserving_format(paragraph, old, new):
                    paragraph_replacements_count += 1

        # **PASO 4: POST-PROCESAMIENTO PARA ACTUALIZAR CAMPOS**
        print("🔄 Aplicando configuración para actualizar campos...")

        # Guardar el documento
        doc.save(final_path)

        # **POST-PROCESAMIENTO EN XML PARA ACTUALIZAR CAMPOS**
        temp_final_dir = os.path.join(temp_dir, "final_temp")

        with zipfile.ZipFile(final_path, 'r') as zip_in:
            zip_in.extractall(temp_final_dir)

        # Configurar actualización automática de campos
        settings_path = os.path.join(temp_final_dir, 'word/settings.xml')
        if os.path.exists(settings_path):
            with open(settings_path, 'r', encoding='utf-8') as f:
                settings_content = f.read()

            # Forzar actualización de campos
            if '<w:updateFields' not in settings_content:
                settings_content = settings_content.replace(
                    '</w:settings>',
                    '<w:updateFields w:val="true"/></w:settings>'
                )
                with open(settings_path, 'w', encoding='utf-8') as f:
                    f.write(settings_content)
                print("✅ Configurado para actualizar campos automáticamente")

        # Recrear el documento final
        with zipfile.ZipFile(final_path, 'w', zipfile.ZIP_DEFLATED) as zip_out:
            for root, dirs, files in os.walk(temp_final_dir):
                for file in files:
                    file_path = os.path.join(root, file)
                    arc_name = os.path.relpath(file_path, temp_final_dir)
                    zip_out.write(file_path, arc_name)

        shutil.rmtree(temp_final_dir, ignore_errors=True)

        # Leer el archivo resultante
        with open(final_path, 'rb') as f:
            output_data = f.read()

        # GENERAR NOMBRE DEL ARCHIVO
        filename = f"EVIDENCIAS - {cod_proyecto_value}"
        filename = clean_filename(filename)
        filename = f"{filename}.docx"

        print(f"📄 Nombre del archivo: {filename}")
        print("=" * 70)
        print("✅✅✅ PROCESO COMPLETADO EXITOSAMENTE!")
        print("📊 RESUMEN FINAL:")
        print(f"   Tablas procesadas: {processed_tables}")
        print(f"   Reemplazos generales: {general_replacements_count}")
        print(f"   Reemplazos en tablas: {table_replacements_count}")
        print(f"   Reemplazos en párrafos: {paragraph_replacements_count}")
        print("=" * 70)
        print("📝 INSTRUCCIONES FINALES:")
        print("   1. Al abrir el documento, si el índice no se ve completo:")
        print("   2. Presione CTRL+A (seleccionar todo)")
        print("   3. Presione F9 (actualizar campos)")
        print("   4. Guarde el documento")
        print("=" * 70)

        return send_file(
            io.BytesIO(output_data),
            as_attachment=True,
            download_name=filename,
            mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        )

    except Exception as e:
        print(f"❌ Error: {str(e)}")
        import traceback
        print(f"🔍 Traceback: {traceback.format_exc()}")
        return f"Error durante el procesamiento: {str(e)}", 500

    finally:
        # Limpiar archivos temporales
        print("🧹 Limpiando archivos temporales...")
        try:
            if temp_dir and os.path.exists(temp_dir):
                shutil.rmtree(temp_dir, ignore_errors=True)
        except Exception as cleanup_error:
            print(f"⚠️  Error al limpiar: {cleanup_error}")

if __name__ == '__main__':
    print("🚀 Iniciando servidor Flask...")
    print("📧 Accede en: http://0.0.0.0:5000")
    app.run(host='0.0.0.0', port=5000, debug=False)