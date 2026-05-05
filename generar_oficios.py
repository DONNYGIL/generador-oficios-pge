import pandas as pd
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
import os
import re
from pathlib import Path

def limpiar_nombre_archivo(nombre):
    """Limpia el nombre para usarlo como nombre de archivo"""
    if pd.isna(nombre):
        return "Sin_nombre"
    nombre = re.sub(r'[<>:"/\\|?*]', '', str(nombre))
    nombre = re.sub(r'\s+', '_', nombre)
    return nombre[:50]

def aplicar_formato_arial11(parrafo):
    """Aplica formato Arial tamaño 11 a todo el párrafo"""
    for run in parrafo.runs:
        run.font.name = 'Arial'
        run.font.size = Pt(11)

def aplicar_negrita_a_placeholder(parrafo, placeholder, valor):
    """Aplica formato negrita específicamente al texto del placeholder"""
    if placeholder in parrafo.text and valor and valor != 'nan':
        texto_completo = parrafo.text
        partes = texto_completo.split(placeholder)
        
        parrafo.clear()
        
        for i, parte in enumerate(partes):
            if parte:
                run = parrafo.add_run(parte)
                run.font.name = 'Arial'
                run.font.size = Pt(11)
            
            if i < len(partes) - 1:
                run_negrita = parrafo.add_run(str(valor))
                run_negrita.bold = True
                run_negrita.font.name = 'Arial'
                run_negrita.font.size = Pt(11)

def formatear_documento_arial11(doc):
    """Formatea todo el documento con Arial tamaño 11"""
    for parrafo in doc.paragraphs:
        aplicar_formato_arial11(parrafo)
    
    for tabla in doc.tables:
        for fila in tabla.rows:
            for celda in fila.cells:
                for parrafo in celda.paragraphs:
                    aplicar_formato_arial11(parrafo)
    
    for seccion in doc.sections:
        for parrafo in seccion.header.paragraphs:
            aplicar_formato_arial11(parrafo)
        for parrafo in seccion.footer.paragraphs:
            aplicar_formato_arial11(parrafo)

def reemplazar_placeholders(parrafo, datos):
    """Reemplaza los placeholders en un párrafo con los datos correspondientes"""
    
    # Obtener valores del Excel
    entidad_original = str(datos.get('ENTIDAD', '')).strip()
    entidad_mayusculas = entidad_original.upper() if entidad_original and entidad_original != 'nan' else ''
    
    # Detectar si el párrafo contiene el asunto (por el texto específico)
    texto_parrafo = parrafo.text
    es_asunto = 'REITERO SOLICITUD DE REMITIR INFORMACIÓN' in texto_parrafo or 'ASUNTO' in texto_parrafo.upper()
    
    # Elegir qué versión de ENTIDAD usar según el contexto
    if es_asunto:
        entidad_a_usar = entidad_mayusculas  # En el asunto: MAYÚSCULAS
    else:
        entidad_a_usar = entidad_original    # En el resto: formato original
    
    placeholders = {
        '[TITULO]': str(datos.get('TITULO', '')).strip(),
        '[NOMBRE DEL PROCURADOR PÚBLICO Y/O ENCARGADO]': str(datos.get('NOMBRE DEL PROCURADOR PÚBLICO Y/O ENCARGADO', '')).strip(),
        '[CARGO]': str(datos.get('CARGO', '')).strip(),
        '[ENTIDAD]': entidad_a_usar,  # Versión según el contexto
        '[DIRECCION]': str(datos.get('DIRECCIÓN', '')).strip(),
        '[CORREO INSTITUCIONAL]': str(datos.get('CORREO INSTITUCIONAL', '')).strip(),
        '[link de mesa de partes]': str(datos.get('link de mesa de partes', '')).strip(),
        '[CUERPO]': str(datos.get('CUERPO', '')).strip()
    }
    
    # Aplicar negrita solo al nombre del procurador
    nombre_placeholder = '[NOMBRE DEL PROCURADOR PÚBLICO Y/O ENCARGADO]'
    nombre_valor = placeholders[nombre_placeholder]
    
    if nombre_placeholder in parrafo.text and nombre_valor and nombre_valor != 'nan':
        aplicar_negrita_a_placeholder(parrafo, nombre_placeholder, nombre_valor)
    else:
        texto = parrafo.text
        modificado = False
        
        for placeholder, valor in placeholders.items():
            if placeholder in texto:
                if valor and valor != 'nan' and valor:
                    texto = texto.replace(placeholder, valor)
                else:
                    texto = texto.replace(placeholder, '')
                modificado = True
        
        texto = re.sub(r'\[.*?\]', '', texto)
        
        if modificado:
            parrafo.clear()
            run = parrafo.add_run(texto)
            run.font.name = 'Arial'
            run.font.size = Pt(11)

def verificar_columnas(df):
    """Verifica que el Excel tenga las columnas necesarias"""
    columnas_requeridas = ['ENTIDAD', 'NOMBRE DEL PROCURADOR PÚBLICO Y/O ENCARGADO', 
                           'CARGO', 'DIRECCIÓN', 'CORREO INSTITUCIONAL', 
                           'link de mesa de partes', 'TITULO', 'CUERPO']
    
    columnas_faltantes = []
    for col in columnas_requeridas:
        if col not in df.columns:
            columnas_faltantes.append(col)
    
    return columnas_faltantes

def generar_oficios(excel_path, plantilla_path, carpeta_salida):
    """Genera oficios para cada fila del Excel usando la plantilla"""
    Path(carpeta_salida).mkdir(parents=True, exist_ok=True)
    
    print("📖 Leyendo archivo Excel...")
    df = pd.read_excel(excel_path, sheet_name=0, dtype=str)
    df = df.fillna('')
    print(f"✅ Se encontraron {len(df)} registros")
    
    # Verificar columnas
    columnas_faltantes = verificar_columnas(df)
    if columnas_faltantes:
        print("❌ Error: Faltan las siguientes columnas en el Excel:")
        for col in columnas_faltantes:
            print(f"   - {col}")
        print("\n💡 Agrega estas columnas con los valores correspondientes:")
        print("   - TITULO: 'Señor' o 'Señora'")
        print("   - CUERPO: 'saludarlo' o 'saludarla'")
        return
    
    print("✅ Columnas verificadas correctamente\n")
    
    exitosos = 0
    fallidos = 0
    
    for idx, fila in df.iterrows():
        try:
            datos = fila.to_dict()
            entidad = datos.get('ENTIDAD', 'Sin_entidad')
            nombre_procurador = datos.get('NOMBRE DEL PROCURADOR PÚBLICO Y/O ENCARGADO', '')
            titulo = datos.get('TITULO', '')
            cuerpo = datos.get('CUERPO', '')
            
            print(f"📄 Procesando ({idx+1}/{len(df)}): {entidad}")
            print(f"   Título: {titulo}, Cuerpo: {cuerpo}")
            
            # Cargar plantilla
            doc = Document(plantilla_path)
            
            # Aplicar formato Arial 11
            formatear_documento_arial11(doc)
            
            # Reemplazar placeholders
            for parrafo in doc.paragraphs:
                reemplazar_placeholders(parrafo, datos)
            
            for tabla in doc.tables:
                for fila_tabla in tabla.rows:
                    for celda in fila_tabla.cells:
                        for parrafo in celda.paragraphs:
                            reemplazar_placeholders(parrafo, datos)
            
            for seccion in doc.sections:
                for parrafo in seccion.header.paragraphs:
                    reemplazar_placeholders(parrafo, datos)
                for parrafo in seccion.footer.paragraphs:
                    reemplazar_placeholders(parrafo, datos)
            
            # Guardar documento
            nombre_archivo = f"{limpiar_nombre_archivo(entidad)}_{limpiar_nombre_archivo(nombre_procurador)}.docx"
            ruta_archivo = os.path.join(carpeta_salida, nombre_archivo)
            doc.save(ruta_archivo)
            
            print(f"  ✅ Guardado: {nombre_archivo}\n")
            exitosos += 1
            
        except Exception as e:
            print(f"  ❌ Error en {entidad}: {str(e)}\n")
            fallidos += 1
    
    print("="*50)
    print("📊 RESUMEN FINAL")
    print("="*50)
    print(f"✅ Oficios generados exitosamente: {exitosos}")
    print(f"❌ Fallos: {fallidos}")
    print(f"📁 Carpeta de salida: {carpeta_salida}")

def main():
    ruta_base = r"D:\2025-AGOSTO\OFICIOS REITERATIVOS PARA PP\OFICIOS"
    excel_path = os.path.join(ruta_base, "DATA_OFICIOS.xlsx")
    plantilla_path = os.path.join(ruta_base, "OFICIO.docx")
    carpeta_salida = os.path.join(ruta_base, "oficios_generados")
    
    if not os.path.exists(excel_path):
        print(f"❌ No se encuentra el archivo Excel: {excel_path}")
        return
    
    if not os.path.exists(plantilla_path):
        print(f"❌ No se encuentra la plantilla: {plantilla_path}")
        return
    
    print("🚀 INICIANDO GENERACIÓN DE OFICIOS")
    print("="*50)
    generar_oficios(excel_path, plantilla_path, carpeta_salida)

if __name__ == "__main__":
    main()