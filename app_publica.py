import os
import json
import io
import pandas as pd
import streamlit as st
from dotenv import load_dotenv
from groq import Groq
from pypdf import PdfReader

# --- 1. CONFIGURACIÓN ---
load_dotenv()
cliente_groq = Groq(api_key=os.getenv("GROQ_API_KEY"))

# --- 2. INTERFAZ WEB ---
st.set_page_config(page_title="Gestoría Auto-IA", page_icon="🧾")
st.title("Extrae tus facturas a Excel con IA")
st.write("Versión de prueba pública: Sube tus facturas y descárgate el Excel al instante.")

nombre_usuario = st.text_input("Tu Nombre Completo:")
dni_usuario = st.text_input("Introduce tu DNI/NIE:")
archivos_usuario = st.file_uploader("Sube tus facturas (PDF)", type="pdf", accept_multiple_files=True)

# --- 3. LÓGICA Y PROCESAMIENTO ---
if st.button("Procesar Facturas", type="primary"):
    if not nombre_usuario or not dni_usuario or not archivos_usuario:
        st.error("Por favor, rellena todos los campos y sube al menos un PDF.")
    else:
        with st.spinner("La IA está leyendo y calculando..."):
            datos_exito = []
            datos_errores = []

            # A. Extracción de datos
            for archivo in archivos_usuario:
                nombre_archivo = archivo.name 
                try:
                    lector = PdfReader(io.BytesIO(archivo.read()))
                    texto_factura = ""
                    for pagina in lector.pages:
                        texto_factura += pagina.extract_text() + "\n"
                        
                    if len(texto_factura.strip()) < 20:
                        raise ValueError("Documento vacío o ilegible.")
                        
                    instrucciones = f"""
                    Eres un sistema de extracción automatizado. Cero creatividad.
                    RESPONDE SOLO CON UN JSON VÁLIDO. NO incluyas € ni letras en los números.
                    Usa el punto (.) para decimales.
                    
                    {{
                      "Archivo": "{nombre_archivo}",
                      "Emisor": "Nombre de la empresa",
                      "CIF_NIF": "CIF o NIF",
                      "Fecha": "DD/MM/YYYY",
                      "Base_Imponible": 0.00,
                      "Cuota_IVA": 0.00,
                      "Total": 0.00,
                      "Concepto": "Resumen muy breve"
                    }}
                    Si falta número pon 0.00. Si falta texto pon "No consta".
                    Factura:
                    {texto_factura}
                    """
                    
                    respuesta = cliente_groq.chat.completions.create(
                        model="llama-3.1-8b-instant",
                        messages=[{"role": "user", "content": instrucciones}],
                        response_format={"type": "json_object"},
                        temperature=0.0 
                    )
                    
                    datos_exito.append(json.loads(respuesta.choices[0].message.content))
                    
                except Exception as e:
                    datos_errores.append({"Archivo_Problematico": nombre_archivo, "Motivo": str(e)})

            # B. Creación del Excel en la Memoria RAM
            buffer_excel = io.BytesIO()
            with pd.ExcelWriter(buffer_excel, engine='openpyxl') as escritor:
                if datos_exito:
                    pd.DataFrame(datos_exito).to_excel(escritor, sheet_name="Facturas", index=False)
                if datos_errores:
                    pd.DataFrame(datos_errores).to_excel(escritor, sheet_name="Errores", index=False)
                
                # Auto-Ajuste de celdas
                for nombre_hoja in escritor.sheets:
                    hoja = escritor.sheets[nombre_hoja]
                    for columna in hoja.columns:
                        max_longitud = 0
                        letra = columna[0].column_letter
                        for celda in columna:
                            try:
                                if len(str(celda.value)) > max_longitud:
                                    max_longitud = len(str(celda.value))
                            except: pass
                        hoja.column_dimensions[letra].width = max_longitud + 2

            archivo_final = buffer_excel.getvalue()
            
            st.success(f"✅ ¡Completado! ({len(datos_exito)} facturas extraídas, {len(datos_errores)} errores)")
            
            # C. El Botón de Descarga
            nombre_limpio = nombre_usuario.replace(' ', '_')
            st.download_button(
                label="📥 Descargar mi Excel",
                data=archivo_final,
                file_name=f"Facturas_{nombre_limpio}_{dni_usuario}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )