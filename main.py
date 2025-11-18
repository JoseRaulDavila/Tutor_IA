from fastapi import FastAPI, File, UploadFile, HTTPException
from fastapi.responses import JSONResponse
from fastapi.middleware.cors import CORSMiddleware
import PyPDF2
import io
import docx
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
import requests
import json 
import os 

# --- Constantes y Configuración de la IA ---
LLM_MODEL = "gemini-2.5-flash-preview-09-2025"

# Clave API proporcionada por el usuario, insertada directamente para asegurar la autenticación.
GEMINI_API_KEY = "AIzaSyDpnG3JTPec0VGhRk4qW9HxjNNt9OkavB0" 

app = FastAPI(
    title="SEI - Sistema Educativo Inteligente API",
    description="API para procesamiento de materiales de estudio con IA.",
    version="1.0.0"
)

# Configuración CORS
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# ----------------------------------------------------------------------
# FUNCIONES DE EXTRACCIÓN DE TEXTO MULTI-FORMATO
# ----------------------------------------------------------------------

def extract_text_from_pdf_stream(file_stream: io.BytesIO) -> str:
    """Extrae texto de un flujo de bytes de PDF."""
    try:
        reader = PyPDF2.PdfReader(file_stream)
        text = ""
        for page in reader.pages:
            if page.extract_text():
                text += page.extract_text() + "\n"
        return text.strip()
    except Exception as e:
        return f"Error: Fallo al procesar el PDF. Asegúrate de que no esté cifrado o corrupto. Detalle: {e}"

def extract_text_from_docx_stream(file_stream: io.BytesIO) -> str:
    """Extrae texto de un flujo de bytes de DOCX."""
    try:
        document = docx.Document(file_stream)
        text = ""
        for paragraph in document.paragraphs:
            text += paragraph.text + "\n"
        return text.strip()
    except Exception as e:
        return f"Error: Fallo al procesar el DOCX. Detalle: {e}"

def extract_text_from_pptx_stream(file_stream: io.BytesIO) -> str:
    """Extrae texto de un flujo de bytes de PPTX."""
    try:
        prs = Presentation(file_stream)
        text = ""
        for slide in prs.slides:
            text += f"\n--- SLIDE {prs.slides.index(slide) + 1} ---\n"
            for shape in slide.shapes:
                if shape.has_text_frame:
                    text += shape.text_frame.text + "\n"
                if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                     for sub_shape in shape.shapes:
                          if sub_shape.has_text_frame:
                              text += sub_shape.text_frame.text + "\n"
        return text.strip()
    except Exception as e:
        return f"Error: Fallo al procesar el PPTX. Detalle: {e}"

# --- NUEVAS FUNCIONES CONCEPTUALES ---

def extract_text_from_xlsx_stream(file_stream: io.BytesIO) -> str:
    """Función conceptual para la extracción de texto de XLSX (Excel). REQUIERE 'openpyxl'."""
    # NOTA: La implementación real requeriría la librería openpyxl.
    return "Error: La extracción de Excel (XLSX) requiere la instalación de 'openpyxl' y una implementación detallada."

def extract_text_from_mp4_stream(file_stream: io.BytesIO) -> str:
    """Función conceptual para la extracción de audio de video (MP4). REQUIERE una API de transcripción."""
    # NOTA: La transcripción de video a texto es un proceso complejo que necesita librerías externas (como pydub y una API de Speech-to-Text).
    return "Error: La transcripción de video (MP4) no es soportada por este backend local. Se requiere una API de Speech-to-Text (ej. Google, Whisper)."

# ----------------------------------------------------------------------
# LÓGICA DE RESUMEN: LLAMADA DIRECTA A LA API DE GEMINI
# ----------------------------------------------------------------------

def generate_summary(text_content: str) -> str:
    """Genera el resumen enviando el texto completo a la API de Gemini."""
    
    API_URL = f"https://generativelanguage.googleapis.com/v1beta/models/{LLM_MODEL}:generateContent?key={GEMINI_API_KEY}"
    
    system_prompt = (
        "Eres un experto en pedagogía. Analiza el texto proporcionado y genera un resumen "
        "conciso, profesional y didáctico en español. Debes mantener el tono informativo y "
        "enfocarte en los puntos clave para el estudio."
    )
    user_prompt = f"Por favor, genera un resumen en español del siguiente material de estudio:\n\n{text_content}"
    
    headers = {
        'Content-Type': 'application/json',
    }
    
    payload = {
        "contents": [{"parts": [{"text": user_prompt}]}],
        "systemInstruction": {"parts": [{"text": system_prompt}]},
    }

    try:
        response = requests.post(API_URL, headers=headers, data=json.dumps(payload))
        response.raise_for_status()
        
        result = response.json()
        
        summary = result['candidates'][0]['content']['parts'][0]['text']
        return summary
        
    except requests.exceptions.HTTPError as e:
        error_detail = f"Error de API: {e.response.status_code}. Mensaje: {e.response.text[:150]}"
        print(f"CRITICAL HTTP ERROR (Gemini API): {error_detail}")
        return f"Error: Fallo de comunicación con la IA. El servidor externo devolvió un error: {e.response.status_code}. La clave API parece ser rechazada (403)."
        
    except requests.exceptions.RequestException as e:
        print(f"CRITICAL NETWORK ERROR: {e}")
        return "Error: Fallo de red. No se pudo conectar con el servicio de IA de Gemini. Revisa tu conexión a Internet o firewall."
        
    except (KeyError, IndexError, json.JSONDecodeError) as e:
        print(f"CRITICAL JSON PARSING ERROR: {e}")
        return "Error: La IA no pudo generar una respuesta válida (KeyError/JSON). El texto pudo haber sido rechazado por políticas de contenido."

# ----------------------------------------------------------------------
# ENDPOINTS DE LA API 
# ----------------------------------------------------------------------

@app.get("/")
async def root():
    return {"message": "SEI API funcionando correctamente."}

@app.post("/api/summarize/")
async def summarize_material(
    file: UploadFile = File(...),
):
    """
    Endpoint para recibir un archivo y devolver su resumen.
    Soporta PDF, DOCX, PPTX, TXT, XLSX, MP4.
    """
    
    # 1. Definición de tipos de contenido y mapeo a funciones de extracción
    MIME_TYPES = {
        "application/pdf": extract_text_from_pdf_stream,
        "text/plain": lambda s: s.read().decode('utf-8').strip(),
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document": extract_text_from_docx_stream, # DOCX
        "application/vnd.openxmlformats-officedocument.presentationml.presentation": extract_text_from_pptx_stream, # PPTX
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": extract_text_from_xlsx_stream, # XLSX (Excel)
        "video/mp4": extract_text_from_mp4_stream, # MP4 (Video)
    }

    if file.content_type not in MIME_TYPES:
        raise HTTPException(
            status_code=400, 
            detail=f"Tipo de archivo no soportado: {file.content_type}. Soportados: PDF, TXT, DOCX, PPTX, XLSX, MP4."
        )
        
    # VALIDACIÓN: Asegurar que la clave API esté disponible en el entorno
    if not GEMINI_API_KEY:
         raise HTTPException(
            status_code=500, 
            detail="Error de configuración: La clave API de Gemini no está disponible internamente en el servidor."
        )

    # 2. Lectura y Extracción de Texto
    try:
        content = await file.read()
        file_stream = io.BytesIO(content)
        
        if file.content_type == "text/plain":
            text_content = file_stream.read().decode('utf-8').strip()
        else:
            extractor_func = MIME_TYPES[file.content_type]
            text_content = extractor_func(file_stream)

    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Error al leer/extraer el archivo: {e}")

    # 3. Validación de Contenido
    
    MIN_WORDS = 50 
    
    if "Error:" in text_content[:20]:
        # Si la función de extracción devolvió un error (ej. Video/Excel no soportado), lo enviamos al frontend
        raise HTTPException(status_code=422, detail=text_content)
        
    word_count = len(text_content.split())
    
    print(f"DEBUG: Archivo: {file.filename}, Tipo: {file.content_type}, Palabras extraídas: {word_count}")

    if word_count < MIN_WORDS:
        error_detail = f"El contenido extraído es demasiado corto ({word_count} palabras). Se requiere un mínimo de {MIN_WORDS} palabras para generar un resumen de calidad."
        raise HTTPException(status_code=422, detail=error_detail)

    # 4. Generación del Resumen con Gemini
    
    summary = generate_summary(text_content) 
    
    if "Error:" in summary[:20]:
        raise HTTPException(status_code=500, detail=summary)

    # 5. Respuesta Exitosa
    return JSONResponse(content={
        "filename": file.filename,
        "summary": summary,
        "char_count": len(text_content)
    })

# ----------------------------------------------------------------------
# Endpoint de Chat (Simulación)
# ----------------------------------------------------------------------

@app.post("/api/chat/")
async def chat_interaction(request_data: dict):
    """
    Simulación de chat interactivo que usaría el contexto cargado.
    """
    user_query = request_data.get("query", "")
    context_material = request_data.get("context", "Termodinámica Básica")
    
    if "entropía" in user_query.lower():
        response = (
            f"La entropía es una medida del desorden o la aleatoriedad de un sistema, "
            f"según el contexto de **{context_material}**. A nivel molecular, "
            f"cuanto mayor es la entropía, menos energía está disponible para realizar trabajo útil. "
            f"¿Te gustaría que te dé un ejemplo práctico con una taza de café caliente?"
        )
    elif "reforzamiento" in user_query.lower():
         response = (
            "Detecto que tienes dudas sobre la Primera Ley de la Termodinámica. "
            "Aquí tienes 3 ejercicios de práctica sobre conservación de la energía."
        )
    else:
        response = (
            f"Gracias por tu pregunta sobre '{user_query}'. En el contexto de {context_material}, "
            "la IA está procesando la información. Recuerda que siempre puedes preguntar por "
            "ejemplos prácticos o ejercicios."
        )

    return {"response": response}

# ----------------------------------------------------------------------
# INICIO DEL SERVIDOR
# ----------------------------------------------------------------------
