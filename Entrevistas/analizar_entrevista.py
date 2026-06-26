"""
Analizador de entrevistas de disertación
-----------------------------------------
Uso:
    python analizar_entrevista.py Interview_001_ANONIMIZADA.docx

Salida:
    Interview_001_MEMO.docx

Genera un memo estructurado con:
- Perfil del entrevistado
- Hallazgos por sub-pregunta (SQ1, SQ2, SQ3)
- Insights clave
- Conexiones teóricas
"""

import sys
import json
import re
import requests
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from pathlib import Path

OLLAMA_URL = "http://localhost:11434/api/generate"
MODEL = "llama3.2:3b"

GUIA_CONTEXTO = """
Sos un asistente de investigación académica. Estás ayudando a analizar entrevistas para una disertación de maestría sobre adopción de Agentic AI en PYMEs latinoamericanas.

La pregunta central de la investigación es:
"How do SMEs in Latin America identify agentic AI as a potential solution, decide whether to adopt it, and navigate the challenges of adoption?"

Las tres sub-preguntas son:
- SQ1: ¿Cómo los tomadores de decisión de PYMEs toman conciencia e identifican la agentic AI como solución viable? (awareness, triggers, casos de uso percibidos - conecta con: Diffusion of Innovations, TOE contexto tecnológico, affordances)
- SQ2: ¿Qué factores organizacionales, económicos y contextuales moldean la decisión de adoptar o no agentic AI? (enablers, barreras, recursos, riesgo percibido - conecta con: TOE, dynamic capabilities)
- SQ3: ¿Qué desafíos emergen cuando las PYMEs intentan experimentar o implementar agentic AI? (integración, skills, value capture - conecta con: TOE, dynamic capabilities, literatura de adopción de AI)

Marco teórico relevante:
- TOE framework (Technology, Organization, Environment)
- Dynamic capabilities (Teece): sensing, seizing, transforming
- Diffusion of Innovations (Rogers)
- Affordances
"""


def extraer_texto(ruta):
    doc = Document(ruta)
    textos = []
    for p in doc.paragraphs:
        if p.text.strip():
            textos.append(p.text)
    for tabla in doc.tables:
        for fila in tabla.rows:
            for celda in fila.cells:
                for p in celda.paragraphs:
                    if p.text.strip():
                        textos.append(p.text)
    return "\n".join(textos)


def llamar_llama(prompt):
    response = requests.post(OLLAMA_URL, json={
        "model": MODEL,
        "prompt": prompt,
        "stream": False,
        "options": {"temperature": 0.3, "num_predict": 800}
    })
    if response.status_code != 200:
        raise Exception(f"Ollama error: {response.status_code}")
    return response.json()["response"].strip()


def analizar_seccion(texto, pregunta):
    prompt = f"""{GUIA_CONTEXTO}

Analizá el siguiente fragmento de entrevista y respondé SOLO lo que se pide, en español, de forma concisa (máximo 4 oraciones):

{pregunta}

ENTREVISTA (fragmento):
{texto[:2500]}
"""
    return llamar_llama(prompt)


def extraer_perfil(texto):
    prompt = f"""{GUIA_CONTEXTO}

Del siguiente texto de entrevista, extraé SOLO la información de perfil. Respondé ÚNICAMENTE con JSON válido, sin texto extra:

{{
  "sector": "sector de la empresa",
  "tamanio": "número aproximado de empleados",
  "ubicacion": "ciudad/país",
  "rol_entrevistado": "rol del entrevistado",
  "antiguedad_empresa": "años de la empresa",
  "etapa_ai": "descripción breve del nivel de adopción de AI"
}}

ENTREVISTA:
{texto[:2000]}
"""
    respuesta = llamar_llama(prompt)
    match = re.search(r'\{.*\}', respuesta, re.DOTALL)
    if match:
        try:
            return json.loads(match.group())
        except:
            pass
    return {
        "sector": "Ver transcripción",
        "tamanio": "Ver transcripción",
        "ubicacion": "Ver transcripción",
        "rol_entrevistado": "Ver transcripción",
        "antiguedad_empresa": "Ver transcripción",
        "etapa_ai": "Ver transcripción"
    }


def extraer_citas(texto):
    prompt = f"""Del siguiente texto de entrevista, extraé exactamente 3 citas textuales cortas (máximo 30 palabras cada una) que sean más relevantes para una investigación sobre adopción de AI en PYMEs latinoamericanas. 

Respondé SOLO con JSON válido:
{{"citas": ["cita 1", "cita 2", "cita 3"]}}

ENTREVISTA:
{texto[:3000]}
"""
    respuesta = llamar_llama(prompt)
    match = re.search(r'\{.*\}', respuesta, re.DOTALL)
    if match:
        try:
            datos = json.loads(match.group())
            return datos.get("citas", [])
        except:
            pass
    return []


def extraer_insights(texto):
    prompt = f"""{GUIA_CONTEXTO}

Analizá esta entrevista y listá exactamente 5 insights clave para la investigación. Cada insight debe ser específico, accionable y conectado con el marco teórico.

Respondé SOLO con JSON válido:
{{"insights": ["insight 1", "insight 2", "insight 3", "insight 4", "insight 5"]}}

ENTREVISTA:
{texto[:3000]}
"""
    respuesta = llamar_llama(prompt)
    match = re.search(r'\{.*\}', respuesta, re.DOTALL)
    if match:
        try:
            datos = json.loads(match.group())
            return datos.get("insights", [])
        except:
            pass
    return []


def generar_memo(ruta_entrada):
    ruta_entrada = Path(ruta_entrada)
    print(f"📄 Leyendo: {ruta_entrada.name}")
    texto = extraer_texto(ruta_entrada)

    print("👤 Extrayendo perfil...")
    perfil = extraer_perfil(texto)

    print("🔍 Analizando SQ1 (Awareness)...")
    sq1 = analizar_seccion(texto,
        "¿Cómo tomó conciencia esta organización de la AI agentic? ¿Cuál fue el trigger o punto de partida? ¿Fue interno o externo? ¿Qué problema concreto intentaban resolver?")

    print("🔍 Analizando SQ2 (Decisión)...")
    sq2 = analizar_seccion(texto,
        "¿Qué factores organizacionales, económicos o contextuales influyeron en la decisión de adoptar AI? ¿Quién tomó la decisión? ¿Qué recursos movilizaron? ¿Hubo barreras o resistencias?")

    print("🔍 Analizando SQ3 (Implementación)...")
    sq3 = analizar_seccion(texto,
        "¿Qué desafíos concretos encontraron al implementar AI o agentes? ¿Qué problemas de integración, capacidades o cultura organizacional emergieron?")

    print("💡 Extrayendo insights clave...")
    insights = extraer_insights(texto)

    print("💬 Extrayendo citas relevantes...")
    citas = extraer_citas(texto)

    print("📝 Generando conexiones teóricas...")
    teoria = analizar_seccion(texto,
        "¿Qué conexiones teóricas relevantes encontrás con: TOE framework, dynamic capabilities de Teece (sensing/seizing/transforming), Diffusion of Innovations de Rogers? Sé específico con evidencia de la entrevista.")

    # --- Crear el documento Word ---
    doc = Document()

    # Estilo general
    style = doc.styles['Normal']
    style.font.name = 'Arial'
    style.font.size = Pt(11)

    # Título
    titulo = doc.add_heading('MEMO DE ANÁLISIS DE ENTREVISTA', 0)
    titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER

    subtitulo = doc.add_paragraph(f"Archivo: {ruta_entrada.name}")
    subtitulo.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph()

    # --- PERFIL ---
    doc.add_heading('1. PERFIL DEL ENTREVISTADO Y ORGANIZACIÓN', level=1)
    tabla = doc.add_table(rows=6, cols=2)
    tabla.style = 'Table Grid'
    campos = [
        ("Sector", perfil.get("sector", "")),
        ("Tamaño", perfil.get("tamanio", "")),
        ("Ubicación", perfil.get("ubicacion", "")),
        ("Rol del entrevistado", perfil.get("rol_entrevistado", "")),
        ("Antigüedad empresa", perfil.get("antiguedad_empresa", "")),
        ("Etapa de adopción AI", perfil.get("etapa_ai", "")),
    ]
    for i, (campo, valor) in enumerate(campos):
        tabla.rows[i].cells[0].text = campo
        tabla.rows[i].cells[1].text = valor
        tabla.rows[i].cells[0].paragraphs[0].runs[0].bold = True

    doc.add_paragraph()

    # --- SQ1 ---
    doc.add_heading('2. SQ1 — AWARENESS E IDENTIFICACIÓN', level=1)
    doc.add_paragraph('¿Cómo identificaron la AI agentic como solución viable?', style='Normal').runs[0].italic = True
    doc.add_paragraph(sq1)
    doc.add_paragraph()

    # --- SQ2 ---
    doc.add_heading('3. SQ2 — DECISIÓN DE ADOPCIÓN', level=1)
    doc.add_paragraph('Factores organizacionales, económicos y contextuales que moldearon la decisión.', style='Normal').runs[0].italic = True
    doc.add_paragraph(sq2)
    doc.add_paragraph()

    # --- SQ3 ---
    doc.add_heading('4. SQ3 — DESAFÍOS DE IMPLEMENTACIÓN', level=1)
    doc.add_paragraph('Desafíos concretos en la experimentación e implementación.', style='Normal').runs[0].italic = True
    doc.add_paragraph(sq3)
    doc.add_paragraph()

    # --- INSIGHTS ---
    doc.add_heading('5. INSIGHTS CLAVE', level=1)
    for i, insight in enumerate(insights, 1):
        p = doc.add_paragraph(style='Normal')
        p.add_run(f"{i}. ").bold = True
        p.add_run(insight)
    doc.add_paragraph()

    # --- CITAS ---
    doc.add_heading('6. CITAS RELEVANTES', level=1)
    for cita in citas:
        p = doc.add_paragraph(style='Normal')
        p.add_run(f'"{cita}"').italic = True
    doc.add_paragraph()

    # --- TEORÍA ---
    doc.add_heading('7. CONEXIONES TEÓRICAS', level=1)
    doc.add_paragraph('TOE Framework | Dynamic Capabilities (Teece) | Diffusion of Innovations (Rogers)', style='Normal').runs[0].italic = True
    doc.add_paragraph(teoria)

    # Guardar
    nombre_salida = ruta_entrada.stem.replace('_ANONIMIZADA', '') + '_MEMO.docx'
    ruta_salida = ruta_entrada.parent / nombre_salida
    doc.save(ruta_salida)
    print(f"\n🎉 ¡Memo generado! → {ruta_salida}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Uso: python analizar_entrevista.py Interview_001_ANONIMIZADA.docx")
        sys.exit(1)
    generar_memo(sys.argv[1]) 