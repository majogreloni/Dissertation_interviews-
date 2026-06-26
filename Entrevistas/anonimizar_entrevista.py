"""
Anonimizador de entrevistas con Llama (via Ollama)
---------------------------------------------------
Uso:
    python anonimizar_entrevista.py entrevista.docx

Salida:
    entrevista_ANONIMIZADA.docx
"""

import sys
import json
import re
import requests
from docx import Document
from pathlib import Path

OLLAMA_URL = "http://localhost:11434/api/generate"
MODEL = "llama3.2:3b"


def extraer_texto_completo(doc):
    """Extrae todo el texto incluyendo tablas."""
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


def detectar_entidades_chunk(chunk, chunk_num):
    """Llama detecta personas y empresas en un fragmento."""
    prompt = f"""You are a research assistant. Extract ALL proper names from this interview fragment.

Return ONLY valid JSON, no other text:
{{
  "personas": ["full name or first name if only first name appears", ...],
  "empresas": ["company or organization name", ...]
}}

Include:
- All person names (full names AND standalone first names like "Franco", "Manuel")
- Researcher names (e.g. "Maria José Greloni")
- Company/organization names
- Use empty lists if none found

FRAGMENT {chunk_num}:
{chunk}
"""

    response = requests.post(OLLAMA_URL, json={
        "model": MODEL,
        "prompt": prompt,
        "stream": False,
        "options": {"temperature": 0}
    })

    if response.status_code != 200:
        raise Exception(f"Ollama error: {response.status_code}")

    respuesta = response.json()["response"].strip()
    match = re.search(r'\{.*\}', respuesta, re.DOTALL)
    if not match:
        print(f"  ⚠️  No JSON in chunk {chunk_num}, skipping")
        return [], []

    try:
        datos = json.loads(match.group())
        return datos.get("personas", []), datos.get("empresas", [])
    except json.JSONDecodeError:
        print(f"  ⚠️  Invalid JSON in chunk {chunk_num}, skipping")
        return [], []


def detectar_todas_entidades(texto_completo):
    """Procesa el texto en chunks para no perder nada."""
    chunk_size = 2000
    chunks = [texto_completo[i:i+chunk_size]
              for i in range(0, len(texto_completo), chunk_size)]

    todas_personas = set()
    todas_empresas = set()

    print(f"  Procesando {len(chunks)} fragmento(s)...")
    for i, chunk in enumerate(chunks, 1):
        personas, empresas = detectar_entidades_chunk(chunk, i)
        todas_personas.update([p.strip() for p in personas if p.strip()])
        todas_empresas.update([e.strip() for e in empresas if e.strip()])
        print(f"  Fragmento {i}: +{len(personas)} personas, +{len(empresas)} empresas")

    return list(todas_personas), list(todas_empresas)


def expandir_con_variantes(mapa):
    """Agrega variantes de cada nombre (solo primer nombre, solo apellido)."""
    mapa_expandido = dict(mapa)
    for nombre, etiqueta in list(mapa.items()):
        partes = nombre.split()
        if len(partes) > 1:
            # Agregar solo el primer nombre si no está ya en el mapa
            primer_nombre = partes[0]
            if primer_nombre not in mapa_expandido:
                mapa_expandido[primer_nombre] = etiqueta
    return mapa_expandido


def construir_mapa(personas, empresas):
    """Crea el diccionario de reemplazos."""
    mapa = {}
    for i, nombre in enumerate(sorted(personas), 1):
        if nombre:
            mapa[nombre] = f"ENTREVISTADO_{i}"
    for i, empresa in enumerate(sorted(empresas), 1):
        if empresa:
            mapa[empresa] = f"EMPRESA_{i}"
    return expandir_con_variantes(mapa)


def reemplazar_en_texto(texto, mapa):
    """Reemplaza todas las ocurrencias, primero los nombres más largos."""
    # Ordenar por longitud descendente para evitar reemplazos parciales
    for original in sorted(mapa.keys(), key=len, reverse=True):
        etiqueta = mapa[original]
        pattern = re.compile(r'\b' + re.escape(original) + r'\b', re.IGNORECASE)
        texto = pattern.sub(etiqueta, texto)
    return texto


def anonimizar_doc(ruta_entrada, numero="001"):
    ruta_entrada = Path(ruta_entrada)
    if not ruta_entrada.exists():
        print(f"❌ Archivo no encontrado: {ruta_entrada}")
        sys.exit(1)

    print(f"📄 Leyendo: {ruta_entrada.name}")
    doc = Document(ruta_entrada)
    texto_completo = extraer_texto_completo(doc)

    if not texto_completo.strip():
        print("❌ El documento está vacío.")
        sys.exit(1)

    print(f"🔍 Detectando nombres con Llama ({len(texto_completo)} caracteres)...")
    personas, empresas = detectar_todas_entidades(texto_completo)

    print(f"\n✅ Personas encontradas: {personas}")
    print(f"✅ Empresas encontradas: {empresas}")

    mapa = construir_mapa(personas, empresas)

    print(f"\n📋 Mapa de reemplazos:")
    for original, etiqueta in sorted(mapa.items(), key=lambda x: x[1]):
        print(f"   {original} → {etiqueta}")

    print("\n✏️  Aplicando anonimización...")
    doc_nuevo = Document(ruta_entrada)

    # Reemplazar en párrafos normales
    for parrafo in doc_nuevo.paragraphs:
        for run in parrafo.runs:
            if run.text:
                run.text = reemplazar_en_texto(run.text, mapa)

    # Reemplazar en tablas
    for tabla in doc_nuevo.tables:
        for fila in tabla.rows:
            for celda in fila.cells:
                for parrafo in celda.paragraphs:
                    for run in parrafo.runs:
                        if run.text:
                            run.text = reemplazar_en_texto(run.text, mapa)

    nombre_salida = f"Interview_{numero}_ANONIMIZADA.docx"
    ruta_salida = ruta_entrada.parent / nombre_salida
    doc_nuevo.save(ruta_salida)

    print(f"\n🎉 ¡Listo! Guardado como: {ruta_salida}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Uso: python anonimizar_entrevista.py archivo.docx")
        sys.exit(1)

    numero = input("📝 Número de entrevista (ej: 002, 003): ").strip().zfill(3)
    anonimizar_doc(sys.argv[1], numero)