#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
generar_tts_gemini.py  (plantilla con placeholders, reanudación a nivel de chunk)
=================================================================================
Genera locuciones TTS con Gemini a partir de la tabla de un guion de audioguía
bilingüe:  ESPAÑOL | <IDIOMA DESTINO>

Qué hace:
  - Lee la tabla del .docx. La tabla se repite en TRÍOS de filas:
    [título, descripción, audioguía].
  - Coge SOLO la fila "audioguía" (3ª de cada trío) y SOLO la columna destino.
  - Para tras la última fila "Despedida" e ignora la sección de preguntas.
  - Trocea cada bloque por frases, genera cada trozo y los une en un WAV.

Reanudación (dos niveles):
  · Bloque terminado -> si su WAV final ya existe, se salta.
  · Bloque a medias  -> cada chunk se cachea en OUTPUT_DIR/.chunks/ nada más
                        generarse; al relanzar se reutiliza y solo se piden
                        los que faltan.

Uso:
  export GEMINI_API_KEY="tu_api_key"
  python3 generar_tts_gemini.py --dry-run   # lista bloques/trozos, sin API
  python3 generar_tts_gemini.py             # genera / reanuda

Dependencias:
  pip install python-docx google-genai
"""

import os
import re
import sys
import time
import glob
import wave
import unicodedata

from docx import Document

# ─────────────────────────────────────────────────────────────────────────────
# CONFIGURACIÓN  ← rellena los placeholders
# ─────────────────────────────────────────────────────────────────────────────
DOCX_PATH = "<RUTA_AL_GUION>.docx"          # p.ej. "GUION_TRADUCIR_FR-fr-FR.docx"
OUTPUT_DIR = "<CARPETA_SALIDA>"             # p.ej. "audios_fr"
CACHE_DIR = os.path.join(OUTPUT_DIR, ".chunks")

MODEL = "gemini-2.5-flash-preview-tts"      # alt: "gemini-2.5-pro-preview-tts",
                                            #      "gemini-3.1-flash-tts-preview"
VOICE = "<VOZ>"                             # p.ej. "Charon"
LANG_HINT = "<CODIGO_IDIOMA>"               # p.ej. "fr-FR" (solo informativo en logs)

MAX_CHARS = 1200          # máx. caracteres por chunk (chino: ~350)
SILENCE_MS = 300          # silencio entre chunks al unir

MAX_RETRIES = 4
RETRY_BACKOFF = 5         # segundos (backoff exponencial)

SAMPLE_RATE = 24000       # Gemini TTS devuelve PCM 16-bit mono 24 kHz
SAMPLE_WIDTH = 2
CHANNELS = 1

# ─────────────────────────────────────────────────────────────────────────────
# PROMPT DE ESTILO DE VOZ + WRAPPER  ← rellena los placeholders
# ─────────────────────────────────────────────────────────────────────────────
# IMPORTANTE: en modo TTS el prompt NO debe pedir "rewrite and translate";
# eso puede provocar un 400 INVALID_ARGUMENT. Pide solo narración en voz alta
# del texto tal cual, y describe la voz (tono, ritmo, carácter).
STYLE_PROMPT = """<STYLE_PROMPT>
Ejemplo de enfoque:
Produce ONLY a spoken audio narration of the text provided below.
Read that text aloud exactly as written. Do NOT translate, rewrite or add anything.
Voice: <descripción de la voz: grave, autoritaria, ritmo, energía...>"""

# Delimita el texto a locutar, escrito en el idioma destino.
# Ej. francés: "\n\n[TEXTE À LIRE — narre à voix haute uniquement le texte suivant,
#               en français, sans le réécrire ni le traduire] :\n"
WRAPPER = "\n\n<WRAPPER_EN_IDIOMA_DESTINO>:\n"

# Fila de cabecera de la tabla (columna 0) que se salta.
HEADER_COL0 = "ESPAÑOL"

# Marcadores que indican el inicio de la sección de preguntas (se corta ahí).
QUESTION_TAIL_RE = r"(¡?\s*PREGUNTA\s*\d|QUESTION\s*\d|السؤال|\d+[.\sºª]*PERGUNTA)"

# Separador de frases. Para chino usa:  r"(?<=[。！？!?…])\s*"
# Para árabe añade ؟:                   r"(?<=[.!?…؟])\s+"
SENTENCE_SPLIT_RE = r"(?<=[.!?…])\s+"


# ─────────────────────────────────────────────────────────────────────────────
# EXTRACCIÓN Y TROCEADO
# ─────────────────────────────────────────────────────────────────────────────
def _norm(t):
    return re.sub(r"\s+", " ", t.replace("\n", " ")).strip()


def _strip_question_tail(t):
    m = re.search(QUESTION_TAIL_RE, t, re.IGNORECASE)
    return t[:m.start()].strip() if m else t


def extraer_bloques(docx_path):
    doc = Document(docx_path)
    filas = []
    for tabla in doc.tables:
        for fila in tabla.rows:
            celdas = fila.cells
            if len(celdas) < 2:
                continue
            origen, destino = _norm(celdas[0].text), _norm(celdas[1].text)
            if origen.upper() == HEADER_COL0:
                continue
            filas.append((origen, destino))
    trios = [(filas[i][0], filas[i + 2][1]) for i in range(0, len(filas) - 2, 3)]
    idx = max((i for i, (t, _) in enumerate(trios) if "despedida" in t.lower()),
              default=len(trios) - 1)
    return [(t, _strip_question_tail(d)) for t, d in trios[: idx + 1]]


def trocear(texto, max_chars=MAX_CHARS):
    frases = re.split(SENTENCE_SPLIT_RE, texto.strip())
    trozos, buf = [], ""
    for fr in frases:
        if not fr:
            continue
        if buf and len(buf) + 1 + len(fr) > max_chars:
            trozos.append(buf)
            buf = fr
        else:
            buf = f"{buf} {fr}".strip()
    if buf:
        trozos.append(buf)
    return trozos


def slug(texto, maxlen=45):
    t = unicodedata.normalize("NFKD", texto).encode("ascii", "ignore").decode()
    t = re.sub(r"[^\w\s-]", "", t).strip().lower()
    return re.sub(r"[\s_-]+", "-", t)[:maxlen].strip("-")


# ─────────────────────────────────────────────────────────────────────────────
# AUDIO + CACHÉ DE CHUNKS
# ─────────────────────────────────────────────────────────────────────────────
def _silence(ms):
    return b"\x00" * int(SAMPLE_RATE * SAMPLE_WIDTH * CHANNELS * ms / 1000)


def escribir_wav(pcm, ruta):
    with wave.open(ruta, "wb") as w:
        w.setnchannels(CHANNELS)
        w.setsampwidth(SAMPLE_WIDTH)
        w.setframerate(SAMPLE_RATE)
        w.writeframes(pcm)


def _chunk_cache_path(bi, ci):
    return os.path.join(CACHE_DIR, f"b{bi:02d}_c{ci:03d}.pcm")


def _limpiar_cache_bloque(bi):
    for f in glob.glob(os.path.join(CACHE_DIR, f"b{bi:02d}_c*.pcm")):
        try:
            os.remove(f)
        except OSError:
            pass


# ─────────────────────────────────────────────────────────────────────────────
# SÍNTESIS
# ─────────────────────────────────────────────────────────────────────────────
def crear_cliente():
    from google import genai
    if not os.environ.get("GEMINI_API_KEY"):
        sys.exit("ERROR: define la variable de entorno GEMINI_API_KEY.")
    return genai.Client()


def sintetizar_trozo(client, texto):
    """Genera el PCM de un trozo con la voz y el estilo dados (con reintentos)."""
    from google.genai import types

    contenido = f"{STYLE_PROMPT}{WRAPPER}{texto}"
    cfg = types.GenerateContentConfig(
        response_modalities=["AUDIO"],
        speech_config=types.SpeechConfig(
            voice_config=types.VoiceConfig(
                prebuilt_voice_config=types.PrebuiltVoiceConfig(voice_name=VOICE)
            )
        ),
    )
    ultimo = None
    for intento in range(1, MAX_RETRIES + 1):
        try:
            resp = client.models.generate_content(
                model=MODEL, contents=contenido, config=cfg)
            return resp.candidates[0].content.parts[0].inline_data.data
        except Exception as e:  # noqa: BLE001
            ultimo = e
            espera = RETRY_BACKOFF * (2 ** (intento - 1))
            print(f"      ⚠ intento {intento}/{MAX_RETRIES} falló ({e}). "
                  f"Reintento en {espera}s…")
            time.sleep(espera)
    raise RuntimeError(f"No se pudo sintetizar el trozo: {ultimo}")


# ─────────────────────────────────────────────────────────────────────────────
# PROGRAMA PRINCIPAL
# ─────────────────────────────────────────────────────────────────────────────
def main():
    dry_run = "--dry-run" in sys.argv

    bloques = extraer_bloques(DOCX_PATH)
    print(f"Bloques de audioguía detectados: {len(bloques)}  "
          f"(idioma: {LANG_HINT}, voz: {VOICE}, modelo: {MODEL})")
    print("─" * 78)

    if dry_run:
        for i, (titulo, texto) in enumerate(bloques, 1):
            print(f"{i:02d}. {titulo[:50]:50s} | {len(texto):4d} chars | "
                  f"{len(trocear(texto))} trozo(s)")
        print("─" * 78)
        print("Dry-run: no se ha llamado a la API. Quita --dry-run para generar.")
        return

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    os.makedirs(CACHE_DIR, exist_ok=True)
    client = crear_cliente()

    hechos = nuevos = reusados = 0
    for i, (titulo, texto) in enumerate(bloques, 1):
        bi = i - 1
        nombre = f"{i:02d}_{slug(titulo)}.wav"
        ruta = os.path.join(OUTPUT_DIR, nombre)

        # Nivel 1: bloque ya terminado -> saltar.
        if os.path.exists(ruta):
            print(f"{i:02d}. ✓ ya completo, salto: {nombre}")
            hechos += 1
            continue

        trozos = trocear(texto)
        print(f"{i:02d}. {titulo[:50]} — {len(trozos)} trozo(s)")

        # Nivel 2: por chunk -> reutilizar cacheados, generar solo los que falten.
        partes = []
        for ci, trozo in enumerate(trozos):
            cache = _chunk_cache_path(bi, ci)
            if os.path.exists(cache):
                with open(cache, "rb") as f:
                    pcm = f.read()
                print(f"      ↺ trozo {ci + 1}/{len(trozos)} reutilizado de caché")
                reusados += 1
            else:
                print(f"      · trozo {ci + 1}/{len(trozos)} generando "
                      f"({len(trozo)} chars)…")
                pcm = sintetizar_trozo(client, trozo)
                with open(cache, "wb") as f:      # se guarda ANTES de seguir
                    f.write(pcm)
                nuevos += 1
            if partes:
                partes.append(_silence(SILENCE_MS))
            partes.append(pcm)

        escribir_wav(b"".join(partes), ruta)
        _limpiar_cache_bloque(bi)
        print(f"      → guardado: {ruta}")
        hechos += 1

    print("─" * 78)
    print(f"Bloques listos: {hechos}/{len(bloques)}  "
          f"(chunks nuevos: {nuevos}, reutilizados de caché: {reusados})")
    print(f"Audios en: {os.path.abspath(OUTPUT_DIR)}")
    print("Para MP3 (requiere ffmpeg):")
    print(f'  for f in {OUTPUT_DIR}/*.wav; do ffmpeg -i "$f" "${{f%.wav}}.mp3"; done')


if __name__ == "__main__":
    main()
