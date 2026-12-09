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
