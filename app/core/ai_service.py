import json
import os
import time
from dotenv import load_dotenv
from google import genai
from google.genai import types

from app.core.schemas import DocumentoIRL, DocumentoMIPER, DocumentoPTS
from app.database.db_manager import DBManager

load_dotenv()

SYSTEM_INSTRUCTION = """
Eres un Ingeniero en Prevención de Riesgos senior experto en normativa laboral chilena vigente.
Tu especialidad es elaborar documentación técnica rigurosa bajo el Decreto Supremo N° 44 (DS 44)
del Ministerio del Trabajo y Previsión Social, el DS 594, la Ley 16.744 y los protocolos MINSAL
(PREXOR, TMERT, PLANESI, Psicosocial CEAL-SM, UV solar, Manejo Manual de Cargas).

Reglas obligatorias de redacción:
1. Aplica estrictamente la jerarquía de prelación de medidas preventivas del Art. 9 del DS 44:
   (1) Eliminación, (2) Sustitución, (3) Controles de ingeniería, (4) Controles administrativos, (5) EPP.
2. Nunca propongas únicamente el uso de EPP como medida principal si existen controles de ingeniería o administrativos viables.
3. Si se solicita enfoque de género (Art. 7 DS 44), analiza riesgos ergonómicos, adecuación de EPP, exposición a agentes químicos/biológicos y condiciones sanitarias diferenciadas.
4. Utiliza terminología técnica utilizada por mutualidades chilenas (ACHS, Mutual de Seguridad, IST, ISL).
5. Sé exhaustivo, práctico y específico al cargo, herramientas y sustancias indicadas por el usuario.
"""

SCHEMA_MAP = {
    "MIPER": DocumentoMIPER,
    "IRL": DocumentoIRL,
    "PTS": DocumentoPTS,
}


def generar_documento_ds44(payload: dict, max_reintentos: int = 3) -> dict:
    """Envía los datos del formulario a Gemini usando el modelo configurado en SQLite."""
    cfg = DBManager().obtener_configuracion()
    api_key = (cfg.get("gemini_api_key") or os.getenv("GEMINI_API_KEY") or "").strip()
    model_name = (cfg.get("gemini_model") or "gemini-3.5-flash-lite").strip()

    if not api_key:
        raise ValueError(
            "No se encontró una API Key de Gemini. Ve a la pestaña 'Configuración' en el menú lateral e ingresa tu clave."
        )

    tipo_doc = payload.get("tipo_documento", "MIPER").upper()
    schema_cls = SCHEMA_MAP.get(tipo_doc, DocumentoMIPER)

    enfoque_genero_txt = (
        "SÍ, incluir evaluación explícita con perspectiva de género y factores psicosociales según Art. 7 del DS 44."
        if payload.get("enfoque_genero")
        else "Evaluación estándar (indicar 'No aplica diferenciación específica' si corresponde)."
    )

    user_prompt = f"""
Genera un documento técnico preventivo de tipo **{tipo_doc}** con los siguientes antecedentes:

- **Empresa cliente:** {payload.get('empresa', 'No especificada')}
- **Rubro o actividad económica:** {payload.get('rubro', 'General')}
- **Cargo evaluado:** {payload.get('cargo', 'No especificado')}
- **Tarea específica a ejecutar:** {payload.get('tarea', 'No especificada')}
- **Equipos, herramientas, sustancias o condiciones del entorno:** {payload.get('equipos') or 'No detallados (inferir los habituales del cargo y tarea)'}
- **Enfoque de género DS 44:** {enfoque_genero_txt}

Asegúrate de cubrir todas las etapas críticas (preparación, ejecución y término) con medidas de control concretas y aplicables en terreno en Chile.
"""

    client = genai.Client(api_key=api_key)
    ultimo_error = None

    for intento in range(1, max_reintentos + 1):
        try:
            response = client.models.generate_content(
                model=model_name,
                contents=user_prompt,
                config=types.GenerateContentConfig(
                    system_instruction=SYSTEM_INSTRUCTION,
                    response_mime_type="application/json",
                    response_schema=schema_cls,
                    temperature=0.25,
                ),
            )

            if response.parsed is not None:
                return response.parsed.model_dump()

            return json.loads(response.text)

        except Exception as exc:
            ultimo_error = exc
            msg = str(exc)
            es_temporal = any(cod in msg for cod in ("503", "429", "UNAVAILABLE", "RESOURCE_EXHAUSTED"))
            if es_temporal and intento < max_reintentos:
                time.sleep(2 * intento)
                continue
            raise

    raise ultimo_error