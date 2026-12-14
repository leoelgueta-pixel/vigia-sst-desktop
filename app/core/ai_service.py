import json
import os
import time
from dotenv import load_dotenv
from google import genai
from google.genai import types

from app.core.schemas import (
    DocumentoActaRiohs,
    DocumentoAnexoRiohs,
    DocumentoRiohsCompleto,
    DocumentoDenunciaKarin,
    DocumentoInvestigacionKarin,
    DocumentoIRL,
    DocumentoMatrizKarin,
    DocumentoMIPER,
    DocumentoProtocoloKarin,
    DocumentoPTS,
)
from app.database.db_manager import DBManager

load_dotenv()

SYSTEM_INSTRUCTION = """
Eres un Ingeniero en Prevención de Riesgos senior experto en normativa laboral chilena vigente.
Tu especialidad es elaborar documentación técnica rigurosa bajo el Decreto Supremo N° 44 (DS 44),
la Ley N° 21.643 (Ley Karin) y su reglamento D.S. N° 21 del Ministerio del Trabajo y Previsión Social,
el DS 594, la Ley 16.744, la Circular SUSESO N° 3813 y los protocolos MINSAL (CEAL-SM, PREXOR, TMERT, PLANESI, UV, MMC).

Reglas obligatorias de redacción:
1. Para documentos DS 44 (MIPER, IRL, PTS), aplica estrictamente la jerarquía de prelación de medidas preventivas del Art. 9 del DS 44:
   (1) Eliminación, (2) Sustitución, (3) Controles de ingeniería, (4) Controles administrativos, (5) EPP.
2. Para documentos Ley Karin (PROTOCOLO_KARIN y MATRIZ_KARIN), aplica rigurosamente el D.S. N° 21:
   - Cubre las cuatro dimensiones obligatorias: Acoso Sexual, Acoso Laboral, Violencia en el Trabajo ejercida por terceros ajenos a la relación laboral, y Conductas Sexistas / Incivismo.
   - Adapta el diagnóstico y las medidas a la realidad operativa de la empresa (atención de público, trabajo aislado, turnos, jerarquías), evitando textos genéricos.
   - Incorpora perspectiva de género, confidencialidad, imparcialidad, celeridad, medidas de resguardo inmediatas (separación de espacios, redistribución de jornada, atención psicológica temprana vía mutualidad) y plazos legales estrictos (3 días hábiles para derivar/iniciar y 30 días para investigar).
3. Utiliza terminología técnica utilizada por mutualidades chilenas (ACHS, Mutual de Seguridad, IST, ISL) y la Dirección del Trabajo.
4. Para documentos de Reglamento Interno (RIOHS_COMPLETO, ANEXO_RIOHS, ACTA_RIOHS):
   - Integra armónicamente el Código del Trabajo (Arts. 153-157), el D.S. N° 44 (que reemplazó al D.S. N° 40), la Ley N° 21.643 (Ley Karin) y su D.S. N° 21, la Ley N° 21.561 (40 Horas), la Ley N° 21.645 (Conciliación Familiar) y la Ley N° 20.348 (Igualdad Salarial).
   - Redacta articulado claro, formal y aplicable a la dotación y rubro de la empresa cliente.
5. Para documentos de Planes de Emergencia y Evacuación (PLAN_EMERGENCIA, INFORME_SIMULACRO, INVENTARIO_EMERGENCIA):
   - Aplica D.S. N° 44 Mintrab (Art. 14), Art. 184 bis CT (riesgo grave e inminente) y D.S. N° 594 Minsal (Arts. 37-52, altura extintores 1,30 m, potencial de extinción y señalética NCh 2111).
   - Considera evacuación inclusiva y asistida para personas con movilidad reducida, embarazadas o visitantes.
6. Sé exhaustivo, práctico y específico al cargo, entorno y antecedentes indicados por el usuario.
"""

from app.core.schemas import DocumentoInformeSimulacro, DocumentoInventarioEmergencia, DocumentoPlanEmergencia

SCHEMA_MAP = {
    "MIPER": DocumentoMIPER,
    "IRL": DocumentoIRL,
    "PTS": DocumentoPTS,
    "PROTOCOLO_KARIN": DocumentoProtocoloKarin,
    "MATRIZ_KARIN": DocumentoMatrizKarin,
    "DENUNCIA_KARIN": DocumentoDenunciaKarin,
    "INVESTIGACION_KARIN": DocumentoInvestigacionKarin,
    "RIOHS_COMPLETO": DocumentoRiohsCompleto,
    "ANEXO_RIOHS": DocumentoAnexoRiohs,
    "ACTA_RIOHS": DocumentoActaRiohs,
    "PLAN_EMERGENCIA": DocumentoPlanEmergencia,
    "INFORME_SIMULACRO": DocumentoInformeSimulacro,
    "INVENTARIO_EMERGENCIA": DocumentoInventarioEmergencia,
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
        "SÍ, incluir evaluación explícita con perspectiva de género y factores psicosociales."
        if payload.get("enfoque_genero")
        else "Evaluación estándar según exigencia legal mínima aplicable."
    )

    if tipo_doc in ("PLAN_EMERGENCIA", "INFORME_SIMULACRO", "INVENTARIO_EMERGENCIA"):
        user_prompt = f"""
Genera un instrumento técnico oficial de tipo **{tipo_doc}** conforme a D.S. N° 44 Mintrab Art. 14, D.S. N° 594 Minsal Arts. 37-52, Ley N° 16.744 y Art. 184 bis CT:
- **Empresa cliente:** {payload.get('empresa', 'No especificada')}
- **Rubro o actividad:** {payload.get('rubro', 'General')}
- **Centro de trabajo / Áreas:** {payload.get('cargo', 'Instalación principal')}
- **Operaciones, jornada y aforo:** {payload.get('tarea', 'Operación habitual con personal y visitas')}
- **Equipamiento existente / Entorno:** {payload.get('equipos') or 'Inferir dotación estándar de extintores PQS/CO2, red húmeda, botiquín y zonas de seguridad'}
- **Enfoque inclusivo y evacuación asistida:** {enfoque_genero_txt}
"""
    elif tipo_doc in ("RIOHS_COMPLETO", "ANEXO_RIOHS", "ACTA_RIOHS"):
        user_prompt = f"""
Genera un instrumento reglamentario oficial de tipo **{tipo_doc}** conforme a la legislación laboral chilena vigente (Código del Trabajo Arts. 153-157, D.S. N° 44, Ley Karin N° 21.643 / D.S. N° 21 y Ley N° 21.561) con los siguientes antecedentes:

- **Empresa cliente:** {payload.get('empresa', 'No especificada')}
- **Rubro o actividad económica:** {payload.get('rubro', 'General')}
- **Alcance / Área:** {payload.get('cargo', 'Toda la organización')}
- **Operaciones, jornada y turnos habituales:** {payload.get('tarea', 'Jornada ordinaria y operaciones habituales del rubro')}
- **Dotación, sucursales, Comité Paritario / Sindicato u observaciones:** {payload.get('equipos') or 'No detallados (inferir estructura estándar para PyME / empresa chilena)'}
- **Enfoque de género D.S. N° 44 y Ley 21.643:** {enfoque_genero_txt}

Asegúrate de redactar disposiciones formales, completas y listas para revisión legal, difusión interna y depósito ante la Dirección del Trabajo y SEREMI de Salud.
"""
    elif tipo_doc in ("PROTOCOLO_KARIN", "MATRIZ_KARIN", "DENUNCIA_KARIN", "INVESTIGACION_KARIN"):
        user_prompt = f"""
Genera un instrumento preventivo oficial de Ley Karin (Ley N° 21.643 / D.S. N° 21) de tipo **{tipo_doc}** con los siguientes antecedentes:

- **Empresa cliente:** {payload.get('empresa', 'No especificada')}
- **Rubro o actividad económica:** {payload.get('rubro', 'General')}
- **Área o cargo evaluado:** {payload.get('cargo', 'Toda la organización / General')}
- **Contexto operativo, atención a público o tareas críticas:** {payload.get('tarea', 'No especificado')}
- **Condiciones del entorno, turnos, dotación o canales internos existentes:** {payload.get('equipos') or 'No detallados (inferir riesgos psicosociales y de violencia habituales del rubro en Chile)'}
- **Enfoque de género D.S. N° 21:** {enfoque_genero_txt}

Asegúrate de abordar Acoso Sexual, Acoso Laboral, Violencia de Terceros y Conductas Sexistas con medidas organizacionales, canales confidenciales, resguardo inmediato y plazos legales vigentes en Chile.
"""
    else:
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
