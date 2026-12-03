from typing import Literal
from pydantic import BaseModel, Field


# ==============================================================================
# 1. ESQUEMA PARA MATRIZ MIPER (DS 44)
# ==============================================================================
class FilaMIPER(BaseModel):
    proceso_o_etapa: str = Field(
        ..., description="Proceso general o etapa operativa donde se ejecuta la labor."
    )
    actividad_o_tarea: str = Field(
        ..., description="Tarea específica evaluada (rutinaria o no rutinaria)."
    )
    peligro_identificado: str = Field(
        ..., description="Fuente, situación o acto con potencial de causar daño."
    )
    riesgo_asociado: str = Field(
        ..., description="Evento peligroso o exposición (ej: caída distinto nivel, contacto eléctrico)."
    )
    consecuencia_posible: str = Field(
        ..., description="Lesión física, enfermedad profesional o daño material esperado."
    )
    consideracion_genero_ds44: str = Field(
        ...,
        description="Evaluación diferenciada con enfoque de género, embarazo, lactancia o factores psicosociales según Art. 7 del DS 44.",
    )
    probabilidad: int = Field(
        ..., ge=1, le=4, description="Escala 1 a 4 (1: Baja, 2: Media, 3: Alta, 4: Muy Alta)."
    )
    severidad: int = Field(
        ..., ge=1, le=4, description="Escala 1 a 4 (1: Leve, 2: Moderada, 3: Grave, 4: Fatal/Incapacitante)."
    )
    nivel_riesgo_inicial: Literal["Bajo", "Moderado", "Importante", "Intolerable"] = Field(
        ..., description="Clasificación resultante de Probabilidad x Severidad."
    )
    medida_eliminacion_sustitucion: str = Field(
        ..., description="1er y 2do nivel de prelación DS 44: cómo eliminar el peligro o sustituirlo por uno menor (o 'No aplicable técnicamente')."
    )
    medida_control_ingenieria: str = Field(
        ..., description="3er nivel de prelación DS 44: barreras físicas, resguardos, ventilación o aislación."
    )
    medida_control_administrativo: str = Field(
        ..., description="4to nivel de prelación DS 44: procedimientos, señalética, rotación, permisos de trabajo y capacitación."
    )
    epp_requeridos: list[str] = Field(
        ..., description="5to nivel de prelación DS 44: lista de Elementos de Protección Personal certificados requeridos."
    )
    responsable_implementacion: str = Field(
        ..., description="Cargo responsable de verificar el cumplimiento en terreno (ej: Supervisor, Jefe de Terreno)."
    )


class DocumentoMIPER(BaseModel):
    titulo_matriz: str
    empresa: str
    rubro: str
    cargo_evaluado: str
    normativa_aplicable: list[str] = Field(
        ..., description="Leyes, decretos (DS 44, DS 594, Ley 16.744) y protocolos MINSAL aplicables."
    )
    filas: list[FilaMIPER] = Field(
        ..., description="Mínimo 4 a 6 filas detalladas cubriendo todas las etapas críticas de la tarea."
    )


# ==============================================================================
# 2. ESQUEMA PARA IRL - INFORMACIÓN DE RIESGOS LABORALES (Art. 15 DS 44)
# ==============================================================================
class RiesgoCriticoIRL(BaseModel):
    peligro: str
    riesgo_y_consecuencia: str
    medidas_preventivas_y_control: str = Field(
        ..., description="Medidas técnicas y administrativas siguiendo la prelación del DS 44."
    )
    metodo_trabajo_correcto: str = Field(
        ..., description="Forma segura y obligatoria de ejecutar la actividad para evitar el riesgo."
    )


class DocumentoIRL(BaseModel):
    titulo_documento: str
    empresa: str
    cargo_trabajador: str
    descripcion_funciones_y_tareas: str
    marco_legal_ds44: str = Field(
        ..., description="Referencia al cumplimiento del Art. 15 del Decreto Supremo N° 44 del Ministerio del Trabajo."
    )
    riesgos_laborales_informados: list[RiesgoCriticoIRL] = Field(
        ..., description="Detalle completo de los riesgos inherentes al cargo y entorno."
    )
    epp_obligatorios: list[str]
    sustancias_peligrosas_o_agentes: str = Field(
        ..., description="Identificación de sustancias químicas, agentes físicos/biológicos y acceso a HDS."
    )
    procedimiento_emergencia_y_primeros_auxilios: str
    prohibiciones_especificas: list[str]


# ==============================================================================
# 3. ESQUEMA PARA PTS - PROCEDIMIENTO DE TRABAJO SEGURO
# ==============================================================================
class PasoPTS(BaseModel):
    numero_paso: int
    etapa_del_trabajo: str = Field(..., description="Ej: Planificación previa, Ejecución, Orden y aseo.")
    descripcion_operativa: str = Field(..., description="Instrucción técnica detallada de cómo hacer el paso.")
    riesgos_asociados: str
    medidas_control_ds44: str


class DocumentoPTS(BaseModel):
    titulo_procedimiento: str
    codigo_sugerido: str = Field(..., description="Ej: PTS-OPE-001")
    empresa: str
    objetivo: str
    alcance: str
    responsabilidades: list[str] = Field(
        ..., description="Roles de Gerencia/Administración, Prevención de Riesgos, Supervisión y Trabajadores."
    )
    epp_requeridos: list[str]
    equipos_herramientas_materiales: list[str]
    secuencia_trabajo_seguro: list[PasoPTS] = Field(
        ..., description="Secuencia lógica paso a paso desde la preparación hasta el cierre de la tarea."
    )
    prohibiciones_seguridad: list[str]
    actuacion_ante_emergencias: str