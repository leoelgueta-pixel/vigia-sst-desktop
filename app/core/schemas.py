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


# ==============================================================================
# 4. ESQUEMA PARA PROTOCOLO DE PREVENCIÓN LEY KARIN (Ley 21.643 / DS 21)
# ==============================================================================
class DefinicionKarin(BaseModel):
    concepto: str = Field(
        ..., description="Acoso Sexual, Acoso Laboral, Violencia en el Trabajo por Terceros, o Conductas Sexistas / Incivismo."
    )
    definicion_legal_y_ejemplos: str = Field(
        ..., description="Definición conforme al Art. 2° del Código del Trabajo y ejemplos prácticos aplicados al rubro de la empresa."
    )


class EtapaInvestigacionKarin(BaseModel):
    etapa: str = Field(..., description="Nombre de la etapa del procedimiento de denuncia e investigación.")
    plazo_legal: str = Field(..., description="Plazo obligatorio según Ley 21.643 y DS 21 (ej: Inmediato, 3 días hábiles, 30 días).")
    acciones_obligatorias: str = Field(..., description="Gestiones confidenciales, resguardo y derechos de las partes.")


class DocumentoProtocoloKarin(BaseModel):
    titulo_protocolo: str
    codigo_sugerido: str = Field(..., description="Ej: PROT-LK-001")
    empresa: str
    rubro: str
    marco_legal: list[str] = Field(
        ..., description="Ley N° 21.643, DS N° 21 Mintrab, Código del Trabajo Art. 2° y 211-A, Circular SUSESO N° 3813."
    )
    objetivo_y_alcance: str = Field(
        ..., description="Objetivo preventivo y cobertura a trabajadores, jefaturas, clientes, proveedores y usuarios."
    )
    definiciones_legales: list[DefinicionKarin] = Field(
        ..., description="Definiciones obligatorias de Acoso Sexual, Acoso Laboral, Violencia de Terceros y Conductas Sexistas."
    )
    diagnostico_riesgos_rubro: str = Field(
        ..., description="Análisis específico de exposición según el rubro, atención a público, trabajo aislado, turnos y jerarquías."
    )
    medidas_preventivas_organizacionales: list[str] = Field(
        ..., description="Medidas concretas de gestión, diseño ambiental/operativo, liderazgo y capacitación."
    )
    canales_denuncia_y_confidencialidad: list[str] = Field(
        ..., description="Canales internos y ante Inspección del Trabajo garantizando confidencialidad, imparcialidad y celeridad."
    )
    medidas_resguardo_inmediatas: list[str] = Field(
        ..., description="Separación de espacios, redistribución de jornada/turnos y atención psicológica temprana via Organismo Administrador."
    )
    procedimiento_investigacion_y_plazos: list[EtapaInvestigacionKarin] = Field(
        ..., description="Secuencia formal desde la denuncia hasta las sanciones/derivación a DT respetando 3 días hábiles y 30 días."
    )
    difusion_y_seguimiento: str = Field(
        ..., description="Incorporación en RIOHS, entrega periódica a trabajadores y seguimiento con Comité Paritario/Sindicato."
    )


# ==============================================================================
# 5. ESQUEMA PARA MATRIZ DE RIESGOS PSICOSOCIALES Y VIOLENCIA (LEY KARIN)
# ==============================================================================
class FilaMatrizKarin(BaseModel):
    area_o_puesto: str = Field(..., description="Área, sucursal o puesto de trabajo evaluado.")
    factor_riesgo_psicosocial_violencia: str = Field(
        ..., description="Factor organizacional o externo (ej: Atención directa a público, Sobrecarga/ambigüedad de rol, Trabajo aislado)."
    )
    tipo_conducta_o_manifestacion: Literal[
        "Acoso Laboral",
        "Acoso Sexual",
        "Violencia de Terceros",
        "Conductas Sexistas / Incivismo",
    ] = Field(..., description="Clasificación normativa según Ley 21.643 y DS 21.")
    situacion_riesgo_detectada: str = Field(
        ..., description="Descripción concreta de la situación o interacción vulnerable en el puesto."
    )
    perspectiva_genero_y_vulnerabilidad: str = Field(
        ..., description="Análisis diferenciado por género, embarazo, diversidad o asimetría jerárquica según DS 21."
    )
    probabilidad: int = Field(..., ge=1, le=4, description="Escala 1 a 4.")
    severidad: int = Field(..., ge=1, le=4, description="Escala 1 a 4.")
    nivel_riesgo_inicial: Literal["Bajo", "Moderado", "Importante", "Intolerable"] = Field(
        ..., description="Clasificación resultante de Probabilidad x Severidad."
    )
    medidas_preventivas_organizacionales: str = Field(
        ..., description="Controles preventivos en diseño de tareas, entorno físico, protocolos de atención y capacitación."
    )
    medida_resguardo_inmediata: str = Field(
        ..., description="Acción inmediata de protección y contención ante denuncia o agresión."
    )
    responsable_implementacion: str = Field(..., description="Cargo responsable de ejecutar y auditar la medida.")
    periodicidad_control: str = Field(..., description="Ej: Mensual, Trimestral, Semestral, Permanente.")


class DocumentoMatrizKarin(BaseModel):
    titulo_matriz: str
    empresa: str
    rubro: str
    area_o_cargo_evaluado: str
    normativa_aplicable: list[str]
    filas_karin: list[FilaMatrizKarin] = Field(
        ..., description="Mínimo 5 a 7 filas cubriendo acoso laboral, acoso sexual, violencia de terceros y conductas sexistas."
    )


# ==============================================================================
# 6. ESQUEMA PARA ACTA DE DENUNCIA Y MEDIDAS DE RESGUARDO (LEY KARIN)
# ==============================================================================
class MedidaResguardoKarin(BaseModel):
    medida: str = Field(
        ..., description="Medida inmediata de protección (separación de espacios, redistribución de jornada/turnos, etc.)."
    )
    responsable_ejecucion: str = Field(..., description="Cargo responsable de aplicar la medida de inmediato.")
    plazo_implementacion: str = Field(..., description="Ej: Inmediato / Dentro de 24 horas.")


class DocumentoDenunciaKarin(BaseModel):
    titulo_documento: str
    codigo_registro: str = Field(..., description="Ej: DEN-LK-001")
    empresa: str
    rubro: str
    marco_legal: list[str] = Field(
        ..., description="Ley N° 21.643, D.S. N° 21 Mintrab, Código del Trabajo Art. 211-A y 211-B, Circular SUSESO N° 3813."
    )
    antecedentes_denuncia_y_contexto: str = Field(
        ..., description="Registro objetivo y confidencial de la conducta denunciada (acoso sexual, laboral o violencia de terceros), circunstancias y medios de prueba."
    )
    derechos_y_garantias_partes: list[str] = Field(
        ..., description="Garantías de confidencialidad, imparcialidad, celeridad, perspectiva de género y no represalias."
    )
    medidas_resguardo_inmediatas: list[MedidaResguardoKarin] = Field(
        ..., description="Medidas urgentes adoptadas para proteger la integridad física y psíquica de la persona denunciante."
    )
    derivacion_atencion_psicologica: str = Field(
        ..., description="Procedimiento de derivación inmediata al Organismo Administrador Ley 16.744 (ACHS, Mutual, IST, ISL) para atención psicológica temprana."
    )
    proximos_pasos_y_plazos: str = Field(
        ..., description="Gestión dentro de 3 días hábiles (inicio investigación interna o derivación a Inspección del Trabajo) y plazo máximo de 30 días."
    )


# ==============================================================================
# 7. ESQUEMA PARA PAUTA E INFORME DE INVESTIGACIÓN INTERNA (D.S. N° 21)
# ==============================================================================
class DiligenciaInvestigacionKarin(BaseModel):
    numero_diligencia: int
    etapa_o_actuacion: str = Field(..., description="Ej: Notificación inicio, Toma de declaración denunciante, Testigos, Informe final.")
    plazo_referencial: str = Field(..., description="Ej: Días 1 a 3 hábiles, Días 4 a 15, Antes del día 30.")
    descripcion_metodologica: str = Field(
        ..., description="Actuación imparcial bajo reserva, perspectiva de género, no revictimización y registro en acta."
    )


class DocumentoInvestigacionKarin(BaseModel):
    titulo_documento: str
    codigo_expediente: str = Field(..., description="Ej: INV-LK-001")
    empresa: str
    rubro: str
    marco_legal: list[str]
    objetivo_y_principios_investigacion: str = Field(
        ..., description="Alcance de la investigación interna conforme a confidencialidad, imparcialidad, celeridad y perspectiva de género."
    )
    cronograma_diligencias: list[DiligenciaInvestigacionKarin] = Field(
        ..., description="Secuencia completa de diligencias investigativas dentro del plazo legal de 30 días."
    )
    pauta_entrevistas_y_valoracion_prueba: list[str] = Field(
        ..., description="Reglas de entrevista separada (prohibición de careos), resguardo documental y valoración objetiva de antecedentes."
    )
    estructura_conclusiones_y_medidas: str = Field(
        ..., description="Criterios para determinar existencia de conductas, medidas correctivas organizacionales y aplicación de sanciones RIOHS (15 días corridos tras pronunciamiento DT)."
    )
    remision_inspeccion_trabajo: str = Field(
        ..., description="Obligación de remitir el expediente e informe de conclusiones a la Dirección del Trabajo dentro de los 30 días desde recibida la denuncia."
    )


# ==============================================================================
# 8. ESQUEMAS PARA REGLAMENTO INTERNO (RIOHS / DS 44 / LEY KARIN / CT)
# ==============================================================================
class SeccionRiohs(BaseModel):
    titulo_capitulo: str = Field(
        ..., description="Título del capítulo o cláusula reglamentaria (ej: Capítulo I - Del Ingreso y Contrato de Trabajo)."
    )
    contenido_articulado: str = Field(
        ..., description="Redacción formal en artículos correlativos (Art. 1°, Art. 2°, etc.) conforme a la legislación laboral chilena vigente."
    )
    puntos_clave: list[str] = Field(
        ..., description="Obligaciones, derechos, plazos o disposiciones prácticas resumidas del capítulo."
    )


class DocumentoRiohsCompleto(BaseModel):
    titulo_documento: str
    codigo_documento: str = Field(..., description="Ej: RIOHS-001")
    empresa: str
    rubro: str
    marco_legal: list[str] = Field(
        ..., description="Código del Trabajo Arts. 153-157, Ley 16.744, D.S. N° 44 Mintrab, Ley N° 21.643, D.S. N° 21, Ley N° 21.561 (40 hrs), Ley N° 20.348."
    )
    preambulo_y_alcance: str = Field(
        ..., description="Preámbulo legal, obligatoriedad para trabajadores, jefaturas, contratistas y objetivo preventivo."
    )
    libro_1_orden: list[SeccionRiohs] = Field(
        ..., description="Mínimo 4 capítulos: Ingreso y contrato; Jornada 40 hrs (Ley 21.561) y conciliación familiar (Ley 21.645); Remuneraciones e igualdad salarial (Ley 20.348); Obligaciones, prohibiciones, reclamos y sanciones (Art. 154 CT)."
    )
    libro_2_higiene_seguridad_ds44: list[SeccionRiohs] = Field(
        ..., description="Mínimo 4 capítulos: Sistema de Gestión SST (D.S. N° 44); Información de Riesgos Laborales (Art. 15 DS 44) y prelación de controles (Art. 9); EPP, protocolos MINSAL y emergencias; Riesgo grave e inminente (Art. 184 bis CT) e investigación de accidentes."
    )
    libro_3_ley_karin: list[SeccionRiohs] = Field(
        ..., description="Mínimo 3 capítulos: Definiciones legales (Acoso Sexual, Laboral, Violencia de Terceros y Conductas Sexistas); Medidas preventivas y canales confidenciales; Medidas de resguardo inmediatas, procedimiento de investigación (3/30 días) y sanciones."
    )
    vigencia_distribucion_y_registro: str = Field(
        ..., description="Disposiciones finales sobre vigencia, entrega gratuita a cada trabajador (Art. 156 CT), publicación y remisión a Dirección del Trabajo y SEREMI de Salud."
    )


class DocumentoAnexoRiohs(BaseModel):
    titulo_documento: str
    codigo_anexo: str = Field(..., description="Ej: ANX-RIOHS-001")
    empresa: str
    rubro: str
    marco_legal: list[str]
    antecedentes_actualizacion: str = Field(
        ..., description="Fundamento normativo de la actualización (entrada en vigencia del D.S. N° 44 que deroga el D.S. N° 40, Ley Karin N° 21.643 / D.S. N° 21 y reducción gradual de jornada Ley N° 21.561)."
    )
    clausulas_actualizadas: list[SeccionRiohs] = Field(
        ..., description="Mínimo 4 cláusulas modificatorias detalladas: (1) Gestión Preventiva D.S. N° 44, (2) Protocolo Ley Karin 21.643, (3) Jornada 40 Horas y Conciliación Familiar, (4) Procedimiento de Sanciones y Reclamos."
    )
    vigencia_y_deposito_legal: str = Field(
        ..., description="Plazo de 30 días de anticipación a la vigencia, difusión interna y depósito ante Inspección del Trabajo y SEREMI de Salud."
    )


class DocumentoActaRiohs(BaseModel):
    titulo_documento: str
    codigo_registro: str = Field(..., description="Ej: ACT-RIOHS-001")
    empresa: str
    rubro: str
    marco_legal: list[str]
    texto_declaracion_recepcion: str = Field(
        ..., description="Texto formal de constancia de recepción gratuita del Reglamento Interno de Orden, Higiene y Seguridad conforme al Art. 156 del Código del Trabajo y D.S. N° 44."
    )
    materias_principales_informadas: list[str] = Field(
        ..., description="Listado de materias clave entregadas y explicadas al trabajador (Orden, Prevención D.S. N° 44, Protocolo Ley Karin, Canales de Denuncia, Emergencias)."
    )
    compromisos_cumplimiento: list[str] = Field(
        ..., description="Compromisos de acatamiento de normas de seguridad, uso de EPP y respeto a la dignidad laboral."
    )
    instrucciones_archivo_carpeta: str = Field(
        ..., description="Indicaciones para archivo en carpeta personal del trabajador y respaldo digital."
    )


# ==============================================================================
# 9. ESQUEMAS PARA PLANES DE EMERGENCIA Y EVACUACIÓN (D.S. N° 44 / D.S. N° 594)
# ==============================================================================
class AmenazaEmergencia(BaseModel):
    tipo_amenaza: str = Field(..., description="Ej: Sismo, Amago o incendio, Fuga de gas/sustancias, Corte de suministros, Emergencia médica.")
    nivel_riesgo: str = Field(..., description="Ej: Alto / Crítico, Medio / Moderado")
    zonas_afectadas: str = Field(..., description="Áreas, bodegas, talleres o puestos expuestos.")
    medidas_mitigacion: str = Field(..., description="Controles preventivos, detección, corte de energía y vías de escape.")


class RolEmergencia(BaseModel):
    rol: str = Field(..., description="Ej: Coordinador General, Líder de Evacuación, Brigada Extintores, Brigada Primeros Auxilios.")
    funciones_antes: str = Field(..., description="Acciones preventivas, revisión de vías y capacitación.")
    funciones_durante: str = Field(..., description="Acciones inmediatas al activarse la alarma.")
    funciones_despues: str = Field(..., description="Conteo en Zona de Seguridad, evaluación de daños y autorización de reingreso.")


class ProcedimientoEmergencia(BaseModel):
    escenario: str = Field(..., description="Escenario de emergencia (ej: En caso de Sismo, En caso de Incendio, Evacuación General).")
    pasos_actuacion: list[str] = Field(..., description="Secuencia ordenada y práctica de actuación paso a paso.")


class ContactoEmergencia(BaseModel):
    entidad: str = Field(..., description="Ej: Mutualidad, Ambulancia SAMU, Bomberos, Carabineros, Emergencia Eléctrica/Gas.")
    telefono_contacto: str = Field(..., description="Número telefónico de emergencia.")
    observacion: str = Field(..., description="Centro asistencial más cercano o instrucción de llamada.")


class DocumentoPlanEmergencia(BaseModel):
    titulo_documento: str
    codigo_documento: str = Field(..., description="Ej: PE-SST-001")
    empresa: str
    rubro: str
    centro_trabajo: str = Field(..., description="Instalación, sucursal, obra o área cubierta por el plan.")
    marco_legal: list[str] = Field(..., description="D.S. N° 44 Mintrab (Art. 14), D.S. N° 594 Minsal (Arts. 37-52), Ley N° 16.744, Art. 184 bis CT, NCh 2111.")
    objetivo_y_alcance: str
    analisis_amenazas: list[AmenazaEmergencia]
    estructura_organizacional_brigada: list[RolEmergencia]
    procedimientos_actuacion: list[ProcedimientoEmergencia]
    rutas_evacuacion_y_zonas_seguridad: str
    telefonos_emergencia: list[ContactoEmergencia]


class HitoSimulacro(BaseModel):
    evento_o_sector: str
    tiempo_objetivo: str
    tiempo_registrado: str
    observacion: str


class AccionMejoraSimulacro(BaseModel):
    hallazgo: str
    accion_correctiva: str
    responsable: str
    plazo_implementacion: str


class DocumentoInformeSimulacro(BaseModel):
    titulo_documento: str
    codigo_registro: str = Field(..., description="Ej: SIM-SST-001")
    empresa: str
    rubro: str
    marco_legal: list[str]
    antecedentes_simulacro: str
    cronograma_y_tiempos_evacuacion: list[HitoSimulacro]
    evaluacion_desempeno: list[str]
    brechas_detectadas: list[str]
    plan_mejora_simulacro: list[AccionMejoraSimulacro]
    conclusion_general: str


class FilaInventarioEmergencia(BaseModel):
    codigo_equipo: str
    tipo_recurso: str
    ubicacion_exacta: str
    capacidad_o_especificacion: str
    senaletica_y_acceso: str
    fecha_ultima_mantencion: str
    estado_operativo: str
    accion_requerida: str


class DocumentoInventarioEmergencia(BaseModel):
    titulo_documento: str
    codigo_inventario: str = Field(..., description="Ej: INV-EMERG-001")
    empresa: str
    rubro: str
    marco_legal: list[str]
    resumen_cumplimiento_ds594: str
    filas_inventario: list[FilaInventarioEmergencia]
    observaciones_generales: list[str]
