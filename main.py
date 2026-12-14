import json
import os
import sys
from datetime import datetime
from pathlib import Path
from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QColor, QIcon
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QListView,
    QFileDialog,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QStackedWidget,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from app.core.exporters import exportar_documento, exportar_documento_pdf
from app.database.db_manager import DBManager
from app.workers.ai_worker import AIWorker


def resource_path(relative_path: str) -> str:
    """Resuelve rutas de recursos tanto en desarrollo como dentro de PyInstaller."""
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        base_path = Path(sys._MEIPASS)
    else:
        base_path = Path(__file__).resolve().parent
    return str(base_path / relative_path)


STYLESHEET = """
QMainWindow {
    background-color: #f4f6f9;
}
#Sidebar {
    background-color: #1e293b;
    min-width: 220px;
    max-width: 220px;
}
#SidebarTitle {
    color: #f8fafc;
    font-size: 18px;
    font-weight: bold;
    padding: 20px 16px 4px 16px;
}
#SidebarSubtitle {
    color: #94a3b8;
    font-size: 11px;
    padding: 0px 16px 16px 16px;
    border-bottom: 1px solid #334155;
}
QPushButton.nav-btn {
    background-color: transparent;
    color: #cbd5e1;
    text-align: left;
    padding: 12px 18px;
    border: none;
    font-size: 14px;
}
QPushButton.nav-btn:hover {
    background-color: #334155;
    color: #ffffff;
}
QPushButton.nav-btn[active="true"] {
    background-color: #2563eb;
    color: #ffffff;
    font-weight: bold;
}
#Card {
    background-color: #ffffff;
    border: 1px solid #e2e8f0;
    border-radius: 8px;
    padding: 16px;
}
QLabel.page-title {
    font-size: 20px;
    font-weight: bold;
    color: #0f172a;
    margin-bottom: 8px;
}
QLabel.section-title {
    font-size: 15px;
    font-weight: bold;
    color: #1e293b;
    margin-bottom: 6px;
}
QLineEdit, QComboBox, QTextEdit {
    border: 1px solid #cbd5e1;
    border-radius: 6px;
    padding: 8px;
    background-color: #ffffff;
    color: #0f172a;
    font-size: 13px;
}
QLineEdit:focus, QComboBox:focus, QTextEdit:focus {
    border: 1px solid #2563eb;
}
QPushButton#PrimaryBtn {
    background-color: #2563eb;
    color: white;
    font-weight: bold;
    padding: 10px 18px;
    border-radius: 6px;
    border: none;
}
QPushButton#PrimaryBtn:hover {
    background-color: #1d4ed8;
}
QPushButton#PrimaryBtn:disabled {
    background-color: #94a3b8;
}
QPushButton#SuccessBtn {
    background-color: #16a34a;
    color: white;
    font-weight: bold;
    padding: 10px 18px;
    border-radius: 6px;
    border: none;
}
QPushButton#SuccessBtn:hover {
    background-color: #15803d;
}
QPushButton#SuccessBtn:disabled {
    background-color: #94a3b8;
}
QPushButton#SecondaryBtn {
    background-color: #f8fafc;
    color: #0f172a;
    font-weight: bold;
    padding: 10px 18px;
    border-radius: 6px;
    border: 1px solid #cbd5e1;
}
QPushButton#SecondaryBtn:hover {
    background-color: #e2e8f0;
}
QPushButton#PdfBtn {
    background-color: #dc2626;
    color: white;
    font-weight: bold;
    padding: 10px 18px;
    border-radius: 6px;
    border: none;
}
QPushButton#PdfBtn:hover {
    background-color: #b91c1c;
}
QPushButton#PdfBtn:disabled {
    background-color: #94a3b8;
}
QTableWidget {
    border: 1px solid #cbd5e1;
    border-radius: 6px;
    gridline-color: #e2e8f0;
    font-size: 12px;
}
QHeaderView::section {
    background-color: #1e293b;
    color: #ffffff;
    padding: 6px;
    font-weight: bold;
    border: none;
}
"""

GEMINI_MODELS = [
    ("Gemini 3.5 Flash-Lite — Rápido y económico (~$6 CLP/doc | Capa gratuita)", "gemini-3.5-flash-lite"),
    ("Gemini 3.5 Flash — Equilibrado y detallado (~$15 CLP/doc)", "gemini-3.5-flash"),
    ("Gemini 3.1 Pro Preview — Razonamiento avanzado (~$45 CLP/doc | Requiere Billing)", "gemini-3.1-pro-preview"),
    ("Gemini 3.5 Pro — Alta precisión normativa (~$45 CLP/doc | Requiere Billing)", "gemini-3.5-pro"),
]

MIPER_COLUMNS = [
    ("proceso_o_etapa", "Proceso / Etapa"),
    ("actividad_o_tarea", "Actividad / Tarea"),
    ("peligro_identificado", "Peligro"),
    ("riesgo_asociado", "Riesgo"),
    ("consecuencia_posible", "Consecuencia"),
    ("consideracion_genero_ds44", "Enfoque Género (Art. 7)"),
    ("probabilidad", "Prob. (1-4)"),
    ("severidad", "Sev. (1-4)"),
    ("nivel_riesgo_inicial", "Nivel Riesgo"),
    ("medida_eliminacion_sustitucion", "1-2. Eliminación / Sustitución"),
    ("medida_control_ingenieria", "3. Control Ingeniería"),
    ("medida_control_administrativo", "4. Control Administrativo"),
    ("epp_requeridos", "5. EPP Requeridos"),
    ("responsable_implementacion", "Responsable"),
]

KARIN_COLUMNS = [
    ("area_o_puesto", "Área / Puesto Evaluado"),
    ("factor_riesgo_psicosocial_violencia", "Factor Riesgo Psicosocial / Violencia"),
    ("tipo_conducta_o_manifestacion", "Tipo de Conducta (Ley 21.643)"),
    ("situacion_riesgo_detectada", "Situación o Exposición Detectada"),
    ("perspectiva_genero_y_vulnerabilidad", "Perspectiva de Género (DS 21)"),
    ("probabilidad", "Prob. (1-4)"),
    ("severidad", "Sev. (1-4)"),
    ("nivel_riesgo_inicial", "Nivel Riesgo"),
    ("medidas_preventivas_organizacionales", "Medidas Preventivas Organizacionales"),
    ("medida_resguardo_inmediata", "Medida de Resguardo Inmediata"),
    ("responsable_implementacion", "Responsable"),
    ("periodicidad_control", "Periodicidad"),
]

RISK_BG_QT = {
    "Bajo": QColor("#d1fae5"),
    "Moderado": QColor("#fef3c7"),
    "Importante": QColor("#ffedd5"),
    "Intolerable": QColor("#fee2e2"),
}


def calcular_nivel_riesgo(prob: int, sev: int) -> str:
    magnitud = prob * sev
    if magnitud <= 3:
        return "Bajo"
    if magnitud <= 6:
        return "Moderado"
    if magnitud <= 9:
        return "Importante"
    return "Intolerable"


class GeneratorPage(QWidget):
    """Página principal con formulario DS 44, tabla editable MIPER y exportación."""

    document_saved = Signal()

    def __init__(self, db: DBManager):
        super().__init__()
        self.db = db
        self.worker = None
        self.current_data: dict | None = None
        self.selected_logo_path: str = ""
        self._updating_table = False
        self._build_ui()
        self.refresh_companies_combo()

    def _build_ui(self):
        root_layout = QVBoxLayout(self)
        root_layout.setContentsMargins(20, 20, 20, 20)
        root_layout.setSpacing(12)

        title = QLabel("Generador Preventivo IA — DS 44 y Ley Karin (21.643)")
        title.setProperty("class", "page-title")
        root_layout.addWidget(title)

        content_layout = QHBoxLayout()
        content_layout.setSpacing(16)

        # --- PANEL IZQUIERDO: FORMULARIO ---
        form_card = QFrame()
        form_card.setObjectName("Card")
        form_card.setMaximumWidth(450)
        self.form_layout = QFormLayout(form_card)
        self.form_layout.setSpacing(10)

        self.docs_ds44 = [
            "MIPER (Matriz de Identificación de Peligros y Riesgos)",
            "PTS (Procedimiento de Trabajo Seguro)",
            "IRL (Información de Riesgos Laborales)",
        ]
        self.docs_ley_karin = [
            "PROTOCOLO_KARIN (Protocolo de Prevención Ley 21.643 / DS 21)",
            "MATRIZ_KARIN (Matriz de Riesgos Psicosociales y Violencia)",
            "DENUNCIA_KARIN (Acta de Denuncia y Medidas de Resguardo Ley 21.643)",
            "INVESTIGACION_KARIN (Pauta e Informe de Investigación Interna DS 21)",
        ]
        self.docs_riohs = [
            "RIOHS_COMPLETO (Reglamento Interno de Orden, Higiene y Seguridad)",
            "ANEXO_RIOHS (Anexo Actualización D.S. N° 44, Ley Karin y 40 Horas)",
            "ACTA_RIOHS (Comprobante de Entrega y Toma de Conocimiento Art. 156 CT)",
        ]

        self.docs_emergencia = [
            "PLAN_EMERGENCIA (Plan Integral de Emergencia y Evacuación DS 44 / DS 594)",
            "INFORME_SIMULACRO (Pauta e Informe de Evaluación de Simulacro)",
            "INVENTARIO_EMERGENCIA (Catastro Extintores, Red Húmeda y Señalética DS 594)",
        ]
        self.cmb_normativa = QComboBox()
        self.cmb_normativa.addItem("Decreto Supremo N° 44 (Prevención de Riesgos)", "DS44")
        self.cmb_normativa.addItem("Ley Karin N° 21.643 / D.S. N° 21 (Acoso y Violencia)", "KARIN")
        self.cmb_normativa.addItem("Reglamento Interno (RIOHS — CT, DS 44 y Ley Karin)", "RIOHS")
        self.cmb_normativa.addItem("Planes de Emergencia y Evacuación (D.S. N° 44 / D.S. N° 594)", "EMERGENCIA")
        self.cmb_normativa.currentIndexChanged.connect(self.on_normativa_changed)

        self.cmb_tipo = QComboBox()
        self.cmb_tipo.addItems(self.docs_ds44)
        self.cmb_tipo.currentIndexChanged.connect(self.on_doc_type_changed)

        for _cmb in (self.cmb_normativa, self.cmb_tipo):
            _view = QListView(_cmb)
            _view.setStyleSheet(
                "QListView { background-color: #ffffff; color: #0f172a; border: 1px solid #cbd5e1; outline: 0; }"
                "QListView::item { padding: 6px 10px; color: #0f172a; background-color: #ffffff; }"
                "QListView::item:hover { background-color: #e2e8f0; color: #0f172a; }"
                "QListView::item:selected { background-color: #2563eb; color: #ffffff; }"
            )
            _cmb.setView(_view)

        self.cmb_empresa_guardada = QComboBox()
        self.cmb_empresa_guardada.currentIndexChanged.connect(self.on_saved_company_selected)

        self.txt_empresa = QLineEdit()
        self.txt_empresa.setPlaceholderText("Ej: Constructora Araucanía Ltda.")

        self.txt_rubro = QLineEdit()
        self.txt_rubro.setPlaceholderText("Ej: Mantenimiento industrial / Construcción")

        self.txt_cargo = QLineEdit()
        self.txt_cargo.setPlaceholderText("Ej: Técnico electromecánico")

        self.txt_tarea = QLineEdit()
        self.txt_tarea.setPlaceholderText("Ej: Soldadura MIG en estructura metálica")

        self.txt_equipos = QTextEdit()
        self.txt_equipos.setPlaceholderText(
            "Herramientas, maquinaria, sustancias químicas o condiciones del entorno..."
        )
        self.txt_equipos.setMaximumHeight(85)

        self.chk_genero = QCheckBox(
            "Incluir enfoque de género (Art. 7 DS 44)"
        )
        self.chk_genero.setChecked(True)

        self.btn_generar = QPushButton("Generar Borrador con IA")
        self.btn_generar.setObjectName("PrimaryBtn")
        self.btn_generar.clicked.connect(self.start_generation)

        self.progress = QProgressBar()
        self.progress.setRange(0, 0)
        self.progress.setVisible(False)

        self.form_layout.addRow("Normativa:", self.cmb_normativa)
        self.form_layout.addRow("Tipo documento:", self.cmb_tipo)
        self.form_layout.addRow("Empresa guardada:", self.cmb_empresa_guardada)
        self.form_layout.addRow("Empresa cliente:", self.txt_empresa)
        self.form_layout.addRow("Rubro / Actividad:", self.txt_rubro)
        self.form_layout.addRow("Cargo evaluado:", self.txt_cargo)
        self.form_layout.addRow("Tarea específica:", self.txt_tarea)
        self.form_layout.addRow("Equipos / Sustancias:", self.txt_equipos)
        self.form_layout.addRow("", self.chk_genero)
        self.form_layout.addRow(self.btn_generar)
        self.form_layout.addRow(self.progress)

        # --- PANEL DERECHO: VISTA PREVIA EDITABLE ---
        preview_card = QFrame()
        preview_card.setObjectName("Card")
        preview_layout = QVBoxLayout(preview_card)

        lbl_preview = QLabel("Revisión Técnica (Edita celdas MIPER o JSON antes de exportar)")
        lbl_preview.setStyleSheet("font-weight: bold; color: #334155;")

        self.tabs = QTabWidget()

        self.table_miper = QTableWidget(0, len(MIPER_COLUMNS))
        self.table_miper.setHorizontalHeaderLabels([col[1] for col in MIPER_COLUMNS])
        self.table_miper.verticalHeader().setDefaultSectionSize(54)
        self.table_miper.itemChanged.connect(self.on_matrix_cell_changed)
        self.tabs.addTab(self.table_miper, "Tabla Editable (MIPER / Matriz Karin)")

        self.txt_resultado = QTextEdit()
        self.txt_resultado.setPlaceholderText(
            "Aquí aparecerá la estructura generada por la IA para su revisión..."
        )
        self.tabs.addTab(self.txt_resultado, "Estructura JSON (PTS / IRL / MIPER)")

        export_row = QHBoxLayout()
        export_row.addStretch()

        self.btn_exportar_pdf = QPushButton("Exportar a PDF")
        self.btn_exportar_pdf.setObjectName("PdfBtn")
        self.btn_exportar_pdf.setEnabled(False)
        self.btn_exportar_pdf.clicked.connect(self.export_pdf)

        self.btn_exportar = QPushButton("Exportar a Excel / Word")
        self.btn_exportar.setObjectName("SuccessBtn")
        self.btn_exportar.setEnabled(False)
        self.btn_exportar.clicked.connect(self.export_document)

        export_row.addWidget(self.btn_exportar_pdf)
        export_row.addWidget(self.btn_exportar)

        preview_layout.addWidget(lbl_preview)
        preview_layout.addWidget(self.tabs)
        preview_layout.addLayout(export_row)

        content_layout.addWidget(form_card, 1)
        content_layout.addWidget(preview_card, 2)
        root_layout.addLayout(content_layout)

    def on_normativa_changed(self):
        normativa = self.cmb_normativa.currentData()
        self.cmb_tipo.blockSignals(True)
        self.cmb_tipo.clear()
        if normativa == "KARIN":
            self.cmb_tipo.addItems(self.docs_ley_karin)
        elif normativa == "RIOHS":
            self.cmb_tipo.addItems(self.docs_riohs)
        elif normativa == "EMERGENCIA":
            self.cmb_tipo.addItems(self.docs_emergencia)
        else:
            self.cmb_tipo.addItems(self.docs_ds44)
        self.cmb_tipo.blockSignals(False)
        self.on_doc_type_changed()

    def on_doc_type_changed(self):
        tipo = self.cmb_tipo.currentText().split(" ")[0]
        lbl_cargo = self.form_layout.labelForField(self.txt_cargo)
        lbl_tarea = self.form_layout.labelForField(self.txt_tarea)
        lbl_equipos = self.form_layout.labelForField(self.txt_equipos)
        if tipo in ("PLAN_EMERGENCIA", "INFORME_SIMULACRO", "INVENTARIO_EMERGENCIA"):
            if lbl_cargo: lbl_cargo.setText("Centro / Áreas:")
            self.txt_cargo.setPlaceholderText("Ej: Casa Matriz, Bodega Central y Sala de Ventas")
            if lbl_tarea: lbl_tarea.setText("Operación / Aforo:")
            self.txt_tarea.setPlaceholderText("Ej: Atención presencial, 45 trabajadores, horario continuado")
            if lbl_equipos: lbl_equipos.setText("Equipos / Entorno:")
            self.txt_equipos.setPlaceholderText("Extintores PQS/CO2, red húmeda, botiquín, punto de encuentro...")
            self.chk_genero.setText("Incluir evacuación inclusiva y asistida (movilidad reducida / embarazadas)")
        elif tipo in ("RIOHS_COMPLETO", "ANEXO_RIOHS", "ACTA_RIOHS", "PLAN_EMERGENCIA", "INFORME_SIMULACRO", "INVENTARIO_EMERGENCIA"):
            if lbl_cargo: lbl_cargo.setText("Alcance / Área:")
            self.txt_cargo.setPlaceholderText("Ej: Toda la organización / Casa Matriz y Sucursales")
            if lbl_tarea: lbl_tarea.setText("Jornada / Turnos:")
            self.txt_tarea.setPlaceholderText("Ej: Jornada ordinaria 40-42 hrs semanales, turnos administrativos y operativos")
            if lbl_equipos: lbl_equipos.setText("Dotación / Comités:")
            self.txt_equipos.setPlaceholderText("N° trabajadores, Comité Paritario, Sindicato, mutualidad afiliada...")
            self.chk_genero.setText("Incluir enfoque de género e igualdad salarial (DS 44 / Ley 20.348)")
        elif tipo in ("PROTOCOLO_KARIN", "MATRIZ_KARIN", "DENUNCIA_KARIN", "INVESTIGACION_KARIN"):
            if lbl_cargo: lbl_cargo.setText("Área / Cargo:")
            self.txt_cargo.setPlaceholderText("Ej: Toda la organización / Atención a público")
            if lbl_tarea: lbl_tarea.setText("Contexto / Público:")
            self.txt_tarea.setPlaceholderText("Ej: Atención presencial a clientes, turnos, terreno")
            if lbl_equipos: lbl_equipos.setText("Entorno / Canales:")
            self.txt_equipos.setPlaceholderText("Dotación, sucursales, trabajo aislado o canales internos...")
            self.chk_genero.setText("Incluir perspectiva de género y grupos vulnerables (D.S. N° 21)")
        else:
            if lbl_cargo: lbl_cargo.setText("Cargo evaluado:")
            self.txt_cargo.setPlaceholderText("Ej: Técnico electromecánico")
            if lbl_tarea: lbl_tarea.setText("Tarea específica:")
            self.txt_tarea.setPlaceholderText("Ej: Soldadura MIG en estructura metálica")
            if lbl_equipos: lbl_equipos.setText("Equipos / Sustancias:")
            self.txt_equipos.setPlaceholderText("Herramientas, maquinaria, sustancias químicas o entorno...")
            self.chk_genero.setText("Incluir enfoque de género (Art. 7 DS 44)")

    def refresh_companies_combo(self):
        self.cmb_empresa_guardada.blockSignals(True)
        self.cmb_empresa_guardada.clear()
        self.cmb_empresa_guardada.addItem("-- Ingreso manual --", None)
        for emp in self.db.listar_empresas():
            self.cmb_empresa_guardada.addItem(f"{emp['razon_social']} ({emp['rut']})", emp)
        self.cmb_empresa_guardada.blockSignals(False)

    def on_saved_company_selected(self):
        emp = self.cmb_empresa_guardada.currentData()
        if emp:
            self.txt_empresa.setText(emp.get("razon_social", ""))
            self.txt_rubro.setText(emp.get("rubro", ""))
            self.selected_logo_path = emp.get("logo_path", "") or ""
        else:
            self.selected_logo_path = ""

    def _resolve_logo_path(self, company_name: str, data: dict) -> str:
        for candidate in (self.selected_logo_path, data.get("logo_path", "")):
            resolved = self.db.resolver_ruta_logo(candidate)
            if resolved:
                return resolved

        target = (company_name or data.get("empresa") or "").strip().lower()
        if target:
            for emp in self.db.listar_empresas():
                if emp.get("razon_social", "").strip().lower() == target:
                    resolved = self.db.resolver_ruta_logo(emp.get("logo_path", ""))
                    if resolved:
                        return resolved
        return ""

    def _attach_specialist_metadata(self, data: dict) -> dict:
        cfg = self.db.obtener_configuracion()
        data["prevencionista"] = {
            "prev_nombre": cfg.get("prev_nombre", ""),
            "prev_rut": cfg.get("prev_rut", ""),
            "prev_titulo": cfg.get("prev_titulo", ""),
            "prev_registro": cfg.get("prev_registro", ""),
        }
        return data

    def start_generation(self):
        tipo_doc = self.cmb_tipo.currentText().split(" ")[0]
        cargo_txt = self.txt_cargo.text().strip()
        tarea_txt = self.txt_tarea.text().strip()

        if tipo_doc in ("PROTOCOLO_KARIN", "MATRIZ_KARIN", "DENUNCIA_KARIN", "INVESTIGACION_KARIN", "RIOHS_COMPLETO", "ANEXO_RIOHS", "ACTA_RIOHS"):
            if not cargo_txt:
                cargo_txt = "Toda la organización"
            if not tarea_txt and not self.txt_rubro.text().strip():
                QMessageBox.warning(self, "Campos requeridos", "Ingresa al menos el rubro o el contexto operativo.")
                return
            if not tarea_txt:
                tarea_txt = f"Operaciones habituales del rubro {self.txt_rubro.text().strip()}"
        elif not cargo_txt or not tarea_txt:
            QMessageBox.warning(self, "Campos requeridos", "Ingresa al menos el cargo evaluado y la tarea específica.")
            return

        cfg = self.db.obtener_configuracion()
        modelo_activo = cfg.get("gemini_model", "gemini-3.5-flash-lite")
        empresa_nombre = self.txt_empresa.text().strip() or "Empresa Genérica"
        payload = {
            "tipo_documento": tipo_doc,
            "empresa": empresa_nombre,
            "rubro": self.txt_rubro.text().strip(),
            "cargo": cargo_txt,
            "tarea": tarea_txt,
            "equipos": self.txt_equipos.toPlainText().strip(),
            "enfoque_genero": self.chk_genero.isChecked(),
        }

        self.btn_generar.setEnabled(False)
        self.btn_exportar.setEnabled(False)
        self.btn_exportar_pdf.setEnabled(False)
        self.progress.setVisible(True)
        self.txt_resultado.setPlainText(
            f"Analizando riesgos y normativa DS 44 con {modelo_activo}..."
        )
        self.tabs.setCurrentIndex(1)

        self.worker = AIWorker(payload)
        self.worker.finished_signal.connect(
            lambda data: self.on_generation_finished(data, payload)
        )
        self.worker.error_signal.connect(self.on_generation_error)
        self.worker.finished.connect(self.worker.deleteLater)
        self.worker.start()

    def on_generation_finished(self, data: dict, payload: dict):
        self.progress.setVisible(False)
        self.btn_generar.setEnabled(True)

        logo = self._resolve_logo_path(payload["empresa"], data)
        if logo:
            data["logo_path"] = logo

        self._attach_specialist_metadata(data)
        self.load_document_data(data)

        self.db.guardar_documento(
            tipo_documento=payload["tipo_documento"],
            empresa=payload["empresa"],
            cargo=payload["cargo"],
            tarea=payload["tarea"],
            data=data,
        )
        self.document_saved.emit()

    def load_document_data(self, data: dict):
        self.current_data = data
        if data.get("logo_path"):
            self.selected_logo_path = data["logo_path"]

        self.btn_exportar.setEnabled(True)
        self.btn_exportar_pdf.setEnabled(True)
        self.txt_resultado.setPlainText(json.dumps(data, indent=2, ensure_ascii=False))

        if "filas_karin" in data:
            self._populate_matrix_table(data["filas_karin"], KARIN_COLUMNS)
            self.tabs.setCurrentIndex(0)
        elif "filas" in data:
            self._populate_matrix_table(data["filas"], MIPER_COLUMNS)
            self.tabs.setCurrentIndex(0)
        else:
            self.table_miper.setRowCount(0)
            self.tabs.setCurrentIndex(1)

    def _populate_matrix_table(self, filas: list[dict], columns: list[tuple[str, str]]):
        self._updating_table = True
        self.table_miper.setColumnCount(len(columns))
        self.table_miper.setHorizontalHeaderLabels([col[1] for col in columns])
        self.table_miper.setRowCount(len(filas))

        for row_idx, fila in enumerate(filas):
            for col_idx, (key, _) in enumerate(columns):
                val = fila.get(key, "")
                val_str = ", ".join(str(x) for x in val) if isinstance(val, list) else str(val)
                item = QTableWidgetItem(val_str)
                if key in ("probabilidad", "severidad", "nivel_riesgo_inicial"):
                    item.setTextAlignment(Qt.AlignCenter)
                if key == "nivel_riesgo_inicial":
                    item.setFlags(item.flags() & ~Qt.ItemIsEditable)
                    if val_str in RISK_BG_QT:
                        item.setBackground(RISK_BG_QT[val_str])
                self.table_miper.setItem(row_idx, col_idx, item)

        self.table_miper.resizeColumnsToContents()
        for col_idx in range(len(columns)):
            if self.table_miper.columnWidth(col_idx) > 260:
                self.table_miper.setColumnWidth(col_idx, 260)
        self._updating_table = False

    def on_matrix_cell_changed(self, item: QTableWidgetItem):
        if self._updating_table or not self.current_data:
            return
        if "filas_karin" in self.current_data:
            rows_key, columns, nivel_col_idx = "filas_karin", KARIN_COLUMNS, 7
        elif "filas" in self.current_data:
            rows_key, columns, nivel_col_idx = "filas", MIPER_COLUMNS, 8
        else:
            return

        row, col = item.row(), item.column()
        if row >= len(self.current_data[rows_key]) or col >= len(columns):
            return
        key = columns[col][0]
        new_val = item.text().strip()

        self._updating_table = True
        try:
            fila_dict = self.current_data[rows_key][row]
            if key in ("probabilidad", "severidad"):
                try:
                    num = max(1, min(4, int(new_val)))
                except ValueError:
                    num = 2
                fila_dict[key] = num
                item.setText(str(num))
                nuevo_nivel = calcular_nivel_riesgo(int(fila_dict.get("probabilidad", 2)), int(fila_dict.get("severidad", 2)))
                fila_dict["nivel_riesgo_inicial"] = nuevo_nivel
                nivel_item = self.table_miper.item(row, nivel_col_idx)
                if nivel_item:
                    nivel_item.setText(nuevo_nivel)
                    if nuevo_nivel in RISK_BG_QT:
                        nivel_item.setBackground(RISK_BG_QT[nuevo_nivel])
            elif key == "epp_requeridos":
                fila_dict[key] = [x.strip() for x in new_val.split(",") if x.strip()]
            else:
                fila_dict[key] = new_val
            self.txt_resultado.setPlainText(json.dumps(self.current_data, indent=2, ensure_ascii=False))
        finally:
            self._updating_table = False

    def on_generation_error(self, error_msg: str):
        self.progress.setVisible(False)
        self.btn_generar.setEnabled(True)
        self.txt_resultado.clear()
        QMessageBox.critical(self, "Error de generación", error_msg)

    def _parse_current_json(self) -> dict | None:
        raw_text = self.txt_resultado.toPlainText().strip()
        if not raw_text:
            return None
        try:
            data = json.loads(raw_text)
            return self._attach_specialist_metadata(data)
        except json.JSONDecodeError as exc:
            QMessageBox.warning(
                self,
                "JSON inválido",
                f"El texto editado en la pestaña JSON tiene un error de formato:\n{exc}",
            )
            return None

    def _build_suggested_filename(self, data: dict, ext: str) -> str:
        if "filas_karin" in data:
            base = f"Matriz_Ley_Karin_{data.get('empresa', 'Empresa').replace(' ', '_')}"
        elif "procedimiento_investigacion_y_plazos" in data:
            base = f"Protocolo_Ley_Karin_{data.get('empresa', 'Empresa').replace(' ', '_')}"
        elif "antecedentes_denuncia_y_contexto" in data:
            base = f"Acta_Denuncia_Resguardo_Karin_{data.get('empresa', 'Empresa').replace(' ', '_')}"
        elif "cronograma_diligencias" in data:
            base = f"Informe_Investigacion_Karin_{data.get('empresa', 'Empresa').replace(' ', '_')}"
        elif "libro_1_orden" in data:
            base = f"RIOHS_Completo_{data.get('empresa', 'Empresa').replace(' ', '_')}"
        elif "clausulas_actualizadas" in data:
            base = f"Anexo_Actualizacion_RIOHS_{data.get('empresa', 'Empresa').replace(' ', '_')}"
        elif "texto_declaracion_recepcion" in data:
            base = f"Acta_Entrega_RIOHS_{data.get('empresa', 'Empresa').replace(' ', '_')}"
        elif "estructura_organizacional_brigada" in data:
            base = f"Plan_Emergencia_{data.get('empresa', 'Empresa').replace(' ', '_')}"
        elif "cronograma_y_tiempos_evacuacion" in data:
            base = f"Informe_Simulacro_{data.get('empresa', 'Empresa').replace(' ', '_')}"
        elif "filas_inventario" in data:
            base = f"Inventario_Emergencia_DS594_{data.get('empresa', 'Empresa').replace(' ', '_')}"
        elif "filas" in data:
            base = f"MIPER_{data.get('cargo_evaluado', 'Cargo').replace(' ', '_')}"
        elif "secuencia_trabajo_seguro" in data:
            base = f"PTS_{data.get('empresa', 'Empresa').replace(' ', '_')}"
        else:
            base = f"IRL_{data.get('empresa', 'Empresa').replace(' ', '_')}"
        return f"{base}.{ext}"

    def export_document(self):
        data = self._parse_current_json()
        if not data:
            return

        logo_path = self._resolve_logo_path(self.txt_empresa.text().strip(), data)

        if "filas" in data or "filas_karin" in data:
            filtro = "Archivo Excel (*.xlsx)"
            nombre_sugerido = self._build_suggested_filename(data, "xlsx")
        else:
            filtro = "Documento Word (*.docx)"
            nombre_sugerido = self._build_suggested_filename(data, "docx")

        filepath, _ = QFileDialog.getSaveFileName(
            self,
            "Guardar documento preventivo",
            nombre_sugerido,
            filtro,
        )
        if not filepath:
            return

        try:
            exportar_documento(data, filepath, logo_path=logo_path)
            respuesta = QMessageBox.question(
                self,
                "Exportación exitosa",
                f"Documento guardado en:\n{filepath}\n\n¿Deseas abrirlo ahora?",
            )
            if respuesta == QMessageBox.StandardButton.Yes:
                os.startfile(filepath)
        except Exception as exc:
            QMessageBox.critical(self, "Error al exportar", str(exc))

    def export_pdf(self):
        data = self._parse_current_json()
        if not data:
            return

        logo_path = self._resolve_logo_path(self.txt_empresa.text().strip(), data)
        nombre_sugerido = self._build_suggested_filename(data, "pdf")

        filepath, _ = QFileDialog.getSaveFileName(
            self,
            "Exportar documento preventivo a PDF",
            nombre_sugerido,
            "Archivo PDF (*.pdf)",
        )
        if not filepath:
            return

        try:
            exportar_documento_pdf(data, filepath, logo_path=logo_path)
            respuesta = QMessageBox.question(
                self,
                "PDF generado correctamente",
                f"PDF guardado en:\n{filepath}\n\n¿Deseas abrirlo ahora?",
            )
            if respuesta == QMessageBox.StandardButton.Yes:
                os.startfile(filepath)
        except Exception as exc:
            QMessageBox.critical(self, "Error al exportar PDF", str(exc))


class CompaniesPage(QWidget):
    """Gestión de empresas clientes y logos en SQLite."""

    companies_updated = Signal()

    def __init__(self, db: DBManager):
        super().__init__()
        self.db = db
        self.logo_path = ""
        self._build_ui()
        self.load_table()

    def _build_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 20, 20, 20)
        layout.setSpacing(14)

        title = QLabel("Empresas Clientes y Logos")
        title.setProperty("class", "page-title")
        layout.addWidget(title)

        card = QFrame()
        card.setObjectName("Card")
        form = QFormLayout(card)

        self.txt_rut = QLineEdit()
        self.txt_rut.setPlaceholderText("Ej: 76.123.456-7")
        self.txt_razon = QLineEdit()
        self.txt_razon.setPlaceholderText("Ej: Constructora Araucanía SpA")
        self.txt_rubro = QLineEdit()
        self.txt_rubro.setPlaceholderText("Ej: Construcción y obras civiles")
        self.txt_dir = QLineEdit()
        self.txt_dir.setPlaceholderText("Ej: Av. Alemania 1234, Temuco")

        logo_row = QHBoxLayout()
        self.lbl_logo = QLabel("Ningún logo seleccionado")
        self.lbl_logo.setStyleSheet("color: #64748b;")
        btn_logo = QPushButton("Seleccionar Logo...")
        btn_logo.clicked.connect(self.pick_logo)
        logo_row.addWidget(btn_logo)
        logo_row.addWidget(self.lbl_logo, 1)

        btn_save = QPushButton("Guardar Empresa")
        btn_save.setObjectName("PrimaryBtn")
        btn_save.clicked.connect(self.save_company)

        form.addRow("RUT Empresa:", self.txt_rut)
        form.addRow("Razón Social:", self.txt_razon)
        form.addRow("Rubro:", self.txt_rubro)
        form.addRow("Dirección:", self.txt_dir)
        form.addRow("Logo:", logo_row)
        form.addRow(btn_save)
        layout.addWidget(card)

        self.table = QTableWidget(0, 5)
        self.table.setHorizontalHeaderLabels(["ID", "RUT", "Razón Social", "Rubro", "Logo Interno"])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        layout.addWidget(self.table)

        btn_del = QPushButton("Eliminar Empresa Seleccionada")
        btn_del.clicked.connect(self.delete_selected)
        layout.addWidget(btn_del, alignment=Qt.AlignRight)

    def pick_logo(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "Seleccionar imagen de logo", "", "Imágenes (*.png *.jpg *.jpeg)"
        )
        if path:
            self.logo_path = path
            self.lbl_logo.setText(os.path.basename(path))

    def save_company(self):
        if not self.txt_razon.text().strip():
            QMessageBox.warning(self, "Dato requerido", "Ingresa la Razón Social de la empresa.")
            return
        self.db.guardar_empresa(
            self.txt_rut.text().strip(),
            self.txt_razon.text().strip(),
            self.txt_rubro.text().strip(),
            self.txt_dir.text().strip(),
            self.logo_path,
        )
        self.txt_rut.clear()
        self.txt_razon.clear()
        self.txt_rubro.clear()
        self.txt_dir.clear()
        self.logo_path = ""
        self.lbl_logo.setText("Ningún logo seleccionado")
        self.load_table()
        self.companies_updated.emit()

    def load_table(self):
        empresas = self.db.listar_empresas()
        self.table.setRowCount(len(empresas))
        for i, emp in enumerate(empresas):
            self.table.setItem(i, 0, QTableWidgetItem(str(emp["id"])))
            self.table.setItem(i, 1, QTableWidgetItem(emp["rut"]))
            self.table.setItem(i, 2, QTableWidgetItem(emp["razon_social"]))
            self.table.setItem(i, 3, QTableWidgetItem(emp["rubro"] or ""))
            self.table.setItem(i, 4, QTableWidgetItem(os.path.basename(emp["logo_path"] or "")))

    def delete_selected(self):
        row = self.table.currentRow()
        if row < 0:
            return
        emp_id = int(self.table.item(row, 0).text())
        self.db.eliminar_empresa(emp_id)
        self.load_table()
        self.companies_updated.emit()


class HistoryPage(QWidget):
    """Historial local de documentos generados."""

    load_in_generator = Signal(dict)

    def __init__(self, db: DBManager):
        super().__init__()
        self.db = db
        self.records: list[dict] = []
        self._build_ui()
        self.load_table()

    def _build_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 20, 20, 20)
        layout.setSpacing(14)

        title = QLabel("Historial de Documentos Generados")
        title.setProperty("class", "page-title")
        layout.addWidget(title)

        self.table = QTableWidget(0, 5)
        self.table.setHorizontalHeaderLabels(["Fecha", "Tipo", "Empresa", "Cargo", "Tarea"])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.table.setSelectionBehavior(QTableWidget.SelectRows)
        layout.addWidget(self.table)

        btn_row = QHBoxLayout()
        btn_open = QPushButton("Abrir en Editor / Exportar")
        btn_open.setObjectName("PrimaryBtn")
        btn_open.clicked.connect(self.open_selected)

        btn_del = QPushButton("Eliminar Registro")
        btn_del.clicked.connect(self.delete_selected)

        btn_row.addStretch()
        btn_row.addWidget(btn_del)
        btn_row.addWidget(btn_open)
        layout.addLayout(btn_row)

    def load_table(self):
        self.records = self.db.listar_historial()
        self.table.setRowCount(len(self.records))
        for i, rec in enumerate(self.records):
            self.table.setItem(i, 0, QTableWidgetItem(rec["fecha"]))
            self.table.setItem(i, 1, QTableWidgetItem(rec["tipo_documento"]))
            self.table.setItem(i, 2, QTableWidgetItem(rec["empresa"]))
            self.table.setItem(i, 3, QTableWidgetItem(rec["cargo"]))
            self.table.setItem(i, 4, QTableWidgetItem(rec["tarea"]))

    def open_selected(self):
        row = self.table.currentRow()
        if row < 0:
            QMessageBox.information(self, "Selección", "Selecciona un documento de la lista.")
            return
        data = json.loads(self.records[row]["contenido_json"])
        self.load_in_generator.emit(data)

    def delete_selected(self):
        row = self.table.currentRow()
        if row < 0:
            return
        doc_id = self.records[row]["id"]
        self.db.eliminar_historial(doc_id)
        self.load_table()


class SettingsPage(QWidget):
    """Gestión de clave API Gemini, modelo, datos del prevencionista y respaldo completo."""

    database_restored = Signal()

    def __init__(self, db: DBManager):
        super().__init__()
        self.db = db
        self._build_ui()
        self.load_settings()

    def _build_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 20, 20, 20)
        layout.setSpacing(14)

        title = QLabel("Configuración del Sistema y Prevencionista")
        title.setProperty("class", "page-title")
        layout.addWidget(title)

        # --- TARJETA 1: API KEY Y MODELO ---
        api_card = QFrame()
        api_card.setObjectName("Card")
        api_layout = QVBoxLayout(api_card)

        lbl_api_sec = QLabel("1. Conexión con Inteligencia Artificial (Google Gemini)")
        lbl_api_sec.setProperty("class", "section-title")
        api_layout.addWidget(lbl_api_sec)

        lbl_api_help = QLabel(
            "Ingresa tu clave API de Google AI Studio y elige el modelo según la complejidad del documento "
            "(los modelos Pro requieren facturación activa en Google Cloud)."
        )
        lbl_api_help.setStyleSheet("color: #64748b; font-size: 12px;")
        lbl_api_help.setWordWrap(True)
        api_layout.addWidget(lbl_api_help)

        api_form = QFormLayout()
        api_form.setSpacing(10)

        api_row = QHBoxLayout()
        self.txt_api_key = QLineEdit()
        self.txt_api_key.setPlaceholderText("AIzaSy...")
        self.txt_api_key.setEchoMode(QLineEdit.EchoMode.Password)

        self.btn_toggle_key = QPushButton("Mostrar")
        self.btn_toggle_key.setCheckable(True)
        self.btn_toggle_key.clicked.connect(self.toggle_api_visibility)

        api_row.addWidget(self.txt_api_key, 1)
        api_row.addWidget(self.btn_toggle_key)

        self.cmb_modelo = QComboBox()
        for label, model_id in GEMINI_MODELS:
            self.cmb_modelo.addItem(label, model_id)

        api_form.addRow("API Key Gemini:", api_row)
        api_form.addRow("Modelo de lenguaje:", self.cmb_modelo)
        api_layout.addLayout(api_form)

        layout.addWidget(api_card)

        # --- TARJETA 2: DATOS DEL PREVENCIONISTA ---
        prev_card = QFrame()
        prev_card.setObjectName("Card")
        prev_layout = QVBoxLayout(prev_card)

        lbl_prev_sec = QLabel("2. Datos del Profesional Prevencionista (Pie de Firma DS 44)")
        lbl_prev_sec.setProperty("class", "section-title")
        prev_layout.addWidget(lbl_prev_sec)

        lbl_prev_help = QLabel(
            "Estos datos completarán automáticamente el bloque 'Elaboró / Relator' al exportar a Excel, Word y PDF."
        )
        lbl_prev_help.setStyleSheet("color: #64748b; font-size: 12px;")
        prev_layout.addWidget(lbl_prev_help)

        form = QFormLayout()
        form.setSpacing(10)

        self.txt_prev_nombre = QLineEdit()
        self.txt_prev_nombre.setPlaceholderText("Ej: Juan Pérez González")

        self.txt_prev_rut = QLineEdit()
        self.txt_prev_rut.setPlaceholderText("Ej: 15.678.901-2")

        self.txt_prev_titulo = QLineEdit()
        self.txt_prev_titulo.setPlaceholderText("Ej: Ingeniero en Prevención de Riesgos")

        self.txt_prev_registro = QLineEdit()
        self.txt_prev_registro.setPlaceholderText("Ej: AM/P-12345 (N° Registro SEREMI / SNS)")

        form.addRow("Nombre completo:", self.txt_prev_nombre)
        form.addRow("RUT profesional:", self.txt_prev_rut)
        form.addRow("Título / Cargo:", self.txt_prev_titulo)
        form.addRow("N° Registro SNS / SEREMI:", self.txt_prev_registro)
        prev_layout.addLayout(form)

        btn_save = QPushButton("Guardar Configuración")
        btn_save.setObjectName("PrimaryBtn")
        btn_save.clicked.connect(self.save_settings)
        prev_layout.addWidget(btn_save, alignment=Qt.AlignRight)

        layout.addWidget(prev_card)

        # --- TARJETA 3: RESPALDO Y MIGRACIÓN DE DATOS ---
        backup_card = QFrame()
        backup_card.setObjectName("Card")
        backup_layout = QVBoxLayout(backup_card)

        lbl_backup_sec = QLabel("3. Respaldo y Migración de Datos (Base de Datos + Logos)")
        lbl_backup_sec.setProperty("class", "section-title")
        backup_layout.addWidget(lbl_backup_sec)

        lbl_backup_help = QLabel(
            "Los logos de empresas se guardan internamente en AppData\\VigiaSST\\logos. "
            "Exporta un paquete .zip para llevar tus empresas, logos, historial y configuración a otro PC."
        )
        lbl_backup_help.setStyleSheet("color: #64748b; font-size: 12px;")
        lbl_backup_help.setWordWrap(True)
        backup_layout.addWidget(lbl_backup_help)

        backup_row = QHBoxLayout()
        self.btn_export_db = QPushButton("Exportar Respaldo (.zip / .db)")
        self.btn_export_db.setObjectName("SuccessBtn")
        self.btn_export_db.clicked.connect(self.export_backup)

        self.btn_import_db = QPushButton("Importar Respaldo (.zip / .db)")
        self.btn_import_db.setObjectName("SecondaryBtn")
        self.btn_import_db.clicked.connect(self.import_backup)

        backup_row.addWidget(self.btn_export_db)
        backup_row.addWidget(self.btn_import_db)
        backup_row.addStretch()
        backup_layout.addLayout(backup_row)

        layout.addWidget(backup_card)
        layout.addStretch()

    def toggle_api_visibility(self, checked: bool):
        if checked:
            self.txt_api_key.setEchoMode(QLineEdit.EchoMode.Normal)
            self.btn_toggle_key.setText("Ocultar")
        else:
            self.txt_api_key.setEchoMode(QLineEdit.EchoMode.Password)
            self.btn_toggle_key.setText("Mostrar")

    def load_settings(self):
        cfg = self.db.obtener_configuracion()
        self.txt_api_key.setText(cfg.get("gemini_api_key", ""))

        saved_model = cfg.get("gemini_model", "gemini-3.5-flash-lite")
        idx = self.cmb_modelo.findData(saved_model)
        self.cmb_modelo.setCurrentIndex(idx if idx >= 0 else 0)

        self.txt_prev_nombre.setText(cfg.get("prev_nombre", ""))
        self.txt_prev_rut.setText(cfg.get("prev_rut", ""))
        self.txt_prev_titulo.setText(cfg.get("prev_titulo", ""))
        self.txt_prev_registro.setText(cfg.get("prev_registro", ""))

    def save_settings(self):
        datos = {
            "gemini_api_key": self.txt_api_key.text().strip(),
            "gemini_model": self.cmb_modelo.currentData() or "gemini-3.5-flash-lite",
            "prev_nombre": self.txt_prev_nombre.text().strip(),
            "prev_rut": self.txt_prev_rut.text().strip(),
            "prev_titulo": self.txt_prev_titulo.text().strip(),
            "prev_registro": self.txt_prev_registro.text().strip(),
        }
        self.db.guardar_configuracion(datos)
        QMessageBox.information(
            self,
            "Configuración guardada",
            "La clave API, el modelo seleccionado y los datos del prevencionista se actualizaron correctamente.",
        )

    def export_backup(self):
        nombre_sugerido = f"Respaldo_VigiaSST_{datetime.now().strftime('%Y%m%d_%H%M')}.zip"
        filepath, _ = QFileDialog.getSaveFileName(
            self,
            "Exportar copia de seguridad de Vigía SST",
            nombre_sugerido,
            "Paquete completo con logos (*.zip);;Solo base de datos (*.db)",
        )
        if not filepath:
            return

        try:
            self.db.exportar_respaldo(filepath)
            QMessageBox.information(
                self,
                "Respaldo exportado",
                f"Copia de seguridad guardada correctamente en:\n{filepath}",
            )
        except Exception as exc:
            QMessageBox.critical(self, "Error al exportar respaldo", str(exc))

    def import_backup(self):
        filepath, _ = QFileDialog.getOpenFileName(
            self,
            "Seleccionar copia de seguridad de Vigía SST",
            "",
            "Respaldo Vigía SST (*.zip *.db);;Paquete completo (*.zip);;Base de datos (*.db)",
        )
        if not filepath:
            return

        confirmacion = QMessageBox.question(
            self,
            "Confirmar restauración",
            "Al importar este respaldo se reemplazarán las empresas, los logos, el historial y la configuración actuales "
            "(se guardará una copia preventiva automática).\n\n¿Deseas continuar?",
        )
        if confirmacion != QMessageBox.StandardButton.Yes:
            return

        try:
            self.db.importar_respaldo(filepath)
            self.load_settings()
            self.database_restored.emit()
            QMessageBox.information(
                self,
                "Respaldo restaurado",
                "Los datos y logos se importaron correctamente en todas las pestañas.",
            )
        except Exception as exc:
            QMessageBox.critical(self, "Error al importar respaldo", str(exc))


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Vigía SST — Gestión Preventiva DS 44, Ley Karin, RIOHS & Emergencias")
        self.resize(1260, 750)

        ico_file = resource_path(os.path.join("assets", "vigia_sst.ico"))
        if os.path.isfile(ico_file):
            self.setWindowIcon(QIcon(ico_file))

        self.db = DBManager()
        self._build_ui()

    def _build_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        main_layout = QHBoxLayout(central)
        main_layout.setContentsMargins(0, 0, 0, 0)
        main_layout.setSpacing(0)

        # --- MENÚ LATERAL ---
        sidebar = QFrame()
        sidebar.setObjectName("Sidebar")
        side_layout = QVBoxLayout(sidebar)
        side_layout.setContentsMargins(0, 0, 0, 0)
        side_layout.setSpacing(4)

        lbl_brand = QLabel("Vigía SST")
        lbl_brand.setObjectName("SidebarTitle")
        side_layout.addWidget(lbl_brand)

        lbl_sub = QLabel("DS 44 • Ley Karin • RIOHS • Emergencias")
        lbl_sub.setObjectName("SidebarSubtitle")
        side_layout.addWidget(lbl_sub)

        self.nav_buttons = []
        menu_items = [
            ("Generador IA", 0),
            ("Empresas y Logos", 1),
            ("Historial de Documentos", 2),
            ("Configuración", 3),
        ]

        for label, index in menu_items:
            btn = QPushButton(label)
            btn.setProperty("class", "nav-btn")
            btn.setCursor(Qt.PointingHandCursor)
            btn.clicked.connect(lambda checked=False, idx=index: self.switch_page(idx))
            side_layout.addWidget(btn)
            self.nav_buttons.append(btn)

        side_layout.addStretch()

        # --- CONTENEDOR DE PÁGINAS ---
        self.stack = QStackedWidget()
        self.generator_page = GeneratorPage(self.db)
        self.companies_page = CompaniesPage(self.db)
        self.history_page = HistoryPage(self.db)
        self.settings_page = SettingsPage(self.db)

        self.companies_page.companies_updated.connect(
            self.generator_page.refresh_companies_combo
        )
        self.generator_page.document_saved.connect(self.history_page.load_table)
        self.history_page.load_in_generator.connect(self._reopen_from_history)
        self.settings_page.database_restored.connect(self.companies_page.load_table)
        self.settings_page.database_restored.connect(
            self.generator_page.refresh_companies_combo
        )
        self.settings_page.database_restored.connect(self.history_page.load_table)

        self.stack.addWidget(self.generator_page)
        self.stack.addWidget(self.companies_page)
        self.stack.addWidget(self.history_page)
        self.stack.addWidget(self.settings_page)

        main_layout.addWidget(sidebar)
        main_layout.addWidget(self.stack, 1)

        self.switch_page(0)

    def _reopen_from_history(self, data: dict):
        self.generator_page.load_document_data(data)
        self.switch_page(0)

    def switch_page(self, index: int):
        self.stack.setCurrentIndex(index)
        for i, btn in enumerate(self.nav_buttons):
            btn.setProperty("active", "true" if i == index else "false")
            btn.style().unpolish(btn)
            btn.style().polish(btn)


if __name__ == "__main__":
    app = QApplication(sys.argv)
    try:
        app.styleHints().setColorScheme(Qt.ColorScheme.Light)
    except Exception:
        pass
    app.setStyleSheet(
        app.styleSheet()
        + "\nQComboBox QAbstractItemView, QListView { background-color: #ffffff; color: #0f172a; selection-background-color: #2563eb; selection-color: #ffffff; }"
        + "\nQCheckBox, QFormLayout QLabel { color: #1e293b; }"
        + "\nQMenu { background-color: #ffffff; color: #0f172a; border: 1px solid #cbd5e1; }"
        + "\nQMenu::item:selected { background-color: #2563eb; color: #ffffff; }"
    )
    app.setStyleSheet(STYLESHEET)
    window = MainWindow()
    window.show()
    sys.exit(app.exec())
