from PySide6.QtCore import QThread, Signal
from app.core.ai_service import generar_documento_ds44


class AIWorker(QThread):
    """Ejecuta la consulta a Gemini en un hilo separado para no bloquear la interfaz."""

    finished_signal = Signal(dict)
    error_signal = Signal(str)

    def __init__(self, payload: dict, parent=None):
        super().__init__(parent)
        self.payload = payload

    def run(self):
        try:
            resultado = generar_documento_ds44(self.payload)
            self.finished_signal.emit(resultado)
        except Exception as exc:
            self.error_signal.emit(f"Error al procesar con Gemini: {str(exc)}")