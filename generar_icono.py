import os
import shutil
import struct
from pathlib import Path
from PySide6.QtCore import QBuffer, QIODevice, QPointF, QRectF, Qt
from PySide6.QtGui import (
    QColor,
    QGuiApplication,
    QImage,
    QLinearGradient,
    QPainter,
    QPainterPath,
    QPen,
)


def render_icon_frame(size: int) -> bytes:
    """Dibuja el emblema de Vigía SST a la resolución indicada y devuelve bytes PNG."""
    img = QImage(size, size, QImage.Format.Format_ARGB32)
    img.fill(Qt.GlobalColor.transparent)

    painter = QPainter(img)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    painter.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform, True)

    # Escalar coordenadas base 256x256 a la resolución destino
    s = size / 256.0
    painter.scale(s, s)

    # 1. Fondo redondeado oscuro (#0f172a -> #1e293b)
    bg_rect = QRectF(12, 12, 232, 232)
    bg_grad = QLinearGradient(12, 12, 244, 244)
    bg_grad.setColorAt(0.0, QColor("#1e293b"))
    bg_grad.setColorAt(1.0, QColor("#0f172a"))

    painter.setBrush(bg_grad)
    painter.setPen(QPen(QColor("#334155"), 4))
    painter.drawRoundedRect(bg_rect, 52, 52)

    # 2. Escudo central azul corporativo (#3b82f6 -> #1d4ed8)
    shield = QPainterPath()
    shield.moveTo(128, 42)
    shield.lineTo(192, 68)
    shield.lineTo(192, 126)
    shield.cubicTo(192, 170, 162, 198, 128, 214)
    shield.cubicTo(94, 198, 64, 170, 64, 126)
    shield.lineTo(64, 68)
    shield.closeSubpath()

    shield_grad = QLinearGradient(64, 42, 192, 214)
    shield_grad.setColorAt(0.0, QColor("#3b82f6"))
    shield_grad.setColorAt(1.0, QColor("#1d4ed8"))

    painter.setBrush(shield_grad)
    painter.setPen(QPen(QColor("#93c5fd"), 3))
    painter.drawPath(shield)

    # 3. Check preventivo blanco de alta legibilidad
    check_pen = QPen(
        QColor("#ffffff"),
        20,
        Qt.PenStyle.SolidLine,
        Qt.PenCapStyle.RoundCap,
        Qt.PenJoinStyle.RoundJoin,
    )
    painter.setPen(check_pen)
    painter.setBrush(Qt.BrushStyle.NoBrush)

    check = QPainterPath()
    check.moveTo(95, 130)
    check.lineTo(118, 153)
    check.lineTo(163, 104)
    painter.drawPath(check)

    painter.end()

    buf = QBuffer()
    buf.open(QIODevice.OpenModeFlag.WriteOnly)
    img.save(buf, "PNG")
    return bytes(buf.data())


def build_ico(output_path: Path, sizes: tuple[int, ...] = (256, 128, 64, 48, 32, 16)):
    """Empaqueta múltiples resoluciones PNG en un archivo .ico compatible con Windows."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    frames = [(sz, render_icon_frame(sz)) for sz in sizes]

    header = struct.pack("<HHH", 0, 1, len(frames))
    offset = 6 + (16 * len(frames))
    entries = bytearray()
    payload = bytearray()

    for sz, png_bytes in frames:
        w = 0 if sz >= 256 else sz
        h = 0 if sz >= 256 else sz
        entries.extend(
            struct.pack("<BBBBHHII", w, h, 0, 0, 1, 32, len(png_bytes), offset)
        )
        payload.extend(png_bytes)
        offset += len(png_bytes)

    output_path.write_bytes(header + entries + payload)


if __name__ == "__main__":
    app = QGuiApplication([])
    root = Path(__file__).resolve().parent
    ico_main = root / "assets" / "vigia_sst.ico"
    build_ico(ico_main)
    print(f"Ícono generado en: {ico_main}")

    # Sincronizar automáticamente con la carpeta portable si existe
    portable_dir = root / "VigiaSST_Portable"
    if portable_dir.exists():
        ico_portable = portable_dir / "assets" / "vigia_sst.ico"
        ico_portable.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(ico_main, ico_portable)
        print(f"Ícono copiado a: {ico_portable}")