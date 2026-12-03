import json
import os
import re
import shutil
import sqlite3
import sys
import tempfile
import zipfile
from datetime import datetime
from pathlib import Path
from dotenv import load_dotenv


def _get_app_data_dir() -> Path:
    """Retorna la carpeta persistente de datos en %APPDATA%\\VigiaSST."""
    base = Path(os.getenv("APPDATA") or Path.home())
    app_dir = base / "VigiaSST"
    app_dir.mkdir(parents=True, exist_ok=True)
    return app_dir


APP_DATA_DIR = _get_app_data_dir()
LOGOS_DIR = APP_DATA_DIR / "logos"
LOGOS_DIR.mkdir(parents=True, exist_ok=True)
DB_PATH = APP_DATA_DIR / "vigia_sst.db"

# Migrar datos previos de desarrollo si aún no existe vigia_sst.db
_legacy_db = Path(__file__).resolve().parents[2] / "prevencion_ai.db"
if not DB_PATH.exists() and _legacy_db.exists():
    shutil.copy2(_legacy_db, DB_PATH)

# Cargar .env tanto en modo desarrollo como en ejecutable empaquetado
if getattr(sys, "frozen", False):
    load_dotenv(Path(sys.executable).parent / ".env")
else:
    load_dotenv()
load_dotenv(APP_DATA_DIR / ".env")


class DBManager:
    def __init__(self, db_path: Path = DB_PATH):
        self.db_path = str(db_path)
        LOGOS_DIR.mkdir(parents=True, exist_ok=True)
        self._init_db()

    def _connect(self):
        conn = sqlite3.connect(self.db_path)
        conn.row_factory = sqlite3.Row
        return conn

    def _init_db(self):
        with self._connect() as conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS empresas (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    rut TEXT NOT NULL,
                    razon_social TEXT NOT NULL,
                    rubro TEXT,
                    direccion TEXT,
                    logo_path TEXT
                )
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS historial (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    fecha TEXT NOT NULL,
                    tipo_documento TEXT NOT NULL,
                    empresa TEXT NOT NULL,
                    cargo TEXT NOT NULL,
                    tarea TEXT NOT NULL,
                    contenido_json TEXT NOT NULL
                )
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS configuracion (
                    clave TEXT PRIMARY KEY,
                    valor TEXT
                )
                """
            )
        self._migrar_logos_existentes()

    # --- GESTIÓN INTERNA DE LOGOS ---
    def guardar_logo_interno(self, origen_path: str) -> str:
        """Copia el logo a %APPDATA%\\VigiaSST\\logos y retorna su ruta relativa portátil."""
        raw = (origen_path or "").strip()
        if not raw:
            return ""

        src = Path(raw)
        if not src.is_file():
            # Si ya es una ruta relativa válida dentro de APP_DATA_DIR, conservarla
            rel_candidate = APP_DATA_DIR / raw
            if rel_candidate.is_file():
                return f"logos/{rel_candidate.name}"
            return ""

        LOGOS_DIR.mkdir(parents=True, exist_ok=True)

        # Si el archivo ya reside dentro de LOGOS_DIR, evitar duplicarlo
        if src.resolve().parent == LOGOS_DIR.resolve():
            return f"logos/{src.name}"

        safe_stem = re.sub(r"[^a-zA-Z0-9_-]+", "_", src.stem).strip("_") or "logo"
        ext = src.suffix.lower() or ".png"
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")[:18]
        dest_name = f"{timestamp}_{safe_stem}{ext}"
        dest_path = LOGOS_DIR / dest_name

        shutil.copy2(src, dest_path)
        return f"logos/{dest_name}"

    def resolver_ruta_logo(self, logo_ref: str) -> str:
        """Resuelve una referencia de logo a una ruta local existente en el equipo actual."""
        raw = (logo_ref or "").strip()
        if not raw:
            return ""

        # 1. Ruta relativa dentro de %APPDATA%\VigiaSST (ej: "logos/archivo.png")
        rel_path = APP_DATA_DIR / raw
        if rel_path.is_file():
            return str(rel_path)

        # 2. Búsqueda por nombre de archivo dentro de %APPDATA%\VigiaSST\logos
        by_name = LOGOS_DIR / Path(raw).name
        if by_name.is_file():
            return str(by_name)

        # 3. Ruta absoluta directa heredada
        abs_path = Path(raw)
        if abs_path.is_file():
            return str(abs_path)

        return ""

    def _migrar_logos_existentes(self):
        """Migra automáticamente logos guardados con rutas externas previas hacia LOGOS_DIR."""
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT id, logo_path FROM empresas WHERE logo_path IS NOT NULL AND logo_path != ''"
            ).fetchall()
            for r in rows:
                current_ref = (r["logo_path"] or "").strip()
                if current_ref.startswith("logos/"):
                    continue
                src = Path(current_ref)
                if src.is_file():
                    new_ref = self.guardar_logo_interno(str(src))
                    if new_ref:
                        conn.execute(
                            "UPDATE empresas SET logo_path = ? WHERE id = ?",
                            (new_ref, r["id"]),
                        )

    # --- RESPALDO Y RESTAURACIÓN (ZIP COMPLETO CON LOGOS O .DB) ---
    def _validar_sqlite(self, db_file: Path):
        with sqlite3.connect(str(db_file)) as test_conn:
            check = test_conn.execute("PRAGMA integrity_check;").fetchone()
            if not check or check[0].lower() != "ok":
                raise ValueError(
                    "El archivo seleccionado está dañado o no es una base de datos SQLite válida."
                )

            tablas = {
                row[0]
                for row in test_conn.execute(
                    "SELECT name FROM sqlite_master WHERE type='table';"
                ).fetchall()
            }
            requeridas = {"empresas", "historial", "configuracion"}
            if not requeridas.issubset(tablas):
                raise ValueError(
                    "El archivo no corresponde a una base de datos de Vigía SST."
                )

    def exportar_respaldo(self, destino_path: str):
        """Exporta un paquete .zip (vigia_sst.db + carpeta logos) o solo el archivo .db."""
        dest = Path(destino_path)
        dest.parent.mkdir(parents=True, exist_ok=True)

        if dest.suffix.lower() == ".zip":
            with tempfile.TemporaryDirectory() as tmpdir:
                tmp_db = Path(tmpdir) / "vigia_sst.db"
                with self._connect() as src_conn:
                    with sqlite3.connect(str(tmp_db)) as dst_conn:
                        src_conn.backup(dst_conn)

                with zipfile.ZipFile(dest, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                    zf.write(tmp_db, arcname="vigia_sst.db")
                    if LOGOS_DIR.exists():
                        for logo_file in LOGOS_DIR.iterdir():
                            if logo_file.is_file():
                                zf.write(logo_file, arcname=f"logos/{logo_file.name}")
        else:
            with self._connect() as src_conn:
                with sqlite3.connect(str(dest)) as dst_conn:
                    src_conn.backup(dst_conn)

    def importar_respaldo(self, origen_path: str):
        """Restaura un paquete .zip (con logos) o un archivo .db reemplazando los datos actuales."""
        src = Path(origen_path)
        if not src.is_file():
            raise FileNotFoundError("El archivo de respaldo seleccionado no existe.")

        if src.suffix.lower() == ".zip":
            with tempfile.TemporaryDirectory() as tmpdir:
                tmp_root = Path(tmpdir)
                with zipfile.ZipFile(src, "r") as zf:
                    if "vigia_sst.db" not in zf.namelist():
                        raise ValueError("El archivo ZIP no contiene vigia_sst.db.")
                    zf.extractall(tmp_root)

                extracted_db = tmp_root / "vigia_sst.db"
                self._validar_sqlite(extracted_db)

                if Path(self.db_path).exists():
                    pre_backup = Path(self.db_path).with_name("vigia_sst_antes_de_restaurar.db")
                    shutil.copy2(self.db_path, pre_backup)

                with sqlite3.connect(str(extracted_db)) as src_conn:
                    with self._connect() as dst_conn:
                        src_conn.backup(dst_conn)

                extracted_logos = tmp_root / "logos"
                if extracted_logos.is_dir():
                    LOGOS_DIR.mkdir(parents=True, exist_ok=True)
                    for item in extracted_logos.iterdir():
                        if item.is_file():
                            shutil.copy2(item, LOGOS_DIR / item.name)
        else:
            self._validar_sqlite(src)
            if Path(self.db_path).exists():
                pre_backup = Path(self.db_path).with_name("vigia_sst_antes_de_restaurar.db")
                shutil.copy2(self.db_path, pre_backup)

            with sqlite3.connect(str(src)) as src_conn:
                with self._connect() as dst_conn:
                    src_conn.backup(dst_conn)

        self._init_db()

    # --- CONFIGURACIÓN (API KEY, MODELO Y PREVENCIONISTA) ---
    def obtener_configuracion(self) -> dict:
        with self._connect() as conn:
            rows = conn.execute("SELECT clave, valor FROM configuracion").fetchall()
            cfg = {r["clave"]: r["valor"] for r in rows}

        if not cfg.get("gemini_api_key"):
            cfg["gemini_api_key"] = os.getenv("GEMINI_API_KEY", "").strip()

        cfg.setdefault("gemini_model", "gemini-3.5-flash-lite")
        cfg.setdefault("prev_nombre", "")
        cfg.setdefault("prev_rut", "")
        cfg.setdefault("prev_titulo", "Ingeniero en Prevención de Riesgos")
        cfg.setdefault("prev_registro", "")
        return cfg

    def guardar_configuracion(self, datos: dict):
        with self._connect() as conn:
            for clave, valor in datos.items():
                conn.execute(
                    """
                    INSERT INTO configuracion (clave, valor)
                    VALUES (?, ?)
                    ON CONFLICT(clave) DO UPDATE SET valor = excluded.valor
                    """,
                    (clave, str(valor or "").strip()),
                )

    # --- EMPRESAS ---
    def listar_empresas(self) -> list[dict]:
        with self._connect() as conn:
            rows = conn.execute("SELECT * FROM empresas ORDER BY razon_social ASC").fetchall()
            return [dict(r) for r in rows]

    def guardar_empresa(self, rut: str, razon_social: str, rubro: str, direccion: str, logo_path: str):
        logo_interno = self.guardar_logo_interno(logo_path)
        with self._connect() as conn:
            conn.execute(
                """
                INSERT INTO empresas (rut, razon_social, rubro, direccion, logo_path)
                VALUES (?, ?, ?, ?, ?)
                """,
                (rut, razon_social, rubro, direccion, logo_interno),
            )

    def eliminar_empresa(self, empresa_id: int):
        with self._connect() as conn:
            row = conn.execute(
                "SELECT logo_path FROM empresas WHERE id = ?", (empresa_id,)
            ).fetchone()
            logo_ref = (row["logo_path"] or "").strip() if row else ""
            conn.execute("DELETE FROM empresas WHERE id = ?", (empresa_id,))

            # Eliminar el archivo de LOGOS_DIR solo si ninguna otra empresa lo usa
            if logo_ref.startswith("logos/"):
                en_uso = conn.execute(
                    "SELECT COUNT(*) FROM empresas WHERE logo_path = ?", (logo_ref,)
                ).fetchone()[0]
                if en_uso == 0:
                    archivo = APP_DATA_DIR / logo_ref
                    if archivo.is_file():
                        archivo.unlink(missing_ok=True)

    # --- HISTORIAL ---
    def guardar_documento(self, tipo_documento: str, empresa: str, cargo: str, tarea: str, data: dict):
        fecha = datetime.now().strftime("%Y-%m-%d %H:%M")
        with self._connect() as conn:
            conn.execute(
                """
                INSERT INTO historial (fecha, tipo_documento, empresa, cargo, tarea, contenido_json)
                VALUES (?, ?, ?, ?, ?, ?)
                """,
                (fecha, tipo_documento, empresa, cargo, tarea, json.dumps(data, ensure_ascii=False)),
            )

    def listar_historial(self) -> list[dict]:
        with self._connect() as conn:
            rows = conn.execute("SELECT * FROM historial ORDER BY id DESC").fetchall()
            return [dict(r) for r in rows]

    def eliminar_historial(self, doc_id: int):
        with self._connect() as conn:
            conn.execute("DELETE FROM historial WHERE id = ?", (doc_id,))