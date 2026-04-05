import sqlite3
from datetime import datetime, date, time
from pathlib import Path
import hashlib
import pandas as pd
import streamlit as st

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    Workbook = None

DB_NAME = "disciplina_escolar.db"
EXPORT_DIR = Path("reportes_disciplina")
EXPORT_DIR.mkdir(exist_ok=True)

CATALOGO_FALTAS = [
    "Corte",
    "Corbata",
    "Basta de pantalón",
    "Hebilla y correa",
    "Medias",
    "Jumper",
    "Ropa interior",
    "Aretes",
    "Insignia",
    "Sortijas",
    "Reloj",
    "Pin",
    "Corbatín",
    "Camisa",
    "Zapatos",
    "Celular",
    "OTRA / MANUAL",
]

USUARIOS_SISTEMA = {
    "admin": {
        "password_hash": hashlib.sha256("Admin123!".encode()).hexdigest(),
        "rol": "admin",
        "nombre": "Administrador",
    },
    "registro": {
        "password_hash": hashlib.sha256("Registro123!".encode()).hexdigest(),
        "rol": "usuario",
        "nombre": "Usuario Registro",
    },
}


def combine_date_time(selected_date: date, selected_time: time) -> str:
    return datetime.combine(selected_date, selected_time).strftime("%Y-%m-%d %H:%M:%S")


def parse_datetime(dt_text: str) -> datetime:
    return datetime.strptime(dt_text, "%Y-%m-%d %H:%M:%S")


def inject_custom_css():
    st.markdown(
        """
        <style>
        .stApp {
            background: linear-gradient(180deg, #f6f8fc 0%, #ffffff 100%);
        }

        .block-container {
            padding-top: 1.5rem;
            padding-bottom: 2rem;
            max-width: 1320px;
        }

        section[data-testid="stSidebar"] {
            background: linear-gradient(180deg, #0f172a 0%, #172554 100%);
            border-right: 1px solid rgba(255,255,255,0.08);
        }

        section[data-testid="stSidebar"] * {
            color: #e5e7eb !important;
        }

        .app-header {
            background: linear-gradient(135deg, #0f172a 0%, #1d4ed8 100%);
            border-radius: 20px;
            padding: 22px 26px;
            margin-bottom: 18px;
            box-shadow: 0 12px 30px rgba(15, 23, 42, 0.18);
        }

        .app-header h1 {
            color: white;
            margin: 0;
            font-size: 2.2rem;
            font-weight: 800;
            letter-spacing: -0.5px;
        }

        .app-header p {
            color: rgba(255,255,255,0.88);
            margin: 8px 0 0 0;
            font-size: 0.98rem;
        }

        .soft-card {
            background: white;
            border: 1px solid #e5e7eb;
            border-radius: 18px;
            padding: 14px 16px;
            box-shadow: 0 6px 18px rgba(15, 23, 42, 0.05);
            margin-bottom: 12px;
        }

        .sidebar-card {
            background: rgba(255,255,255,0.08);
            border: 1px solid rgba(255,255,255,0.10);
            border-radius: 16px;
            padding: 14px 14px;
            margin-top: 10px;
            margin-bottom: 12px;
        }

        .sidebar-title {
            font-size: 1rem;
            font-weight: 700;
            margin-bottom: 8px;
        }

        .small-muted {
            color: #64748b;
            font-size: 0.9rem;
        }

        div[data-testid="stMetric"] {
            background: white;
            border: 1px solid #e5e7eb;
            border-radius: 18px;
            padding: 10px 14px;
            box-shadow: 0 6px 18px rgba(15, 23, 42, 0.05);
        }

        div[data-testid="stMetricLabel"] {
            font-weight: 600;
        }

        .section-title {
            font-weight: 800;
            font-size: 1.15rem;
            margin-top: 0.4rem;
            margin-bottom: 0.7rem;
            color: #0f172a;
        }

        .stTabs [data-baseweb="tab-list"] {
            gap: 10px;
        }

        .stTabs [data-baseweb="tab"] {
            background: white;
            border-radius: 12px 12px 0 0;
            border: 1px solid #e5e7eb;
            padding-left: 16px;
            padding-right: 16px;
        }

        .stTabs [aria-selected="true"] {
            background: #eff6ff !important;
            border-color: #93c5fd !important;
            color: #1d4ed8 !important;
        }

        .stButton > button {
            border-radius: 12px !important;
            font-weight: 600 !important;
        }

        .stDownloadButton > button {
            border-radius: 12px !important;
            font-weight: 600 !important;
        }

        .stTextInput input,
        .stDateInput input,
        .stTimeInput input,
        .stTextArea textarea {
            border-radius: 12px !important;
        }

        .stSelectbox div[data-baseweb="select"] > div,
        .stMultiSelect div[data-baseweb="select"] > div {
            border-radius: 12px !important;
        }

        hr {
            margin-top: 1.2rem !important;
            margin-bottom: 1.2rem !important;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def render_header():
    st.markdown(
        """
        <div class="app-header">
            <h1>📘 Sistema Profesional de Disciplina Escolar</h1>
            <p>Cada falta se controla por separado: llamado verbal, amonestación 1, 2 y 3.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )


def verify_password(username: str, password: str) -> bool:
    user = USUARIOS_SISTEMA.get(username)
    if not user:
        return False
    password_hash = hashlib.sha256(password.encode()).hexdigest()
    return password_hash == user["password_hash"]


def init_auth_state():
    if "authenticated" not in st.session_state:
        st.session_state["authenticated"] = False
    if "username" not in st.session_state:
        st.session_state["username"] = ""
    if "rol" not in st.session_state:
        st.session_state["rol"] = ""
    if "nombre_usuario" not in st.session_state:
        st.session_state["nombre_usuario"] = ""


def login_screen():
    st.markdown(
        """
        <div class="soft-card">
            <div class="section-title">🔐 Iniciar sesión</div>
            <div class="small-muted">Ingresa con un usuario autorizado para continuar.</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    with st.form("login_form"):
        username = st.text_input("Usuario")
        password = st.text_input("Contraseña", type="password")
        submit = st.form_submit_button("Entrar")

        if submit:
            if verify_password(username, password):
                st.session_state["authenticated"] = True
                st.session_state["username"] = username
                st.session_state["rol"] = USUARIOS_SISTEMA[username]["rol"]
                st.session_state["nombre_usuario"] = USUARIOS_SISTEMA[username]["nombre"]
                st.success("Acceso correcto.")
                st.rerun()
            else:
                st.error("Usuario o contraseña incorrectos.")


def logout():
    st.session_state["authenticated"] = False
    st.session_state["username"] = ""
    st.session_state["rol"] = ""
    st.session_state["nombre_usuario"] = ""
    st.rerun()


def can_edit() -> bool:
    return st.session_state.get("rol") == "admin"


def can_delete() -> bool:
    return st.session_state.get("rol") == "admin"


def can_register() -> bool:
    return st.session_state.get("rol") in {"admin", "usuario"}


def can_view() -> bool:
    return st.session_state.get("rol") in {"admin", "usuario"}


class DisciplinaDB:
    def __init__(self, db_name: str = DB_NAME):
        self.db_name = db_name
        self.crear_bd()
        self.cargar_catalogo()
        self.migrar_bd()

    def connect(self):
        conn = sqlite3.connect(self.db_name)
        conn.row_factory = sqlite3.Row
        return conn

    @staticmethod
    def now_str() -> str:
        return datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    def crear_bd(self):
        with self.connect() as conn:
            cur = conn.cursor()

            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS estudiantes (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    nombre TEXT NOT NULL,
                    nivel TEXT NOT NULL,
                    seccion TEXT NOT NULL,
                    activo INTEGER NOT NULL DEFAULT 1,
                    fecha_creacion TEXT NOT NULL
                )
                """
            )

            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS faltas_catalogo (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    nombre_falta TEXT NOT NULL UNIQUE,
                    activa INTEGER NOT NULL DEFAULT 1
                )
                """
            )

            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS incidencias (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    estudiante_id INTEGER NOT NULL,
                    falta_id INTEGER NOT NULL,
                    falta_manual TEXT DEFAULT '',
                    fecha TEXT NOT NULL,
                    observacion TEXT,
                    responsable TEXT NOT NULL,
                    estado TEXT NOT NULL DEFAULT '',
                    procesada_para_amonestacion INTEGER NOT NULL DEFAULT 0,
                    numero_incidencia INTEGER DEFAULT 0,
                    accion_generada TEXT DEFAULT '',
                    FOREIGN KEY (estudiante_id) REFERENCES estudiantes(id),
                    FOREIGN KEY (falta_id) REFERENCES faltas_catalogo(id)
                )
                """
            )

            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS amonestaciones (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    estudiante_id INTEGER NOT NULL,
                    incidencia_id INTEGER,
                    fecha TEXT NOT NULL,
                    cantidad_advertencias INTEGER NOT NULL DEFAULT 0,
                    tipo_amonestacion TEXT DEFAULT '',
                    observacion TEXT,
                    responsable TEXT NOT NULL,
                    FOREIGN KEY (estudiante_id) REFERENCES estudiantes(id),
                    FOREIGN KEY (incidencia_id) REFERENCES incidencias(id)
                )
                """
            )

            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS alertas (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    estudiante_id INTEGER,
                    incidencia_id INTEGER,
                    fecha TEXT NOT NULL,
                    tipo_alerta TEXT NOT NULL,
                    mensaje TEXT NOT NULL,
                    atendida INTEGER NOT NULL DEFAULT 0,
                    FOREIGN KEY (estudiante_id) REFERENCES estudiantes(id),
                    FOREIGN KEY (incidencia_id) REFERENCES incidencias(id)
                )
                """
            )

            conn.commit()

    def migrar_bd(self):
        self._ensure_column("incidencias", "numero_incidencia", "INTEGER DEFAULT 0")
        self._ensure_column("incidencias", "accion_generada", "TEXT DEFAULT ''")
        self._ensure_column("incidencias", "falta_manual", "TEXT DEFAULT ''")
        self._ensure_column("amonestaciones", "incidencia_id", "INTEGER")
        self._ensure_column("amonestaciones", "tipo_amonestacion", "TEXT DEFAULT ''")
        self._ensure_column("alertas", "incidencia_id", "INTEGER")

    def _ensure_column(self, table_name: str, column_name: str, definition: str):
        with self.connect() as conn:
            cur = conn.cursor()
            cur.execute(f"PRAGMA table_info({table_name})")
            existing_cols = [row[1] for row in cur.fetchall()]
            if column_name not in existing_cols:
                cur.execute(f"ALTER TABLE {table_name} ADD COLUMN {column_name} {definition}")
                conn.commit()

    def cargar_catalogo(self):
        with self.connect() as conn:
            cur = conn.cursor()
            for falta in CATALOGO_FALTAS:
                cur.execute(
                    "INSERT OR IGNORE INTO faltas_catalogo (nombre_falta) VALUES (?)",
                    (falta,),
                )
            conn.commit()

    def add_student(self, nombre: str, nivel: str, seccion: str, fecha_creacion: str):
        with self.connect() as conn:
            cur = conn.cursor()
            cur.execute(
                """
                INSERT INTO estudiantes (nombre, nivel, seccion, fecha_creacion)
                VALUES (?, ?, ?, ?)
                """,
                (nombre.strip(), nivel.strip(), seccion.strip(), fecha_creacion),
            )
            conn.commit()

    def update_student(self, student_id: int, nombre: str, nivel: str, seccion: str, fecha_creacion: str):
        with self.connect() as conn:
            cur = conn.cursor()
            cur.execute(
                """
                UPDATE estudiantes
                SET nombre = ?, nivel = ?, seccion = ?, fecha_creacion = ?
                WHERE id = ?
                """,
                (nombre.strip(), nivel.strip(), seccion.strip(), fecha_creacion, student_id),
            )
            conn.commit()

    def delete_student(self, student_id: int, hard_delete: bool = False):
        with self.connect() as conn:
            cur = conn.cursor()

            if hard_delete:
                cur.execute("DELETE FROM alertas WHERE estudiante_id = ?", (student_id,))
                cur.execute("DELETE FROM amonestaciones WHERE estudiante_id = ?", (student_id,))
                cur.execute("DELETE FROM incidencias WHERE estudiante_id = ?", (student_id,))
                cur.execute("DELETE FROM estudiantes WHERE id = ?", (student_id,))
            else:
                cur.execute("UPDATE estudiantes SET activo = 0 WHERE id = ?", (student_id,))

            conn.commit()

    def get_student_by_id(self, student_id: int):
        with self.connect() as conn:
            cur = conn.cursor()
            cur.execute("SELECT * FROM estudiantes WHERE id = ?", (student_id,))
            return cur.fetchone()

    def get_students(
        self,
        nombre: str = "",
        nivel: str = "",
        seccion: str = "",
        solo_activos: bool = True,
    ):
        with self.connect() as conn:
            cur = conn.cursor()
            query = "SELECT * FROM estudiantes WHERE 1=1"
            params = []

            if solo_activos:
                query += " AND activo = 1"
            if nombre.strip():
                query += " AND nombre LIKE ?"
                params.append(f"%{nombre.strip()}%")
            if nivel.strip():
                query += " AND nivel = ?"
                params.append(nivel.strip())
            if seccion.strip():
                query += " AND seccion = ?"
                params.append(seccion.strip())

            query += " ORDER BY nombre ASC"
            cur.execute(query, params)
            return cur.fetchall()

    def get_levels(self):
        with self.connect() as conn:
            cur = conn.cursor()
            cur.execute("SELECT DISTINCT nivel FROM estudiantes WHERE activo = 1 ORDER BY nivel")
            return [r[0] for r in cur.fetchall() if r[0]]

    def get_sections(self):
        with self.connect() as conn:
            cur = conn.cursor()
            cur.execute("SELECT DISTINCT seccion FROM estudiantes WHERE activo = 1 ORDER BY seccion")
            return [r[0] for r in cur.fetchall() if r[0]]

    def get_faltas(self):
        with self.connect() as conn:
            cur = conn.cursor()
            cur.execute("SELECT * FROM faltas_catalogo WHERE activa = 1 ORDER BY nombre_falta ASC")
            return cur.fetchall()

    def get_falta_id_by_name(self, nombre_falta: str):
        with self.connect() as conn:
            cur = conn.cursor()
            cur.execute("SELECT id FROM faltas_catalogo WHERE nombre_falta = ?", (nombre_falta,))
            row = cur.fetchone()
            return row[0] if row else None

    def _clave_falta(self, nombre_falta: str, falta_manual: str = "") -> str:
        nombre_falta = (nombre_falta or "").strip()
        falta_manual = (falta_manual or "").strip()

        if nombre_falta == "OTRA / MANUAL" and falta_manual:
            return f"MANUAL::{falta_manual.upper()}"
        return f"CAT::{nombre_falta.upper()}"

    def _nombre_falta_mostrada(self, nombre_falta: str, falta_manual: str = "") -> str:
        nombre_falta = (nombre_falta or "").strip()
        falta_manual = (falta_manual or "").strip()

        if nombre_falta == "OTRA / MANUAL" and falta_manual:
            return falta_manual
        return nombre_falta

    def get_incidencia_by_id(self, incidencia_id: int):
        with self.connect() as conn:
            cur = conn.cursor()
            cur.execute(
                """
                SELECT
                    i.*,
                    e.nombre AS estudiante_nombre,
                    e.nivel,
                    e.seccion,
                    CASE
                        WHEN f.nombre_falta = 'OTRA / MANUAL' AND TRIM(COALESCE(i.falta_manual, '')) <> ''
                            THEN i.falta_manual
                        ELSE f.nombre_falta
                    END AS nombre_falta
                FROM incidencias i
                JOIN estudiantes e ON i.estudiante_id = e.id
                JOIN faltas_catalogo f ON i.falta_id = f.id
                WHERE i.id = ?
                """,
                (incidencia_id,),
            )
            return cur.fetchone()

    def registrar_incidencia(
        self,
        estudiante_id: int,
        falta_id: int,
        falta_manual: str,
        observacion: str,
        responsable: str,
        fecha: str,
    ):
        with self.connect() as conn:
            cur = conn.cursor()
            cur.execute(
                """
                INSERT INTO incidencias (
                    estudiante_id, falta_id, falta_manual, fecha, observacion, responsable
                )
                VALUES (?, ?, ?, ?, ?, ?)
                """,
                (
                    estudiante_id,
                    falta_id,
                    (falta_manual or "").strip(),
                    fecha,
                    observacion.strip(),
                    responsable.strip(),
                ),
            )
            conn.commit()

        self.recalcular_flujo_estudiante(estudiante_id)

    def update_incidencia(
        self,
        incidencia_id: int,
        falta_id: int,
        falta_manual: str,
        observacion: str,
        responsable: str,
        fecha: str,
    ):
        with self.connect() as conn:
            cur = conn.cursor()
            cur.execute("SELECT estudiante_id FROM incidencias WHERE id = ?", (incidencia_id,))
            row = cur.fetchone()
            if not row:
                return

            estudiante_id = row["estudiante_id"]

            cur.execute(
                """
                UPDATE incidencias
                SET falta_id = ?, falta_manual = ?, observacion = ?, responsable = ?, fecha = ?
                WHERE id = ?
                """,
                (
                    falta_id,
                    (falta_manual or "").strip(),
                    observacion.strip(),
                    responsable.strip(),
                    fecha,
                    incidencia_id,
                ),
            )
            conn.commit()

        self.recalcular_flujo_estudiante(estudiante_id)

    def _accion_por_numero(self, numero_incidencia: int):
        if numero_incidencia == 1:
            return "llamado_verbal_1", "Llamado verbal 1"
        if numero_incidencia == 2:
            return "amonestacion_1", "Amonestación 1"
        if numero_incidencia == 3:
            return "amonestacion_2", "Amonestación 2"
        return "amonestacion_3", "Amonestación 3"

    def _observacion_amonestacion(self, numero_incidencia: int) -> str:
        if numero_incidencia == 2:
            return "Amonestación 1. Debe firmarla el padre o acudiente."
        if numero_incidencia == 3:
            return "Amonestación 2."
        return "Amonestación 3. Corresponde llamar a los padres."

    def _mensaje_alerta(self, numero_incidencia: int) -> str:
        if numero_incidencia == 1:
            return "Primera incidencia: Llamado verbal 1."
        if numero_incidencia == 2:
            return "Segunda incidencia: Amonestación 1. Debe firmarla el padre o acudiente."
        if numero_incidencia == 3:
            return "Tercera incidencia: Amonestación 2."
        return "Cuarta incidencia o más: Amonestación 3. Corresponde llamar a los padres."

    def recalcular_flujo_estudiante(self, estudiante_id: int):
        with self.connect() as conn:
            cur = conn.cursor()

            cur.execute(
                """
                SELECT
                    i.id,
                    i.fecha,
                    i.responsable,
                    i.observacion,
                    i.falta_manual,
                    f.nombre_falta,
                    CASE
                        WHEN f.nombre_falta = 'OTRA / MANUAL' AND TRIM(COALESCE(i.falta_manual, '')) <> ''
                            THEN 'MANUAL::' || UPPER(TRIM(i.falta_manual))
                        ELSE 'CAT::' || UPPER(TRIM(f.nombre_falta))
                    END AS clave_falta,
                    CASE
                        WHEN f.nombre_falta = 'OTRA / MANUAL' AND TRIM(COALESCE(i.falta_manual, '')) <> ''
                            THEN i.falta_manual
                        ELSE f.nombre_falta
                    END AS nombre_falta_mostrada
                FROM incidencias i
                JOIN faltas_catalogo f ON i.falta_id = f.id
                WHERE i.estudiante_id = ?
                ORDER BY i.fecha ASC, i.id ASC
                """,
                (estudiante_id,),
            )
            incidencias = cur.fetchall()

            cur.execute("DELETE FROM amonestaciones WHERE estudiante_id = ?", (estudiante_id,))
            cur.execute("DELETE FROM alertas WHERE estudiante_id = ?", (estudiante_id,))

            contadores_por_falta = {}

            for inc in incidencias:
                clave_falta = inc["clave_falta"]
                contadores_por_falta[clave_falta] = contadores_por_falta.get(clave_falta, 0) + 1
                numero_incidencia = contadores_por_falta[clave_falta]

                estado, accion = self._accion_por_numero(numero_incidencia)

                cur.execute(
                    """
                    UPDATE incidencias
                    SET numero_incidencia = ?, accion_generada = ?, estado = ?, procesada_para_amonestacion = ?
                    WHERE id = ?
                    """,
                    (
                        numero_incidencia,
                        accion,
                        estado,
                        1 if numero_incidencia >= 2 else 0,
                        inc["id"],
                    ),
                )

                if numero_incidencia >= 2:
                    cur.execute(
                        """
                        INSERT INTO amonestaciones (
                            estudiante_id, incidencia_id, fecha, cantidad_advertencias,
                            tipo_amonestacion, observacion, responsable
                        )
                        VALUES (?, ?, ?, ?, ?, ?, ?)
                        """,
                        (
                            estudiante_id,
                            inc["id"],
                            inc["fecha"],
                            numero_incidencia,
                            accion,
                            f"{self._observacion_amonestacion(numero_incidencia)} Falta: {inc['nombre_falta_mostrada']}.",
                            inc["responsable"] or "Sistema",
                        ),
                    )

                cur.execute(
                    """
                    INSERT INTO alertas (estudiante_id, incidencia_id, fecha, tipo_alerta, mensaje, atendida)
                    VALUES (?, ?, ?, ?, ?, 0)
                    """,
                    (
                        estudiante_id,
                        inc["id"],
                        inc["fecha"],
                        estado,
                        f"{self._mensaje_alerta(numero_incidencia)} Falta: {inc['nombre_falta_mostrada']}.",
                    ),
                )

            conn.commit()

    def get_total_incidencias_por_falta_estudiante(self, estudiante_id: int, falta_id: int, falta_manual: str = "") -> int:
        with self.connect() as conn:
            cur = conn.cursor()
            cur.execute("SELECT nombre_falta FROM faltas_catalogo WHERE id = ?", (falta_id,))
            row = cur.fetchone()
            if not row:
                return 0

            clave_busqueda = self._clave_falta(row["nombre_falta"], falta_manual)

            cur.execute(
                """
                SELECT
                    COUNT(*) AS total
                FROM incidencias i
                JOIN faltas_catalogo f ON i.falta_id = f.id
                WHERE i.estudiante_id = ?
                  AND (
                    CASE
                        WHEN f.nombre_falta = 'OTRA / MANUAL' AND TRIM(COALESCE(i.falta_manual, '')) <> ''
                            THEN 'MANUAL::' || UPPER(TRIM(i.falta_manual))
                        ELSE 'CAT::' || UPPER(TRIM(f.nombre_falta))
                    END
                  ) = ?
                """,
                (estudiante_id, clave_busqueda),
            )
            return cur.fetchone()["total"]

    def mark_alert_done(self, alert_id: int):
        with self.connect() as conn:
            cur = conn.cursor()
            cur.execute("UPDATE alertas SET atendida = 1 WHERE id = ?", (alert_id,))
            conn.commit()

    def get_student_history(self, estudiante_id: int):
        with self.connect() as conn:
            cur = conn.cursor()
            cur.execute(
                """
                SELECT
                    i.id,
                    i.fecha,
                    CASE
                        WHEN f.nombre_falta = 'OTRA / MANUAL' AND TRIM(COALESCE(i.falta_manual, '')) <> ''
                            THEN i.falta_manual
                        ELSE f.nombre_falta
                    END AS nombre_falta,
                    i.observacion,
                    i.responsable,
                    i.estado,
                    i.numero_incidencia,
                    i.accion_generada
                FROM incidencias i
                JOIN faltas_catalogo f ON i.falta_id = f.id
                WHERE i.estudiante_id = ?
                ORDER BY i.fecha DESC, i.id DESC
                """,
                (estudiante_id,),
            )
            incidencias = cur.fetchall()

            cur.execute(
                """
                SELECT
                    id,
                    incidencia_id,
                    fecha,
                    cantidad_advertencias,
                    tipo_amonestacion,
                    observacion,
                    responsable
                FROM amonestaciones
                WHERE estudiante_id = ?
                ORDER BY fecha DESC, id DESC
                """,
                (estudiante_id,),
            )
            amonestaciones = cur.fetchall()

            return incidencias, amonestaciones

    def get_alerts(self, only_pending: bool = True):
        with self.connect() as conn:
            cur = conn.cursor()
            query = (
                "SELECT a.id, a.fecha, a.tipo_alerta, a.mensaje, a.atendida, "
                "a.incidencia_id, e.nombre "
                "FROM alertas a "
                "LEFT JOIN estudiantes e ON a.estudiante_id = e.id"
            )
            if only_pending:
                query += " WHERE a.atendida = 0"
            query += " ORDER BY a.fecha DESC, a.id DESC"
            cur.execute(query)
            return cur.fetchall()

    def get_stats_summary(self):
        with self.connect() as conn:
            cur = conn.cursor()
            cur.execute("SELECT COUNT(*) total FROM estudiantes WHERE activo = 1")
            students = cur.fetchone()["total"]

            cur.execute("SELECT COUNT(*) total FROM incidencias")
            incidencias = cur.fetchone()["total"]

            cur.execute("SELECT COUNT(*) total FROM amonestaciones")
            amonestaciones = cur.fetchone()["total"]

            cur.execute("SELECT COUNT(*) total FROM alertas WHERE atendida = 0")
            alertas = cur.fetchone()["total"]

            return students, incidencias, amonestaciones, alertas

    def get_top_faltas(self):
        with self.connect() as conn:
            cur = conn.cursor()
            cur.execute(
                """
                SELECT
                    CASE
                        WHEN f.nombre_falta = 'OTRA / MANUAL' AND TRIM(COALESCE(i.falta_manual, '')) <> ''
                            THEN i.falta_manual
                        ELSE f.nombre_falta
                    END AS nombre_falta,
                    COUNT(*) AS total
                FROM incidencias i
                JOIN faltas_catalogo f ON i.falta_id = f.id
                GROUP BY nombre_falta
                ORDER BY total DESC, nombre_falta ASC
                """
            )
            return cur.fetchall()

    def get_top_students(self):
        with self.connect() as conn:
            cur = conn.cursor()
            cur.execute(
                """
                SELECT e.id, e.nombre, e.nivel, e.seccion, COUNT(*) AS total
                FROM incidencias i
                JOIN estudiantes e ON i.estudiante_id = e.id
                GROUP BY e.id, e.nombre, e.nivel, e.seccion
                ORDER BY total DESC, e.nombre ASC
                """
            )
            return cur.fetchall()

    def get_stats_by_level(self):
        with self.connect() as conn:
            cur = conn.cursor()
            cur.execute(
                """
                SELECT e.nivel, COUNT(*) AS total
                FROM incidencias i
                JOIN estudiantes e ON i.estudiante_id = e.id
                GROUP BY e.nivel
                ORDER BY total DESC, e.nivel ASC
                """
            )
            return cur.fetchall()

    def get_stats_by_month(self):
        with self.connect() as conn:
            cur = conn.cursor()
            cur.execute(
                """
                SELECT strftime('%Y-%m', fecha) AS periodo, COUNT(*) AS total
                FROM incidencias
                GROUP BY periodo
                ORDER BY periodo DESC
                """
            )
            return cur.fetchall()

    def get_incidencias_detalle(self, student_name: str = "", nivel: str = "", falta: str = ""):
        with self.connect() as conn:
            cur = conn.cursor()
            query = (
                "SELECT i.id, i.fecha, e.nombre, e.nivel, e.seccion, "
                "CASE "
                "   WHEN f.nombre_falta = 'OTRA / MANUAL' AND TRIM(COALESCE(i.falta_manual, '')) <> '' THEN i.falta_manual "
                "   ELSE f.nombre_falta "
                "END AS nombre_falta, "
                "i.observacion, i.responsable, i.estado, "
                "i.numero_incidencia, i.accion_generada "
                "FROM incidencias i "
                "JOIN estudiantes e ON i.estudiante_id = e.id "
                "JOIN faltas_catalogo f ON i.falta_id = f.id WHERE 1=1"
            )
            params = []

            if student_name.strip():
                query += " AND e.nombre LIKE ?"
                params.append(f"%{student_name.strip()}%")
            if nivel.strip():
                query += " AND e.nivel = ?"
                params.append(nivel.strip())
            if falta.strip():
                query += " AND (f.nombre_falta = ? OR i.falta_manual LIKE ?)"
                params.append(falta.strip())
                params.append(f"%{falta.strip()}%")

            query += " ORDER BY i.fecha DESC, i.id DESC"
            cur.execute(query, params)
            return cur.fetchall()

    def get_amonestaciones_detalle(self):
        with self.connect() as conn:
            cur = conn.cursor()
            cur.execute(
                """
                SELECT
                    a.id,
                    a.fecha,
                    e.nombre,
                    e.nivel,
                    e.seccion,
                    a.incidencia_id,
                    a.cantidad_advertencias,
                    a.tipo_amonestacion,
                    a.observacion,
                    a.responsable
                FROM amonestaciones a
                JOIN estudiantes e ON a.estudiante_id = e.id
                ORDER BY a.fecha DESC, a.id DESC
                """
            )
            return cur.fetchall()

    def export_excel(self, filepath: str):
        if Workbook is None:
            raise RuntimeError("openpyxl no está instalado. Instale con: pip install openpyxl")

        wb = Workbook()
        ws_resumen = wb.active
        ws_resumen.title = "Resumen"
        ws_incidencias = wb.create_sheet("Incidencias")
        ws_amon = wb.create_sheet("Amonestaciones")
        ws_alertas = wb.create_sheet("Alertas")
        ws_faltas = wb.create_sheet("Top_Faltas")
        ws_students = wb.create_sheet("Top_Estudiantes")
        ws_nivel = wb.create_sheet("Por_Nivel")
        ws_mes = wb.create_sheet("Por_Mes")

        self._fill_header(ws_resumen, ["Indicador", "Valor"])
        students, incidencias, amon, alertas = self.get_stats_summary()
        ws_resumen.append(["Estudiantes activos", students])
        ws_resumen.append(["Incidencias registradas", incidencias])
        ws_resumen.append(["Amonestaciones generadas", amon])
        ws_resumen.append(["Alertas pendientes", alertas])
        ws_resumen.append(["Fecha de exportación", self.now_str()])

        self._fill_header(
            ws_incidencias,
            [
                "ID",
                "Fecha",
                "Alumno",
                "Nivel",
                "Sección",
                "Falta",
                "Observación",
                "Responsable",
                "Estado",
                "N° Incidencia",
                "Acción generada",
            ],
        )
        for row in self.get_incidencias_detalle():
            ws_incidencias.append(
                [
                    row["id"],
                    row["fecha"],
                    row["nombre"],
                    row["nivel"],
                    row["seccion"],
                    row["nombre_falta"],
                    row["observacion"],
                    row["responsable"],
                    row["estado"],
                    row["numero_incidencia"],
                    row["accion_generada"],
                ]
            )

        self._fill_header(
            ws_amon,
            [
                "ID",
                "Fecha",
                "Alumno",
                "Nivel",
                "Sección",
                "ID Incidencia",
                "Cantidad",
                "Tipo amonestación",
                "Observación",
                "Responsable",
            ],
        )
        for row in self.get_amonestaciones_detalle():
            ws_amon.append(
                [
                    row["id"],
                    row["fecha"],
                    row["nombre"],
                    row["nivel"],
                    row["seccion"],
                    row["incidencia_id"],
                    row["cantidad_advertencias"],
                    row["tipo_amonestacion"],
                    row["observacion"],
                    row["responsable"],
                ]
            )

        self._fill_header(
            ws_alertas,
            ["ID", "Fecha", "Tipo", "Alumno", "ID Incidencia", "Mensaje", "Atendida"],
        )
        for row in self.get_alerts(False):
            ws_alertas.append(
                [
                    row["id"],
                    row["fecha"],
                    row["tipo_alerta"],
                    row["nombre"] or "General",
                    row["incidencia_id"],
                    row["mensaje"],
                    "Sí" if row["atendida"] else "No",
                ]
            )

        self._fill_header(ws_faltas, ["Falta", "Total"])
        for row in self.get_top_faltas():
            ws_faltas.append([row["nombre_falta"], row["total"]])

        self._fill_header(ws_students, ["Alumno", "Nivel", "Sección", "Total incidencias"])
        for row in self.get_top_students():
            ws_students.append([row["nombre"], row["nivel"], row["seccion"], row["total"]])

        self._fill_header(ws_nivel, ["Nivel", "Total"])
        for row in self.get_stats_by_level():
            ws_nivel.append([row["nivel"], row["total"]])

        self._fill_header(ws_mes, ["Mes", "Total"])
        for row in self.get_stats_by_month():
            ws_mes.append([row["periodo"], row["total"]])

        for ws in wb.worksheets:
            self._style_sheet(ws)

        wb.save(filepath)

    @staticmethod
    def _fill_header(ws, headers):
        ws.append(headers)
        fill = PatternFill(fill_type="solid", fgColor="1F4E78")
        font = Font(color="FFFFFF", bold=True)
        thin = Side(border_style="thin", color="D9D9D9")
        for cell in ws[1]:
            cell.fill = fill
            cell.font = font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)

    @staticmethod
    def _style_sheet(ws):
        thin = Side(border_style="thin", color="E0E0E0")
        for row in ws.iter_rows():
            for cell in row:
                cell.alignment = Alignment(vertical="center")
                cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)

        for col in ws.columns:
            max_len = 0
            letter = get_column_letter(col[0].column)
            for cell in col:
                value = "" if cell.value is None else str(cell.value)
                max_len = max(max_len, len(value))
            ws.column_dimensions[letter].width = min(max_len + 3, 45)

        ws.freeze_panes = "A2"


def get_db():
    return DisciplinaDB()


def rows_to_df(rows):
    if not rows:
        return pd.DataFrame()
    return pd.DataFrame([dict(r) for r in rows])


def main():
    st.set_page_config(page_title="Disciplina Escolar", page_icon="📘", layout="wide")
    inject_custom_css()
    init_auth_state()

    if not st.session_state["authenticated"]:
        render_header()
        login_screen()
        return

    db = get_db()

    if "new_student_date" not in st.session_state:
        st.session_state["new_student_date"] = datetime.now().date()
    if "new_student_time" not in st.session_state:
        st.session_state["new_student_time"] = datetime.now().time().replace(second=0, microsecond=0)
    if "new_inc_date" not in st.session_state:
        st.session_state["new_inc_date"] = datetime.now().date()
    if "new_inc_time" not in st.session_state:
        st.session_state["new_inc_time"] = datetime.now().time().replace(second=0, microsecond=0)

    render_header()

    with st.sidebar:
        st.markdown('<div class="sidebar-title">⚙️ Panel rápido</div>', unsafe_allow_html=True)

        st.markdown(
            f"""
            <div class="sidebar-card">
                <div><b>👤 Usuario:</b> {st.session_state['nombre_usuario']}</div>
                <div><b>🔑 Rol:</b> {st.session_state['rol'].upper()}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        c1, c2 = st.columns(2)
        with c1:
            if st.button("🔄 Actualizar", use_container_width=True):
                st.rerun()
        with c2:
            if st.button("🚪 Salir", use_container_width=True):
                logout()

        students, incidencias, amonestaciones, alertas = db.get_stats_summary()

        st.markdown('<div class="sidebar-card">', unsafe_allow_html=True)
        st.markdown("**📊 Resumen general**")
        r1, r2 = st.columns(2)
        r1.metric("Activos", students)
        r2.metric("Incidencias", incidencias)
        r3, r4 = st.columns(2)
        r3.metric("Amonest.", amonestaciones)
        r4.metric("Alertas", alertas)
        st.markdown('</div>', unsafe_allow_html=True)

        st.markdown(
            """
            <div class="sidebar-card">
                <div class="sidebar-title">📘 Flujo disciplinario</div>
                <div style="font-size:14px; line-height:1.75;">
                    Cada falta se maneja por separado.<br><br>
                    1️⃣ Llamado verbal 1<br>
                    2️⃣ Amonestación 1<br>
                    3️⃣ Amonestación 2<br>
                    4️⃣ Amonestación 3<br>
                    <span style="color:#fca5a5;"><b>→ Corresponde llamar a los padres</b></span>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs(
        ["Dashboard", "Estudiantes", "Registrar falta", "Historial", "Alertas", "Reportes"]
    )

    with tab1:
        st.markdown('<div class="section-title">Resumen principal</div>', unsafe_allow_html=True)
        students, incidencias, amonestaciones, alertas = db.get_stats_summary()
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Estudiantes activos", students)
        c2.metric("Incidencias", incidencias)
        c3.metric("Amonestaciones", amonestaciones)
        c4.metric("Alertas pendientes", alertas)

        a, b = st.columns(2)
        with a:
            st.markdown('<div class="soft-card">', unsafe_allow_html=True)
            st.markdown('<div class="section-title">Faltas más recurrentes</div>', unsafe_allow_html=True)
            df_faltas = rows_to_df(db.get_top_faltas())
            if not df_faltas.empty:
                st.dataframe(
                    df_faltas.rename(columns={"nombre_falta": "Falta", "total": "Total"}),
                    use_container_width=True,
                )
            else:
                st.info("Sin datos aún.")
            st.markdown('</div>', unsafe_allow_html=True)

        with b:
            st.markdown('<div class="soft-card">', unsafe_allow_html=True)
            st.markdown('<div class="section-title">Estudiantes con más incidencias</div>', unsafe_allow_html=True)
            df_students = rows_to_df(db.get_top_students())
            if not df_students.empty:
                st.dataframe(
                    df_students[["nombre", "nivel", "seccion", "total"]].rename(
                        columns={
                            "nombre": "Alumno",
                            "nivel": "Nivel",
                            "seccion": "Sección",
                            "total": "Total",
                        }
                    ),
                    use_container_width=True,
                )
            else:
                st.info("Sin datos aún.")
            st.markdown('</div>', unsafe_allow_html=True)

        st.markdown("---")
        st.markdown('<div class="section-title">🚨 Alertas urgentes</div>', unsafe_allow_html=True)

        df_alertas_dashboard = rows_to_df(db.get_alerts(False))

        if not df_alertas_dashboard.empty:
            urgentes = df_alertas_dashboard[
                df_alertas_dashboard.apply(
                    lambda row: (
                        "cuarta incidencia" in str(row["mensaje"]).lower()
                        or "llamar a los padres" in str(row["mensaje"]).lower()
                        or "amonestacion_3" in str(row["tipo_alerta"]).lower()
                    ),
                    axis=1
                )
            ]

            if not urgentes.empty:
                for _, r in urgentes.iterrows():
                    st.error(f"👤 {r['nombre']} → {r['mensaje']}")
            else:
                st.success("No hay alertas urgentes activas.")
        else:
            st.info("No hay alertas registradas.")

    with tab2:
        if not can_view():
            st.warning("No tienes permisos para ver esta sección.")
            st.stop()

        if can_edit():
            st.markdown('<div class="section-title">Registrar estudiante</div>', unsafe_allow_html=True)
            with st.form("form_nuevo_estudiante", clear_on_submit=True):
                c1, c2, c3 = st.columns([2, 1, 1])
                nombre = c1.text_input("Nombre completo", key="new_student_name")
                nivel = c2.text_input("Nivel", key="new_student_level")
                seccion = c3.text_input("Sección", key="new_student_section")

                c4, c5 = st.columns(2)
                fecha_est = c4.date_input("Fecha de registro", key="new_student_date")
                hora_est = c5.time_input("Hora de registro", key="new_student_time")

                guardar_estudiante = st.form_submit_button("Guardar estudiante")

                if guardar_estudiante:
                    if not nombre.strip() or not nivel.strip() or not seccion.strip():
                        st.warning("Complete nombre, nivel y sección.")
                    else:
                        fecha_creacion = combine_date_time(fecha_est, hora_est)
                        db.add_student(nombre, nivel, seccion, fecha_creacion)
                        st.success("Estudiante registrado correctamente.")
                        st.rerun()
        else:
            st.info("Con tu rol solo puedes consultar estudiantes.")

        if can_edit():
            st.markdown("---")
            st.markdown('<div class="section-title">Editar estudiante</div>', unsafe_allow_html=True)

            estudiantes_activos = db.get_students()
            if estudiantes_activos:
                student_options = {
                    f"{r['id']} - {r['nombre']} | {r['nivel']} | {r['seccion']}": r["id"]
                    for r in estudiantes_activos
                }
                selected_student_label = st.selectbox(
                    "Seleccione el estudiante a editar",
                    list(student_options.keys()),
                    key="edit_student_select"
                )
                selected_student_id = student_options[selected_student_label]
                student = db.get_student_by_id(selected_student_id)

                student_dt = parse_datetime(student["fecha_creacion"])
                with st.form("form_editar_estudiante"):
                    e1, e2, e3 = st.columns([2, 1, 1])
                    edit_nombre = e1.text_input("Nombre", value=student["nombre"], key=f"edit_nombre_{selected_student_id}")
                    edit_nivel = e2.text_input("Nivel", value=student["nivel"], key=f"edit_nivel_{selected_student_id}")
                    edit_seccion = e3.text_input("Sección", value=student["seccion"], key=f"edit_seccion_{selected_student_id}")

                    e4, e5 = st.columns(2)
                    edit_fecha = e4.date_input(
                        "Fecha de registro",
                        value=student_dt.date(),
                        key=f"edit_fecha_{selected_student_id}",
                    )
                    edit_hora = e5.time_input(
                        "Hora de registro",
                        value=student_dt.time().replace(microsecond=0),
                        key=f"edit_hora_{selected_student_id}",
                    )

                    actualizar_est = st.form_submit_button("Actualizar estudiante")
                    if actualizar_est:
                        nueva_fecha = combine_date_time(edit_fecha, edit_hora)
                        db.update_student(selected_student_id, edit_nombre, edit_nivel, edit_seccion, nueva_fecha)
                        st.success("Estudiante actualizado correctamente.")
                        st.rerun()
            else:
                st.info("No hay estudiantes activos para editar.")

            st.markdown("---")
            st.markdown('<div class="section-title">Gestionar estudiante</div>', unsafe_allow_html=True)

            estudiantes_para_gestion = db.get_students(solo_activos=False)
            if estudiantes_para_gestion:
                gestion_options = {
                    f"{r['id']} - {r['nombre']} | {r['nivel']} | {r['seccion']} | Activo: {'Sí' if r['activo'] == 1 else 'No'}": r["id"]
                    for r in estudiantes_para_gestion
                }

                selected_manage_label = st.selectbox(
                    "Seleccione el estudiante",
                    list(gestion_options.keys()),
                    key="manage_student_select",
                )
                selected_manage_id = gestion_options[selected_manage_label]
                selected_manage_student = db.get_student_by_id(selected_manage_id)

                modo_borrado = st.radio(
                    "Tipo de acción",
                    ["Desactivar estudiante", "Eliminar completamente"],
                    key="modo_borrado_estudiante"
                )

                if modo_borrado == "Desactivar estudiante":
                    st.warning(
                        "Esto solo desactiva al estudiante. Su historial seguirá apareciendo en reportes, alertas e incidencias."
                    )
                else:
                    st.error(
                        "Esto eliminará completamente al estudiante y también sus incidencias, amonestaciones y alertas. Esta acción no se puede deshacer."
                    )

                confirm_delete = st.checkbox(
                    "Confirmo que deseo ejecutar esta acción",
                    key="confirm_delete_student",
                )

                if st.button("Ejecutar acción", key="btn_manage_student"):
                    if not confirm_delete:
                        st.warning("Debe confirmar primero.")
                    else:
                        if modo_borrado == "Desactivar estudiante":
                            if selected_manage_student["activo"] == 0:
                                st.info("Este estudiante ya está desactivado.")
                            else:
                                db.delete_student(selected_manage_id, hard_delete=False)
                                st.success("Estudiante desactivado correctamente.")
                                st.rerun()
                        else:
                            db.delete_student(selected_manage_id, hard_delete=True)
                            st.success("Estudiante y todos sus registros fueron eliminados completamente.")
                            st.rerun()
            else:
                st.info("No hay estudiantes registrados para gestionar.")

        st.markdown("---")
        st.markdown('<div class="section-title">Listado de estudiantes</div>', unsafe_allow_html=True)
        f1, f2, f3 = st.columns(3)
        filtro_nombre = f1.text_input("Filtrar por nombre", key="filtro_est_nombre")
        filtro_nivel = f2.selectbox("Filtrar por nivel", [""] + db.get_levels(), key="filtro_est_nivel")
        filtro_seccion = f3.selectbox("Filtrar por sección", [""] + db.get_sections(), key="filtro_est_seccion")

        mostrar_inactivos = st.checkbox("Mostrar también estudiantes inactivos", key="show_inactive_students")

        df_estudiantes = rows_to_df(
            db.get_students(
                filtro_nombre,
                filtro_nivel,
                filtro_seccion,
                solo_activos=not mostrar_inactivos,
            )
        )
        if not df_estudiantes.empty:
            df_estudiantes["activo_txt"] = df_estudiantes["activo"].apply(lambda x: "Sí" if x == 1 else "No")
            st.dataframe(
                df_estudiantes[["id", "nombre", "nivel", "seccion", "fecha_creacion", "activo_txt"]].rename(
                    columns={
                        "id": "ID",
                        "nombre": "Nombre",
                        "nivel": "Nivel",
                        "seccion": "Sección",
                        "fecha_creacion": "Fecha registro",
                        "activo_txt": "Activo",
                    }
                ),
                use_container_width=True,
            )
        else:
            st.info("No hay estudiantes con esos filtros.")

    with tab3:            
        st.markdown('<div class="section-title">Registrar falta disciplinaria</div>', unsafe_allow_html=True)
        students_rows = db.get_students()

        if not students_rows:
            st.info("Primero registra al menos un estudiante.")
        else:
            student_map = {
                f"{r['nombre']} | {r['nivel']} | {r['seccion']}": r["id"]
                for r in students_rows
            }
            faltas = [r["nombre_falta"] for r in db.get_faltas()]

            selected_student = st.selectbox(
                "Seleccione el estudiante",
                list(student_map.keys()),
                key="registro_student_select"
            )

            selected_falta = st.selectbox(
                "Seleccione la falta",
                faltas,
                key="registro_falta_select"
            )

            falta_manual = ""
            if selected_falta == "OTRA / MANUAL":
                falta_manual = st.text_input(
                    "Escriba la falta manual",
                    key="registro_falta_manual",
                    placeholder="Ejemplo: Cabello no reglamentario"
                ).strip()

            responsable = st.text_input(
                "Responsable que registra",
                key="new_inc_responsable"
            )

            observacion = st.text_area(
                "Observación",
                height=120,
                key="new_inc_observacion"
            )

            i1, i2 = st.columns(2)
            fecha_inc = i1.date_input("Fecha de la incidencia", key="new_inc_date")
            hora_inc = i2.time_input("Hora de la incidencia", key="new_inc_time")

            guardar_falta = st.button("Guardar falta", key="btn_guardar_falta")

            if guardar_falta:
                if not responsable.strip():
                    st.warning("Ingrese el responsable.")
                elif selected_falta == "OTRA / MANUAL" and not falta_manual:
                    st.warning("Debe escribir la falta manual.")
                else:
                    estudiante_id = student_map[selected_student]
                    falta_id = db.get_falta_id_by_name(selected_falta)
                    fecha_guardar = combine_date_time(fecha_inc, hora_inc)

                    db.registrar_incidencia(
                        estudiante_id=estudiante_id,
                        falta_id=falta_id,
                        falta_manual=falta_manual,
                        observacion=observacion,
                        responsable=responsable,
                        fecha=fecha_guardar,
                    )

                    repeticion = db.get_total_incidencias_por_falta_estudiante(
                        estudiante_id,
                        falta_id,
                        falta_manual,
                    )
                    _, accion = db._accion_por_numero(repeticion)
                    nombre_falta_mostrada = db._nombre_falta_mostrada(selected_falta, falta_manual)

                    st.success(f"Falta registrada correctamente. {nombre_falta_mostrada}: {accion}")
                    st.rerun()

    with tab4:
        st.markdown('<div class="section-title">Historial por estudiante</div>', unsafe_allow_html=True)
        students_rows = db.get_students()

        if not students_rows:
            st.info("No hay estudiantes registrados.")
        else:
            student_map = {
                f"{r['nombre']} | {r['nivel']} | {r['seccion']}": r["id"]
                for r in students_rows
            }

            selected_student_hist = st.selectbox(
                "Seleccione el estudiante",
                list(student_map.keys()),
                key="hist_student",
            )
            estudiante_id = student_map[selected_student_hist]

            incidencias_rows, amon_rows = db.get_student_history(estudiante_id)

            st.markdown("**Incidencias**")
            df_inc = rows_to_df(incidencias_rows)
            if not df_inc.empty:
                st.dataframe(
                    df_inc[
                        [
                            "id",
                            "fecha",
                            "numero_incidencia",
                            "nombre_falta",
                            "responsable",
                            "estado",
                            "accion_generada",
                            "observacion",
                        ]
                    ].rename(
                        columns={
                            "id": "ID",
                            "fecha": "Fecha",
                            "numero_incidencia": "N° Falta",
                            "nombre_falta": "Falta",
                            "responsable": "Responsable",
                            "estado": "Estado",
                            "accion_generada": "Acción generada",
                            "observacion": "Observación",
                        }
                    ),
                    use_container_width=True,
                )

                if can_edit():
                    st.markdown("### Editar incidencia")
                    inc_options = {
                        f"ID {r['id']} | #{r['numero_incidencia']} | {r['nombre_falta']} | {r['fecha']}": r["id"]
                        for r in incidencias_rows
                    }
                    selected_inc_label = st.selectbox("Seleccione la incidencia a editar", list(inc_options.keys()))
                    incidencia_id = inc_options[selected_inc_label]
                    inc = db.get_incidencia_by_id(incidencia_id)
                    inc_dt = parse_datetime(inc["fecha"])
                    faltas_lista = [r["nombre_falta"] for r in db.get_faltas()]
                    falta_inicial = "OTRA / MANUAL" if inc["nombre_falta"] not in faltas_lista else inc["nombre_falta"]

                    with st.form("form_editar_incidencia"):
                        edit_falta = st.selectbox(
                            "Falta",
                            faltas_lista,
                            index=faltas_lista.index(falta_inicial),
                            key=f"edit_falta_{incidencia_id}",
                        )

                        edit_falta_manual = ""
                        if edit_falta == "OTRA / MANUAL":
                            valor_manual = inc["falta_manual"] if inc["falta_manual"] else ""
                            if not valor_manual and inc["nombre_falta"] not in faltas_lista:
                                valor_manual = inc["nombre_falta"]
                            edit_falta_manual = st.text_input(
                                "Escriba la falta manual",
                                value=valor_manual,
                                key=f"edit_falta_manual_{incidencia_id}",
                            )

                        edit_responsable = st.text_input(
                            "Responsable",
                            value=inc["responsable"],
                            key=f"edit_resp_{incidencia_id}",
                        )
                        edit_obs = st.text_area(
                            "Observación",
                            value=inc["observacion"] or "",
                            key=f"edit_obs_{incidencia_id}",
                        )

                        h1, h2 = st.columns(2)
                        edit_fecha_inc = h1.date_input(
                            "Fecha de la incidencia",
                            value=inc_dt.date(),
                            key=f"edit_fecha_inc_{incidencia_id}",
                        )
                        edit_hora_inc = h2.time_input(
                            "Hora de la incidencia",
                            value=inc_dt.time().replace(microsecond=0),
                            key=f"edit_hora_inc_{incidencia_id}",
                        )

                        actualizar_inc = st.form_submit_button("Actualizar incidencia")
                        if actualizar_inc:
                            if edit_falta == "OTRA / MANUAL" and not edit_falta_manual.strip():
                                st.warning("Debe escribir la falta manual.")
                            else:
                                nueva_fecha_inc = combine_date_time(edit_fecha_inc, edit_hora_inc)
                                db.update_incidencia(
                                    incidencia_id=incidencia_id,
                                    falta_id=db.get_falta_id_by_name(edit_falta),
                                    falta_manual=edit_falta_manual,
                                    observacion=edit_obs,
                                    responsable=edit_responsable,
                                    fecha=nueva_fecha_inc,
                                )
                                st.success("Incidencia actualizada correctamente.")
                                st.rerun()
                else:
                    st.info("Con tu rol puedes ver el historial, pero no editar incidencias.")
            else:
                st.info("Este estudiante no tiene incidencias.")

            st.markdown("**Amonestaciones generadas**")
            df_amon = rows_to_df(amon_rows)
            if not df_amon.empty:
                st.dataframe(
                    df_amon[
                        [
                            "id",
                            "fecha",
                            "incidencia_id",
                            "cantidad_advertencias",
                            "tipo_amonestacion",
                            "responsable",
                            "observacion",
                        ]
                    ].rename(
                        columns={
                            "id": "ID",
                            "fecha": "Fecha",
                            "incidencia_id": "ID Incidencia",
                            "cantidad_advertencias": "Cantidad",
                            "tipo_amonestacion": "Tipo",
                            "responsable": "Responsable",
                            "observacion": "Observación",
                        }
                    ),
                    use_container_width=True,
                )
            else:
                st.info("Este estudiante no tiene amonestaciones.")

    with tab5:
        st.markdown('<div class="section-title">Alertas</div>', unsafe_allow_html=True)
        df_alerts = rows_to_df(db.get_alerts(False))
        if not df_alerts.empty:
            df_alerts["atendida_txt"] = df_alerts["atendida"].apply(lambda x: "Sí" if x else "No")

            def color_alerta(row):
                msg = str(row["Mensaje"]).lower()
                tipo = str(row["Tipo"]).lower()

                if (
                    "cuarta incidencia" in msg
                    or "llamar a los padres" in msg
                    or "amonestacion_3" in tipo
                ):
                    return ['background-color: #ff4d4f; color: white; font-weight: bold;'] * len(row)

                elif "amonestacion_2" in tipo:
                    return ['background-color: #fff3cd; color: #856404; font-weight: bold;'] * len(row)

                elif "amonestacion_1" in tipo:
                    return ['background-color: #d1ecf1; color: #0c5460;'] * len(row)

                return [''] * len(row)

            df_alertas_mostrar = df_alerts[
                ["id", "fecha", "tipo_alerta", "nombre", "incidencia_id", "mensaje", "atendida_txt"]
            ].rename(
                columns={
                    "id": "ID",
                    "fecha": "Fecha",
                    "tipo_alerta": "Tipo",
                    "nombre": "Alumno",
                    "incidencia_id": "ID Incidencia",
                    "mensaje": "Mensaje",
                    "atendida_txt": "Atendida",
                }
            )

            st.dataframe(
                df_alertas_mostrar.style.apply(color_alerta, axis=1),
                use_container_width=True,
            )

            if can_edit():
                pendientes = df_alerts[df_alerts["atendida"] == 0]
                if not pendientes.empty:
                    opciones = pendientes["id"].tolist()
                    selected_alert = st.selectbox("Marcar alerta como atendida", opciones)
                    if st.button("Marcar como atendida"):
                        db.mark_alert_done(int(selected_alert))
                        st.success("Alerta actualizada.")
                        st.rerun()
            else:
                st.info("Con tu rol solo puedes ver las alertas.")
        else:
            st.info("No hay alertas registradas.")

    with tab6:
        st.markdown('<div class="section-title">Reportes y filtros</div>', unsafe_allow_html=True)
        c1, c2, c3 = st.columns(3)
        filtro_alumno = c1.text_input("Filtrar por alumno", key="rep_alumno")
        filtro_nivel = c2.selectbox("Filtrar por nivel", [""] + db.get_levels(), key="rep_nivel")
        filtro_falta = c3.selectbox(
            "Filtrar por falta",
            [""] + [r["nombre_falta"] for r in db.get_faltas()],
            key="rep_falta",
        )

        df_rep = rows_to_df(db.get_incidencias_detalle(filtro_alumno, filtro_nivel, filtro_falta))
        if not df_rep.empty:
            st.dataframe(
                df_rep[
                    [
                        "id",
                        "fecha",
                        "nombre",
                        "nivel",
                        "seccion",
                        "nombre_falta",
                        "responsable",
                        "estado",
                        "numero_incidencia",
                        "accion_generada",
                        "observacion",
                    ]
                ].rename(
                    columns={
                        "id": "ID",
                        "fecha": "Fecha",
                        "nombre": "Alumno",
                        "nivel": "Nivel",
                        "seccion": "Sección",
                        "nombre_falta": "Falta",
                        "responsable": "Responsable",
                        "estado": "Estado",
                        "numero_incidencia": "N° Falta",
                        "accion_generada": "Acción generada",
                        "observacion": "Observación",
                    }
                ),
                use_container_width=True,
            )
        else:
            st.info("No hay incidencias con esos filtros.")

        st.markdown("---")
        st.markdown('<div class="section-title">Exportar a Excel</div>', unsafe_allow_html=True)
        export_name = EXPORT_DIR / f"reporte_disciplina_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

        if st.button("Generar archivo Excel"):
            try:
                db.export_excel(str(export_name))
                with open(export_name, "rb") as f:
                    st.download_button(
                        label="Descargar reporte Excel",
                        data=f.read(),
                        file_name=export_name.name,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )
                st.success(f"Reporte generado: {export_name}")
            except Exception as exc:
                st.error(str(exc))


if __name__ == "__main__":
    main()
