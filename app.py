"""SmartInsight · Portal de gestión de personas del Hospital Dr. Eduardo Pereira Ramírez.

Inicio local: python -m streamlit run app.py
Tras validar el usuario o RUT y la contraseña, el portal muestra el código de demostración.
"""

import calendar
import hashlib
import hmac
import io
import os
import secrets
import smtplib
import sqlite3
import ssl
import sys
import time
import tempfile
import unicodedata
import uuid
from collections import Counter
from contextlib import closing, contextmanager
from datetime import date, datetime, timedelta, timezone
from email.message import EmailMessage
from functools import lru_cache
from html import escape
from pathlib import Path
from urllib.parse import urlencode
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile, ZipFile
from zoneinfo import ZoneInfo

import holidays
import pandas as pd
import streamlit as st
from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel
from openpyxl.utils.exceptions import InvalidFileException

ZONA = ZoneInfo("America/Santiago")
DB = Path(os.getenv("SMARTINSIGHT_DB", str(Path(__file__).with_name("smartinsight_hep.db")))).resolve()
COPIAS = Path(os.getenv("SMARTINSIGHT_BACKUP_DIR", str(DB.parent / "respaldos"))).resolve()
MESES = (
    "enero",
    "febrero",
    "marzo",
    "abril",
    "mayo",
    "junio",
    "julio",
    "agosto",
    "septiembre",
    "octubre",
    "noviembre",
    "diciembre",
)
SEMANA = ("Lun", "Mar", "Mié", "Jue", "Vie", "Sáb", "Dom")
ROLES = {"funcionario": "Funcionario clínico", "jefe": "Jefatura de servicio", "rrhh": "Gestión de Personas"}
UNIDADES_JEFE = ("Pabellón Central", "UPC Adulto", "Pabellón y UPC")
LIC, VAC, ADM, APL = "Licencia médica", "Vacaciones", "Permiso administrativo", "Aplazamiento de vacaciones"
SG = "Permiso sin goce de remuneraciones"
SG_OK = "Permiso sin goce aprobado"
LIC_NO = "Licencia rechazada"
CONSTANCIA = "Registrar aprobación de jefatura"
FRACCION_MAX, BLOQUE_MIN = 5, 10
CORTOS = {SG: "Sin goce", LIC: "Licencia", VAC: "Vacaciones", ADM: "Permiso", APL: "Aplazamiento"}

PEND, JEFE, OK, NO, CAMBIO = (
    "Validación de RR. HH.",
    "Pendiente de jefatura",
    "Aprobada",
    "Rechazada",
    "Aplazada",
)
LIC_OK = "Licencia aprobada"
VAC_OK = "Vacaciones aprobadas"
ADM_OK = "Permiso aprobado"
APL_OK = "Aplazamiento aprobado"
ESTADOS_APROBADOS = (OK, LIC_OK, VAC_OK, ADM_OK, APL_OK, SG_OK)
APROBACION = {VAC: VAC_OK, ADM: ADM_OK, APL: APL_OK, SG: SG_OK}

REC, REV, DEV, ENV, HIST = (
    "Recibida en RR. HH.",
    "En revisión",
    "Antecedentes solicitados",
    "Derivación registrada",
    "Registro histórico",
)
FECHAS = "Fechas por reprogramar"
PAPEL, LME = "Papel o copia impresa", "Electrónica con empleador adscrito"
COMPLETA, AM, PM = "Completa", "Mañana", "Tarde"
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
SU = "https://www.suseso.gob.cl/622/alt-propertyvalue-774938.pdf"
ESTATUTO = "https://www.bcn.cl/leychile/navegar?idNorma=236392"
REGLAMENTO = "https://www.bcn.cl/leychile/navegar?idNorma=7281"

ENTIDADES_DESTINATARIAS = (
    "COMPIN Región de Valparaíso",
    "Isapre correspondiente",
    "Unidad de Remuneraciones y Control Horario (HEP)",
    "Subdirección de Gestión y Desarrollo de Personas (HEP)",
    "Jefatura de Servicio Clínico (Pabellón Central / UPC)",
    "Dirección Hospital Dr. Eduardo Pereira Ramírez",
)

# Cuentas ficticias del prototipo local (3 perfiles institucionales).
CLAVE_DEMO = "1234"
CUENTAS = (
    (
        "marco.munoz",
        "Enf. Marco Muñoz",
        "funcionario",
        "Enfermero clínico",
        "Pabellón Central",
        "Profesional clínico",
        16,
        2,
        2,
        CLAVE_DEMO,
    ),
    (
        "camila.soto",
        "Dra. Camila Soto (Jefa)",
        "jefe",
        "Jefa de servicio",
        "Pabellón y UPC",
        "Jefatura clínica",
        12,
        3,
        1,
        CLAVE_DEMO,
    ),
    (
        "recursos.humanos",
        "Recursos Humanos",
        "rrhh",
        "Encargado/a de Recursos Humanos",
        "Subdirección Gestión de Personas",
        "Administrativo",
        6,
        4,
        2,
        CLAVE_DEMO,
    ),
)
RUTS_DEMO = {
    "funcionario": "16.482.910-4",
    "jefe": "14.903.221-8",
    "rrhh": "18.215.640-2",
}
ALIAS = {
    "Dra. Camila Soto": CUENTAS[1][1],
    "Ejec. Franchesca H.": CUENTAS[2][1],
    "Ejec. Franchesca Hernández": CUENTAS[2][1],
}
ESTADOS_PLAN = ("Sin programar", "Turno", "Libre", "Licencia", "Vacaciones", "Permiso")
ESTADOS_EXCEL = ("Turno", "Libre", "Asistió", "Inasistencia", "Licencia", "Vacaciones", "Permiso")


def ahora():
    return datetime.now(ZONA)


def hoy():
    return ahora().date()


def iso(d):
    return d.isoformat()


def fecha(s):
    return date.fromisoformat(str(s)[:10])


def corta(s):
    return fecha(s).strftime("%d/%m/%Y") if s else "—"


def periodo(d):
    return f"{MESES[d.month - 1].capitalize()} de {d.year}"


def numero(n):
    return f"{float(n):g}".replace(".", ",")


def duracion(n, unidad=""):
    singular = float(n) == 1
    base = "día" if singular else "días"
    if unidad == "habil":
        base += " hábil" if singular else " hábiles"
    if unidad == "reposo":
        base += " corrido de reposo" if singular else " corridos de reposo"
    return f"{numero(n)} {base}"


def normal(s):
    return "".join(
        c for c in unicodedata.normalize("NFKD", str(s).strip().lower()) if not unicodedata.combining(c)
    )


def normal_rut(s):
    return "".join(ch for ch in str(s).strip().lower() if ch.isalnum())


def es_aprobada(estado):
    return estado in ESTADOS_APROBADOS


@lru_cache(maxsize=32)
def feriados(anio):
    return holidays.country_holidays("CL", subdiv="VS", years=[anio], language="es")


def habil(d):
    return d.weekday() < 5 and d not in feriados(d.year)


def avanzar_habiles(d, n):
    while n:
        d += timedelta(days=1)
        if habil(d):
            n -= 1
    return d


def rango(inicio, termino):
    return (inicio + timedelta(days=n) for n in range((termino - inicio).days + 1))


def dias_periodo(clase, inicio, fin, jornada=COMPLETA):
    if clase == SG and fin > fin_tres_meses(inicio):
        raise ValueError("El permiso sin goce admite hasta tres meses calendario continuos.")
    if fin < inicio:
        raise ValueError("La fecha de término debe ser igual o posterior al inicio.")
    if clase == ADM and jornada != COMPLETA and inicio != fin:
        raise ValueError("Selecciona una sola fecha para el permiso de media jornada.")
    cantidad = 0.5 if clase == ADM and jornada != COMPLETA else 1
    dias = [(iso(d), cantidad) for d in rango(inicio, fin) if clase in (LIC, SG) or habil(d)]
    if not dias:
        raise ValueError("El período seleccionado no incluye días hábiles.")
    return dias


def cupo_feriado(anios):
    return 25 if anios >= 20 else 20 if anios >= 15 else 15


def get_conn():
    c = sqlite3.connect(DB, timeout=12)
    c.row_factory = sqlite3.Row
    c.execute("PRAGMA foreign_keys=ON")
    return c


@contextmanager
def escritura():
    with closing(get_conn()) as c, c:
        c.execute("BEGIN IMMEDIATE")
        yield c


def leer(sql, args=()):
    with closing(get_conn()) as c:
        return [dict(r) for r in c.execute(sql, args)]


def registrar(c, actor, accion, detalle):
    c.execute(
        "INSERT INTO auditoria(fecha_hora,usuario,rol,accion,detalle,respaldo) VALUES(?,?,?,?,?,?)",
        (
            ahora().isoformat(timespec="seconds"),
            actor["nombre"],
            ROLES[actor["rol_sistema"]],
            accion,
            detalle,
            "SQLite local",
        ),
    )


def respaldo(destino, forzar=False):
    COPIAS.mkdir(parents=True, exist_ok=True)
    if destino.exists() and not forzar:
        return
    with tempfile.NamedTemporaryFile(dir=COPIAS, suffix=".tmp", delete=False) as f:
        tmp = Path(f.name)
    try:
        with closing(get_conn()) as origen, closing(sqlite3.connect(tmp)) as copia:
            origen.backup(copia)
        os.replace(tmp, destino)
    finally:
        tmp.unlink(missing_ok=True)


def copia_diaria(forzar=False):
    dia = hoy()
    destino = COPIAS / f"smartinsight-{dia}.db"
    respaldo(destino, forzar)
    for ruta in COPIAS.glob("smartinsight-????-??-??.db"):
        try:
            antiguedad = (dia - fecha(ruta.stem.removeprefix("smartinsight-"))).days
        except ValueError:
            continue
        if antiguedad >= 30:
            ruta.unlink(missing_ok=True)
    return destino


ESQUEMA = """
CREATE TABLE IF NOT EXISTS funcionarios(id INTEGER PRIMARY KEY AUTOINCREMENT,nombre TEXT,rol_sistema TEXT,cargo TEXT,unidad TEXT,estamento TEXT,anios_servicio INTEGER,vacaciones_asignadas INTEGER,vacaciones_usadas INTEGER,dias_admin_asignados INTEGER,dias_admin_usados INTEGER);
CREATE TABLE IF NOT EXISTS marcas(id INTEGER PRIMARY KEY AUTOINCREMENT,fecha TEXT,mes TEXT,funcionario TEXT,rol TEXT,unidad TEXT,hora_entrada TEXT,hora_salida TEXT,estado TEXT);
CREATE TABLE IF NOT EXISTS solicitudes(id TEXT PRIMARY KEY,funcionario TEXT,rol TEXT,unidad TEXT,tipo TEXT,fecha_inicio TEXT,fecha_termino TEXT,dias_calculados INTEGER,plazo_tramitacion TEXT,archivo TEXT,estado TEXT,observacion TEXT);
CREATE TABLE IF NOT EXISTS turnos(id INTEGER PRIMARY KEY AUTOINCREMENT,funcionario TEXT,rol TEXT,unidad TEXT,d18 TEXT,d19 TEXT,d20 TEXT,d21 TEXT,d22 TEXT);
CREATE TABLE IF NOT EXISTS auditoria(id INTEGER PRIMARY KEY AUTOINCREMENT,fecha_hora TEXT,usuario TEXT,rol TEXT,accion TEXT,detalle TEXT,respaldo TEXT);
CREATE TABLE IF NOT EXISTS cuentas(usuario TEXT PRIMARY KEY,funcionario_id INTEGER NOT NULL UNIQUE REFERENCES funcionarios(id),sal BLOB NOT NULL,verificador BLOB NOT NULL);
CREATE TABLE IF NOT EXISTS dotacion(nombre TEXT PRIMARY KEY,rol TEXT NOT NULL,unidad TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS turnos_fecha(funcionario TEXT REFERENCES dotacion(nombre),fecha TEXT,estado TEXT NOT NULL,PRIMARY KEY(funcionario,fecha));
CREATE TABLE IF NOT EXISTS registro_excel(funcionario TEXT NOT NULL,fecha TEXT NOT NULL,estado TEXT NOT NULL,detalle TEXT NOT NULL,PRIMARY KEY(funcionario,fecha));
CREATE TABLE IF NOT EXISTS dias_solicitud(solicitud TEXT REFERENCES solicitudes(id),fecha TEXT,cantidad REAL NOT NULL,PRIMARY KEY(solicitud,fecha));
CREATE TABLE IF NOT EXISTS saldo_apertura(funcionario TEXT,anio INTEGER,vacaciones REAL,administrativos REAL,PRIMARY KEY(funcionario,anio));
CREATE TABLE IF NOT EXISTS adjuntos(solicitud TEXT PRIMARY KEY REFERENCES solicitudes(id),nombre TEXT NOT NULL,mime TEXT NOT NULL,contenido BLOB NOT NULL);
CREATE INDEX IF NOT EXISTS idx_dias_fecha ON dias_solicitud(fecha);
CREATE INDEX IF NOT EXISTS idx_sol_persona ON solicitudes(funcionario,estado);
CREATE INDEX IF NOT EXISTS idx_sol_unidad ON solicitudes(unidad,estado);
CREATE INDEX IF NOT EXISTS idx_marcas_persona ON marcas(funcionario,fecha);
"""
COLUMNAS_SOL = {
    "clase": "TEXT",
    "estado_op": "TEXT",
    "creado": "TEXT",
    "recepcion": "TEXT",
    "vence_presentacion": "TEXT",
    "vence_gestion": "TEXT",
    "canal": "TEXT",
    "folio": "TEXT",
    "emision": "TEXT",
    "emisor": "TEXT",
    "disposicion": "TEXT",
    "dias_origen": "REAL",
    "estado_origen": "TEXT",
    "original": "TEXT REFERENCES solicitudes(id)",
    "jornada": "TEXT DEFAULT 'Completa'",
    "respuesta": "TEXT",
    "gestionado": "TEXT",
    "referencia": "TEXT",
    "stakeholder": "TEXT",
    "derivada_en": "TEXT",
    "entidad_derivacion": "TEXT",
    "ref_derivacion": "TEXT",
    "nota_derivacion": "TEXT",
    "registro_rrhh": "TEXT",
    "nota_rrhh": "TEXT",
    "revision": "INTEGER NOT NULL DEFAULT 0",
    "responsable": "TEXT",
}


def ampliar_base(c):
    columnas = {r[1] for r in c.execute("PRAGMA table_info(solicitudes)")}
    for col, definicion in COLUMNAS_SOL.items():
        if col not in columnas:
            c.execute(f"ALTER TABLE solicitudes ADD COLUMN {col} {definicion}")
    if "dictamen" in columnas:
        c.execute(
            """UPDATE solicitudes SET estado_op=dictamen,estado=dictamen
                     WHERE clase=? AND dictamen IN (?,?)""",
            (LIC, LIC_OK, LIC_NO),
        )
        c.execute(
            "UPDATE solicitudes SET stakeholder=COALESCE(stakeholder,entidad_destino) WHERE clase=?", (LIC,)
        )
    c.execute(
        """UPDATE solicitudes SET derivada_en=COALESCE(derivada_en,gestionado),
                 entidad_derivacion=stakeholder,ref_derivacion=referencia,nota_derivacion=COALESCE(nota_derivacion,respuesta)
                 WHERE clase=? AND estado_op=? AND ref_derivacion IS NULL""",
        (LIC, ENV),
    )
    c.execute("""CREATE TABLE IF NOT EXISTS control_acceso(usuario TEXT PRIMARY KEY,
                 fallos INTEGER NOT NULL DEFAULT 0,bloqueo_hasta INTEGER NOT NULL DEFAULT 0,
                 ultimo_paso INTEGER NOT NULL DEFAULT -1)""")
    c.execute("""CREATE TABLE IF NOT EXISTS avisos(id INTEGER PRIMARY KEY,evento TEXT NOT NULL,
                 solicitud TEXT NOT NULL REFERENCES solicitudes(id),destinatario INTEGER NOT NULL REFERENCES funcionarios(id),
                 mensaje TEXT NOT NULL,creado TEXT NOT NULL,estado TEXT NOT NULL DEFAULT 'Pendiente',
                 proximo INTEGER NOT NULL DEFAULT 0,intentos INTEGER NOT NULL DEFAULT 0,
                 UNIQUE(evento,destinatario))""")
    c.execute("CREATE INDEX IF NOT EXISTS avisos_destino ON avisos(destinatario,id)")
    c.execute("CREATE INDEX IF NOT EXISTS avisos_envio ON avisos(estado,proximo)")
    c.execute("PRAGMA user_version=3")


def cargar_dias(c, sid, dias):
    c.executemany(
        "INSERT INTO dias_solicitud(solicitud,fecha,cantidad) VALUES(?,?,?)", [(sid, d, n) for d, n in dias]
    )


def clase_antigua(tipo):
    t = normal(tipo)
    if "licencia" in t:
        return LIC
    if any(x in t for x in ("posponer", "apla", "modificar")):
        return APL
    if "feriado" in t or "vacac" in t:
        return VAC
    return ADM if "admin" in t or "permiso" in t else None


def migrar_solicitudes(c):
    for r in c.execute("SELECT * FROM solicitudes WHERE clase IS NULL").fetchall():
        clase = clase_antigua(r["tipo"])
        estado = normal(r["estado"])
        if clase == LIC:
            nuevo = HIST
        elif estado == "aprobada":
            nuevo = OK
        elif "rechaz" in estado:
            nuevo = NO
        else:
            nuevo = PEND
        c.execute(
            "UPDATE solicitudes SET clase=?,estado_op=?,dias_origen=dias_calculados,estado_origen=estado WHERE id=?",
            (clase or r["tipo"], nuevo, r["id"]),
        )
        try:
            dias = dias_periodo(clase, fecha(r["fecha_inicio"]), fecha(r["fecha_termino"]))
        except (TypeError, ValueError):
            continue
        cargar_dias(c, r["id"], dias)
        c.execute("UPDATE solicitudes SET dias_calculados=? WHERE id=?", (sum(n for _, n in dias), r["id"]))


def comprobante_ejemplo(folio):
    """Documento sintético para ensayar la carga y la recuperación del adjunto."""
    from PIL import Image, ImageDraw, ImageFont

    papel = Image.new("RGB", (940, 440), "white")
    dibujo = ImageDraw.Draw(papel)

    def fuente(tam):
        try:
            return ImageFont.load_default(size=tam)
        except TypeError:
            return ImageFont.load_default()

    def linea(x, y, texto_img, tamano, color):
        dibujo.text((x, y), texto_img, fill=color, font=fuente(tamano))

    dibujo.rectangle((0, 0, 15, 440), fill="#2457A6")
    linea(58, 36, "SmartInsight · Hospital Dr. Eduardo Pereira Ramírez", 26, "#102E55")
    linea(59, 90, "COMPROBANTE DE PRUEBA", 23, "#2457A6")
    dibujo.line((59, 144, 880, 144), fill="#ccdbe2", width=2)
    linea(59, 171, "Folio de prueba", 21, "#485f71")
    linea(59, 202, folio, 30, "#18384a")
    linea(59, 285, "Archivo ficticio para registrar una licencia en el portal.", 22, "#18384a")
    linea(59, 326, "Uso exclusivo para demostración institucional. Sin validez legal.", 21, "#485f71")
    buffer = io.BytesIO()
    papel.save(buffer, format="PNG")
    return buffer.getvalue()


def crear_ejemplos(c, dia):
    marco = CUENTAS[0][1]
    pasado = avanzar_habiles(dia - timedelta(days=29), 1)
    futuro = avanzar_habiles(dia, 7)
    for programado in (dia, futuro, avanzar_habiles(futuro, 1), avanzar_habiles(futuro, 2)):
        c.execute(
            """INSERT INTO turnos_fecha VALUES(?,?, 'Turno') ON CONFLICT(funcionario,fecha)
               DO UPDATE SET estado=excluded.estado""",
            (marco, iso(programado)),
        )
    modelos = [
        ("VAC-108", marco, VAC, pasado, avanzar_habiles(pasado, 1), OK, "Descanso utilizado."),
        (
            "VAC-109",
            marco,
            VAC,
            futuro,
            avanzar_habiles(futuro, 1),
            OK,
            "Período programado para demostrar el aplazamiento.",
        ),
        (
            "LIC-301",
            marco,
            LIC,
            dia - timedelta(days=1),
            dia + timedelta(days=1),
            REC,
            "Comprobante de demostración.",
        ),
        (
            "ADM-052",
            marco,
            ADM,
            avanzar_habiles(dia, 4),
            avanzar_habiles(dia, 4),
            PEND,
            "Permiso por motivos particulares.",
        ),
    ]
    for sid, nombre, clase, inicio, fin, estado, detalle in modelos:
        f = c.execute("SELECT * FROM funcionarios WHERE nombre=?", (nombre,)).fetchone()
        dias = dias_periodo(clase, inicio, fin)
        c.execute(
            """INSERT INTO solicitudes(id,funcionario,rol,unidad,tipo,clase,fecha_inicio,fecha_termino,dias_calculados,
                     estado,estado_op,observacion,creado) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            (
                sid,
                nombre,
                ROLES[f["rol_sistema"]],
                f["unidad"],
                clase,
                clase,
                iso(inicio),
                iso(fin),
                sum(n for _, n in dias),
                estado,
                estado,
                detalle,
                iso(min(inicio, dia)),
            ),
        )
        cargar_dias(c, sid, dias)
    c.execute(
        """UPDATE solicitudes SET canal=?,recepcion=?,emision=?,folio='DEMO-301',emisor='Unidad emisora de demostración',
                 vence_presentacion=?,vence_gestion=? WHERE id='LIC-301'""",
        (
            PAPEL,
            iso(dia),
            iso(dia - timedelta(days=1)),
            iso(avanzar_habiles(dia - timedelta(days=1), 3)),
            iso(avanzar_habiles(dia, 3)),
        ),
    )
    c.execute(
        "INSERT INTO adjuntos VALUES(?,?,?,?)",
        ("LIC-301", "comprobante_demo_301.png", "image/png", comprobante_ejemplo("DEMO-301")),
    )
    c.execute("UPDATE solicitudes SET archivo='comprobante_demo_301.png' WHERE id='LIC-301'")
    anterior = dia - timedelta(days=4)
    c.execute(
        "INSERT INTO marcas(fecha,mes,funcionario,rol,unidad,hora_entrada,hora_salida,estado) VALUES(?,?,?,?,?,?,?,?)",
        (
            corta(anterior),
            periodo(anterior),
            marco,
            ROLES["funcionario"],
            UNIDADES_JEFE[0],
            "08:00",
            "17:00",
            "Completo",
        ),
    )


def inicializar():
    DB.parent.mkdir(parents=True, exist_ok=True)
    with closing(get_conn()) as c:
        previa = c.execute("SELECT 1 FROM sqlite_master WHERE name='funcionarios'").fetchone() is not None
        version = c.execute("PRAGMA user_version").fetchone()[0]
    if version == 3:
        return
    if version in (1, 2):
        respaldo(COPIAS / "antes-de-gestion-v3.db")
        with escritura() as c:
            if c.execute("PRAGMA user_version").fetchone()[0] in (1, 2):
                ampliar_base(c)
        return
    if version > 3:
        raise ValueError("La base corresponde a una versión posterior de SmartInsight.")
    if previa:
        respaldo(COPIAS / "antes-de-migrar.db")
    dia = hoy()
    with escritura() as c:
        if c.execute("PRAGMA user_version").fetchone()[0] >= 1:
            return
        for ddl in ESQUEMA.split(";"):
            if ddl.strip():
                c.execute(ddl)
        existentes = {r[1] for r in c.execute("PRAGMA table_info(solicitudes)")}
        for col, definicion in COLUMNAS_SOL.items():
            if col not in existentes:
                c.execute(f"ALTER TABLE solicitudes ADD COLUMN {col} {definicion}")
        c.execute(
            "CREATE UNIQUE INDEX IF NOT EXISTS idx_sol_folio ON solicitudes(funcionario,folio) WHERE folio IS NOT NULL"
        )
        for usuario, nombre, rol, cargo, unidad, estamento, anios, vus, aus, clave in CUENTAS:
            f = c.execute(
                "SELECT * FROM funcionarios WHERE nombre=? AND rol_sistema=? ORDER BY id", (nombre, rol)
            ).fetchone()
            if not f:
                c.execute(
                    """INSERT INTO funcionarios(nombre,rol_sistema,cargo,unidad,estamento,anios_servicio,
                             vacaciones_asignadas,vacaciones_usadas,dias_admin_asignados,dias_admin_usados) VALUES(?,?,?,?,?,?,?,?,?,?)""",
                    (nombre, rol, cargo, unidad, estamento, anios, cupo_feriado(anios), vus, 6, aus),
                )
                f = c.execute("SELECT * FROM funcionarios WHERE id=last_insert_rowid()").fetchone()
            sal = secrets.token_bytes(16)
            verificador = hashlib.pbkdf2_hmac("sha256", clave.encode(), sal, 600000)
            c.execute("INSERT INTO cuentas VALUES(?,?,?,?)", (usuario, f["id"], sal, verificador))
        for f in c.execute("SELECT * FROM funcionarios").fetchall():
            c.execute(
                "INSERT OR IGNORE INTO dotacion VALUES(?,?,?)",
                (f["nombre"], ROLES.get(f["rol_sistema"], f["cargo"]), f["unidad"]),
            )
        leyenda = {"T": "Turno", "V": "Vacaciones", "LM": "Licencia", "L": "Libre", "A": "Permiso"}
        for t in c.execute("SELECT * FROM turnos").fetchall():
            nombre = ALIAS.get(t["funcionario"], t["funcionario"])
            c.execute(
                "INSERT OR IGNORE INTO dotacion VALUES(?,?,?)",
                (nombre, t["rol"], t["unidad"]),
            )
            for n in range(18, 23):
                estado = leyenda.get(t[f"d{n}"])
                if estado:
                    c.execute(
                        "INSERT OR IGNORE INTO turnos_fecha VALUES(?,?,?)",
                        (nombre, iso(date(2026, 11, n)), estado),
                    )
        if previa:
            migrar_solicitudes(c)
        else:
            c.executemany(
                "INSERT OR IGNORE INTO dotacion VALUES(?,?,?)",
                [
                    ("Dr. Matías Villarroel", "Médico residente", "UPC Adulto"),
                    ("TENS Rosa Espinoza", "TENS", "UPC Adulto"),
                    ("Dr. Felipe Araya", "Médico cirujano", "Cirugía Adulto"),
                    ("TENS Paula Rojas", "TENS", "Pabellón Central"),
                ],
            )
            for k, r in enumerate(c.execute("SELECT nombre FROM dotacion ORDER BY nombre").fetchall()):
                for d in rango(dia - timedelta(days=8), dia + timedelta(days=20)):
                    estado = "Libre" if (d.toordinal() + k) % 6 in (4, 5) else "Turno"
                    c.execute("INSERT INTO turnos_fecha VALUES(?,?,?)", (r[0], iso(d), estado))
            crear_ejemplos(c, dia)
        anio_base = 2026 if previa else dia.year
        for f in c.execute("SELECT * FROM funcionarios").fetchall():
            desglose = dict(
                c.execute(
                    """SELECT CASE WHEN clase=? THEN ? ELSE clase END,SUM(d.cantidad)
                  FROM solicitudes s JOIN dias_solicitud d ON s.id=d.solicitud WHERE funcionario=? AND estado_op IN (?,?,?,?,?,?)
                  AND d.fecha BETWEEN ? AND ? GROUP BY 1""",
                    (
                        APL,
                        VAC,
                        f["nombre"],
                        *ESTADOS_APROBADOS,
                        f"{anio_base}-01-01",
                        min(iso(dia), f"{anio_base}-12-31"),
                    ),
                ).fetchall()
            )
            c.execute(
                "INSERT INTO saldo_apertura VALUES(?,?,?,?)",
                (
                    f["nombre"],
                    anio_base,
                    max(0, (f["vacaciones_usadas"] or 0) - desglose.get(VAC, 0)),
                    max(0, (f["dias_admin_usados"] or 0) - desglose.get(ADM, 0)),
                ),
            )
        ampliar_base(c)


def cuenta(usuario):
    filas = leer(
        "SELECT f.*, c.usuario FROM funcionarios f JOIN cuentas c ON c.funcionario_id=f.id WHERE c.usuario=?",
        (usuario,),
    )
    return filas[0] if filas else None


def nueva_verificacion_demo(usuario, rol):
    return {
        "usuario": usuario,
        "rol": rol,
        "codigo": f"{secrets.randbelow(1_000_000):06d}",
        "vence": int(time.time()) + 300,
        "intentos": 0,
    }


def control_intentos(c, usuario, instante):
    c.execute("INSERT OR IGNORE INTO control_acceso(usuario) VALUES(?)", (usuario,))
    control = c.execute("SELECT * FROM control_acceso WHERE usuario=?", (usuario,)).fetchone()
    if control["bloqueo_hasta"] > instante:
        raise ValueError("Acceso en pausa por intentos fallidos. Vuelve a intentarlo en unos minutos.")
    return control


def fallo_acceso(c, usuario, instante):
    # El quinto fallo abre una pausa de cinco minutos. El contador vuelve a cero al abrirla.
    c.execute(
        """UPDATE control_acceso SET
                 bloqueo_hasta=CASE WHEN fallos>=4 THEN ? ELSE 0 END,
                 fallos=CASE WHEN fallos>=4 THEN 0 ELSE fallos+1 END WHERE usuario=?""",
        (instante + 300, usuario),
    )


def autenticar(usuario, clave):
    instante = int(time.time())
    with escritura() as c:
        fila = c.execute("SELECT sal,verificador FROM cuentas WHERE usuario=?", (usuario,)).fetchone()
        if fila is None:
            return False
        control_intentos(c, usuario, instante)
        huella = hashlib.pbkdf2_hmac("sha256", clave.encode(), fila["sal"], 600000)
        if hmac.compare_digest(huella, fila["verificador"]):
            return True
        fallo_acceso(c, usuario, instante)
        return False


def verificar_acceso(reto, codigo):
    instante = int(time.time())
    if instante >= reto["vence"] or not reto["codigo"]:
        raise ValueError("El código dejó de estar vigente. Elige tu perfil y pulsa Continuar para obtener otro.")
    usuario = reto["usuario"]
    actor = cuenta(usuario)
    if not actor or actor["rol_sistema"] != reto["rol"]:
        raise ValueError("Elige tu perfil de nuevo para verificar tu acceso.")
    ingresado = codigo.strip()
    coincide = ingresado.isascii() and hmac.compare_digest(reto["codigo"], ingresado)
    with escritura() as c:
        control_intentos(c, usuario, instante)
        if coincide:
            c.execute("UPDATE control_acceso SET fallos=0,bloqueo_hasta=0 WHERE usuario=?", (usuario,))
            registrar(c, actor, "Inicio de sesión", "Acceso al prototipo con código de demostración")
        else:
            fallo_acceso(c, usuario, instante)
    if coincide:
        reto["codigo"] = ""
        return True
    reto["intentos"] += 1
    if reto["intentos"] >= 3:
        reto["codigo"] = ""
        raise ValueError("Se agotaron los tres intentos de este código. Vuelve a seleccionar tu perfil.")
    return False


def autorizadas(actor):
    campos = """id,funcionario,rol,unidad,clase,fecha_inicio,fecha_termino,dias_calculados,estado_op,jornada,original,creado,revision"""
    rol = actor["rol_sistema"]
    if rol == "jefe":
        return leer(
            f"SELECT {campos} FROM solicitudes WHERE unidad IN (?,?,?) ORDER BY COALESCE(creado,'') DESC, rowid DESC",
            UNIDADES_JEFE,
        )
    if rol == "funcionario":
        return leer(
            "SELECT * FROM solicitudes WHERE funcionario=? ORDER BY COALESCE(creado,'') DESC, rowid DESC",
            (actor["nombre"],),
        )
    if rol == "rrhh":
        return leer(
            """SELECT * FROM solicitudes
               ORDER BY CASE
                   WHEN estado_op IN ('Validación de RR. HH.','Recibida en RR. HH.','En revisión','Antecedentes solicitados','Fechas por reprogramar','Registro histórico') THEN 0
                   ELSE 1
               END, COALESCE(creado,'') DESC, rowid DESC"""
        )
    return []


def saldo(c, f, anio, referencia=None):
    dia = iso(referencia or hoy())
    inicial = c.execute(
        "SELECT vacaciones,administrativos FROM saldo_apertura WHERE funcionario=? AND anio=?",
        (f["nombre"], anio),
    ).fetchone()
    usado_v, usado_a = inicial or (0, 0)
    resumen = {VAC: [usado_v, 0], ADM: [usado_a, 0]}
    for r in c.execute(
        """SELECT s.clase,d.fecha > ? AS futuro,SUM(d.cantidad) AS dias
              FROM solicitudes s JOIN dias_solicitud d ON s.id=d.solicitud
              WHERE s.funcionario=? AND s.estado_op IN (?,?,?,?,?,?)
              AND d.fecha BETWEEN ? AND ? GROUP BY s.clase,futuro""",
        (dia, f["nombre"], *ESTADOS_APROBADOS, f"{anio}-01-01", f"{anio}-12-31"),
    ):
        clase = VAC if r["clase"] == APL else r["clase"]
        if clase in resumen:
            resumen[clase][r["futuro"]] += r["dias"]
    cupos = {VAC: f["vacaciones_asignadas"], ADM: f["dias_admin_asignados"]}
    return {
        k: {"cupo": cupos[k], "usados": v[0], "programados": v[1], "disponibles": cupos[k] - sum(v)}
        for k, v in resumen.items()
    }


def saldos(f, anio):
    with closing(get_conn()) as c:
        return saldos_con_reservas(c, f, anio)


def reservas_administrativas(c, f, anio, excluir=""):
    return c.execute(
        """SELECT COALESCE(SUM(d.cantidad),0) FROM dias_solicitud d
             JOIN solicitudes s ON s.id=d.solicitud WHERE s.funcionario=? AND s.clase=? AND s.id<>?
             AND s.estado_op IN (?,?,?) AND d.fecha BETWEEN ? AND ?""",
        (f["nombre"], ADM, excluir, PEND, JEFE, DEV, f"{anio}-01-01", f"{anio}-12-31"),
    ).fetchone()[0]


def saldos_con_reservas(c, f, anio):
    resumen = saldo(c, f, anio)
    libre, _, _ = margen_vacaciones(c, f, anio)
    resumen[VAC]["para_solicitar"] = libre
    resumen[VAC]["reservados"] = max(0, resumen[VAC]["disponibles"] - libre)
    pendientes = reservas_administrativas(c, f, anio)
    resumen[ADM]["reservados"] = pendientes
    resumen[ADM]["para_solicitar"] = max(0, resumen[ADM]["disponibles"] - pendientes)
    return resumen


def fin_tres_meses(inicio):
    anio, mes0 = divmod(inicio.year * 12 + inicio.month - 1 + 3, 12)
    mes = mes0 + 1
    ultimo = calendar.monthrange(anio, mes)[1]
    if inicio.day > ultimo:
        return date(anio, mes, ultimo)
    return date(anio, mes, inicio.day) - timedelta(days=1)


def validar_sin_goce(c, f, inicio, fin, excluir):
    # Los permisos consecutivos forman una sola ausencia, aunque tengan folios diferentes.
    tramos = [(inicio, fin)]
    for r in c.execute(
        """SELECT fecha_inicio,fecha_termino FROM solicitudes
             WHERE funcionario=? AND clase=? AND id<>? AND estado_op NOT IN (?,?,?)""",
        (f["nombre"], SG, excluir, NO, CAMBIO, FECHAS),
    ):
        tramos.append((fecha(r[0]), fecha(r[1])))
    unidos = []
    for desde, hasta in sorted(tramos):
        if unidos and (desde - unidos[-1][1]).days <= 1:
            unidos[-1] = (unidos[-1][0], max(unidos[-1][1], hasta))
        else:
            unidos.append((desde, hasta))
    for desde, hasta in unidos:
        if desde <= inicio <= hasta and hasta > fin_tres_meses(desde):
            raise ValueError(
                f"El período continuo sin goce puede llegar hasta {corta(fin_tres_meses(desde))}. El máximo del prototipo es de tres meses calendario."
            )


def margen_vacaciones(c, f, anio, original=None, excluir=""):
    """Reserva pendientes y cuenta cada aplazamiento por el incremento respecto de su original."""
    filas = c.execute(
        """SELECT s.id,s.clase,s.original,s.estado_op,COALESCE(s.dias_calculados,SUM(d.cantidad)) AS total,
                  SUM(d.cantidad) AS n
               FROM solicitudes s JOIN dias_solicitud d ON d.solicitud=s.id
               WHERE s.funcionario=? AND s.clase IN (?,?) AND s.id<>? AND d.fecha BETWEEN ? AND ?
               GROUP BY s.id""",
        (f["nombre"], VAC, APL, excluir, f"{anio}-01-01", f"{anio}-12-31"),
    ).fetchall()
    aprobadas = {r["id"]: r for r in filas if es_aprobada(r["estado_op"])}
    periodo_anterior = aprobadas.pop(original, None)
    anterior = periodo_anterior["n"] if periodo_anterior else 0
    apertura = c.execute(
        "SELECT vacaciones FROM saldo_apertura WHERE funcionario=? AND anio=?", (f["nombre"], anio)
    ).fetchone()
    ocupados = (apertura[0] if apertura else 0) + sum(r["n"] for r in aprobadas.values())
    fraccion = sum(r["n"] for r in aprobadas.values() if r["total"] < BLOQUE_MIN)
    con_bloque = any(r["total"] >= BLOQUE_MIN for r in aprobadas.values())
    for r in filas:
        if r["estado_op"] not in (PEND, JEFE, DEV):
            continue
        n = r["n"]
        base = aprobadas.get(r["original"]) if r["clase"] == APL else None
        ocupados += max(0, n - (base["n"] if base else 0))
        por_fraccion = n if r["total"] < BLOQUE_MIN else 0
        ya_fraccionados = base["n"] if base and base["total"] < BLOQUE_MIN else 0
        fraccion += max(0, por_fraccion - ya_fraccionados)
        con_bloque = con_bloque or r["total"] >= BLOQUE_MIN
    libre = max(0, f["vacaciones_asignadas"] - ocupados)
    cortos = max(0, min(FRACCION_MAX - fraccion, libre if con_bloque else libre - BLOQUE_MIN))
    return libre, cortos, anterior


def fechas_ocupadas(c, f, inicio, ultimo, original=None):
    return {
        r[0]
        for r in c.execute(
            """SELECT d.fecha FROM dias_solicitud d JOIN solicitudes s ON s.id=d.solicitud
        WHERE s.funcionario=? AND s.id<>? AND s.estado_op NOT IN (?,?,?,?) AND d.fecha BETWEEN ? AND ?""",
            (f["nombre"], original or "", NO, CAMBIO, FECHAS, LIC_NO, iso(inicio), iso(ultimo)),
        )
    }


def primer_inicio_vacaciones(c, f, desde):
    for anio in (desde.year, desde.year + 1):
        libre, cortos, _ = margen_vacaciones(c, f, anio)
        minimo = 1 if cortos else BLOQUE_MIN
        if libre <= 0:
            continue
        inicio, fin = max(desde, date(anio, 1, 1)), date(anio, 12, 31)
        ocupadas = fechas_ocupadas(c, f, inicio, fin)
        consecutivos = []
        for dia in rango(inicio, fin):
            if habil(dia):
                if iso(dia) in ocupadas:
                    consecutivos.clear()
                else:
                    consecutivos.append(dia)
                    if len(consecutivos) == minimo and libre >= minimo:
                        return consecutivos[0]
        # Un bloque de diez hábiles puede empezar en diciembre y terminar en enero.
        for candidato in consecutivos[-min(int(libre), BLOQUE_MIN - 1):]:
            if maximo_desde(c, f, candidato)[0]:
                return candidato
    return desde


def maximo_desde(c, f, inicio, original=None):
    objetivo = None
    if original:
        origen = c.execute(
            "SELECT fecha_inicio,dias_calculados FROM solicitudes WHERE id=? AND funcionario=?",
            (original, f["nombre"]),
        ).fetchone()
        if not origen or iso(inicio) <= origen["fecha_inicio"] or not origen["dias_calculados"]:
            return 0, None
        objetivo = origen["dias_calculados"]
    ultimo = date(inicio.year + 1, 12, 31)
    ocupadas = fechas_ocupadas(c, f, inicio, ultimo, original)
    anio = None
    fraccion_admisible = True
    total = 0
    mejor = (0, None)
    for dia in rango(inicio, ultimo):
        if not habil(dia):
            continue
        if anio != dia.year:
            anio = dia.year
            libre, cortos, anterior = margen_vacaciones(c, f, anio, original)
            usados_anio = 0
        if iso(dia) in ocupadas or usados_anio + 1 > libre:
            break
        total += 1
        usados_anio += 1
        fraccion_admisible = fraccion_admisible and (
            usados_anio <= cortos or (objetivo is not None and usados_anio <= anterior)
        )
        admisible = total >= BLOQUE_MIN or (fraccion_admisible and (total <= FRACCION_MAX or original))
        if objetivo is not None:
            if total == objetivo:
                return (total, dia) if admisible else (0, None)
        elif admisible:
            mejor = total, dia
    return mejor


def validar_permiso(c, f, clase, dias, jornada, original=None, excluir=""):
    ex = original or ""
    if clase == APL:
        viejo = c.execute(
            "SELECT * FROM solicitudes WHERE id=? AND funcionario=?", (ex, f["nombre"])
        ).fetchone()
        if (
            not viejo
            or viejo["clase"] not in (VAC, APL)
            or not es_aprobada(viejo["estado_op"])
            or fecha(viejo["fecha_inicio"]) < hoy()
        ):
            raise ValueError("Selecciona un período propio de vacaciones aprobado que aún no haya comenzado.")
        if dias[0][0] <= viejo["fecha_inicio"]:
            raise ValueError("Las nuevas vacaciones deben comenzar después del inicio del período original.")
        if c.execute(
            "SELECT 1 FROM solicitudes WHERE original=? AND id<>? AND estado_op IN (?,?,?)",
            (ex, excluir, PEND, JEFE, DEV),
        ).fetchone():
            raise ValueError("El período ya tiene un aplazamiento pendiente.")
        original_dias = c.execute(
            "SELECT SUM(cantidad) FROM dias_solicitud WHERE solicitud=?", (ex,)
        ).fetchone()[0]
        if not original_dias:
            raise ValueError("El período de origen necesita fechas verificadas para aplazarlo.")
        if original_dias != sum(n for _, n in dias):
            raise ValueError(
                f"El aplazamiento conserva los {numero(original_dias or 0)} días del período original."
            )
    elif original:
        raise ValueError("El vínculo de origen corresponde a un aplazamiento.")
    fechas = {d for d, _ in dias}
    for b in c.execute(
        """SELECT d.fecha,s.jornada FROM dias_solicitud d JOIN solicitudes s ON d.solicitud=s.id
               WHERE s.funcionario=? AND s.id NOT IN (?,?) AND d.fecha BETWEEN ? AND ?
               AND s.estado_op NOT IN (?,?,?,?)""",
        (f["nombre"], ex, excluir, dias[0][0], dias[-1][0], NO, CAMBIO, FECHAS, LIC_NO),
    ):
        if b["fecha"] in fechas and (
            jornada == COMPLETA or b["jornada"] not in (AM, PM) or b["jornada"] == jornada
        ):
            raise ValueError(f"Ya existe una ausencia o solicitud para el {corta(b['fecha'])}.")
    if clase == SG:
        validar_sin_goce(c, f, fecha(dias[0][0]), fecha(dias[-1][0]), excluir)
        return
    por_anio = Counter()
    for d, n in dias:
        por_anio[fecha(d).year] += n
    total_periodo = sum(por_anio.values())
    if clase == VAC and FRACCION_MAX < total_periodo < BLOQUE_MIN:
        raise ValueError("Elige hasta cinco días fraccionables o un bloque continuo de al menos diez días hábiles.")
    for anio, n in por_anio.items():
        if clase in (VAC, APL):
            libre, fraccion, anterior = margen_vacaciones(c, f, anio, original, excluir)
            if n > libre:
                raise ValueError(f"Para {anio} quedan {numero(libre)} días de vacaciones descontando reservas.")
            if total_periodo < BLOQUE_MIN and n > fraccion and not (clase == APL and n <= anterior):
                raise ValueError(
                    f"En {anio} puedes fraccionar hasta {numero(fraccion)} días más. El bloque continuo requiere al menos 10 días hábiles."
                )
        elif clase == ADM:
            libre = saldo(c, f, anio)[ADM]["disponibles"]
            pendientes = reservas_administrativas(c, f, anio, excluir)
            if n > libre - pendientes:
                raise ValueError(
                    f"En {anio} quedan {numero(max(0, libre - pendientes))} días administrativos para solicitar."
                )


def comprobar_adjunto(archivo):
    if not archivo:
        raise ValueError("Adjunta el comprobante digital en PDF, JPG o PNG.")
    nombre, datos = archivo
    if not datos or len(datos) > 5 * 1024 * 1024:
        raise ValueError("El comprobante debe tener contenido y pesar hasta 5 MB.")
    mime = {"pdf": "application/pdf", "png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg"}.get(
        nombre.rsplit(".", 1)[-1].lower()
    )
    firmas = {"application/pdf": b"%PDF-", "image/png": b"\x89PNG\r\n\x1a\n", "image/jpeg": b"\xff\xd8\xff"}
    if mime not in firmas or not datos.startswith(firmas[mime]):
        raise ValueError("El contenido del archivo debe corresponder a su extensión PDF, JPG o PNG.")
    return (Path(nombre.replace("\\", "/")).name[:160], mime, datos)


def crear_solicitud(f, clase, inicio, fin, detalle, jornada=COMPLETA, original=None, archivo=None):
    if f["rol_sistema"] != "funcionario" or clase not in (VAC, ADM, SG, APL):
        raise ValueError("Este perfil solicita permisos y vacaciones. Las licencias médicas son de consulta.")
    if jornada not in ((COMPLETA, AM, PM) if clase == ADM else (COMPLETA,)):
        raise ValueError("La media jornada corresponde al permiso administrativo.")
    return guardar_expediente(f, f, clase, inicio, fin, detalle, jornada, original, archivo)


def registrar_licencia_recibida(actor, titular_id, inicio, fin, detalle, **datos):
    if actor["rol_sistema"] != "rrhh":
        raise ValueError("La recepción de licencias emitidas corresponde a Recursos Humanos.")
    titular = leer("SELECT * FROM funcionarios WHERE id=? AND rol_sistema='funcionario'", (titular_id,))
    if not titular:
        raise ValueError("Selecciona al funcionario titular de la licencia.")
    return guardar_expediente(actor, titular[0], LIC, inicio, fin, detalle, **datos)


def guardar_expediente(
    actor,
    f,
    clase,
    inicio,
    fin,
    detalle,
    jornada=COMPLETA,
    original=None,
    archivo=None,
    folio="",
    emisor="",
    emision=None,
    canal=PAPEL,
    disposicion=None,
):
    if (clase == LIC and actor["rol_sistema"] != "rrhh") or (
        clase != LIC and (actor["rol_sistema"] != "funcionario" or actor["id"] != f["id"])
    ):
        raise ValueError("Este perfil no puede ingresar esa solicitud.")
    dia = hoy()
    dias = dias_periodo(clase, inicio, fin, jornada)
    instante = ahora().isoformat(timespec="seconds")
    doc = comprobar_adjunto(archivo) if archivo or clase == LIC else None
    if clase == LIC:
        if not folio.strip() or not emisor.strip() or not emision or emision > dia:
            raise ValueError("Completa folio, entidad emisora y una fecha de emisión válida.")
        if canal == LME and (not disposicion or not emision <= disposicion <= dia):
            raise ValueError("La puesta a disposición debe estar entre la emisión y hoy.")
    if clase == APL and not detalle.strip():
        raise ValueError("Indica el motivo del aplazamiento.")
    sid = (
        {SG: "SG", LIC: "LIC", VAC: "VAC", ADM: "ADM", APL: "APL"}[clase] + "-" + uuid.uuid4().hex[:12].upper()
    )
    gest = pres = None
    if clase == LIC:
        pres = iso(avanzar_habiles(inicio, 3)) if canal == PAPEL else None
        gest = iso(avanzar_habiles(disposicion, 4)) if canal == LME else iso(avanzar_habiles(dia, 3))
    estado = REC if clase == LIC else PEND
    with escritura() as c:
        if clase != LIC:
            validar_permiso(c, f, clase, dias, jornada, original)
        elif c.execute(
            "SELECT 1 FROM solicitudes WHERE funcionario=? AND folio=?", (f["nombre"], folio.strip().upper())
        ).fetchone():
            raise ValueError("Ya ingresaste una licencia con ese folio.")
        c.execute(
            """INSERT INTO solicitudes(id,funcionario,rol,unidad,tipo,clase,fecha_inicio,fecha_termino,dias_calculados,
                 archivo,estado,estado_op,observacion,creado,recepcion,vence_presentacion,vence_gestion,canal,folio,emision,emisor,
                 disposicion,original,jornada) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            (
                sid,
                f["nombre"],
                ROLES[f["rol_sistema"]],
                f["unidad"],
                clase,
                clase,
                iso(inicio),
                iso(fin),
                sum(n for _, n in dias),
                doc[0] if doc else None,
                estado,
                estado,
                detalle.strip(),
                instante,
                instante if clase == LIC else None,
                pres,
                gest,
                canal if clase == LIC else None,
                folio.strip().upper() or None,
                iso(emision) if emision else None,
                emisor.strip() or None,
                iso(disposicion) if disposicion else None,
                original,
                jornada,
            ),
        )
        cargar_dias(c, sid, dias)
        if doc:
            c.execute("INSERT INTO adjuntos VALUES(?,?,?,?)", (sid, *doc))
        encolar_avisos(c, sid, "Ingreso", estado)
        registrar(
            c,
            actor,
            "Recepción de licencia emitida" if clase == LIC else "Solicitud ingresada",
            f"{sid} · {corta(inicio)} al {corta(fin)} · {estado}",
        )
    return sid


def opciones_gestion(rol, s):
    est, clase = s["estado_op"], s["clase"]
    if rol == "rrhh":
        if clase == LIC:
            if est == HIST:
                return ["Confirmar recepción histórica"]
            if est in (REC, DEV):
                return [REV, ENV]
            if est == REV:
                return [ENV]
            if est == ENV:
                return [LIC_OK, LIC_NO]
        elif est == PEND:
            return [JEFE, DEV]
        elif es_aprobada(est) and not s["registro_rrhh"]:
            return [CONSTANCIA]
    elif rol == "jefe" and est == JEFE and clase != LIC:
        return [APROBACION.get(clase, OK), NO if clase in (ADM, SG) else FECHAS]
    return []


def resolver(
    f,
    sid,
    nuevo,
    nota="",
    ref="",
    recepcion=None,
    canal=PAPEL,
    disposicion=None,
    origen_previo=None,
    entidad_dest="",
    revision=None,
):
    with escritura() as c:
        s = c.execute("SELECT * FROM solicitudes WHERE id=?", (sid,)).fetchone()
        if (
            not s
            or (revision is not None and s["revision"] != revision)
            or nuevo not in opciones_gestion(f["rol_sistema"], s)
        ):
            raise ValueError(
                "La solicitud cambió o tu perfil no puede realizar esta acción. Actualiza la bandeja."
            )
        if f["rol_sistema"] == "jefe" and (s["unidad"] not in UNIDADES_JEFE or f["nombre"] == s["funcionario"]):
            raise ValueError("La decisión requiere una jefatura autorizada distinta del solicitante.")

        nota, ref, entidad_dest = nota.strip(), ref.strip(), (entidad_dest or "").strip()
        if f["rol_sistema"] == "rrhh":
            if entidad_dest not in ENTIDADES_DESTINATARIAS:
                raise ValueError("Selecciona la entidad o unidad destinataria.")
            if nuevo in (ENV, LIC_OK, LIC_NO) and entidad_dest not in ENTIDADES_DESTINATARIAS[:2]:
                raise ValueError("Selecciona la COMPIN o la Isapre que tramita esta licencia.")
            if (
                nuevo in (LIC_OK, LIC_NO)
                and s["entidad_derivacion"] in ENTIDADES_DESTINATARIAS[:2]
                and entidad_dest != s["entidad_derivacion"]
            ):
                raise ValueError("La entidad debe coincidir con la derivación registrada.")
            if not ref:
                raise ValueError("Escribe una referencia de la gestión antes de guardar.")
        if not nota or len(nota) > 500 or len(ref) > 140:
            raise ValueError("Escribe una observación de hasta 500 caracteres. La referencia admite 140.")
        momento = ahora().isoformat(timespec="seconds")
        if nuevo == CONSTANCIA:
            c.execute(
                """UPDATE solicitudes SET registro_rrhh=?,nota_rrhh=?,stakeholder=?,referencia=?,revision=revision+1 WHERE id=?""",
                (momento, nota, entidad_dest, ref, sid),
            )
            encolar_avisos(c, sid, "Cierre administrativo", APROBACION.get(s["clase"], OK))
            registrar(c, f, "Aprobación de jefatura registrada", sid)
            return
        if nuevo == ENV:
            c.execute(
                "UPDATE solicitudes SET derivada_en=?,entidad_derivacion=?,ref_derivacion=?,nota_derivacion=? WHERE id=?",
                (momento, entidad_dest, ref, nota, sid),
            )

        if nuevo in (JEFE, APL_OK) and s["clase"] == APL and not s["original"]:
            titular = c.execute("SELECT * FROM funcionarios WHERE nombre=?", (s["funcionario"],)).fetchone()
            dias = [
                tuple(d)
                for d in c.execute(
                    "SELECT fecha,cantidad FROM dias_solicitud WHERE solicitud=? ORDER BY fecha", (sid,)
                )
            ]
            if not titular or not dias:
                raise ValueError("Verifica primero la ficha y las fechas del aplazamiento anterior.")
            validar_permiso(c, titular, APL, dias, COMPLETA, origen_previo, sid)
            c.execute("UPDATE solicitudes SET original=? WHERE id=?", (origen_previo, sid))
            registrar(c, f, "Vínculo histórico confirmado", f"{origen_previo} → {sid}")

        if nuevo == "Confirmar recepción histórica":
            if (
                not recepcion
                or recepcion > hoy()
                or (canal == LME and (not disposicion or disposicion > hoy()))
            ):
                raise ValueError(
                    "Indica las fechas verificadas de recepción y, si corresponde, puesta a disposición."
                )
            vence = avanzar_habiles(disposicion, 4) if canal == LME else avanzar_habiles(recepcion, 3)
            limite = iso(avanzar_habiles(fecha(s["fecha_inicio"]), 3)) if canal == PAPEL else None
            c.execute(
                "UPDATE solicitudes SET recepcion=?,canal=?,disposicion=?,vence_presentacion=?,vence_gestion=? WHERE id=?",
                (iso(recepcion), canal, iso(disposicion) if disposicion else None, limite, iso(vence), sid),
            )
            nuevo = REC

        if nuevo in (OK, VAC_OK, ADM_OK, APL_OK, SG_OK):
            titular = c.execute("SELECT * FROM funcionarios WHERE nombre=?", (s["funcionario"],)).fetchone()
            if not titular:
                raise ValueError("La ficha del funcionario requiere revisión antes de aprobar.")
            dias = [
                tuple(r)
                for r in c.execute(
                    "SELECT fecha,cantidad FROM dias_solicitud WHERE solicitud=? ORDER BY fecha", (sid,)
                )
            ]
            if not dias:
                raise ValueError("Faltan fechas válidas para aprobar el permiso.")
            validar_permiso(c, titular, s["clase"], dias, s["jornada"], s["original"], sid)
            if s["clase"] == APL and s["original"]:
                c.execute(
                    "UPDATE solicitudes SET estado=?,estado_op=? WHERE id=?", (CAMBIO, CAMBIO, s["original"])
                )
                registrar(c, f, "Período reemplazado", f"{s['original']} → {sid}")

        c.execute(
            """UPDATE solicitudes
               SET estado=?,estado_op=?,respuesta=?,responsable=?,gestionado=?,
                   referencia=COALESCE(?,referencia),stakeholder=COALESCE(?,stakeholder),revision=revision+1
               WHERE id=?""",
            (
                nuevo,
                nuevo,
                nota.strip(),
                f["nombre"] + " · " + ROLES[f["rol_sistema"]],
                ahora().isoformat(timespec="seconds"),
                ref.strip() or None,
                entidad_dest.strip() or None,
                sid,
            ),
        )
        encolar_avisos(c, sid, "Gestión registrada", nuevo)
        extra = f" · Destino: {entidad_dest.strip()} · Ref: {ref.strip()}" if entidad_dest.strip() else ""
        registrar(c, f, "Cambio de estado", f"{sid} · {s['estado_op']} → {nuevo}{extra}")


def complementar(f, sid, mensaje, archivo):
    if not mensaje.strip():
        raise ValueError("Escribe la aclaración solicitada.")
    doc = comprobar_adjunto(archivo) if archivo else None
    with escritura() as c:
        s = c.execute(
            "SELECT * FROM solicitudes WHERE id=? AND funcionario=? AND estado_op=?", (sid, f["nombre"], DEV)
        ).fetchone()
        if not s or s["clase"] == LIC or f["rol_sistema"] != "funcionario":
            raise ValueError("Esta solicitud ya no admite antecedentes.")
        estado = REC if s["clase"] == LIC else PEND
        if doc:
            c.execute("INSERT OR REPLACE INTO adjuntos VALUES(?,?,?,?)", (sid, *doc))
        c.execute(
            """UPDATE solicitudes SET observacion=COALESCE(observacion,'')||char(10)||?,estado=?,estado_op=?,
                     archivo=COALESCE(?,archivo),revision=revision+1 WHERE id=?""",
            ("Aclaración: " + mensaje.strip(), estado, estado, doc[0] if doc else None, sid),
        )
        encolar_avisos(c, sid, "Antecedentes complementados", estado)
        registrar(c, f, "Antecedentes complementados", sid)


def marca(f, entrada):
    t = ahora()
    if f["rol_sistema"] != "funcionario":
        raise ValueError("Solo el titular puede registrar su asistencia.")
    with escritura() as c:
        abierta = c.execute(
            """SELECT id,fecha FROM marcas WHERE funcionario=? AND fecha IN (?,?) AND
                   (hora_salida IS NULL OR hora_salida IN ('','-')) ORDER BY id DESC LIMIT 1""",
            (f["nombre"], corta(t.date()), corta(t.date() - timedelta(days=1))),
        ).fetchone()
        if entrada:
            if abierta:
                raise ValueError("Ya tienes una entrada abierta. Registra la salida para cerrar la jornada.")
            c.execute(
                """INSERT INTO marcas(fecha,mes,funcionario,rol,unidad,hora_entrada,hora_salida,estado)
                         VALUES(?,?,?,?,?,?,?,?)""",
                (
                    corta(t.date()),
                    periodo(t.date()),
                    f["nombre"],
                    ROLES["funcionario"],
                    f["unidad"],
                    t.strftime("%H:%M"),
                    "-",
                    "En turno",
                ),
            )
        else:
            if not abierta:
                raise ValueError("No hay una entrada abierta de hoy o de ayer.")
            salida = t.strftime("%H:%M") if abierta["fecha"] == corta(t.date()) else f"{t:%H:%M} (+1 día)"
            c.execute("UPDATE marcas SET hora_salida=?,estado='Completo' WHERE id=?", (salida, abierta["id"]))
        registrar(c, f, "Marca de entrada" if entrada else "Marca de salida", t.isoformat(timespec="seconds"))


def alerta(s, al_dia=None):
    if s["clase"] != LIC or not s.get("vence_gestion"):
        return "Recepción por confirmar" if s["clase"] == LIC else "—"
    if s["estado_op"] in (LIC_OK, LIC_NO) and not s.get("derivada_en"):
        return s["estado_op"]
    limite = fecha(s["vence_gestion"])
    if s.get("derivada_en"):
        return "Derivada en plazo" if fecha(s["derivada_en"]) <= limite else "Derivada fuera de plazo"
    d = al_dia or hoy()
    if limite < d:
        return "Plazo vencido"
    if limite == d:
        return "Vence hoy"
    if limite == avanzar_habiles(d, 1):
        return "Próximo vencimiento"
    return "En plazo"


def turnos_visibles(f):
    if f["rol_sistema"] == "funcionario":
        return leer("SELECT * FROM dotacion WHERE nombre=?", (f["nombre"],))
    if f["rol_sistema"] == "jefe":
        return leer("SELECT * FROM dotacion WHERE unidad IN (?,?,?) ORDER BY unidad,nombre", UNIDADES_JEFE)
    return leer("SELECT * FROM dotacion ORDER BY unidad,nombre")


def datos_calendario(f, inicio, fin):
    personas = turnos_visibles(f)
    nombres = [p["nombre"] for p in personas]
    if not nombres:
        return personas, {}, {}, {}, {}
    marcas, ausencias, planes, personales = {}, {}, {}, {}
    slots = ",".join("?" for _ in nombres)
    args = (*nombres, iso(inicio), iso(fin))
    for r in leer(f"SELECT * FROM turnos_fecha WHERE funcionario IN ({slots}) AND fecha BETWEEN ? AND ?", args):
        planes[r["funcionario"], r["fecha"]] = r["estado"]
    for r in leer(
        f"""SELECT *,substr(fecha,7,4)||'-'||substr(fecha,4,2)||'-'||substr(fecha,1,2) AS dia
                   FROM marcas WHERE funcionario IN ({slots}) AND
                   (substr(fecha,7,4)||'-'||substr(fecha,4,2)||'-'||substr(fecha,1,2)) BETWEEN ? AND ? ORDER BY id""",
        args,
    ):
        marcas[r["funcionario"], r["dia"]] = r["estado"]
    for r in leer(
        f"""SELECT funcionario,clase,jornada,estado_op,d.fecha FROM solicitudes s JOIN dias_solicitud d ON d.solicitud=s.id
               WHERE funcionario IN ({slots}) AND d.fecha BETWEEN ? AND ? AND
               ((clase=? AND estado_op NOT IN (?,?,?) AND
                  (estado_op!='Registro histórico' OR lower(COALESCE(estado_origen,'')) NOT LIKE '%rechaz%'))
                OR (clase IN (?,?,?,?) AND estado_op NOT IN (?,?,?)))""",
        (*args, LIC, NO, CAMBIO, LIC_NO, VAC, ADM, APL, SG, NO, CAMBIO, FECHAS),
    ):
        base = (
            "Licencia"
            if r["clase"] == LIC
            else "Permiso"
            if r["clase"] == ADM
            else "Sin goce"
            if r["clase"] == SG
            else "Vacaciones"
        )
        if base == "Permiso" and r["jornada"] in (AM, PM):
            base += " AM" if r["jornada"] == AM else " PM"
        pendiente = r["clase"] != LIC and not es_aprobada(r["estado_op"])
        if pendiente and f["rol_sistema"] != "funcionario":
            continue
        estado = f"{base} (Pendiente)" if pendiente else base
        key = r["funcionario"], r["fecha"]
        if key in ausencias and {estado, ausencias[key]} == {"Permiso AM", "Permiso PM"}:
            estado = "Permiso"
        if ausencias.get(key) != "Licencia" and (not pendiente or key not in ausencias):
            ausencias[key] = estado
    if f["rol_sistema"] == "funcionario":
        for r in leer("SELECT * FROM registro_excel WHERE funcionario=? AND fecha BETWEEN ? AND ?", args):
            personales[r["funcionario"], r["fecha"]] = r["estado"]
    return personas, planes, ausencias, marcas, personales


def operativo(k, planes, ausencias):
    return ausencias.get(k) or planes.get(k) or "Sin programar"


def editar_turnos(f, cambios):
    if f["rol_sistema"] != "rrhh":
        raise ValueError("La edición corresponde a Gestión de Personas.")
    with escritura() as c:
        for nombre, d, antes, despues in cambios:
            fila = c.execute(
                "SELECT estado FROM turnos_fecha WHERE funcionario=? AND fecha=?", (nombre, d)
            ).fetchone()
            if (fila[0] if fila else "Sin programar") != antes:
                raise ValueError("Otra sesión modificó el turno. Actualiza la planificación antes de guardar.")
            if despues not in ESTADOS_PLAN:
                raise ValueError("Estado de turno no válido.")
            c.execute(
                """INSERT INTO turnos_fecha VALUES(?,?,?) ON CONFLICT(funcionario,fecha)
                         DO UPDATE SET estado=excluded.estado""",
                (nombre, d, despues),
            )
            registrar(c, f, "Turno actualizado", f"{nombre} · {d} · {antes} → {despues}")


def libro_excel(hojas):
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        for nombre, tabla_df in hojas.items():
            df = pd.DataFrame(tabla_df).copy()
            for col in df.columns:
                df[col] = df[col].map(
                    lambda x: (
                        "'" + x if isinstance(x, str) and x.lstrip().startswith(("=", "+", "-", "@")) else x
                    )
                )
            df.to_excel(writer, index=False, sheet_name=nombre)
            ws = writer.sheets[nombre]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for cells in ws.iter_cols(min_row=1, max_row=min(ws.max_row, 150)):
                ws.column_dimensions[cells[0].column_letter].width = min(
                    52, max(13, max(len(str(a.value or "")) for a in cells) + 3)
                )
    return buffer.getvalue()


def abrir_excel(datos):
    if len(datos) > 5 * 1024 * 1024:
        raise ValueError("El Excel debe pesar como máximo 5 MB.")
    with ZipFile(io.BytesIO(datos)) as z:
        if sum(archivo.file_size for archivo in z.infolist()) > 40 * 1024 * 1024:
            raise ValueError("La planilla descomprimida supera el límite de lectura.")
    return load_workbook(io.BytesIO(datos), read_only=True, data_only=False)


def filas_excel(libro, hoja, f):
    ws = libro[hoja]
    if ws.max_row and ws.max_row > 5001 or ws.max_column and ws.max_column > 100:
        raise ValueError("Usa una hoja con hasta 5.000 registros y 100 columnas.")
    it = ws.values
    titulos = [normal(s) for s in next(it, ())]
    if not {"fecha", "estado"}.issubset(titulos) or len([t for t in titulos if t != "none"]) != len(
        {t for t in titulos if t != "none"}
    ):
        raise ValueError("Incluye columnas únicas llamadas Fecha y Estado. La plantilla muestra el formato.")
    estados = {normal(v): v for v in ESTADOS_EXCEL}
    estados.update(
        {
            "dia libre": "Libre",
            "descanso": "Libre",
            "t": "Turno",
            "l": "Libre",
            "lm": "Licencia",
            "v": "Vacaciones",
            "vacacion": "Vacaciones",
            "asistencia": "Asistió",
            "asistio": "Asistió",
            "licencia medica": "Licencia",
            "permiso administrativo": "Permiso",
            "inasistente": "Inasistencia",
        }
    )
    vistos = {}
    for n, valores in enumerate(it, 2):
        if not any(v is not None and v != "" for v in valores):
            continue
        if n > 5001:
            raise ValueError("La hoja supera los 5.000 registros.")
        row = dict(zip(titulos, valores))
        titular = row.get("funcionario")
        if titular and normal(titular) not in (normal(f["nombre"]), normal(f.get("usuario", ""))):
            raise ValueError(f"Fila {n}. El archivo debe contener solo registros de la cuenta activa.")
        v = row["fecha"]
        try:
            if isinstance(v, (datetime, date)):
                d = v.date() if isinstance(v, datetime) else v
            elif isinstance(v, (int, float)):
                d = from_excel(v, libro.epoch).date()
            else:
                texto_f = str(v).strip()
                d = (
                    date.fromisoformat(texto_f)
                    if len(texto_f) >= 5 and texto_f[4] == "-"
                    else datetime.strptime(texto_f.replace("-", "/"), "%d/%m/%Y").date()
                )
        except (TypeError, ValueError, AttributeError, OverflowError) as error:
            raise ValueError(f"Fila {n}. Escribe la fecha como DD/MM/AAAA o AAAA-MM-DD.") from error
        estado = estados.get(normal(row["estado"]))
        if not estado:
            raise ValueError(f"Fila {n}. Usa un estado de la lista de la plantilla.")
        detalle = str(row.get("detalle") or "").strip()
        if len(detalle) > 500:
            raise ValueError(f"Fila {n}. El detalle admite hasta 500 caracteres.")
        clave = iso(d)
        if clave in vistos and vistos[clave] != (estado, detalle):
            raise ValueError(f"Fila {n}. Hay dos registros distintos para el {corta(d)} en la misma hoja.")
        vistos[clave] = (estado, detalle)
    if not vistos:
        raise ValueError("Agrega al menos una fecha y un estado.")
    return [(d, *v) for d, v in sorted(vistos.items())]


def importar_excel(f, filas):
    if f["rol_sistema"] != "funcionario":
        raise ValueError("Solo el titular puede importar su registro personal.")
    with escritura() as c:
        antes = c.total_changes
        c.executemany(
            """INSERT INTO registro_excel VALUES(?,?,?,?) ON CONFLICT(funcionario,fecha)
              DO UPDATE SET estado=excluded.estado,detalle=excluded.detalle
              WHERE registro_excel.estado<>excluded.estado OR registro_excel.detalle<>excluded.detalle""",
            [(f["nombre"], *r) for r in filas],
        )
        n = c.total_changes - antes
        if n:
            registrar(c, f, "Importación de calendario personal", f"{n} fechas · {filas[0][0]} a {filas[-1][0]}")
        return n


def encolar_avisos(c, sid, accion, estado):
    s = c.execute("SELECT funcionario,unidad,clase FROM solicitudes WHERE id=?", (sid,)).fetchone()
    evento = uuid.uuid4().hex
    receptores = c.execute(
        """SELECT f.id,f.rol_sistema FROM funcionarios f JOIN cuentas a ON a.funcionario_id=f.id
               WHERE f.nombre=? OR (f.rol_sistema='rrhh' AND a.usuario IN ('recursos.humanos','franchesca.hernandez'))
               OR (a.usuario='camila.soto' AND f.rol_sistema='jefe' AND ? IN (?,?,?))""",
        (s["funcionario"], s["unidad"], *UNIDADES_JEFE),
    )
    for r in receptores:
        mensaje = f"{sid} · {accion} · {estado}"
        if s["clase"] == LIC and r["rol_sistema"] == "jefe":
            mensaje = f"{sid} · Actualización de disponibilidad en tu unidad. Consulta la cobertura."
        c.execute(
            "INSERT INTO avisos(evento,solicitud,destinatario,mensaje,creado) VALUES(?,?,?,?,?)",
            (evento, sid, r["id"], mensaje, ahora().isoformat(timespec="seconds")),
        )


def configuracion_correo():
    try:
        cfg = dict(st.secrets.get("correo", {}))
        return cfg, dict(st.secrets.get("destinatarios", {}))
    except (FileNotFoundError, st.errors.StreamlitSecretNotFoundError):
        return {}, {}


def despachar_avisos(cfg, destinos):
    if cfg.get("habilitado") is not True or not all(cfg.get(x) for x in ("servidor", "remitente")):
        return
    cuentas = {usuario: str(buzon).strip() for usuario, buzon in destinos.items() if buzon}
    if "recursos.humanos" in cuentas:
        cuentas.setdefault("franchesca.hernandez", cuentas["recursos.humanos"])
    if not cuentas:
        return
    parametros = ",".join("?" for _ in cuentas)
    # Reclamar una entrega por transacción. Una entrega interrumpida después de conectar requiere revisión.
    for _ in range(8):
        t = int(time.time())
        with escritura() as c:
            c.execute("UPDATE avisos SET estado='Por revisar' WHERE estado='En envío' AND proximo<=?", (t,))
            aviso_correo = c.execute(
                f"""SELECT n.id,n.evento,c.usuario FROM avisos n
                JOIN funcionarios f ON f.id=n.destinatario JOIN cuentas c ON c.funcionario_id=f.id
                WHERE n.estado IN ('Pendiente','Reintento') AND n.proximo<=? AND c.usuario IN ({parametros})
                ORDER BY n.id LIMIT 1""",
                (t, *cuentas),
            ).fetchone()
            if aviso_correo is None:
                return
            identificador = aviso_correo["id"]
            c.execute(
                "UPDATE avisos SET estado='En envío',proximo=?,intentos=intentos+1 WHERE id=?",
                (t + 180, identificador),
            )
        destino = cuentas[aviso_correo["usuario"]]
        entrega_iniciada = False
        try:
            msg = EmailMessage()
            msg["From"], msg["To"] = cfg["remitente"], destino
            msg["Message-ID"] = f"<{aviso_correo['evento']}.{identificador}@smartinsight.invalid>"
            msg["Subject"] = "SmartInsight · Novedad en tu bandeja"
            msg.set_content(
                "Tienes una actualización de Gestión de Personas. Ingresa a SmartInsight y abre Mis avisos para revisar el expediente."
            )
            contexto = ssl.create_default_context()
            puerto = int(cfg.get("puerto", 587))
            cliente = (
                smtplib.SMTP_SSL(cfg["servidor"], puerto, timeout=5, context=contexto)
                if puerto == 465
                else smtplib.SMTP(cfg["servidor"], puerto, timeout=5)
            )
            with cliente as servidor:
                if puerto != 465:
                    servidor.starttls(context=contexto)
                if cfg.get("usuario"):
                    servidor.login(cfg["usuario"], cfg.get("clave", ""))
                entrega_iniciada = True
                servidor.send_message(msg)
            resultado = "Aceptado por SMTP"
        except (ValueError, OSError, smtplib.SMTPException):
            resultado = "Por revisar" if entrega_iniciada else "Reintento"
        with escritura() as c:
            c.execute("UPDATE avisos SET estado=?,proximo=? WHERE id=?", (resultado, t + 120, identificador))
        if resultado != "Aceptado por SMTP":
            return


@st.fragment(run_every=60)
def procesar_correo():
    cfg, destinos = configuracion_correo()
    despachar_avisos(cfg, destinos)


def mis_avisos(f):
    with st.expander("Mis avisos"):
        items = leer(
            "SELECT mensaje,creado,estado FROM avisos WHERE destinatario=? ORDER BY id DESC LIMIT 12",
            (f["id"],),
        )
        if not items:
            st.caption("Aquí aparecerán las novedades de los expedientes que te correspondan.")
        for r in items:
            st.text(r["mensaje"])
            st.caption(f"{corta(r['creado'])} · {r['creado'][11:16]} · Correo: {r['estado']}")
        cfg, _ = configuracion_correo()
        if not cfg.get("habilitado"):
            st.caption(
                "Ensayo local: los avisos quedan en el portal. Para entregarlos por correo, configura SMTP y los destinatarios."
            )
        if f["rol_sistema"] == "rrhh":
            with st.expander("Seguimiento del correo"):
                tabla(
                    leer("""SELECT n.solicitud AS Folio,f.rol_sistema AS Perfil,n.estado AS Entrega,n.intentos AS Intentos
                        FROM avisos n JOIN funcionarios f ON f.id=n.destinatario ORDER BY n.id DESC LIMIT 30"""),
                    "Todavía no hay correos en cola.",
                )
                if st.button("Actualizar entregas de correo"):
                    st.rerun()
                revisables = leer("SELECT id,solicitud FROM avisos WHERE estado='Por revisar' ORDER BY id")
                if revisables:
                    n = st.selectbox("Entrega por revisar", [r["id"] for r in revisables])
                    st.caption(
                        "Verifica primero el correo de destino: el servidor pudo aceptar el mensaje antes del corte."
                    )
                    if st.button("Reintentar entrega revisada"):
                        with escritura() as c:
                            c.execute(
                                "UPDATE avisos SET estado='Pendiente',proximo=0 WHERE id=? AND estado='Por revisar'",
                                (n,),
                            )
                        st.rerun()


# ==============================================================================
# EXPORTACIÓN DE CALENDARIO (.ICS Y GOOGLE CALENDAR)
# ==============================================================================
def evento_del_dia(f, dia, planes, ausencias, personales):
    if f["rol_sistema"] not in ("funcionario", "jefe"):
        return None
    k = f["nombre"], iso(dia)
    plan, ausencia, personal = planes.get(k), ausencias.get(k), personales.get(k)
    if "Licencia" in (plan, ausencia, personal):
        return None
    if ausencia in ("Vacaciones", "Permiso", "Sin goce"):
        titulo = "Tiempo personal"
    elif ausencia in ("Permiso AM", "Permiso PM"):
        titulo = "Recordatorio personal " + ausencia[-2:]
    elif plan == "Turno" and not ausencia and personal in (None, "Turno", "Asistió"):
        titulo = "Jornada programada"
    else:
        return None
    inicio = dia.strftime("%Y%m%d")
    fin = (dia + timedelta(days=1)).strftime("%Y%m%d")
    uid = uuid.uuid5(uuid.NAMESPACE_URL, f"urn:smartinsight:agenda:{f['id']}:{inicio}")
    sello = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    lineas = [
        "BEGIN:VCALENDAR",
        "VERSION:2.0",
        "PRODID:-//SmartInsight//Agenda personal//ES",
        "CALSCALE:GREGORIAN",
        "BEGIN:VEVENT",
        f"UID:{uid}@smartinsight.invalid",
        f"DTSTAMP:{sello}",
        f"DTSTART;VALUE=DATE:{inicio}",
        f"DTEND;VALUE=DATE:{fin}",
        f"SUMMARY:{titulo}",
        "CLASS:PRIVATE",
        "TRANSP:TRANSPARENT",
        "END:VEVENT",
        "END:VCALENDAR",
    ]
    enlace = "https://calendar.google.com/calendar/r/eventedit?" + urlencode(
        {
            "action": "TEMPLATE",
            "text": titulo,
            "dates": f"{inicio}/{fin}",
            "stz": ZONA.key,
            "etz": ZONA.key,
        }
    )
    return titulo, enlace, ("\r\n".join(lineas) + "\r\n").encode("utf-8")


# ==============================================================================
# INTERFAZ Y COMPONENTES VISUALES
# ==============================================================================
CSS = """
<style>
:root {--tinta:#142f45;--petroleo:#2457A6;--gris:#526675;--borde:#d7e2e8;}
.stApp {background:#f5f8fa;color:#18364a;}
[data-testid="stHeader"] {background:transparent;}
[data-testid="stToolbar"],[data-testid="stToolbarActions"],[data-testid="stMainMenu"] {display:none;}
[data-testid="stCaptionContainer"] *,[data-testid="stCaptionContainer"],[data-testid="stCaption"] * {color:#4b6271!important;opacity:1;}
.block-container {max-width:1220px;padding-top:2.2rem;padding-bottom:3rem;}
h1,h2,h3 {letter-spacing:-.035em;color:var(--tinta);line-height:1.18}
h1 {font-size:2rem} h2 {font-size:1.55rem} h3 {font-size:1.15rem}
[data-testid="stCaptionContainer"],[data-testid="stCaptionContainer"] p {color:#4b6271;}
[data-testid="stForm"],[data-testid="stVerticalBlockBorderWrapper"] {background-color:white;}
button[kind="primary"],button[kind="primaryFormSubmit"] {background:#2457A6!important;border:1px solid #2457A6!important;color:white!important;}
button[kind="primary"]:hover,button[kind="primaryFormSubmit"]:hover {background:#102E55!important;}
[data-baseweb="tab-list"] {gap:1.2rem;border-bottom:1px solid var(--borde);}
button[data-baseweb="tab"] {color:#425969;padding:.5rem 0;}
button[data-baseweb="tab"][aria-selected=true] {color:#2457A6;font-weight:700;}
[data-baseweb="tab-highlight"] {background:#2457A6!important;}
.metricbox {border:1px solid var(--borde);border-radius:10px;background:white;padding:13px 16px;height:100%;}
.metricbox span,.metricbox small {display:block;color:#4a6271;font-size:.82rem;}
.metricbox b {font-size:1.55rem;font-weight:720;color:#15405a;letter-spacing:-.045em;}
.metricbox small {font-size:.75rem}
</style>
"""


def tarjeta(col, titulo, valor, nota):
    col.markdown(
        f'<div class="metricbox"><span>{escape(titulo)}</span><b>{escape(str(valor))}</b><small>{escape(nota)}</small></div>',
        unsafe_allow_html=True,
    )


def aviso(texto_aviso, tipo="success"):
    st.session_state["aviso"] = (tipo, texto_aviso)
    st.rerun()


def tabla(registros, vacio="Todavía no hay registros para mostrar."):
    if len(registros):
        st.dataframe(pd.DataFrame(registros), hide_index=True, width="stretch")
    else:
        st.caption(vacio)


def registros_asistencia(f):
    campos = "fecha AS Fecha,mes AS Período,funcionario AS Funcionario,rol AS Rol,unidad AS Unidad,hora_entrada AS Entrada,hora_salida AS Salida,estado AS Estado"
    orden = " ORDER BY substr(fecha,7,4)||substr(fecha,4,2)||substr(fecha,1,2) DESC,id DESC"
    if f["rol_sistema"] == "funcionario":
        return leer(f"SELECT {campos} FROM marcas WHERE funcionario=?" + orden, (f["nombre"],))
    if f["rol_sistema"] == "jefe":
        return leer(f"SELECT {campos} FROM marcas WHERE unidad IN (?,?,?)" + orden, UNIDADES_JEFE)
    return leer(f"SELECT {campos} FROM marcas" + orden)


def ficha(f):
    st.subheader("Ficha y saldos")
    st.caption(f"{f['cargo']} · Año {hoy().year} · Días hábiles")
    s = saldos(f, hoy().year)
    cols = st.columns(3)
    tarjeta(
        cols[0],
        "Años de servicio reconocidos",
        f["anios_servicio"],
        f"Feriado anual de {numero(s[VAC]['cupo'])} días",
    )
    for col, clase, titulo in (
        (cols[1], VAC, "Vacaciones disponibles"),
        (cols[2], ADM, "Permiso administrativo disponible"),
    ):
        a = s[clase]
        tarjeta(
            col,
            titulo,
            duracion(a["para_solicitar"]),
            f"{numero(a['usados'])} utilizados · {numero(a['programados'])} programados · {numero(a['reservados'])} en trámite",
        )
    st.subheader("Registro de asistencia")
    a, b = st.columns(2)
    entrada = a.button("Registrar entrada", icon=":material/login:", type="primary")
    salida = b.button("Registrar salida", icon=":material/logout:")
    if entrada or salida:
        try:
            marca(f, entrada)
            aviso("Entrada registrada." if entrada else "Salida registrada en la misma jornada.")
        except ValueError as e:
            st.error(str(e))
    tabla(registros_asistencia(f))


def archivo_widget(a):
    return (a.name, a.getvalue()) if a is not None else None


def etiqueta_solicitud(s):
    return (
        f"{s['id']} · {s['funcionario']} · {CORTOS.get(s['clase'], s['clase'])} · "
        f"{corta(s['fecha_inicio'])} al {corta(s['fecha_termino'])} ({s['estado_op']})"
    )


def selector_solicitud(titulo, filas, key):
    por_id = {s["id"]: s for s in filas}
    ids = list(por_id)
    firma = hashlib.sha256("\0".join(ids).encode()).hexdigest()[:16]
    widget = f"selector_{key}_{firma}"
    memoria = f"ultimo_{key}"
    destino = st.session_state.pop(key, None)
    if destino in por_id:
        st.session_state[widget] = destino
    elif widget not in st.session_state and st.session_state.get(memoria) in por_id:
        st.session_state[widget] = st.session_state[memoria]
    sid = st.selectbox(titulo, ids, format_func=lambda k: etiqueta_solicitud(por_id[k]), key=widget)
    st.session_state[memoria] = sid
    return por_id[sid]


def nueva_solicitud(f):
    clase = st.selectbox("Tipo de solicitud", [VAC, ADM, SG, APL], key="nueva_clase")
    base = None
    inicial = hoy()
    if clase == APL:
        todas = autorizadas(f)
        reservadas = {s["original"] for s in todas if s["estado_op"] in (PEND, JEFE, DEV)}
        aptas = [
            s
            for s in todas
            if s["clase"] in (VAC, APL)
            and es_aprobada(s["estado_op"])
            and s["fecha_inicio"] >= iso(inicial)
            and s["id"] not in reservadas
        ]
        if not aptas:
            st.info("Puedes aplazar un período de vacaciones aprobado que aún no haya comenzado.")
            return
        base = selector_solicitud("Período aprobado que deseas aplazar", aptas, "origen_apl")
        inicial = avanzar_habiles(fecha(base["fecha_termino"]), 1)
        st.caption(
            f"Conserva sus {numero(base['dias_calculados'])} días. Las fechas originales siguen vigentes hasta la aprobación."
        )
    elif clase == SG:
        st.caption(
            "Permiso sin goce de sueldo por motivos particulares. El prototipo admite hasta tres meses calendario continuos."
        )
    elif clase == VAC:
        with closing(get_conn()) as c:
            inicial = primer_inicio_vacaciones(c, f, inicial)
        st.caption("El inicio sugerido corresponde al primer período compatible con tus reservas.")
    elif clase == ADM:
        ocupadas = {
            r["fecha"]
            for r in leer(
                """SELECT d.fecha FROM dias_solicitud d JOIN solicitudes s ON s.id=d.solicitud
                     WHERE s.funcionario=? AND s.estado_op NOT IN (?,?,?,?) AND d.fecha>=?""",
                (f["nombre"], NO, CAMBIO, FECHAS, LIC_NO, iso(inicial)),
            )
        }
        while not habil(inicial) or iso(inicial) in ocupadas:
            inicial += timedelta(days=1)
    clave = clase + (base["id"] if base else "")
    jornada = (
        st.radio("Extensión del permiso", [COMPLETA, AM, PM], horizontal=True) if clase == ADM else COMPLETA
    )
    izquierda, derecha = st.columns(2)
    ini = izquierda.date_input("Fecha de inicio", value=inicial, format="DD/MM/YYYY", key="inicio" + clave)
    sugerido = ini
    if clase in (VAC, APL):
        with closing(get_conn()) as c:
            disponible, fraccion, _ = margen_vacaciones(c, f, ini.year, base["id"] if base else None)
            max_dias, ultimo_dia = maximo_desde(c, f, ini, base["id"] if base else None)
        if base:
            sugerido = avanzar_habiles(ini, max(0, int(base["dias_calculados"]) - 1))
        elif fraccion < 1 and max_dias >= BLOQUE_MIN:
            sugerido = avanzar_habiles(ini if habil(ini) else avanzar_habiles(ini, 1), BLOQUE_MIN - 1)
        bloque = "Sin bloque disponible"
        if max_dias >= BLOQUE_MIN:
            bloque = duracion(max_dias) if max_dias == BLOQUE_MIN else f"10 a {numero(max_dias)} días"
        indicadores(
            (
                (
                    "Disponibles para solicitar",
                    numero(disponible),
                    f"Saldo de {ini.year} tras descontar las solicitudes en trámite",
                ),
                ("Bloque continuo", bloque, "Desde el inicio seleccionado"),
                ("Fraccionables restantes", numero(fraccion), "Máximo de 5 por año en el prototipo"),
            )
        )
        if ultimo_dia:
            st.caption(
                f"Desde el {corta(ini)} puedes programar hasta {duracion(max_dias, 'habil')}, hasta el {corta(ultimo_dia)}, según tu saldo y las fechas ya ocupadas."
            )
            if ultimo_dia.year != ini.year:
                st.caption("El bloque conserva su continuidad al pasar a enero. Cada día se descuenta del saldo del año al que pertenece.")
        else:
            st.caption(
                f"Desde el {corta(ini)} no cabe un período válido con el saldo y las fechas disponibles. Revisa las fechas ocupadas en Calendario."
            )
    elif clase == SG:
        st.info(
            f"Si el período comienza el {corta(ini)}, el último día de un permiso nuevo de tres meses es el {corta(fin_tres_meses(ini))}."
        )
    elif clase == ADM:
        st.caption(f"Saldo administrativo para solicitar · {duracion(saldos(f, ini.year)[ADM]['para_solicitar'])}.")
    fin = (
        ini
        if jornada != COMPLETA
        else derecha.date_input("Fecha de término", value=sugerido, format="DD/MM/YYYY", key="fin" + clave)
    )
    valido = False
    try:
        dias = dias_periodo(clase, ini, fin, jornada)
        with closing(get_conn()) as c:
            validar_permiso(c, f, clase, dias, jornada, base["id"] if base else None)
        st.caption(
            f"Período solicitado · {numero(sum(n for _, n in dias))} días {'corridos' if clase == SG else 'hábiles'}."
        )
        valido = True
    except ValueError as e:
        st.warning(str(e))
    with st.form("sol_" + clave):
        with st.expander("Adjuntar un respaldo opcional"):
            arch = st.file_uploader("Respaldo administrativo", type=["pdf", "jpg", "jpeg", "png"])
        detalle = st.text_area(
            "Motivo del aplazamiento" if clase == APL else "Detalle de la solicitud",
            max_chars=600,
            placeholder="Explica el motivo administrativo de tu solicitud.",
        )
        st.caption(
            "El solicitante, Recursos Humanos y la jefatura de la unidad reciben un aviso al ingresar la solicitud."
        )
        enviar = st.form_submit_button("Enviar a Gestión de Personas", type="primary", disabled=not valido)
    if enviar:
        try:
            sid = crear_solicitud(
                f, clase, ini, fin, detalle, jornada, base["id"] if base else None, archivo_widget(arch)
            )
            aviso(f"{sid} · Solicitud recibida en Recursos Humanos. Los avisos quedaron registrados.")
        except ValueError as exc:
            st.error(str(exc))


def resumen_sol(filas, ver_plazo=False):
    out = []
    for s in filas:
        r = {
            "Solicitud": s["id"],
            "Funcionario": s["funcionario"],
            "Rol": s["rol"],
            "Tipo": s["clase"],
            "Desde": corta(s["fecha_inicio"]),
            "Hasta": corta(s["fecha_termino"]),
            "Días": s["dias_calculados"],
            "Estado": s["estado_op"],
            "Entidad destinataria": s.get("stakeholder") or "—",
            "Referencia de gestión": s.get("referencia") or "—",
        }
        if ver_plazo:
            r.update({"Vence gestión": corta(s.get("vence_gestion")), "Alerta": alerta(s)})
        out.append(r)
    return out


def detalle_solicitud(f, s):
    st.markdown(f"**{s['estado_op']}** · {s['id']}")
    st.write(f"{s['funcionario']} · Rol {s['rol']} · {s['unidad']}")
    st.write(
        f"**Fechas:** {corta(s['fecha_inicio'])} al {corta(s['fecha_termino'])} · {duracion(s['dias_calculados'] or 0)}"
    )
    if s.get("estado_origen") and f["rol_sistema"] in ("funcionario", "rrhh"):
        st.caption(f"Estado consignado en la versión anterior · {s['estado_origen']}")
    if s.get("registro_rrhh"):
        st.caption(f"Cierre de Recursos Humanos · {corta(s['registro_rrhh'])}")
        st.text(s["nota_rrhh"])
    if s.get("ref_derivacion") and s["estado_op"] != ENV and f["rol_sistema"] in ("rrhh", "funcionario"):
        st.caption(
            f"Derivación · {s['entidad_derivacion']} · {s['ref_derivacion']} · {corta(s['derivada_en'])}"
        )
        if s.get("nota_derivacion"):
            st.text(s["nota_derivacion"])
    if s.get("original"):
        st.caption(f"Período de origen · {s['original']}")
    if f["rol_sistema"] == "jefe" and s["clase"] == LIC:
        return
    if s.get("observacion"):
        st.text(s["observacion"])
    if s.get("respuesta") or s.get("responsable"):
        st.caption(
            f"Última gestión · {s.get('responsable') or 'Equipo a cargo'} · {corta(s.get('gestionado'))}"
        )
        if s.get("respuesta"):
            st.info(f"**Observación de la gestión:** {s['respuesta']}")
    if s.get("stakeholder") or s.get("referencia"):
        st.caption(
            f"Última referencia administrativa · {s.get('stakeholder') or '—'} · {s.get('referencia') or '—'}"
        )
    if s["clase"] == LIC:
        st.write(
            f"Folio {s.get('folio') or 'sin dato histórico'} · {s.get('canal') or 'Modalidad por confirmar'}"
        )
        if s.get("emisor"):
            st.caption(f"{s['emisor']} · Emisión {corta(s.get('emision'))}")
        st.write(
            f"Recepción en RR. HH. · {corta(s.get('recepcion'))} | Límite de gestión · {corta(s.get('vence_gestion'))}"
        )
        if s.get("vence_presentacion") and s.get("recepcion"):
            entrega = (
                "En plazo" if fecha(s["recepcion"]) <= fecha(s["vence_presentacion"]) else "Fuera de plazo"
            )
            st.caption(f"Presentación al empleador · {entrega} · Vencimiento {corta(s['vence_presentacion'])}")
    if f["rol_sistema"] in ("funcionario", "rrhh") and s.get("archivo"):
        adj = leer("SELECT nombre,mime,contenido FROM adjuntos WHERE solicitud=?", (s["id"],))
        if adj:
            a = adj[0]
            st.download_button(
                "Descargar comprobante",
                a["contenido"],
                file_name=a["nombre"],
                mime=a["mime"],
                key="adj_" + f["rol_sistema"] + "_" + s["id"],
            )
        else:
            st.caption(
                "El registro anterior contiene el nombre del archivo. El contenido no se guardó en esa versión."
            )


def matriz_turnos(f, inicio, ndias):
    fin = inicio + timedelta(days=ndias - 1)
    personas, planes, ausencias, _, personales = datos_calendario(f, inicio, fin)
    filas = []
    for p in personas:
        fila = {"Funcionario": p["nombre"], "Rol": p["rol"], "Unidad": p["unidad"]}
        for d in rango(inicio, fin):
            k = (p["nombre"], iso(d))
            value = operativo(k, planes, ausencias)
            if k in personales:
                value += f" · Excel: {personales[k]}"
            fila[f"{SEMANA[d.weekday()]} {d:%d/%m}"] = value
        filas.append(fila)
    return filas


def proximos_turnos(f):
    dia = hoy()
    st.subheader("Próximos tres días")
    st.caption(f"{periodo(dia)} · Actualizado a las {ahora():%H:%M} de Chile")
    tabla(matriz_turnos(f, dia, 3))
    with st.expander("Disponibilidad del equipo de mi unidad"):
        final = dia + timedelta(days=2)
        registros = leer(
            """SELECT p.nombre,p.rol,t.fecha,t.estado FROM dotacion p LEFT JOIN turnos_fecha t
                       ON t.funcionario=p.nombre AND t.fecha BETWEEN ? AND ? WHERE p.unidad=? ORDER BY p.nombre""",
            (iso(dia), iso(final), f["unidad"]),
        )
        ausentes = {
            (r["funcionario"], r["fecha"])
            for r in leer(
                """SELECT s.funcionario,d.fecha FROM solicitudes s
                  JOIN dias_solicitud d ON d.solicitud=s.id WHERE unidad=? AND d.fecha BETWEEN ? AND ?
                  AND ((clase=? AND estado_op NOT IN (?,?,?) AND (estado_op!=? OR lower(COALESCE(estado_origen,'')) NOT LIKE '%rechaz%'))
                  OR (clase IN (?,?,?,?) AND estado_op IN (?,?,?,?,?,?)))""",
                (
                    f["unidad"],
                    iso(dia),
                    iso(final),
                    LIC,
                    NO,
                    CAMBIO,
                    LIC_NO,
                    HIST,
                    VAC,
                    ADM,
                    APL,
                    SG,
                    *ESTADOS_APROBADOS,
                ),
            )
        }
        equipo = {}
        for r in registros:
            fila = equipo.setdefault(
                r["nombre"],
                {
                    "Funcionario": r["nombre"],
                    "Rol": r["rol"],
                    **{corta(d): "Sin programar" for d in rango(dia, final)},
                },
            )
            if r["fecha"]:
                fila[corta(r["fecha"])] = (
                    "Revisar cobertura"
                    if (r["nombre"], r["fecha"]) in ausentes
                    else "Turno"
                    if r["estado"] == "Turno"
                    else "Sin programar"
                    if r["estado"] == "Sin programar"
                    else "No disponible"
                )
        tabla(list(equipo.values()))


def excel_personal(f):
    with st.container(border=True):
        st.markdown("### Cargar mi registro de turnos o días libres")
        st.caption(
            "Usa una fila por fecha. El registro personal se muestra junto a la planificación de Gestión de Personas."
        )
        modelo = [
            {"Fecha": hoy() - timedelta(days=2), "Estado": "Libre", "Detalle": "Descanso de ejemplo"},
            {"Fecha": hoy() - timedelta(days=1), "Estado": "Asistió", "Detalle": "Registro de ejemplo"},
        ]
        st.download_button(
            "Descargar plantilla Excel",
            libro_excel({"Registro": modelo}),
            "Plantilla_registro_personal.xlsx",
            XLSX,
        )
        st.caption("Estados admitidos · " + ", ".join(ESTADOS_EXCEL) + ".")
        arch = st.file_uploader("Seleccionar archivo Excel", type=["xlsx"], key="excel_personal")
        if arch:
            try:
                with closing(abrir_excel(arch.getvalue())) as wb:
                    hoja = st.selectbox("Hoja a importar", wb.sheetnames, key="hoja_" + str(arch.file_id))
                    filas = filas_excel(wb, hoja, f)
                st.caption(
                    f"Vista previa · {len(filas)} fechas. Una fecha repetida actualiza tu registro personal."
                )
                tabla([{"Fecha": corta(d), "Estado": e, "Detalle": m} for d, e, m in filas[:12]])
                if st.button("Confirmar importación", type="primary"):
                    n = importar_excel(f, filas)
                    aviso(
                        (
                            "Se actualizó una fecha del registro personal."
                            if n == 1
                            else f"Se actualizaron {n} fechas del registro personal."
                        )
                        if n
                        else "El registro personal ya contiene esas fechas y estados."
                    )
            except (
                ValueError,
                BadZipFile,
                InvalidFileException,
                ParseError,
                SyntaxError,
                KeyError,
                OSError,
                TypeError,
            ) as e:
                st.error(
                    str(e)
                    if isinstance(e, ValueError)
                    else "No se pudo leer este .xlsx. Revisa la plantilla y el archivo."
                )
    filas = leer(
        "SELECT fecha,estado,detalle FROM registro_excel WHERE funcionario=? ORDER BY fecha DESC", (f["nombre"],)
    )
    if filas:
        with st.expander("Mi registro importado", expanded=True):
            tabla([{"Fecha": corta(r["fecha"]), "Estado": r["estado"], "Detalle": r["detalle"]} for r in filas])


def mover_mes(d, salto):
    y, m = divmod(d.year * 12 + d.month - 1 + salto, 12)
    return date(y, m + 1, 1)


def estado_dia(k, planes, ausencias, marcas, personales):
    if k in ausencias:
        return ausencias[k], "ausente", "Solicitud registrada"
    if k in marcas:
        return "Asistió", "confirmado", "Registro de asistencia"
    if k in personales:
        return personales[k], "personal", "Excel personal"
    e = planes.get(k)
    if e:
        estilo = "libre" if e == "Libre" else "planeado" if e == "Turno" else "ausente"
        return ("Turno previsto" if e == "Turno" else e), estilo, "Planificación de Gestión de Personas"
    return "Sin registro", "", "Sin registro"


def calendario_mensual(f):
    dia = hoy()
    mes = st.session_state.get("mes_elegido") or dia.replace(day=1)
    seleccionado = st.session_state.get("cal_dia_seleccionado") or dia
    if seleccionado.year != mes.year or seleccionado.month != mes.month:
        seleccionado = dia if (dia.year == mes.year and dia.month == mes.month) else mes

    st.subheader("Calendario mensual de turnos, ausencias y Google Calendar")
    st.caption(
        f"{f['nombre']} · {ROLES[f['rol_sistema']]} · Selecciona un día para consultar tu jornada y exportar un recordatorio."
    )

    fin = mes.replace(day=calendar.monthrange(mes.year, mes.month)[1])
    _, planes, ausencias, marcas, personales = datos_calendario(f, mes, fin)
    mis_sol = {s["id"]: s for s in autorizadas(f)}
    sol_por_fecha = {}
    for r in leer(
        """SELECT d.fecha,s.id FROM dias_solicitud d JOIN solicitudes s ON s.id=d.solicitud
                  WHERE s.funcionario=? AND d.fecha BETWEEN ? AND ? AND s.estado_op NOT IN (?,?,?,?)
                  ORDER BY (s.clase=?) ASC, s.rowid ASC""",
        (f["nombre"], iso(mes), iso(fin), CAMBIO, NO, FECHAS, LIC_NO, LIC),
    ):
        if r["id"] in mis_sol:
            sol_por_fecha[r["fecha"]] = mis_sol[r["id"]]

    col_izq, col_der = st.columns([1.25, 1], gap="large")

    with col_izq, st.container(border=True, key="si_cal_mes"):
        nav1, nav2, nav3 = st.columns([1, 2.2, 1], vertical_alignment="center")
        if nav1.button("‹", key="mes_anterior", width="stretch", help="Mes anterior"):
            nuevo_mes = mover_mes(mes, -1)
            st.session_state["mes_elegido"] = nuevo_mes
            st.session_state["cal_dia_seleccionado"] = nuevo_mes
            st.rerun()
        nav2.markdown(
            f"<div style='text-align:center;font-weight:750;font-size:1.15rem;color:#142f45;'>{periodo(mes)}</div>",
            unsafe_allow_html=True,
        )
        if nav3.button("›", key="mes_siguiente", width="stretch", help="Mes siguiente"):
            nuevo_mes = mover_mes(mes, 1)
            st.session_state["mes_elegido"] = nuevo_mes
            st.session_state["cal_dia_seleccionado"] = nuevo_mes
            st.rerun()

        if st.button("Volver a hoy", key="mes_hoy"):
            st.session_state.pop("mes_elegido", None)
            st.session_state.pop("cal_dia_seleccionado", None)
            st.rerun()
        with st.container(key="si_cal_semanas"):
            cols_sem = st.columns(7)
            for i, nom_sem in enumerate(SEMANA):
                cols_sem[i].markdown(
                    f"<div style='text-align:center;font-size:.78rem;font-weight:700;color:#47606b;padding:4px 0;'>{nom_sem}</div>",
                    unsafe_allow_html=True,
                )

            for semana in calendar.Calendar(firstweekday=0).monthdayscalendar(mes.year, mes.month):
                cols_d = st.columns(7)
                for idx_d, num in enumerate(semana):
                    if not num:
                        cols_d[idx_d].markdown("<div style='height:42px;'></div>", unsafe_allow_html=True)
                        continue
                    d_celda = mes.replace(day=num)
                    k = (f["nombre"], iso(d_celda))
                    estado_c, _, _ = estado_dia(k, planes, ausencias, marcas, personales)
                    tiene_evento = estado_c != "Sin registro" or iso(d_celda) in sol_por_fecha
                    etiqueta_btn = f"{num}\n•" if tiene_evento else f"{num}"
                    es_sel = d_celda == seleccionado
                    if cols_d[idx_d].button(
                        etiqueta_btn,
                        key=f"cal_btn_{iso(d_celda)}",
                        type="primary" if es_sel else "secondary",
                        width="stretch",
                        help=f"{corta(d_celda)} · {estado_c}",
                    ):
                        st.session_state["cal_dia_seleccionado"] = d_celda
                        st.rerun()

        st.caption("● Punto indicador: día con turno, licencia, vacaciones, permiso o registro.")

    with col_der, st.container(border=True):
        k_sel = (f["nombre"], iso(seleccionado))
        estado_sel, _, fuente_sel = estado_dia(k_sel, planes, ausencias, marcas, personales)
        sol_dia = sol_por_fecha.get(iso(seleccionado))

        st.markdown(
            "<span style='font-size:.72rem;font-weight:750;letter-spacing:.1em;text-transform:uppercase;color:#2457A6;'>DETALLE DE JORNADA / EVENTO</span>",
            unsafe_allow_html=True,
        )
        st.subheader(fecha_larga(seleccionado))
        html(insignia(sol_dia["estado_op"] if sol_dia else estado_sel))

        if sol_dia:
            st.markdown(f"**Motivo / solicitud:** {sol_dia['clase']} ({sol_dia['id']})")
            st.write(
                f"Período: {corta(sol_dia['fecha_inicio'])} al {corta(sol_dia['fecha_termino'])} · {duracion(sol_dia['dias_calculados'] or 0)}"
            )
            if sol_dia.get("observacion"):
                st.caption(sol_dia["observacion"])
        else:
            st.write(f"{estado_sel} · {fuente_sel}")
        evento = evento_del_dia(f, seleccionado, planes, ausencias, personales)
        if evento:
            titulo, enlace, ics = evento
            st.caption(
                f"Recordatorio del día seleccionado · {titulo}. Si cambias las fechas en el hospital, actualiza también tu copia."
            )
            a_ics, a_google = st.columns(2)
            a_ics.download_button(
                "Descargar evento .ics",
                ics,
                f"agenda-{iso(seleccionado)}.ics",
                "text/calendar",
                width="stretch",
            )
            a_google.link_button("Agregar a Google Calendar", enlace, width="stretch")
        else:
            st.caption(
                "Los turnos planificados y los permisos o vacaciones aprobados se pueden exportar al calendario personal."
            )

    detalles = []
    for num in range(1, fin.day + 1):
        d = mes.replace(day=num)
        k = (f["nombre"], iso(d))
        if any(k in mapa for mapa in (planes, ausencias, marcas, personales)):
            detalles.append(
                {
                    "Fecha": corta(d),
                    "Planificación": planes.get(k, "—"),
                    "Ausencia registrada": ausencias.get(k, "—"),
                    "Marca de asistencia": marcas.get(k, "—"),
                    "Excel personal": personales.get(k, "—"),
                }
            )
    with st.expander("Detalle y origen de los registros del mes"):
        tabla(detalles, "Este mes todavía no tiene marcas, solicitudes, turnos ni registros importados.")


def normativa():
    st.subheader("Normativa y plazos")
    with st.expander("Licencias médicas y gestión de plazos", expanded=True):
        st.write(
            "En el sector público, la presentación en papel se cuenta desde el día hábil siguiente al inicio del reposo y vence al tercer día hábil. Gestión de Personas dispone de tres días hábiles siguientes a la recepción para tramitar el formulario en papel."
        )
        st.write(
            "Para una licencia íntegramente electrónica con empleador adscrito, la presentación del funcionario se entiende cumplida al emitirla. Para el empleador el primer día del plazo es el segundo día hábil posterior a la puesta a disposición. El portal permite registrar esa fecha y una referencia de derivación simulada."
        )
        st.caption(
            "El vencimiento genera una alerta para revisión. La autorización médica corresponde a COMPIN o Isapre, según proceda."
        )
        st.markdown(f"[Compendio SUSESO]({SU}) · [D.S. N.º 3, arts. 11, 13 y 69]({REGLAMENTO})")
    with st.expander("Feriado legal por años de servicio y permisos administrativos"):
        st.write(
            "Bajo el Estatuto Administrativo, el feriado anual es de 15 días hábiles con menos de 15 años de servicio reconocidos, de 20 con 15 a 19 años y de 25 desde los 20. El perfil de Marco acredita 16 años en el ejercicio."
        )
        st.write(
            "El permiso administrativo permite solicitar hasta seis días hábiles por año calendario, con goce de remuneraciones, para motivos particulares. Se puede solicitar por días completos o medios días y requiere autorización de la autoridad competente o delegada."
        )
        st.caption(
            "El ejercicio usa los cupos registrados en la ficha y los feriados de Valparaíso. Gestión de Personas debe validar los años reconocidos y las situaciones particulares."
        )
        st.markdown(f"[Estatuto Administrativo, arts. 103, 104, 107, 108 y 109]({ESTATUTO})")
    with st.expander("Bloque de vacaciones y permiso sin goce"):
        st.write(
            "Cuando se fracciona el feriado, el Estatuto Administrativo contempla una fracción de al menos diez días. El prototipo reserva ese bloque y limita los días fraccionables a cinco por año. Los saldos consideran los períodos aprobados y los pendientes de resolución."
        )
        st.write(
            "Para el ensayo, un permiso sin goce por motivos particulares se limita a tres meses calendario continuos. No consume vacaciones ni días administrativos. El artículo 110 contempla un máximo legal distinto para motivos particulares: hasta seis meses en cada año calendario."
        )
        st.markdown(f"[Estatuto Administrativo, arts. 104 y 110]({ESTATUTO})")
    with st.expander("Régimen laboral del ejercicio"):
        st.write(
            "La demostración considera personal público sujeto al Estatuto Administrativo. Si el vínculo se rige por el Código del Trabajo u otro estatuto, Gestión de Personas debe revisar el régimen antes de aplicar estos cupos y plazos."
        )
        st.markdown(f"[Compendio SUSESO]({SU})")


def cobertura(f):
    st.subheader("Cobertura de la unidad")
    cuando = st.date_input("Día de la cobertura", value=hoy(), format="DD/MM/YYYY", key="cob_fecha")
    personas, planes, ausencias, _, _ = datos_calendario(f, cuando, cuando)
    n_turnos = n_disponibles = 0
    huecos = []
    for p in personas:
        k = p["nombre"], iso(cuando)
        estado = operativo(k, planes, ausencias)
        if planes.get(k) == "Turno":
            n_turnos += 1
            if estado == "Turno":
                n_disponibles += 1
            else:
                fraccion = 0.5 if estado in ("Permiso AM", "Permiso PM") else 1
                n_disponibles += 1 - fraccion
                huecos.append(
                    {
                        "Funcionario": p["nombre"],
                        "Rol": p["rol"],
                        "Unidad": p["unidad"],
                        "Ausencia": estado,
                        "Jornada a cubrir": numero(fraccion),
                    }
                )
    cols = st.columns(3)
    tarjeta(cols[0], "Jornadas planificadas", numero(n_turnos), corta(cuando))
    tarjeta(cols[1], "Jornadas disponibles", numero(n_disponibles), "Según turnos y ausencias registradas")
    tarjeta(cols[2], "Jornadas por cubrir", numero(n_turnos - n_disponibles), "Sobre las jornadas planificadas")
    if huecos:
        tabla(huecos)
    elif not n_turnos:
        st.caption("Sin turnos planificados para la fecha seleccionada.")
    st.markdown("### Calendario consolidado de cinco días")
    st.caption(f"Desde {corta(cuando)} · Actualizado a las {ahora():%H:%M} de Chile")
    tabla(matriz_turnos(f, cuando, 5))


def recepcion_licencia_rrhh(f):
    with st.expander("Registrar recepción de una licencia ya emitida"):
        st.caption("Usa el comprobante de una licencia ficticia emitida fuera del portal.")
        personas = leer("SELECT id,nombre FROM funcionarios WHERE rol_sistema='funcionario' ORDER BY nombre")
        if not personas:
            st.info("No hay titulares clínicos registrados.")
            return
        por_id = {r["id"]: r["nombre"] for r in personas}
        canal = st.radio("Canal de la licencia recibida", (PAPEL, LME), horizontal=True, key="rc_canal")
        with st.form("recepcion_rrhh", clear_on_submit=True):
            titular = st.selectbox("Titular de la licencia", list(por_id), format_func=por_id.get)
            izq, der = st.columns(2)
            folio = izq.text_input("Folio emitido", max_chars=80)
            emisor = der.text_input("Entidad emisora", max_chars=120)
            ini = izq.date_input("Inicio del reposo", format="DD/MM/YYYY")
            fin = der.date_input("Fin del reposo", format="DD/MM/YYYY")
            emision = izq.date_input("Emisión del comprobante", max_value=hoy(), format="DD/MM/YYYY")
            dispo = (
                der.date_input("Puesta a disposición", max_value=hoy(), format="DD/MM/YYYY")
                if canal == LME
                else None
            )
            archivo = st.file_uploader("Comprobante de licencia emitida", type=["pdf", "png", "jpg", "jpeg"])
            guardar = st.form_submit_button("Registrar recepción", type="primary")
        if guardar:
            try:
                sid = registrar_licencia_recibida(
                    f,
                    titular,
                    ini,
                    fin,
                    "Recepción administrativa",
                    archivo=archivo_widget(archivo),
                    folio=folio,
                    emisor=emisor,
                    emision=emision,
                    canal=canal,
                    disposicion=dispo,
                )
                aviso(f"{sid} · Recepción registrada. El titular ya puede consultar su licencia.")
            except ValueError as e:
                st.error(str(e))


def bandeja(f):
    rrhh = f["rol_sistema"] == "rrhh"
    st.subheader("Bandeja de Gestión de Personas" if rrhh else "Solicitudes de la unidad")
    todas_base = autorizadas(f)

    # CAJA DE CONTROL EN PANEL BANDEJA DE SOLICITUDES (PERFIL RECURSOS HUMANOS)
    if rrhh:
        pendientes_cnt = sum(1 for x in todas_base if opciones_gestion("rrhh", x))
        lic_cnt = sum(1 for x in todas_base if x["clase"] == LIC)
        aprob_cnt = sum(1 for x in todas_base if es_aprobada(x["estado_op"]))
        deriv_cnt = sum(1 for x in todas_base if x.get("derivada_en") or x["estado_op"] == ENV)
        with st.container(border=True, key="si_rrhh_inbox_box"):
            html(
                '<div class="si-inbox-header">'
                '<div><span class="si-sobre" style="margin-bottom:.2rem!important;">MÓDULO DE GESTIÓN DE PERSONAS · HEP</span>'
                '<h3 style="margin:0;font-size:1.22rem;">Caja de Control · Bandeja de Solicitudes</h3>'
                '<p style="margin:.25rem 0 0;color:#425c63;font-size:.86rem;">'
                "Consolida licencias médicas, feriados legales y permisos administrativos. "
                "Para gestionar cualquier expediente, selecciona la <b>Entidad / Unidad destinataria</b>, completa la "
                "<b>Referencia de derivación simulada</b> (obligatoria) y registra tu <b>Observación de la gestión</b>.</p></div>"
                "</div>"
            )
            bx1, bx2, bx3, bx4 = st.columns(4)
            tarjeta(bx1, "Pendientes de gestión", pendientes_cnt, "Requieren resolución de RR. HH.")
            tarjeta(bx2, "Licencias médicas", lic_cnt, "Total registradas en el hospital")
            tarjeta(bx3, "Aprobadas (Lic. / Vac. / Perm.)", aprob_cnt, "Resoluciones aprobadas")
            tarjeta(bx4, "Derivadas / Tramitadas", deriv_cnt, "Con referencia registrada")

    if rrhh:
        recepcion_licencia_rrhh(f)
    a, b = st.columns([4, 1], vertical_alignment="bottom")
    ver = a.radio(
        "Ver solicitudes",
        ["Todas", "Licencias médicas", "Vacaciones y permisos"],
        horizontal=True,
        key="grupo_" + f["rol_sistema"],
    )
    if b.button("Actualizar", icon=":material/refresh:", key="act_bandeja"):
        st.rerun()

    lista = list(todas_base)
    if ver != "Todas":
        lista = [s for s in lista if (s["clase"] == LIC) == (ver == "Licencias médicas")]

    if rrhh:
        f_col1, f_col2, f_col3 = st.columns([2.2, 1.3, 1.1])
        q_rrhh = f_col1.text_input(
            "Buscar en la caja de solicitudes",
            placeholder="Filtrar por funcionario, ID, fecha (ej. 26/11/2026) o entidad...",
            key="rrhh_busqueda_box",
        ).strip()
        est_filtro = f_col2.selectbox(
            "Filtrar por estado",
            [
                "Todos los estados",
                "Solo pendientes",
                LIC_OK,
                LIC_NO,
                VAC_OK,
                ADM_OK,
                APL_OK,
                SG_OK,
                ENV,
                JEFE,
                DEV,
                NO,
            ],
            key="rrhh_filtro_estado",
        )
        usar_fecha = f_col3.checkbox("Filtrar por fecha", key="rrhh_usar_fecha")
        fecha_filtro = None
        if usar_fecha:
            fecha_filtro = f_col3.date_input(
                "Fecha solicitada",
                value=hoy(),
                format="DD/MM/YYYY",
                key="rrhh_fecha_exacta",
                label_visibility="collapsed",
            )
        if q_rrhh:
            lista = buscar(lista, q_rrhh)
        if est_filtro == "Solo pendientes":
            lista = [s for s in lista if opciones_gestion("rrhh", s)]
        elif est_filtro != "Todos los estados":
            lista = [
                s
                for s in lista
                if (APROBACION.get(s["clase"], OK) if s["estado_op"] == OK else s["estado_op"]) == est_filtro
            ]
        if usar_fecha and fecha_filtro:
            iso_f = iso(fecha_filtro)
            lista = [s for s in lista if s["fecha_inicio"] <= iso_f <= s["fecha_termino"]]

    if rrhh and ver == "Licencias médicas":
        orden = {
            "Plazo vencido": 0,
            "Vence hoy": 1,
            "Próximo vencimiento": 2,
            "En plazo": 3,
            "Recepción por confirmar": 4,
            "Licencia aprobada": 5,
        }
        lista.sort(key=lambda s: (orden.get(alerta(s), 6), s["vence_gestion"] or "9999"))

    tabla(resumen_sol(lista, rrhh), "No hay solicitudes que coincidan con el filtro aplicado.")
    if not lista:
        return

    s = selector_solicitud("Seleccionar solicitud para gestionar", lista, "gest_" + f["rol_sistema"])
    if not rrhh and s["clase"] != LIC:
        s.update(
            leer("SELECT observacion,respuesta,responsable,gestionado FROM solicitudes WHERE id=?", (s["id"],))[
                0
            ]
        )

    with st.container(border=True, key="si_mesa_de_gestion"):
        if rrhh:
            st.subheader("Mesa de gestión")
            st.caption(siguiente_gestion(s))
        detalle_solicitud(f, s)
        acciones = opciones_gestion(f["rol_sistema"], s)
        if f["nombre"] == s["funcionario"] and not rrhh:
            acciones = []
        if not acciones:
            if not rrhh and s["clase"] == LIC:
                st.caption("Visible para organizar la cobertura. Gestión de Personas tramita la licencia.")
            else:
                st.success(f"Expediente cerrado en estado **{s['estado_op']}**.")
            return

        nombres = {
            LIC_OK: "Licencia aprobada · registrar resolución externa",
            VAC_OK: "Vacaciones aprobadas",
            ADM_OK: "Permiso aprobado",
            APL_OK: "Aplazamiento aprobado",
            LIC_NO: "Licencia rechazada · registrar resolución externa",
            SG_OK: "Permiso sin goce aprobado",
            CONSTANCIA: APROBACION.get(s["clase"], OK) + " · registrar cierre",
            JEFE: "Validar y enviar a jefatura",
            REV: "Iniciar revisión",
            DEV: "Solicitar antecedentes",
            ENV: "Registrar derivación externa / interna",
            OK: "Aprobar permiso o vacaciones",
            NO: "Rechazar con motivo",
            FECHAS: "Solicitar otras fechas por necesidades del servicio",
        }
        accion = st.selectbox(
            "Resolución / Acción disponible",
            acciones,
            format_func=lambda x: nombres.get(x, x),
            key="accion_" + s["id"],
        )
        if accion == FECHAS:
            st.caption(
                "Indica el motivo y las fechas que propones. La solicitud de cambio de fechas conserva el derecho a feriado."
            )

        with st.form(f"resolver_{s['id']}_{accion}_{s['revision']}"):
            recep = dispo = None
            canal = PAPEL
            origen_previo = None

            if accion in (JEFE, APL_OK) and s["clase"] == APL and not s["original"]:
                periodos = leer(
                    """SELECT * FROM solicitudes WHERE funcionario=? AND clase IN (?,?)
                              AND estado_op IN (?,?,?,?,?,?) AND fecha_inicio>=? AND fecha_inicio<? ORDER BY fecha_inicio""",
                    (s["funcionario"], VAC, APL, *ESTADOS_APROBADOS, iso(hoy()), s["fecha_inicio"]),
                )
                if periodos:
                    origen_previo = selector_solicitud(
                        "Vincular el período aprobado del registro anterior", periodos, "antiguo_" + s["id"]
                    )["id"]
                else:
                    st.caption(
                        "El aplazamiento anterior requiere identificar un período aprobado para poder validarse."
                    )

            if accion == "Confirmar recepción histórica":
                st.caption("Usa la fecha del comprobante anterior para calcular el plazo correspondiente.")
                recep = st.date_input(
                    "Fecha de recepción acreditada", value=None, max_value=hoy(), format="DD/MM/YYYY"
                )
                canal = st.selectbox("Modalidad histórica", [PAPEL, LME])
                dispo = st.date_input(
                    "Puesta a disposición si fue electrónica", value=None, max_value=hoy(), format="DD/MM/YYYY"
                )

            entidad_val = ""
            ref = ""
            if rrhh:
                # RECUADRO DE REFERENCIA DE DERIVACIÓN SIMULADA Y ENTIDAD DESTINATARIA
                with st.container(border=True):
                    st.markdown("#### 📋 Referencia de derivación simulada y entidad destinataria")
                    st.caption("Identifica quién recibe la gestión y escribe la referencia del documento.")
                    c_stk, c_ref = st.columns([1.05, 1.35])
                    vinculada = s.get("entidad_derivacion")
                    if accion in (LIC_OK, LIC_NO) and vinculada in ENTIDADES_DESTINATARIAS[:2]:
                        entidad_val = vinculada
                        c_stk.text_input("Entidad que emitió la resolución", value=vinculada, disabled=True)
                    else:
                        entidad_val = c_stk.selectbox(
                            "Entidad / Unidad destinataria *",
                            ENTIDADES_DESTINATARIAS[:2]
                            if accion in (ENV, LIC_OK, LIC_NO)
                            else ENTIDADES_DESTINATARIAS,
                            index=None,
                            placeholder="Selecciona el actor destinatario",
                        )
                    ref = c_ref.text_input(
                        "Referencia de la resolución *"
                        if accion in (LIC_OK, LIC_NO)
                        else "Referencia de derivación simulada *",
                        value="",
                        max_chars=140,
                        placeholder="Ej. ORD-RRHH-2026-104 · Derivado a COMPIN / Remuneraciones",
                    )

            nota = st.text_area(
                "Observación de la gestión *",
                value="",
                max_chars=500,
                height=85,
                placeholder="Registra el fundamento técnico, validación documental o resolución aplicada...",
            )
            guardar = st.form_submit_button("Guardar gestión y resolución", type="primary")

        if guardar:
            try:
                resolver(
                    f,
                    s["id"],
                    accion,
                    nota,
                    ref,
                    recep,
                    canal,
                    dispo,
                    origen_previo,
                    entidad_dest=entidad_val,
                    revision=s["revision"],
                )
                aviso(
                    f"{s['id']} · Se guardó la resolución '{accion}' y el funcionario ya puede consultar su estado."
                )
            except ValueError as e:
                st.error(str(e))


def planificacion(f):
    st.subheader("Planificación de turnos y ausencias")
    inicio = st.date_input("Primer día de la vista", value=hoy(), format="DD/MM/YYYY")
    dias = list(rango(inicio, inicio + timedelta(days=4)))
    personas, planes, ausencias, _, _ = datos_calendario(f, dias[0], dias[-1])
    filas = []
    for p in personas:
        fila = {"Funcionario": p["nombre"], "Rol": p["rol"], "Unidad": p["unidad"]}
        fila.update({corta(d): planes.get((p["nombre"], iso(d)), "Sin programar") for d in dias})
        filas.append(fila)
    st.caption(
        "Edita el plan de base en la tabla superior. Debajo verás la vista consolidada con las vacaciones, licencias y permisos solicitados o aprobados."
    )
    key = "plan_" + iso(inicio)
    if key not in st.session_state:
        st.session_state[key] = filas
        st.session_state["revision_" + key] = st.session_state.get("revision_" + key, 0) + 1
    base = st.session_state[key]
    with st.form("edicion_" + key):
        editado = st.data_editor(
            pd.DataFrame(base),
            column_config={
                corta(d): st.column_config.SelectboxColumn(corta(d), options=ESTADOS_PLAN, required=True)
                for d in dias
            },
            disabled=["Funcionario", "Rol", "Unidad"],
            hide_index=True,
            width="stretch",
            key=f"tabla_{key}_{st.session_state['revision_' + key]}",
        )
        guardar = st.form_submit_button("Guardar turnos", type="primary")
    if guardar:
        cambios = [
            (registro["Funcionario"], iso(d), registro[corta(d)], editado.iloc[i][corta(d)])
            for i, registro in enumerate(base)
            for d in dias
            if registro[corta(d)] != editado.iloc[i][corta(d)]
        ]
        try:
            editar_turnos(f, cambios)
            del st.session_state[key]
            aviso(f"Planificación guardada · {len(cambios)} turnos modificados.")
        except ValueError as e:
            st.error(str(e))
    if st.button("Recargar planificación"):
        del st.session_state[key]
        aviso("Se cargó la última planificación.")

    st.markdown("### Vista consolidada (Turnos + Vacaciones / Licencias / Permisos)")
    tabla(matriz_turnos(f, inicio, 5))


def dotacion(f):
    st.subheader("Años de servicio y saldos")
    anio = st.number_input("Año de consulta", min_value=2000, max_value=2100, value=hoy().year, step=1)
    filas = []
    with closing(get_conn()) as c:
        for p in c.execute("SELECT * FROM funcionarios ORDER BY nombre").fetchall():
            s = saldos_con_reservas(c, p, anio)
            filas.append(
                {
                    "Funcionario": p["nombre"],
                    "Rol": ROLES.get(p["rol_sistema"], p["cargo"]),
                    "Unidad": p["unidad"],
                    "Años reconocidos": p["anios_servicio"],
                    "Feriado anual": s[VAC]["cupo"],
                    "Vac. utilizadas": s[VAC]["usados"],
                    "Vac. programadas": s[VAC]["programados"],
                    "Vac. en trámite": s[VAC]["reservados"],
                    "Vacaciones disponibles": s[VAC]["para_solicitar"],
                    "Permisos utilizados": s[ADM]["usados"],
                    "Permisos programados": s[ADM]["programados"],
                    "Permisos en trámite": s[ADM]["reservados"],
                    "Permisos disponibles": s[ADM]["para_solicitar"],
                }
            )
    tabla(filas)


def reportes(f):
    st.subheader("Reportes y respaldos")
    st.caption("El archivo Excel reúne la asistencia, la planificación y las solicitudes administrativas.")
    if st.button("Preparar reporte Excel"):
        planes = leer(
            "SELECT t.funcionario AS Funcionario,p.rol AS Rol,p.unidad AS Unidad,t.fecha AS Fecha,t.estado AS Estado FROM turnos_fecha t JOIN dotacion p ON p.nombre=t.funcionario ORDER BY t.fecha,t.funcionario"
        )
        datos = libro_excel(
            {
                "Asistencia": registros_asistencia(f),
                "Turnos": planes,
                "Licencias_Permisos": resumen_sol(autorizadas(f), True),
            }
        )
        st.download_button("Descargar reporte consolidado", datos, "SmartInsight_reporte.xlsx", XLSX)
    with st.expander("Almacenamiento y copia de seguridad"):
        st.write(
            "La base SQLite guarda registros y comprobantes en el equipo que ejecuta Streamlit. La primera apertura de cada día crea una copia íntegra. En este prototipo las copias diarias se conservan durante 30 días y se rotan al usar la aplicación."
        )
        st.code(str(DB), language=None)
        st.caption(f"Directorio de copias · {COPIAS}")
        if st.button("Respaldar cambios de hoy"):
            try:
                destino = copia_diaria(forzar=True)
                st.success(f"Copia actualizada · {destino.name}")
            except (OSError, sqlite3.Error) as e:
                st.error(f"No se pudo crear la copia. Revisa los permisos del directorio. {e}")
@st.cache_resource
def preparar_base(ruta):
    inicializar()
    return str(ruta)


def turnos_personales(f):
    proximos_turnos(f)
    excel_personal(f)


def asistencia_unidad(f):
    st.subheader("Asistencia de la unidad")
    tabla(registros_asistencia(f))


# ==============================================================================
# ACCESO DE DEMOSTRACIÓN, GUÍA Y NAVEGACIÓN POR ROL
# ==============================================================================
HOSPITAL = "Hospital Dr. Eduardo Pereira Ramírez"
ROLES_ACCESO = {**ROLES, "rrhh": "Recursos Humanos"}
DIAS = ("lunes", "martes", "miércoles", "jueves", "viernes", "sábado", "domingo")
INICIOS = {"funcionario": "Mi jornada", "jefe": "Mi servicio", "rrhh": "Gestión de personas"}
NAVEGACION = {
    "funcionario": (
        ("inicio", "Mi jornada", "space_dashboard"),
        ("solicitudes", "Solicitudes", "description"),
        ("turnos", "Turnos y días libres", "view_week"),
        ("calendario", "Calendario y Google", "calendar_month"),
        ("ficha", "Ficha y asistencia", "badge"),
        ("normativa", "Normativa y plazos", "menu_book"),
    ),
    "jefe": (
        ("inicio", "Mi servicio", "space_dashboard"),
        ("cobertura", "Cobertura", "groups"),
        ("bandeja", "Solicitudes de la unidad", "inbox"),
        ("calendario", "Calendario y Google", "calendar_month"),
        ("asistencia", "Asistencia", "how_to_reg"),
    ),
    "rrhh": (
        ("inicio", "Gestión de personas", "space_dashboard"),
        ("bandeja", "Bandeja de solicitudes", "inbox"),
        ("plan", "Planificación de turnos", "calendar_month"),
        ("dotacion", "Dotación y saldos", "groups"),
        ("reportes", "Reportes y respaldos", "inventory_2"),
    ),
}
NUEVA, DETALLE, LICENCIAS = "Nueva solicitud", "Detalle de solicitudes", "Mis licencias médicas"


def html(texto_html):
    st.html(texto_html)


def texto(valor):
    return escape(str(valor), quote=True)


def marca_portal():
    return (
        '<div class="si-marca"><span aria-hidden="true" class="si-signo"><i></i><i></i><i></i></span>'
        '<span>Smart<span class="si-marca-fin">Insight</span></span></div>'
    )


def fecha_larga(dia):
    return f"{DIAS[dia.weekday()].capitalize()} {dia.day} de {MESES[dia.month - 1]} de {dia.year}"


@st.cache_resource
def preparar_accesos(ruta):
    preparar_base(ruta)
    usuarios = {r[0]: r[2] for r in CUENTAS}
    usuarios.update({"recursos.humanos": "rrhh", "franchesca.hernandez": "rrhh"})
    accesos = {}
    nombres_antiguos_rrhh = ("Ejec. Franchesca Hernández", "Ejec. Franchesca H.")
    with escritura() as db:
        db.execute(
            """UPDATE funcionarios SET nombre='Recursos Humanos', cargo='Encargado/a de Recursos Humanos'
               WHERE rol_sistema='rrhh'"""
        )

        db.execute(
            """INSERT OR IGNORE INTO dotacion(nombre, rol, unidad)
               VALUES('Recursos Humanos', 'Encargado/a de Recursos Humanos', 'Subdirección Gestión de Personas')"""
        )
        for viejo in nombres_antiguos_rrhh:
            db.execute(
                """INSERT OR IGNORE INTO turnos_fecha(funcionario, fecha, estado)
                   SELECT 'Recursos Humanos', fecha, estado FROM turnos_fecha WHERE funcionario=?""",
                (viejo,),
            )
            db.execute("DELETE FROM turnos_fecha WHERE funcionario=?", (viejo,))
            db.execute("DELETE FROM dotacion WHERE nombre=?", (viejo,))
            db.execute("UPDATE solicitudes SET funcionario='Recursos Humanos' WHERE funcionario=?", (viejo,))
            db.execute("UPDATE marcas SET funcionario='Recursos Humanos' WHERE funcionario=?", (viejo,))

        cuentas = db.execute(
            """SELECT c.usuario, c.sal, c.verificador, f.rol_sistema AS rol
               FROM cuentas c JOIN funcionarios f ON f.id=c.funcionario_id
               ORDER BY (c.usuario='recursos.humanos') DESC, c.usuario"""
        ).fetchall()
        for cuenta_row in cuentas:
            usuario, rol = cuenta_row["usuario"], cuenta_row["rol"]
            if rol not in ROLES_ACCESO or usuarios.get(usuario) != rol:
                continue
            huella = hashlib.pbkdf2_hmac("sha256", CLAVE_DEMO.encode(), cuenta_row["sal"], 600_000)
            if cuenta_row["verificador"] != huella:
                db.execute("UPDATE cuentas SET verificador=? WHERE usuario=?", (huella, usuario))
            accesos.setdefault(rol, usuario)
    return accesos


def franja_superior(sesion=False):
    identidad = f'<span class="si-hospital">{texto(HOSPITAL)}</span>'
    if not sesion:
        identidad = marca_portal() + identidad
    html(
        f'<header class="si-franja"><div>{identidad}</div>'
        '<span class="si-demo">Prototipo académico · Acceso en dos pasos</span></header>'
    )


def calendario_acceso(dia):
    lunes = dia - timedelta(days=dia.weekday())
    celdas = []
    for n in range(7):
        f_cel = lunes + timedelta(days=n)
        actual = ' class="es-hoy" aria-current="date"' if f_cel == dia else ""
        celdas.append(f"<li{actual}><span>{SEMANA[n]}</span><b>{f_cel.day:02d}</b></li>")
    html(
        '<section class="si-portada" aria-label="Portal de gestión de personas">'
        '<div class="si-contorno" aria-hidden="true"></div>'
        '<div class="si-portada-txt"><p class="si-sobre">Valparaíso · Chile</p>'
        "<h2>Gestión de<br><em>personas.</em></h2>"
        "<p>Consulta tus licencias, solicita permisos y revisa la cobertura de los turnos del hospital.</p></div>"
        '<div class="si-semana-portada"><div><strong>Semana actual</strong>'
        f"<span>{texto(periodo(dia))}</span></div><ol>{''.join(celdas)}</ol>"
        f"<p>Hoy · {texto(fecha_larga(dia))}</p></div></section>"
    )


def completar_acceso_demo(rut_valor, clave_valor):
    st.session_state["si_login_rut_input"] = rut_valor
    st.session_state["si_login_pass_input"] = clave_valor


def acceso(accesos):
    franja_superior()
    with st.container(key="si_acceso"):
        izq, der = st.columns([1.05, 0.95], gap="small", vertical_alignment="center")
        with izq:
            calendario_acceso(hoy())

        with der, st.container(key="si_formulario"):
            if not accesos:
                st.error("No se encontraron cuentas de demostración en esta base.")
                return

            reto = st.session_state.get("si_verificacion_demo")
            if reto and (time.time() >= reto["vence"] or accesos.get(reto["rol"]) != reto["usuario"]):
                st.session_state.pop("si_verificacion_demo", None)
                reto = None
                st.session_state["si_aviso_acceso"] = (
                    "La verificación dejó de estar vigente. Elige tu perfil y pulsa Continuar para recibir otro código."
                )
            if reto is None:
                html('<p class="si-sobre" style="margin-bottom:.25rem!important;">ACCESO A LA PLATAFORMA</p>')
                html('<h1 class="si-titulo-acceso">Entra a SmartInsight</h1>')
                st.caption("Accede a tu jornada de trabajo en el Hospital Dr. Eduardo Pereira Ramírez.")
                html(
                    '<p class="si-login-hint">Ingresa el usuario o RUT de la cuenta. '
                    "El sistema identificará automáticamente el perfil.</p>"
                )
                mensaje = st.session_state.pop("si_aviso_acceso", None)
                if mensaje:
                    st.warning(mensaje)

                usuario_input = st.text_input(
                    "Usuario / RUT",
                    placeholder="Ej. 16.482.910-4 o marco.munoz",
                    key="si_login_rut_input",
                )
                clave = st.text_input(
                    "Contraseña",
                    type="password",
                    placeholder="Ingresa tu contraseña",
                    autocomplete="current-password",
                    key="si_login_pass_input",
                )

                if st.button("Continuar →", type="primary", width="stretch"):
                    entrada_limpia = usuario_input.strip()
                    if not entrada_limpia:
                        st.error("Ingresa un usuario o RUT válido para continuar.")
                    elif not clave:
                        st.error("Ingresa tu contraseña para continuar a la verificación de identidad.")
                    else:
                        mapa_ruts = {
                            normal_rut(v): (k, accesos[k]) for k, v in RUTS_DEMO.items() if k in accesos
                        }
                        mapa_usuarios = {v.lower(): (k, v) for k, v in accesos.items()}
                        parte_principal = entrada_limpia.split("·")[0].strip()

                        if normal_rut(parte_principal) in mapa_ruts:
                            rol_detectado, usr_objetivo = mapa_ruts[normal_rut(parte_principal)]
                        elif parte_principal.lower() in mapa_usuarios:
                            rol_detectado, usr_objetivo = mapa_usuarios[parte_principal.lower()]
                        else:
                            rol_detectado, usr_objetivo = "", parte_principal

                        if parte_principal.lower() == "recursos.humanos" and "rrhh" in accesos:
                            rol_detectado, usr_objetivo = "rrhh", accesos["rrhh"]
                        try:
                            if rol_detectado and autenticar(usr_objetivo, clave):
                                st.session_state["si_verificacion_demo"] = nueva_verificacion_demo(
                                    usr_objetivo, rol_detectado
                                )
                                st.rerun()
                            else:
                                st.error("Revisa el usuario o RUT y la contraseña.")
                        except (ValueError, OSError, sqlite3.Error) as exc:
                            st.error(str(exc))

                with st.expander("Accesos de prueba", expanded=True):
                    st.caption(
                        "Selecciona un perfil para completar el acceso. Solo para pruebas con datos ficticios."
                    )
                    perfiles_demo = [
                        (
                            r_code,
                            ROLES_ACCESO[r_code],
                            "recursos.humanos" if r_code == "rrhh" else accesos[r_code],
                            RUTS_DEMO[r_code],
                        )
                        for r_code in ("funcionario", "jefe", "rrhh")
                        if r_code in accesos
                    ]
                    for idx_fila in range(0, len(perfiles_demo), 2):
                        cols_cards = st.columns(2)
                        for idx_col, (r_code, r_tit, r_usr, r_rut) in enumerate(
                            perfiles_demo[idx_fila : idx_fila + 2]
                        ):
                            with cols_cards[idx_col]:
                                etiqueta_card = (
                                    f"**{r_tit}**  \nRUT: {r_rut} ({r_usr})  \nContraseña: {CLAVE_DEMO}"
                                )
                                st.button(
                                    etiqueta_card,
                                    key=f"btn_demo_{r_code}",
                                    width="stretch",
                                    on_click=completar_acceso_demo,
                                    args=(r_rut, CLAVE_DEMO),
                                )

                html(
                    '<p class="si-login-footer">Prototipo demostrativo · Los accesos muestran datos ficticios.</p>'
                )
            else:
                st.subheader("Verifica tu acceso")
                st.caption(f"{ROLES_ACCESO[reto['rol']]} · El código de esta sesión dura cinco minutos.")
                st.markdown("**Código de demostración**")
                st.code(reto["codigo"], language=None)
                with st.form("si_verificar", border=False):
                    codigo = st.text_input(
                        "Código de verificación",
                        max_chars=6,
                        placeholder="Copia los seis dígitos de arriba",
                        autocomplete="off",
                    )
                    enviar = st.form_submit_button("Verificar e ingresar", type="primary", width="stretch")
                if enviar:
                    try:
                        if verificar_acceso(reto, codigo):
                            st.session_state.pop("si_verificacion_demo", None)
                            st.session_state.update(
                                si_usuario_verificado=reto["usuario"],
                                si_pagina="inicio",
                                si_tour_activo=True,
                                si_tour_paso=0,
                            )
                            st.rerun()
                        faltan = 3 - reto["intentos"]
                        st.error(
                            f"El código es incorrecto. Copia los seis dígitos de arriba. "
                            f"{'Queda un intento.' if faltan == 1 else 'Quedan dos intentos.'}"
                        )
                    except ValueError as exc:
                        st.session_state.pop("si_verificacion_demo", None)
                        st.session_state["si_aviso_acceso"] = str(exc)
                        st.rerun()
                    except (OSError, sqlite3.Error) as exc:
                        st.error(str(exc))
                if st.button("Volver al ingreso"):
                    st.session_state.pop("si_verificacion_demo", None)
                    st.rerun()


def pasos_guia_rol(rol):
    return {
        "funcionario": (
            (
                "Solicita vacaciones y permisos",
                "En Solicitudes puedes pedir vacaciones, días administrativos, permisos sin goce y aplazamientos. Verás el saldo y el máximo disponible antes de enviar.",
            ),
            (
                "Consulta tus licencias médicas",
                "En Mis licencias médicas revisa los días de reposo, el estado y el comprobante de las licencias ya emitidas y recibidas por Recursos Humanos.",
            ),
            (
                "Revisa tu respuesta",
                "En Mis avisos encontrarás las decisiones de tu expediente. En Calendario puedes exportar turnos y días aprobados como recordatorios personales.",
            ),
        ),
        "jefe": (
            (
                "Consulta la cobertura",
                "Revisa los turnos y las ausencias de tus unidades para organizar el servicio.",
            ),
            (
                "Decide sobre el período",
                "Recibirás un aviso al ingreso y otro cuando Recursos Humanos derive el expediente. En Solicitudes de la unidad puedes aprobar, rechazar un permiso o proponer otras fechas para vacaciones.",
            ),
            (
                "Comunica tu decisión",
                "Escribe una observación antes de guardar. El solicitante y Recursos Humanos reciben un aviso. Los antecedentes médicos quedan con su titular y Recursos Humanos.",
            ),
        ),
        "rrhh": (
            (
                "Revisa la bandeja",
                "Busca por fecha, folio o estado. Comprueba saldos y deriva los permisos a la jefatura de la unidad.",
            ),
            (
                "Registra una licencia ya emitida",
                "Registra su recepción, los días de reposo y el comprobante. Identifica a la entidad destinataria y registra la resolución que comunica COMPIN o la Isapre.",
            ),
            (
                "Cierra y notifica",
                "Deja constancia de la aprobación de jefatura con una referencia y observación. En Mis avisos puedes comprobar el estado de entrega del correo.",
            ),
        ),
    }[rol]


def cerrar_ventana_guia():
    st.session_state["si_tour_activo"] = False
    st.session_state.pop("si_tour_paso", None)


def cambiar_paso_guia(paso):
    st.session_state["si_tour_paso"] = paso


@st.dialog("Guía del perfil", on_dismiss=cerrar_ventana_guia)
def ventana_guia(rol):
    pasos = pasos_guia_rol(rol)
    indice = st.session_state.get("si_tour_paso", 0)
    titulo, descripcion = pasos[indice]
    st.caption(f"{ROLES_ACCESO[rol]} · Paso {indice + 1} de {len(pasos)}")
    st.progress((indice + 1) / len(pasos))
    st.subheader(titulo)
    st.write(descripcion)
    salir, atras, avance = st.columns(3)
    if salir.button("Salir", width="stretch"):
        cerrar_ventana_guia()
        st.rerun()
    atras.button("Atrás", disabled=indice == 0, on_click=cambiar_paso_guia, args=(indice - 1,), width="stretch")
    if indice < len(pasos) - 1:
        avance.button(
            "Siguiente", on_click=cambiar_paso_guia, args=(indice + 1,), type="primary", width="stretch"
        )
    elif avance.button("Finalizar", type="primary", width="stretch"):
        cerrar_ventana_guia()
        st.rerun()


def ir(pagina, ajustes=None):
    st.session_state["si_pagina"] = pagina
    if ajustes:
        st.session_state.update(ajustes)


def boton_destino(titulo, pagina, clave, icono, ajustes=None, principal=False):
    if st.button(
        titulo,
        key=clave,
        icon=f":material/{icono}:",
        width="stretch",
        type="primary" if principal else "secondary",
    ):
        ir(pagina, ajustes)
        st.rerun()


def cerrar_sesion(f):
    with escritura() as db:
        registrar(db, f, "Cierre de sesión", "Salida del portal")
    st.session_state.clear()


def nombre_visible(f):
    return ROLES_ACCESO["rrhh"] if f["rol_sistema"] == "rrhh" else f["nombre"]


def menu(f, seccion):
    rol = f["rol_sistema"]
    with st.sidebar:
        html(marca_portal())
        html('<p class="si-menu-label">Mi espacio</p>')
        for pagina, etiqueta, icono in NAVEGACION[rol]:
            boton_destino(etiqueta, pagina, "si_nav_" + pagina, icono, principal=pagina == seccion)
        if st.button("? Guía rápida", key="si_nav_guia", icon=":material/help:", width="stretch"):
            st.session_state["si_tour_activo"] = True
            st.session_state["si_tour_paso"] = 0
            st.rerun()
        with st.container(key="si_sesion"):
            identidad = nombre_visible(f)
            unidad = f["unidad"] if rol == "rrhh" else ROLES_ACCESO[rol]
            html(f'<div class="si-persona"><strong>{texto(identidad)}</strong><small>{texto(unidad)}</small></div>')
            st.button("Cerrar sesión", icon=":material/logout:", on_click=cerrar_sesion, args=(f,), width="stretch")


def encabezado_inicio(f, dia):
    rol = f["rol_sistema"]
    with st.container(key="si_hero"):
        identidad, accion = st.columns([1.7, 1], vertical_alignment="center")
        with identidad:
            html(
                '<div class="si-cabecera">'
                f'<p class="si-sobre">{texto(ROLES_ACCESO[rol])}</p><h1>{texto(INICIOS[rol])}</h1>'
                f'<p>{texto(f["unidad"])}</p></div>'
            )
        with accion:
            html(
                f'<div class="si-fecha"><strong>{dia.day:02d}</strong>'
                f'<span>{texto(DIAS[dia.weekday()].capitalize())}<br>{texto(MESES[dia.month - 1])} {dia.year}</span></div>'
            )
            if rol == "funcionario":
                boton_destino("Nueva solicitud", "solicitudes", "si_nueva", "add", {"si_modo": NUEVA}, True)
            elif rol == "jefe":
                boton_destino(
                    "Revisar solicitudes",
                    "bandeja",
                    "si_bandeja",
                    "inbox",
                    {"grupo_jefe": "Vacaciones y permisos"},
                    True,
                )
            else:
                boton_destino("Abrir bandeja completa", "bandeja", "si_bandeja", "inbox", {"grupo_rrhh": "Todas"}, True)


def indicadores(items):
    tarjetas = []
    for titulo, valor, nota in items:
        tarjetas.append(
            '<div class="si-kpi">'
            f'<span>{texto(titulo)}</span><strong>{texto(valor)}</strong><small>{texto(nota)}</small></div>'
        )
    html(f'<div class="si-indicadores">{"".join(tarjetas)}</div>')


def tono(estado):
    if es_aprobada(estado) or estado in (ENV, "En plazo", "Derivada en plazo", "Licencia aprobada", "Asistió"):
        return "verde"
    if estado in (NO, LIC_NO, "Plazo vencido"):
        return "rojo"
    if estado in (DEV, FECHAS, "Vence hoy", "Próximo vencimiento"):
        return "ambar"
    return "azul"


def insignia(estado):
    return f'<span class="si-estado {tono(estado)}">{texto(estado)}</span>'


def siguiente_gestion(s):
    estado = s["estado_op"]
    if estado in (LIC_OK, LIC_NO):
        return "Recursos Humanos registró el resultado comunicado por la entidad competente."
    if estado == ENV and s["clase"] == LIC:
        return "Se espera la resolución de COMPIN o Isapre."
    if estado == DEV:
        return (
            "Recursos Humanos revisa la licencia."
            if s["clase"] == LIC
            else "El solicitante debe completar los antecedentes."
        )
    if estado == JEFE:
        return "La jefatura de la unidad revisa la cobertura y registra su decisión."
    if estado == FECHAS:
        return "El funcionario puede ingresar una nueva solicitud con las fechas propuestas."
    if estado == NO or s.get("registro_rrhh"):
        return "La gestión quedó registrada."
    if es_aprobada(estado):
        return "Período aprobado. Recursos Humanos puede registrar el cierre administrativo."
    return "Recursos Humanos revisa el expediente."


def grupo(s):
    return "Licencias médicas" if s["clase"] == LIC else "Vacaciones y permisos"


def destino_expediente(rol, s):
    if rol == "funcionario":
        modo = LICENCIAS if s["clase"] == LIC else DETALLE
        return "solicitudes", {"si_modo": modo, "si_folio": s["id"], "si_busca_detalle": ""}
    ajustes = {"grupo_" + rol: grupo(s), "gest_" + rol: s["id"]}
    if rol == "rrhh":
        ajustes.update(rrhh_busqueda_box="", rrhh_filtro_estado="Todos los estados", rrhh_usar_fecha=False)
    return "bandeja", ajustes


def buscar(registros, consulta):
    valor = normal(consulta)
    if not valor:
        return registros
    resultados = []
    for s in registros:
        campos = (
            s.get("id") or "",
            s.get("folio") or "",
            s.get("funcionario") or "",
            s.get("unidad") or "",
            s.get("clase") or "",
            s.get("estado_op") or "",
            s.get("stakeholder") or "",
            s.get("referencia") or "",
            s.get("fecha_inicio") or "",
            s.get("fecha_termino") or "",
            corta(s.get("fecha_inicio")),
            corta(s.get("fecha_termino")),
        )
        if any(valor in normal(c) for c in campos):
            resultados.append(s)
    return resultados


def lista_inicio(f, lista, destacados, titulo):
    rol = f["rol_sistema"]
    with st.container(key="si_lista", border=True):
        st.subheader(titulo)
        consulta = st.text_input(
            "Buscar solicitud",
            placeholder="Buscar por folio, tipo, fecha (ej. 26/11/2026) o estado",
            key="si_buscar_inicio",
            label_visibility="collapsed",
            icon=":material/search:",
        ).strip()
        filas = buscar(lista, consulta) if consulta else destacados
        if not filas:
            st.caption("No hay coincidencias para esa búsqueda." if consulta else "No hay solicitudes en esta lista.")
        for s in filas[:6]:
            with st.container(key="si_fila_" + s["id"]):
                datos, accion = st.columns([3.1, 1], vertical_alignment="center")
                persona = s["unidad"] if rol == "funcionario" else s["funcionario"]
                rango_fechas = (
                    corta(s["fecha_inicio"])
                    if s["fecha_inicio"] == s["fecha_termino"]
                    else f"{corta(s['fecha_inicio'])} al {corta(s['fecha_termino'])}"
                )
                with datos:
                    html(
                        f'<div class="si-exp"><small>{texto(s["id"])}</small><strong>{texto(s["clase"])}</strong>'
                        f'<span>{texto(persona)} · {texto(rango_fechas)} ({duracion(s["dias_calculados"] or 0)})</span>'
                        f'{insignia(s["estado_op"])}</div>'
                    )
                with accion:
                    pagina, ajustes = destino_expediente(rol, s)
                    if st.button("Abrir", key="si_abrir_" + s["id"], help="Abrir " + s["id"]):
                        ir(pagina, ajustes)
                        st.rerun()
        if len(filas) > 6:
            st.caption(f"Mostrando 6 de {len(filas)} solicitudes. Afina la búsqueda o abre la bandeja completa.")


def cobertura_hoy(f, dia):
    personas, planes, ausencias, _, _ = datos_calendario(f, dia, dia)
    programadas = 0
    huecos = []
    for p in personas:
        k = p["nombre"], iso(dia)
        if planes.get(k) != "Turno":
            continue
        programadas += 1
        estado = operativo(k, planes, ausencias)
        if estado != "Turno":
            cantidad = 0.5 if estado in ("Permiso AM", "Permiso PM") else 1
            huecos.append((p["nombre"], p["unidad"], cantidad))
    return programadas, huecos


def linea_agenda(rotulo, titulo, detalle):
    html(
        '<div class="si-agenda"><div>'
        f'<small>{texto(rotulo)}</small><strong>{texto(titulo)}</strong></div>'
        f'<span>{texto(detalle)}</span></div>'
    )


def agenda_personal(f, dia):
    dias = list(rango(dia, dia + timedelta(days=2)))
    _, planes, ausencias, marcas, personales = datos_calendario(f, dias[0], dias[-1])
    st.subheader("Mis próximos días")
    for d in dias:
        estado, _, fuente = estado_dia((f["nombre"], iso(d)), planes, ausencias, marcas, personales)
        rotulo = "Hoy" if d == dia else DIAS[d.weekday()].capitalize()
        linea_agenda(rotulo + " · " + d.strftime("%d/%m"), estado, fuente)
    boton_destino("Abrir calendario y Google", "calendario", "si_agenda_mes", "calendar_month")


def agenda_cobertura(huecos):
    st.subheader("Cobertura de hoy")
    if not huecos:
        st.caption("No hay ausencias que cubrir entre los turnos planificados de hoy.")
    for persona, unidad, cantidad in huecos[:4]:
        linea_agenda(unidad, persona, f"{numero(cantidad)} jornada por cubrir")
    boton_destino("Revisar cobertura", "cobertura", "si_agenda_cobertura", "groups")


def agenda_licencias(licencias, dia):
    st.subheader("Plazos de licencias")
    con_plazo = [s for s in licencias if s.get("vence_gestion")]
    for s in sorted(con_plazo, key=lambda fila: fila["vence_gestion"])[:3]:
        html(
            '<div class="si-plazo">'
            f'<small>{texto(s["id"])}</small><strong>{corta(s["vence_gestion"])}</strong>'
            f'{insignia(alerta(s, dia))}</div>'
        )
    if not con_plazo:
        st.caption("No hay licencias abiertas con vencimiento registrado.")
    boton_destino("Revisar licencias", "bandeja", "si_agenda_lic", "inbox", {"grupo_rrhh": "Licencias médicas"})


def inicio(f):
    dia = hoy()
    rol = f["rol_sistema"]
    lista = autorizadas(f)
    encabezado_inicio(f, dia)
    if rol == "funcionario":
        saldos_anuales = saldos(f, dia.year)
        vacaciones, administrativos = saldos_anuales[VAC], saldos_anuales[ADM]
        pendientes = [s for s in lista if s["estado_op"] in (REC, REV, DEV, PEND, JEFE, ENV)]
        indicadores(
            (
                (
                    "Vacaciones disponibles",
                    duracion(vacaciones["para_solicitar"]),
                    f"{numero(vacaciones['usados'])} utilizados · {numero(vacaciones['programados'])} programados · {numero(vacaciones['reservados'])} en trámite",
                ),
                (
                    "Permisos disponibles",
                    duracion(administrativos["para_solicitar"]),
                    f"Permisos administrativos · {numero(administrativos['reservados'])} en trámite",
                ),
                ("Solicitudes en trámite", len(pendientes), "Licencias, permisos y vacaciones"),
            )
        )
        titulo, destacados = "Mis solicitudes recientes", lista
    elif rol == "jefe":
        programadas, huecos = cobertura_hoy(f, dia)
        faltan = sum(cantidad for _, _, cantidad in huecos)
        destacados = [s for s in lista if s["funcionario"] != f["nombre"] and opciones_gestion(rol, s)]
        indicadores(
            (
                ("Jornadas planificadas", programadas, "Hoy en tus unidades"),
                ("Jornadas por cubrir", numero(faltan), "Ausencias sobre turnos previstos"),
                ("Solicitudes por resolver", len(destacados), "Pendientes de jefatura"),
            )
        )
        titulo = "Decisiones pendientes"
    else:
        licencias = [
            s for s in lista if s["clase"] == LIC and s["estado_op"] not in (ENV, NO, CAMBIO, LIC_OK, LIC_NO)
        ]
        urgentes = sum(alerta(s, dia) in ("Vence hoy", "Plazo vencido") for s in licencias)
        destacados = [s for s in lista if opciones_gestion(rol, s)]
        indicadores(
            (
                ("Licencias por tramitar", len(licencias), "Pendientes de revisión o derivación"),
                ("Vencen hoy o vencidas", urgentes, "Plazo de gestión del empleador"),
                (
                    "Permisos por validar",
                    sum(s["clase"] != LIC and s["estado_op"] == PEND for s in destacados),
                    "Vacaciones, aplazamientos y permisos",
                ),
            )
        )
        titulo = "Solicitudes por gestionar"

    izquierda, derecha = st.columns([1.45, 1], gap="medium")
    with izquierda:
        lista_inicio(f, lista, destacados, titulo)
    with derecha:
        with st.container(border=True, key="si_agenda"):
            if rol == "funcionario":
                agenda_personal(f, dia)
            elif rol == "jefe":
                agenda_cobertura(huecos)
            else:
                agenda_licencias(licencias, dia)


def solicitudes_funcionario(f):
    st.title("Mis solicitudes")
    modo = st.radio("Vista de solicitudes", (NUEVA, DETALLE, LICENCIAS), horizontal=True, key="si_modo")
    if modo == NUEVA:
        nueva_solicitud(f)
        return
    consulta = st.text_input(
        "Buscar por folio, tipo, fecha o estado", key="si_busca_detalle", icon=":material/search:"
    )
    lista = autorizadas(f)
    if modo == LICENCIAS:
        st.caption(
            "Visor personal de licencias emitidas: período de reposo, días, tramitación y resultado registrado."
        )
        lista = [s for s in lista if s["clase"] == LIC]
    lista = buscar(lista, consulta)
    tabla(resumen_sol(lista, modo == LICENCIAS), "No hay solicitudes que coincidan.")
    if not lista:
        return
    with st.container(border=True):
        s = selector_solicitud("Ver detalle", lista, "si_folio")
        detalle_solicitud(f, s)
        proximo = siguiente_gestion(s)
        if proximo:
            st.info(proximo, icon=":material/assignment_ind:")
        if s["clase"] != LIC and s["estado_op"] == DEV:
            with st.form("si_antecedentes_" + s["id"]):
                mensaje = st.text_input("Aclaración para Gestión de Personas")
                archivo = st.file_uploader(
                    "Reemplazar el comprobante si corresponde", type=["pdf", "png", "jpg", "jpeg"]
                )
                enviar = st.form_submit_button("Enviar antecedentes", type="primary")
            if enviar:
                try:
                    complementar(f, s["id"], mensaje, archivo_widget(archivo))
                    aviso("Antecedentes recibidos. Se conservó la fecha original de recepción.")
                except ValueError as exc:
                    st.error(str(exc))


def main():
    st.set_page_config(
        page_title="SmartInsight · Portal del hospital",
        page_icon=":material/calendar_month:",
        layout="wide",
        initial_sidebar_state="auto",
    )
    html(CSS + ESTILO)
    try:
        accesos = preparar_accesos(str(DB))
    except (OSError, ValueError, sqlite3.Error) as exc:
        st.error(f"No se pudo abrir la base de SmartInsight. {exc}")
        return
    usuario = st.session_state.get("si_usuario_verificado")
    f = cuenta(usuario) if usuario in accesos.values() else None
    if f is None:
        acceso(accesos)
        return
    permitidas = {k: titulo for k, titulo, _ in NAVEGACION[f["rol_sistema"]]}
    pagina = st.session_state.get("si_pagina", "inicio")
    if pagina not in permitidas:
        pagina = "inicio"
    procesar_correo()
    menu(f, pagina)
    franja_superior(sesion=True)
    if st.session_state.pop("si_tour_activo", False):
        ventana_guia(f["rol_sistema"])
    try:
        copia_diaria()
    except (OSError, sqlite3.Error):
        if f["rol_sistema"] == "rrhh":
            st.warning("Respaldo pendiente. Puedes reintentarlo en Reportes y respaldos.")
    mensaje_portal = st.empty()
    if "aviso" in st.session_state:
        tipo, mensaje = st.session_state.pop("aviso")
        getattr(mensaje_portal, tipo)(mensaje)
    if pagina == "inicio":
        inicio(f)
        mis_avisos(f)
        return
    html(
        f'<div class="si-ruta">{texto(ROLES_ACCESO[f["rol_sistema"]])} <span>/</span> <b>{texto(permitidas[pagina])}</b></div>'
    )
    vistas = {
        "solicitudes": solicitudes_funcionario,
        "turnos": turnos_personales,
        "calendario": calendario_mensual,
        "ficha": ficha,
        "normativa": lambda _: normativa(),
        "cobertura": cobertura,
        "bandeja": bandeja,
        "asistencia": asistencia_unidad,
        "plan": planificacion,
        "dotacion": dotacion,
        "reportes": reportes,
    }
    vistas[pagina](f)


ESTILO = """
<style>
:root{
  --si-ink:#172E4D; --si-mute:#425c63; --si-teal:#2457A6; --si-deep:#102E55;
  --si-lime:#BFDBFE; --si-line:#D4E1F0; --si-paper:#F4F7FC; --si-w:#fff;
}
.stApp{background:var(--si-paper);color:var(--si-ink)}
[data-testid="stMainBlockContainer"]{max-width:1390px;padding:2.1rem clamp(1.15rem,3.8vw,4rem) 3.5rem}
[data-testid="stMainBlockContainer"]:has(.st-key-si_acceso){max-width:1260px}
[data-testid="stHeader"]{height:2rem;background:transparent}
[data-testid="stHeader"] [data-testid="stToolbar"]{display:flex}
[data-testid="stHeader"] [data-testid="stToolbarActions"]{display:none}
.stApp h1,.stApp h2,.stApp h3{color:var(--si-ink);letter-spacing:-.035em}
[data-testid="stWidgetLabel"] p{font-weight:600;color:var(--si-ink)}
.stApp button[kind="primary"],.stApp button[kind="primaryFormSubmit"]{
  background:var(--si-teal)!important;border-color:var(--si-teal)!important;color:#fff!important;font-weight:650
}
.stApp button[kind="primary"]:hover,.stApp button[kind="primaryFormSubmit"]:hover{background:var(--si-deep)!important}
.stApp button:focus-visible,.stApp [tabindex="0"]:focus-visible{outline:3px solid #2457A6;outline-offset:3px}
.si-franja,.si-franja>div,.si-marca{display:flex;align-items:center}
.si-franja{justify-content:space-between;gap:1rem;border-bottom:1px solid var(--si-line);padding:.5rem 0 1.1rem}
.si-franja>div{gap:1rem;min-width:0}.si-hospital{color:var(--si-mute);font-size:.9rem;font-weight:550}
.si-franja .si-marca+.si-hospital{border-left:1px solid #b9ccc7;padding-left:1rem}
.si-demo{display:inline-flex;align-items:center;gap:.45rem;color:#2457A6;font-size:.76rem;font-weight:620;white-space:nowrap}
.si-demo:before{content:"";width:7px;height:7px;background:var(--si-teal);border-radius:50%}
.si-marca{gap:.6rem;font-size:1.41rem;font-weight:740;letter-spacing:-.055em;color:var(--si-ink);line-height:1}
.si-marca-fin{font-weight:440}
.si-signo{width:33px;height:33px;border-radius:9px;background:var(--si-deep);display:inline-flex;align-items:center;
  justify-content:center;gap:2px;flex-shrink:0;transform:rotate(-3deg)}
.si-signo i{background:var(--si-lime);width:4px;height:10px;border-radius:2px}.si-signo i:nth-child(2){height:20px}
.si-signo i:nth-child(3){height:14px}
.si-sobre,.si-menu-label{font-size:.7rem!important;letter-spacing:.14em!important;text-transform:uppercase;font-weight:730!important;line-height:1.5}
.si-sobre{color:var(--si-teal);margin:0 0 .75rem!important}
.st-key-si_acceso{margin:clamp(1.1rem,4vh,2.8rem) auto 0;background:white;border:1px solid var(--si-line);
  border-radius:22px;box-shadow:0 18px 65px #102E5512;padding:8px!important;overflow:hidden}
.st-key-si_formulario{padding:clamp(1.2rem,3vw,2.6rem)!important;gap:.65rem}
.st-key-si_formulario h1.si-titulo-acceso{font-size:clamp(2rem,3.6vw,3.1rem);line-height:1.04;padding:0;margin:0;letter-spacing:-.055em}
.si-login-hint{text-align:center;color:#526675;font-size:.82rem;margin:.35rem 0 .2rem!important}
.si-login-footer{text-align:center;color:#526675;font-size:.76rem;margin:.45rem 0 0!important}
.st-key-si_reset_wrap [data-testid="stButton"] button{
  border:none!important;background:transparent!important;color:#3d566e!important;
  font-size:.86rem!important;font-weight:550!important;box-shadow:none!important;padding:.2rem .5rem!important;
}
.st-key-si_reset_wrap [data-testid="stButton"] button:hover{color:var(--si-teal)!important;text-decoration:underline}
.st-key-si_formulario [data-testid="stExpander"]{
  background:#f4f8fd;border:1px solid #d4e1f0;border-radius:14px;margin-top:.25rem;
}
.st-key-si_formulario [data-testid="stExpander"] summary p{color:var(--si-deep)!important;font-weight:700!important}
.st-key-si_formulario [data-testid="stExpander"] [data-testid="stButton"] button{
  background:#ffffff!important;border:1px solid #d4e1f0!important;border-radius:11px!important;
  padding:.68rem .85rem!important;text-align:left!important;justify-content:flex-start!important;
  color:var(--si-ink)!important;line-height:1.4!important;
}
.st-key-si_formulario [data-testid="stExpander"] [data-testid="stButton"] button>div{
  justify-content:flex-start!important;text-align:left!important;
}
.st-key-si_formulario [data-testid="stExpander"] [data-testid="stButton"] button p{
  font-size:.8rem!important;color:#425c63!important;margin:0!important;
}
.st-key-si_formulario [data-testid="stExpander"] [data-testid="stButton"] button p strong{
  font-size:.9rem!important;color:var(--si-ink)!important;display:inline-block;margin-bottom:.1rem;
}
.st-key-si_formulario [data-testid="stExpander"] [data-testid="stButton"] button:hover{
  border-color:var(--si-teal)!important;background:#eef5ff!important;
}
.si-portada{position:relative;isolation:isolate;overflow:hidden;display:flex;flex-direction:column;justify-content:space-between;
  min-height:clamp(490px,62vh,580px);padding:clamp(1.4rem,3.4vw,3.2rem);color:#f1f6ef;border-radius:16px;
  background:linear-gradient(115deg,var(--si-deep) 12%,var(--si-teal) 100%)}
.si-contorno{position:absolute;z-index:-1;pointer-events:none;right:-6%;top:-4%;width:68%;height:65%;opacity:.68;
  transform:skewY(-13deg);background:
  linear-gradient(#BFDBFE66,#BFDBFE66) 81% 22%/29% 6px no-repeat,
  linear-gradient(#93C5FD55,#93C5FD55) 55% 43%/38% 6px no-repeat,
  linear-gradient(#DBEAFE55,#DBEAFE55) 89% 65%/22% 6px no-repeat,
  repeating-linear-gradient(90deg,#BFDBFE25 0 1px,transparent 1px 42px),
  repeating-linear-gradient(0deg,#BFDBFE25 0 1px,transparent 1px 31px);
  mask-image:linear-gradient(115deg,transparent 3%,#000 78%)}
.si-portada .si-sobre,.si-cabecera .si-sobre{color:var(--si-lime)}
.si-portada .si-portada-txt h2{color:#f8fbf6!important;line-height:.99;letter-spacing:-.055em;
  font-size:clamp(2.4rem,4.5vw,4.1rem);font-weight:640;margin:0;padding:0 0 .9rem}
.si-portada h2 em{color:var(--si-lime);font:inherit}
.si-portada-txt>p:last-child{max-width:34ch;color:#e0ecff;font-size:1rem;line-height:1.48;margin:0}
.si-semana-portada{border-top:1px solid #93c5fd66;margin-top:1.8rem;padding-top:.8rem}
.si-semana-portada>div{display:flex;align-items:baseline;justify-content:space-between;gap:.5rem;color:#eff6ff}
.si-semana-portada>div span,.si-semana-portada>p{font-size:.76rem!important;color:#dbeafe}
.si-semana-portada ol{display:grid;grid-template-columns:repeat(7,minmax(0,1fr));gap:4px;list-style:none;margin:.6rem 0 0!important;padding:0!important}
.si-semana-portada li{display:flex;align-items:center;flex-direction:column;background:#ffffff12;color:#eff6ff;border:1px solid #ffffff26;border-radius:7px;padding:.3rem 0!important;margin:0!important}
.si-semana-portada li span{font-size:.7rem}.si-semana-portada li b{font-size:1.12rem;line-height:1.35}
.si-semana-portada li.es-hoy{background:var(--si-lime);color:var(--si-deep);border-color:var(--si-lime)}
.si-semana-portada>p{margin:.55rem 0 0!important}
[data-testid="stSidebar"]{background:#EDF3FB;border-right:1px solid #cfdceb;min-width:0}
[data-testid="stSidebarContent"]{padding:0 .45rem!important}
[data-testid="stSidebarHeader"]{height:2.7rem;margin-bottom:.35rem}
[data-testid="stSidebarUserContent"]{padding:.4rem .4rem 1rem!important}
[data-testid="stSidebar"] .si-marca{padding:.2rem .55rem .85rem}
.si-menu-label{color:#4b627a;margin:1.15rem .65rem .1rem!important}
[data-testid="stSidebar"] [data-testid="stVerticalBlock"]{gap:.32rem}
[data-testid="stSidebar"] [data-testid="stButton"] button{justify-content:flex-start;border:1px solid transparent;
  background:transparent;border-radius:8px;min-height:39px;color:#1e3a5f;padding:.4rem .65rem;text-align:left}
[data-testid="stSidebar"] [data-testid="stButton"] button:hover{border-color:#c3d4ea;background:#e1ebf8;color:#102E55}
[data-testid="stSidebar"] [data-testid="stButton"] button[kind="primary"]{background:var(--si-teal)!important;border-color:var(--si-teal)!important;color:#fff!important}
[data-testid="stSidebar"] [data-testid="stButton"] button p{font-size:.91rem}
[data-testid="stSidebar"] [data-testid="stButton"] button>div{justify-content:flex-start;gap:.58rem}
[data-testid="stExpandSidebarButton"]::after{content:"Menú";font-size:.85rem;font-weight:650;color:var(--si-teal);margin-left:.08rem}
.st-key-si_sesion{border-top:1px solid #cbd8ea;margin-top:1.2rem;padding-top:.85rem}
.si-persona{padding:.2rem .6rem .4rem;display:grid;gap:.15rem;color:var(--si-ink)}
.si-persona strong{font-size:.92rem}.si-persona small{font-size:.78rem;color:var(--si-mute)}
.st-key-si_hero{border-radius:15px;padding:1.15rem clamp(1.2rem,2.4vw,2.15rem)!important;background:linear-gradient(115deg,var(--si-deep),var(--si-teal));color:#f4f8ff}
.st-key-si_hero [data-testid="stColumn"]:last-child [data-testid="stVerticalBlock"]{gap:.45rem;align-items:flex-end}
.st-key-si_hero [data-testid="stColumn"]:last-child [data-testid="stElementContainer"]{max-width:14rem}
.st-key-si_hero button[kind="primary"]{background:var(--si-lime)!important;border-color:var(--si-lime)!important;color:var(--si-deep)!important}
.st-key-si_hero button[kind="primary"]:hover{background:#DBEAFE!important}
.si-cabecera .si-sobre{grid-column:1;margin:0 0 .3rem!important}
.si-cabecera h1{grid-column:1;color:#f7fbff!important;font-size:clamp(1.9rem,3vw,2.85rem);line-height:1.1;letter-spacing:-.052em;padding:0;margin:0}
.si-cabecera>p:last-of-type{grid-column:1;color:#dbeafe;margin:.3rem 0 0;font-size:.89rem}
.si-fecha{display:flex;gap:.65rem;align-items:center;justify-content:flex-end}
.si-fecha strong{font-weight:550;font-size:clamp(2rem,3vw,3.4rem);line-height:1;letter-spacing:-.06em;color:var(--si-lime)}
.si-fecha span{font-size:.79rem;line-height:1.45;color:#eff6ff}
.si-indicadores{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:.8rem;margin:.85rem 0}
.si-kpi,.metricbox{border:1px solid var(--si-line);border-radius:12px;background:white}
.si-kpi{padding:.95rem 1.05rem;display:grid;align-content:start;gap:.22rem}
.si-kpi>span{font-size:.85rem;font-weight:640;color:#334e6f}.si-kpi>strong{font-size:clamp(1.6rem,2.8vw,2.2rem);
  line-height:1.12;font-weight:650;letter-spacing:-.055em;color:var(--si-deep)}.si-kpi>small{font-size:.76rem;line-height:1.35;color:var(--si-mute)}
.st-key-si_lista,.st-key-si_agenda{background:#fff;border-color:var(--si-line)!important;border-radius:13px!important}
.st-key-si_lista h2,.st-key-si_lista h3,.st-key-si_agenda h2,.st-key-si_agenda h3{font-size:1.25rem!important;line-height:1.25;padding:0;margin:.1rem 0}
/* Ventana emergente compacta flotante (1 DE 3) */
.st-key-si_tour_modal{
  position:fixed!important;
  top:4.1rem!important;
  right:2.1rem!important;
  width:385px!important;
  max-width:calc(100vw - 2rem)!important;
  z-index:9999!important;
  background:#ffffff!important;
  border:1px solid #cbd9ea!important;
  border-radius:16px!important;
  padding:1.05rem 1.2rem!important;
  box-shadow:0 20px 52px rgba(16,46,85,0.22)!important;
}
.si-popover-caret{
  position:absolute;
  top:-8px;
  right:36px;
  width:14px;
  height:14px;
  background:#ffffff;
  border-left:1px solid #cbd9ea;
  border-top:1px solid #cbd9ea;
  transform:rotate(45deg);
}
.st-key-si_rrhh_inbox_box{background:linear-gradient(180deg,#ffffff 0%,#f0f6ff 100%)!important;
  border:1.5px solid #b6ccec!important;border-left:5px solid var(--si-teal)!important;border-radius:14px!important}
[class*="st-key-si_fila_"]{border-top:1px solid #e0e9f2;padding-top:.6rem}
.si-exp{display:flex;align-items:flex-start;flex-direction:column;gap:.14rem}
.si-exp small,.si-plazo small,.si-agenda small{color:#4a637d;font-size:.72rem;letter-spacing:.025em;font-weight:650}
.si-exp>strong,.si-agenda strong,.si-plazo strong{color:var(--si-ink);font-size:1rem;line-height:1.25}
.si-exp>span:not(.si-estado){font-size:.79rem;color:var(--si-mute)}
.si-estado{display:inline-block;width:fit-content;max-width:100%;border-radius:5px;padding:.13rem .48rem;
  font-size:.73rem;line-height:1.35;font-weight:640;margin-top:.15rem}
.si-estado.verde{background:#e2efe1;color:#205738}.si-estado.azul{background:#e4edf8;color:#1e498a}
.si-estado.ambar{background:#fff0cd;color:#74490a}.si-estado.rojo{background:#f9e4df;color:#8b3728}
.si-agenda,.si-plazo{padding:.55rem 0 .2rem;border-top:1px solid #e0e9f2}
.si-agenda>div,.si-plazo{display:flex;flex-direction:column;align-items:flex-start;gap:.15rem}
.si-agenda>span{color:var(--si-mute);font-size:.79rem}.si-ruta{color:#425c7a;font-size:.84rem;margin:.25rem 0}
.si-ruta span{color:#7696b8;margin:0 .35rem}.si-ruta b{font-weight:650;color:var(--si-deep)}
@media(min-width:1024px){[data-testid="stSidebar"]{width:264px!important;max-width:264px!important}}
@media(max-width:800px){
  [data-testid="stMainBlockContainer"]{padding:2.5rem 1rem 2.2rem}
  .si-hospital{font-size:.78rem}.si-franja{align-items:flex-start}.si-franja>div{gap:.5rem;align-items:flex-start}
  .si-franja:has(.si-marca)>div{flex-direction:column}.si-franja .si-marca+.si-hospital{border:0;padding:0}
  .si-demo{font-size:.69rem;margin-top:.23rem}.si-indicadores{gap:.45rem}.si-kpi{padding:.75rem .65rem}
  .st-key-si_tour_modal{right:1rem!important;top:3.5rem!important;width:calc(100vw - 2rem)!important}
}
@media(max-width:640px){
  .st-key-si_acceso{margin:.4rem 0;border-radius:15px;padding:5px!important}
  .st-key-si_formulario{padding:1.1rem!important}.si-portada{min-height:0;padding:1.35rem;border-radius:11px}
  .si-portada-txt h2 br{display:none}.si-portada-txt h2 em:before{content:" "}
  .si-portada .si-portada-txt h2{font-size:1.85rem}.si-portada-txt>p:last-child{max-width:none;font-size:.88rem}
  .si-semana-portada{margin-top:1rem}.st-key-si_hero{padding:1.1rem!important}
  .st-key-si_hero [data-testid="stColumn"]:last-child [data-testid="stElementContainer"]{max-width:none}
  .si-fecha{justify-content:flex-start;gap:.45rem}
  .si-fecha strong{font-size:1.45rem}.si-fecha span{font-size:.75rem}.si-kpi>span{font-size:.72rem}.si-kpi>small{font-size:.69rem}.si-kpi>strong{font-size:1.4rem}
}
@media(max-width:360px){.si-indicadores{grid-template-columns:1fr}.si-kpi{grid-template-columns:1fr auto}.si-kpi small{grid-column:1 / -1}}

.st-key-si_mesa_de_gestion{background:#fff;border-top:4px solid var(--si-teal)!important;border-radius:14px!important}
.st-key-si_cal_semanas [data-testid="stHorizontalBlock"]{display:grid!important;grid-template-columns:repeat(7,minmax(0,1fr));gap:.22rem!important}
.st-key-si_cal_semanas [data-testid="stColumn"]{width:auto!important;min-width:0!important}
.st-key-si_cal_semanas button{min-width:0!important;padding:0 .12rem!important}
[role="dialog"] [role="progressbar"]>div>div{background:#2457a6!important}
</style>
"""


if __name__ == "__main__":
    if sys.argv[1:] in (["--codigos-demo"], ["--vincular"]):
        print("El código de demostración aparece en el navegador al pulsar Continuar.")
    else:
        main()
