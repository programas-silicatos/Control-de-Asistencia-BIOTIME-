import os
import secrets
import calendar
from datetime import datetime, date
from typing import Optional, List, Dict, Any

import pandas as pd
from flask import (
    Flask, render_template, request, redirect, url_for, session, send_file, abort
)

from parser import procesar_csv_tarjeta_tiempo

from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

# =========================
# Paths
# =========================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
UPLOADS_DIR = os.path.join(BASE_DIR, "uploads")
REPORTS_DIR = os.path.join(BASE_DIR, "reports")
CONFIG_DIR = os.path.join(BASE_DIR, "config")

os.makedirs(UPLOADS_DIR, exist_ok=True)
os.makedirs(REPORTS_DIR, exist_ok=True)
os.makedirs(CONFIG_DIR, exist_ok=True)

ALLOWED_EXT = {".csv"}

HORARIOS_FIJOS_PATH = os.path.join(CONFIG_DIR, "horarios_fijos_normalizado.csv")
EMPLEADOS_DEPTO_PATH = os.path.join(CONFIG_DIR, "empleados_departamento_normalizado.csv")
TURNOS_CATALOGO_PATH = os.path.join(CONFIG_DIR, "turnos_catalogo_normalizado.csv")

# =========================
# Flask app
# =========================
app = Flask(__name__)
app.secret_key = os.environ.get("FLASK_SECRET", secrets.token_hex(16))

# =========================
# Helpers de sesión / archivos
# =========================

def _get_last_csv() -> Optional[str]:
    return session.get("last_csv")


def _set_last_csv(path: str) -> None:
    session["last_csv"] = path


def _save_upload(file_storage) -> str:
    filename = (file_storage.filename or "").strip()
    _, ext = os.path.splitext(filename.lower())
    if ext not in ALLOWED_EXT:
        raise ValueError("Solo se aceptan archivos .csv")

    sid = session.get("sid")
    if not sid:
        sid = secrets.token_hex(8)
        session["sid"] = sid

    out_path = os.path.join(UPLOADS_DIR, f"{sid}_nomina.csv")
    file_storage.save(out_path)
    _set_last_csv(out_path)
    return out_path


# =========================
# Excel helpers
# =========================

GREEN = PatternFill("solid", fgColor="C6EFCE")
RED = PatternFill("solid", fgColor="FFC7CE")
HEAD = PatternFill("solid", fgColor="E5E7EB")

def _auto_width(ws):
    for col in ws.columns:
        max_len = 0
        letter = get_column_letter(col[0].column)
        for cell in col:
            v = "" if cell.value is None else str(cell.value)
            max_len = max(max_len, len(v))
        ws.column_dimensions[letter].width = min(70, max(10, max_len + 2))


def exportar_resumen_rh_biotime(diario: pd.DataFrame, out_path: str):
    wb = Workbook()
    ws = wb.active
    ws.title = "Resumen"

    df = diario.copy()

    # Asegura columnas base
    for c in ["No. de Usuario", "Nombre", "Apellido", "Fecha", "entrada", "descanso_ini", "descanso_fin", "salida", "razon"]:
        if c not in df.columns:
            df[c] = ""

    # Columna para pintar (premio) si no existe
    if "dia_premio" not in df.columns:
        df["dia_premio"] = df.get("dia_valido", False)
        df["dia_premio"] = df["dia_premio"].fillna(False).astype(bool)

    extras = []
    for c in ["id_departamento", "nombre_departamento", "turno_id_asignado", "turno_nombre", "entrada_turno", "salida_turno", "asignacion_confianza"]:
        if c in df.columns:
            extras.append(c)

    headers = [
        "No. de Usuario", "Nombre", "Apellido", "Fecha",
        "Entrada", "Descanso", "Regreso", "Salida",
        "Razón",
    ] + extras

    ws.append(headers)
    for c in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = HEAD
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    def _v(x):
        s = "" if x is None else str(x).strip()
        return s if s else "—"

    if "Fecha" in df.columns:
        df = df.sort_values(["No. de Usuario", "Fecha"], ascending=[True, True])

    for _, r in df.iterrows():
        row = [
            r.get("No. de Usuario", ""),
            r.get("Nombre", ""),
            r.get("Apellido", ""),
            r.get("Fecha", ""),
            _v(r.get("entrada")),
            _v(r.get("descanso_ini")),
            _v(r.get("descanso_fin")),
            _v(r.get("salida")),
            r.get("razon", ""),
        ]
        for c in extras:
            row.append(r.get(c, ""))
        ws.append(row)

    ok_list = df["dia_premio"].fillna(False).astype(bool).tolist()
    for i, ok in enumerate(ok_list, start=2):
        fill = GREEN if ok else RED
        for col in range(1, len(headers) + 1):
            ws.cell(row=i, column=col).fill = fill

    _auto_width(ws)
    wb.save(out_path)


def exportar_detalle_excel(df: pd.DataFrame, out_path: str):
    wb = Workbook()
    ws = wb.active
    ws.title = "Detalle"

    wanted = [
        "Fecha",
        "entrada", "descanso_ini", "descanso_fin", "salida",
        "total_checadas", "checadas_requeridas_dia", "faltan",
        "dia_valido",
        "tarde_estricta", "minutos_comida", "comida_ok",
        "dia_premio_txt", "razon",
        "checadas_lista", "extras",
        "id_departamento", "nombre_departamento",
        "turno_id_asignado", "turno_nombre", "entrada_turno", "salida_turno", "asignacion_confianza",
        "entrada_hf", "salida_hf", "comida_minutos", "entrada_estricta",
    ]

    headers = ["No. de Usuario"] + [h for h in wanted if h in df.columns]

    ws.append(headers)
    for c in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = HEAD
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    for _, r in df.iterrows():
        ws.append([r.get(h, "") for h in headers])

    color_col = "dia_premio" if "dia_premio" in df.columns else ("dia_valido" if "dia_valido" in df.columns else None)
    if color_col:
        ok_series = df[color_col].fillna(False).astype(bool).tolist()
        for i, ok in enumerate(ok_series, start=2):
            fill = GREEN if ok else RED
            for col in range(1, len(headers) + 1):
                ws.cell(row=i, column=col).fill = fill

    _auto_width(ws)
    wb.save(out_path)


# =========================
# Calendario México (real)
# =========================

def _nth_weekday_of_month(year: int, month: int, weekday: int, n: int) -> date:
    """
    weekday: Monday=0 ... Sunday=6
    n: 1=primer, 2=segundo, 3=tercero...
    """
    first = date(year, month, 1)
    shift = (weekday - first.weekday()) % 7
    day = 1 + shift + (n - 1) * 7
    return date(year, month, day)

def _first_monday(year: int, month: int) -> date:
    return _nth_weekday_of_month(year, month, weekday=0, n=1)

def _third_monday(year: int, month: int) -> date:
    return _nth_weekday_of_month(year, month, weekday=0, n=3)

def generar_calendario_mexico(year: int) -> List[Dict[str, Any]]:
    """
    - Oficial (LFT): descanso obligatorio real (incluye puentes)
    - Otros tipos: cívico/cultural/salud/conmemorativo (importantes)
    """
    eventos: List[Dict[str, Any]] = []

    def add(fecha: date, tipo: str, titulo: str, detalle: str = ""):
        eventos.append({
            "fecha": fecha.isoformat(),  # YYYY-MM-DD
            "tipo": tipo,
            "titulo": titulo,
            "detalle": detalle
        })

    # ===== Descansos obligatorios (LFT Art. 74) =====
    add(date(year, 1, 1), "Oficial", "Año Nuevo", "Descanso obligatorio")
    add(_first_monday(year, 2), "Oficial", "Día de la Constitución", "Descanso obligatorio (conmemoración 5 feb)")
    add(_third_monday(year, 3), "Oficial", "Natalicio de Benito Juárez", "Descanso obligatorio (conmemoración 21 mar)")
    add(date(year, 5, 1), "Oficial", "Día del Trabajo", "Descanso obligatorio")
    add(date(year, 9, 16), "Oficial", "Independencia de México", "Descanso obligatorio")
    add(_third_monday(year, 11), "Oficial", "Revolución Mexicana", "Descanso obligatorio (conmemoración 20 nov)")
    add(date(year, 12, 25), "Oficial", "Navidad", "Descanso obligatorio")

    # Transmisión del Poder Ejecutivo: 1 Oct cada 6 años (desde 2024)
    if year >= 2024 and (year - 2024) % 6 == 0:
        add(date(year, 10, 1), "Oficial", "Transmisión del Poder Ejecutivo", "Descanso obligatorio (cada 6 años)")

    # ===== Culturales / Familia =====
    add(date(year, 1, 6), "Cultural", "Día de Reyes", "Tradición 👑")
    add(date(year, 4, 30), "Cultural", "Día del Niño", "Infancias 🎈")
    add(date(year, 5, 10), "Cultural", "Día de las Madres", "Celebración 💐")
    add(date(year, 9, 15), "Cultural", "Grito de Independencia", "Celebración 🇲🇽")
    add(date(year, 11, 2), "Cultural", "Día de Muertos", "Tradición 🕯️")

    # ===== Cívicos (fecha histórica) =====
    add(date(year, 2, 5), "Cívico", "Constitución (fecha histórica)", "Conmemoración")
    add(date(year, 3, 21), "Cívico", "Benito Juárez (fecha histórica)", "Conmemoración")
    add(date(year, 5, 5), "Cívico", "Batalla de Puebla", "Conmemoración 🇲🇽")
    add(date(year, 11, 20), "Cívico", "Revolución Mexicana (fecha histórica)", "Conmemoración")

    # ===== Salud / Concientización =====
    add(date(year, 2, 4), "Salud", "Día Mundial contra el Cáncer", "Concientización 🎗️")
    add(date(year, 4, 2), "Salud", "Concienciación sobre el Autismo", "Inclusión 🧩")
    add(date(year, 4, 7), "Salud", "Día Mundial de la Salud", "Promoción 🩺")
    add(date(year, 5, 31), "Salud", "Día Mundial Sin Tabaco", "Prevención 🚭")
    add(date(year, 9, 10), "Salud", "Prevención del Suicidio", "Salud mental 💛")
    add(date(year, 10, 19), "Salud", "Cáncer de Mama", "Detección 🎀")
    add(date(year, 11, 14), "Salud", "Día Mundial de la Diabetes", "Prevención 💙")
    add(date(year, 12, 1), "Salud", "Día Mundial del Sida", "Prevención ❤️")

    # ===== Conmemorativos =====
    add(date(year, 3, 8), "Conmemorativo", "Día Internacional de la Mujer", "Igualdad 💜")
    add(date(year, 5, 15), "Conmemorativo", "Día del Maestro", "Reconocimiento 🍎")
    add(date(year, 5, 17), "Conmemorativo", "Contra la Homofobia y Transfobia", "Inclusión 🏳️‍🌈")
    add(date(year, 11, 25), "Conmemorativo", "No Violencia contra la Mujer", "Concientización 💜")

    return eventos


# =========================
# Rutas
# =========================

@app.route("/")
def root():
    return redirect(url_for("home"))

@app.route("/home")
def home():
    now = datetime.now()
    anio = now.year
    mes = now.month

    first_weekday, days_in_month = calendar.monthrange(anio, mes)
    meses = ["Enero","Febrero","Marzo","Abril","Mayo","Junio","Julio","Agosto","Septiembre","Octubre","Noviembre","Diciembre"]

    # ✅ Genera varios años para que el calendario pinte también en 2027+
    years = list(range(anio - 1, anio + 6))  # ej. 2025..2031
    festivos: List[Dict[str, Any]] = []
    for y in years:
        festivos.extend(generar_calendario_mexico(y))

    return render_template(
        "home.html",
        title="Inicio",
        now_str=now.strftime("%A %d/%m/%Y %H:%M"),
        mes_nombre=meses[mes-1],
        anio=anio,
        offset_inicio=first_weekday,
        dias_mes=days_in_month,
        hoy_dia=now.day,
        festivos=festivos,
    )

@app.route("/nomina", methods=["GET", "POST"])
def nomina():
    error = None
    semanal = None

    # Validar config
    if not os.path.exists(HORARIOS_FIJOS_PATH):
        error = f"No encuentro: {HORARIOS_FIJOS_PATH}"
    elif not os.path.exists(EMPLEADOS_DEPTO_PATH):
        error = f"No encuentro: {EMPLEADOS_DEPTO_PATH}"
    elif not os.path.exists(TURNOS_CATALOGO_PATH):
        error = f"No encuentro: {TURNOS_CATALOGO_PATH}"

    if request.method == "POST" and error is None:
        f = request.files.get("archivo")
        if not f:
            error = "No se recibió archivo."
        else:
            try:
                ruta = _save_upload(f)
                semanal, _diario = procesar_csv_tarjeta_tiempo(
                    ruta_csv=ruta,
                    checadas_requeridas=4,
                    ruta_horarios_fijos=HORARIOS_FIJOS_PATH,
                    ruta_empleados_depto=EMPLEADOS_DEPTO_PATH,
                    ruta_turnos_catalogo=TURNOS_CATALOGO_PATH,
                )
            except Exception as e:
                error = f"Error procesando CSV: {e}"

    if request.method == "GET" and error is None:
        ruta = _get_last_csv()
        if ruta and os.path.exists(ruta):
            try:
                semanal, _diario = procesar_csv_tarjeta_tiempo(
                    ruta_csv=ruta,
                    checadas_requeridas=4,
                    ruta_horarios_fijos=HORARIOS_FIJOS_PATH,
                    ruta_empleados_depto=EMPLEADOS_DEPTO_PATH,
                    ruta_turnos_catalogo=TURNOS_CATALOGO_PATH,
                )
            except Exception as e:
                error = f"Error leyendo el último CSV: {e}"

    if semanal is not None:
        semanal = semanal.copy()
        semanal["premio_mostrar"] = semanal["premio_txt"] if "premio_txt" in semanal.columns else semanal.get("premio", "")

    return render_template(
        "nomina.html",
        title="Nómina",
        semanal=semanal,
        error=error,
    )

@app.route("/nomina/detalle/<uid>")
def detalle(uid):
    ruta = _get_last_csv()
    if not ruta or not os.path.exists(ruta):
        return redirect(url_for("nomina"))

    semanal, diario = procesar_csv_tarjeta_tiempo(
        ruta_csv=ruta,
        checadas_requeridas=4,
        ruta_horarios_fijos=HORARIOS_FIJOS_PATH,
        ruta_empleados_depto=EMPLEADOS_DEPTO_PATH,
        ruta_turnos_catalogo=TURNOS_CATALOGO_PATH,
    )

    try:
        uid_int = int(uid)
        df_user = diario[diario["No. de Usuario"] == uid_int].copy()
        row_user = semanal[semanal["No. de Usuario"] == uid_int].head(1)
    except Exception:
        df_user = diario[diario["No. de Usuario"].astype(str) == str(uid)].copy()
        row_user = semanal[semanal["No. de Usuario"].astype(str) == str(uid)].head(1)

    nombre = ""
    if not row_user.empty:
        nombre = f"{row_user.iloc[0].get('Nombre','')} {row_user.iloc[0].get('Apellido','')}".strip()

    if not df_user.empty and "Fecha" in df_user.columns:
        df_user = df_user.sort_values(by="Fecha")

    return render_template(
        "detalle.html",
        title="Detalle",
        uid=uid,
        nombre=nombre,
        diario=df_user,
    )

@app.route("/nomina/reset")
def reset_nomina():
    session.pop("last_csv", None)
    return redirect(url_for("nomina"))

@app.route("/nomina/download/detalle/<uid>")
def download_detalle(uid):
    ruta = _get_last_csv()
    if not ruta or not os.path.exists(ruta):
        return redirect(url_for("nomina"))

    _semanal, diario = procesar_csv_tarjeta_tiempo(
        ruta_csv=ruta,
        checadas_requeridas=4,
        ruta_horarios_fijos=HORARIOS_FIJOS_PATH,
        ruta_empleados_depto=EMPLEADOS_DEPTO_PATH,
        ruta_turnos_catalogo=TURNOS_CATALOGO_PATH,
    )

    try:
        uid_int = int(uid)
        df_user = diario[diario["No. de Usuario"] == uid_int].copy()
    except Exception:
        df_user = diario[diario["No. de Usuario"].astype(str) == str(uid)].copy()

    if not df_user.empty and "Fecha" in df_user.columns:
        df_user = df_user.sort_values(by="Fecha")

    out_path = os.path.join(REPORTS_DIR, f"detalle_{uid}.xlsx")
    exportar_detalle_excel(df_user, out_path)
    return send_file(out_path, as_attachment=True, download_name=os.path.basename(out_path))

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)
