# parser.py
import re
import pandas as pd
import numpy as np


# =========================
# Helpers base
# =========================

def _norm_cols(df: pd.DataFrame) -> pd.DataFrame:
    df.columns = [str(c).strip() for c in df.columns]
    return df


def _pick_col(df: pd.DataFrame, opciones: list[str]) -> str | None:
    cols = set(df.columns)
    for c in opciones:
        if c in cols:
            return c
    return None


def _read_csv_flexible(path: str) -> pd.DataFrame:
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin1"):
        try:
            return pd.read_csv(path, encoding=enc)
        except UnicodeDecodeError:
            continue
    return pd.read_csv(path, encoding="latin1", errors="replace")


def _norm_depto_id(x) -> str:
    s = str(x).strip()
    s = re.sub(r"\.0$", "", s)
    return s


def _extract_times_from_cell(cell) -> list[str]:
    if cell is None or (isinstance(cell, float) and np.isnan(cell)):
        return []
    s = str(cell)
    s = s.replace("\u200b", "").replace("\t", " ")
    s = re.sub(r"\s+", " ", s).strip()
    found = re.findall(r"\b(\d{1,2}:\d{2})\b", s)

    out = []
    for t in found:
        dt = pd.to_datetime(t, format="%H:%M", errors="coerce")
        if not pd.isna(dt):
            out.append(dt.strftime("%H:%M"))
    return sorted(set(out))


def _to_min(hhmm: str) -> int | None:
    if not hhmm:
        return None
    m = re.match(r"^(\d{1,2}):(\d{2})$", str(hhmm).strip())
    if not m:
        return None
    return int(m.group(1)) * 60 + int(m.group(2))


def _delta_minutes(a: int | None, b: int | None) -> int:
    if a is None or b is None:
        return 10**9
    d = abs(a - b)
    return min(d, 1440 - d)


def _safe_int(x, default=0) -> int:
    try:
        if x is None:
            return default
        if isinstance(x, float) and np.isnan(x):
            return default
        return int(x)
    except Exception:
        return default


# =========================
# 1) Tarjeta de tiempo (RH)
# =========================

def cargar_datos_tarjeta_tiempo(ruta_csv: str) -> pd.DataFrame:
    df = _read_csv_flexible(ruta_csv)
    df = _norm_cols(df)

    c_uid = _pick_col(df, ["No. de Usuario", "No de Usuario", "Usuario", "User ID"])
    c_fecha = _pick_col(df, ["Fecha", "FECHA", "Date", "fecha"])
    c_chec = _pick_col(df, ["Checadas", "Checada", "Registros", "Marcaciones", "checadas", "Hora de Checada", "Hora"])

    if not c_uid or not c_fecha or not c_chec:
        raise ValueError(f"CSV RH inválido. Columnas: {list(df.columns)}")

    out = pd.DataFrame()
    out["No. de Usuario"] = pd.to_numeric(df[c_uid], errors="coerce")
    out["Fecha_dt"] = pd.to_datetime(df[c_fecha], errors="coerce")
    out = out.dropna(subset=["No. de Usuario", "Fecha_dt"]).copy()
    out["No. de Usuario"] = out["No. de Usuario"].astype(int)

    out["Fecha"] = out["Fecha_dt"].dt.date.astype(str)
    out["horas"] = df.loc[out.index, c_chec].apply(_extract_times_from_cell)

    out["total_checadas"] = out["horas"].apply(len)
    out["entrada"] = out["horas"].apply(lambda xs: xs[0] if xs else "")
    out["salida"] = out["horas"].apply(lambda xs: xs[-1] if xs else "")

    # descanso/regreso: 2da y 3ra checada (si existen)
    out["descanso_ini"] = out["horas"].apply(lambda xs: xs[1] if len(xs) >= 2 else "")
    out["descanso_fin"] = out["horas"].apply(lambda xs: xs[2] if len(xs) >= 3 else "")

    # minutos comida (estimada)
    def _min_comida(xs: list[str]) -> float | None:
        if len(xs) < 3:
            return None
        a = _to_min(xs[1]); b = _to_min(xs[2])
        if a is None or b is None:
            return None
        return float(abs(b - a))

    out["minutos_comida"] = out["horas"].apply(_min_comida)

    return out[[
        "No. de Usuario", "Fecha", "horas",
        "entrada", "descanso_ini", "descanso_fin", "salida",
        "total_checadas", "minutos_comida"
    ]].copy()


# =========================
# 2) Catálogos
# =========================

def cargar_empleados_depto(ruta_csv: str) -> pd.DataFrame:
    emp = _read_csv_flexible(ruta_csv)
    emp = _norm_cols(emp)

    c_uid = _pick_col(emp, ["No. de Usuario", "Usuario", "User ID"])
    c_nombre = _pick_col(emp, ["Nombre", "NOMBRE"])
    c_depto = _pick_col(emp, ["id_departamento", "DEPTO_ID", "depto_id", "ID_DEPARTAMENTO"])
    c_depton = _pick_col(emp, ["nombre_departamento", "NOMBRE_DEPTO", "Departamento", "departamento"])

    if not c_uid or not c_depto:
        raise ValueError(f"empleados_departamento inválido. Columnas: {list(emp.columns)}")

    out = pd.DataFrame()
    out["No. de Usuario"] = pd.to_numeric(emp[c_uid], errors="coerce").fillna(0).astype(int)
    out["Nombre"] = emp[c_nombre].astype(str).str.strip() if c_nombre else ""
    out["Apellido"] = ""  # tu archivo no trae Apellido, lo dejamos vacío
    out["id_departamento"] = emp[c_depto].apply(_norm_depto_id)
    out["nombre_departamento"] = emp[c_depton].astype(str).str.strip() if c_depton else ""
    return out


def cargar_horarios_fijos(ruta_csv: str) -> pd.DataFrame:
    hf = _read_csv_flexible(ruta_csv)
    hf = _norm_cols(hf)

    c_uid = _pick_col(hf, ["No. de Usuario", "Usuario", "User ID"])
    c_ent = _pick_col(hf, ["entrada", "entrada_hf", "Entrada"])
    c_sal = _pick_col(hf, ["salida", "salida_hf", "Salida"])
    c_com = _pick_col(hf, ["comida_minutos", "DESCANSO_MIN", "comida"])
    c_est = _pick_col(hf, ["entrada_estricta", "estricta"])
    c_req = _pick_col(hf, ["checadas_requeridas", "checadas"])

    if not c_uid or not c_ent or not c_sal:
        raise ValueError(f"horarios_fijos inválido. Columnas: {list(hf.columns)}")

    out = pd.DataFrame()
    out["No. de Usuario"] = pd.to_numeric(hf[c_uid], errors="coerce").fillna(0).astype(int)
    out["entrada_hf"] = hf[c_ent].astype(str).str.strip()
    out["salida_hf"] = hf[c_sal].astype(str).str.strip()
    out["comida_minutos"] = pd.to_numeric(hf[c_com], errors="coerce").fillna(0).astype(int) if c_com else 0
    out["entrada_estricta"] = pd.to_numeric(hf[c_est], errors="coerce").fillna(0).astype(int) if c_est else 0
    out["checadas_requeridas"] = pd.to_numeric(hf[c_req], errors="coerce").fillna(4).astype(int) if c_req else 4
    return out


def cargar_turnos_catalogo(ruta_csv: str) -> pd.DataFrame:
    tur = _read_csv_flexible(ruta_csv)
    tur = _norm_cols(tur)

    c_depto = _pick_col(tur, ["DEPTO_ID", "id_departamento", "depto_id", "ID_DEPARTAMENTO"])
    c_dia = _pick_col(tur, ["DIA", "dia", "Día"])
    c_ent = _pick_col(tur, ["HORA_INICIO", "entrada", "ENTRADA"])
    c_sal = _pick_col(tur, ["HORA_FIN", "salida", "SALIDA"])

    c_nombre_turno = _pick_col(tur, ["NOMBRE_TURNO"])
    c_orden = _pick_col(tur, ["ORDEN"])
    c_cruza = _pick_col(tur, ["CRUZA_MEDIANOCHE"])

    c_es_desc = _pick_col(tur, ["ES_DESCANSO"])
    c_tiene_desc = _pick_col(tur, ["TIENE_DESCANSO"])
    c_desc_min = _pick_col(tur, ["DESCANSO_MIN"])

    faltan = []
    if not c_depto: faltan.append("DEPTO_ID")
    if not c_dia: faltan.append("DIA")
    if not c_ent: faltan.append("HORA_INICIO")
    if not c_sal: faltan.append("HORA_FIN")
    if faltan:
        raise ValueError(f"Catálogo turnos incompleto, faltan: {set(faltan)}")

    out = pd.DataFrame()
    out["id_departamento"] = tur[c_depto].apply(_norm_depto_id)
    out["dia"] = tur[c_dia].astype(str).str.strip()
    out["entrada"] = tur[c_ent].astype(str).str.strip()
    out["salida"] = tur[c_sal].astype(str).str.strip()

    out["turno_nombre"] = tur[c_nombre_turno].astype(str).str.strip() if c_nombre_turno else ""
    out["turno_orden"] = pd.to_numeric(tur[c_orden], errors="coerce").fillna(0).astype(int) if c_orden else 0
    out["cruza_medianoche"] = pd.to_numeric(tur[c_cruza], errors="coerce").fillna(0).astype(int) if c_cruza else 0

    # descanso/comida
    if c_tiene_desc and c_desc_min:
        tiene = pd.to_numeric(tur[c_tiene_desc], errors="coerce").fillna(0).astype(int) == 1
        mins = pd.to_numeric(tur[c_desc_min], errors="coerce").fillna(0).astype(int)
        out["comida_minutos"] = np.where(tiene, mins, 0).astype(int)
    else:
        out["comida_minutos"] = 0

    # si es descanso programado
    if c_es_desc:
        es_desc = pd.to_numeric(tur[c_es_desc], errors="coerce").fillna(0).astype(int) == 1
        out.loc[es_desc, "entrada"] = "DESCANSO"
        out.loc[es_desc, "salida"] = "DESCANSO"

    # defaults (puedes ajustar después si lo necesitas)
    out["entrada_estricta"] = 0
    out["checadas_requeridas"] = 0

    return out


# =========================
# 3) Ajuste nocturno (ciclos)
# =========================

def _ajustar_nocturnos(diario: pd.DataFrame, corte_madrugada_min: int = 7*60, umbral_tarde_prev: int = 18*60) -> pd.DataFrame:
    """
    Si hoy tiene checadas en madrugada (<07:00) y ayer tuvo checada tarde (>=18:00),
    movemos las checadas de madrugada al día anterior (para respetar turno nocturno).
    """
    d = diario.copy()
    d["Fecha_dt"] = pd.to_datetime(d["Fecha"], errors="coerce")

    out_rows = []
    for uid, g in d.sort_values("Fecha_dt").groupby("No. de Usuario", sort=False):
        g = g.copy().reset_index(drop=True)

        for i in range(1, len(g)):
            horas_hoy = list(g.at[i, "horas"]) if isinstance(g.at[i, "horas"], list) else []
            horas_ayer = list(g.at[i-1, "horas"]) if isinstance(g.at[i-1, "horas"], list) else []

            if not horas_hoy or not horas_ayer:
                continue

            min_hoy = [_to_min(x) for x in horas_hoy]
            min_ayer = [_to_min(x) for x in horas_ayer]
            min_hoy = [m for m in min_hoy if m is not None]
            min_ayer = [m for m in min_ayer if m is not None]
            if not min_hoy or not min_ayer:
                continue

            # condición para mover
            if (min(min_hoy) < corte_madrugada_min) and (max(min_ayer) >= umbral_tarde_prev):
                madrugadas = [h for h in horas_hoy if (_to_min(h) is not None and _to_min(h) < corte_madrugada_min)]
                if madrugadas:
                    # mover
                    horas_ayer = sorted(set(horas_ayer + madrugadas))
                    horas_hoy = [h for h in horas_hoy if h not in madrugadas]

                    g.at[i-1, "horas"] = horas_ayer
                    g.at[i, "horas"] = horas_hoy

        # reconstruye campos derivados
        def _recalc(row):
            xs = row["horas"] if isinstance(row["horas"], list) else []
            row["total_checadas"] = len(xs)
            row["entrada"] = xs[0] if xs else ""
            row["salida"] = xs[-1] if xs else ""
            row["descanso_ini"] = xs[1] if len(xs) >= 2 else ""
            row["descanso_fin"] = xs[2] if len(xs) >= 3 else ""

            if len(xs) >= 3:
                a = _to_min(xs[1]); b = _to_min(xs[2])
                row["minutos_comida"] = float(abs(b-a)) if (a is not None and b is not None) else None
            else:
                row["minutos_comida"] = None
            return row

        g = g.apply(_recalc, axis=1)
        # elimina días que se quedaron sin checadas
        g = g[g["total_checadas"] > 0].copy()
        out_rows.append(g)

    if not out_rows:
        return d.drop(columns=["Fecha_dt"], errors="ignore")

    res = pd.concat(out_rows, ignore_index=True)
    return res.drop(columns=["Fecha_dt"], errors="ignore")


# =========================
# 4) Fijos (strict) + comida (FIX series)
# =========================

def aplicar_horarios_fijos_strict(diario: pd.DataFrame, hf: pd.DataFrame, checadas_default: int = 4) -> pd.DataFrame:
    d = diario.merge(hf, on="No. de Usuario", how="left")
    d["es_fijo"] = d["entrada_hf"].notna() & (d["entrada_hf"].astype(str).str.strip() != "")

    d["checadas_requeridas_dia"] = np.where(
        d["es_fijo"], d["checadas_requeridas"], checadas_default
    ).astype(int)

    d["dia_valido"] = d["total_checadas"] >= d["checadas_requeridas_dia"]
    d["faltan"] = (d["checadas_requeridas_dia"] - d["total_checadas"]).clip(lower=0)

    ent_real = pd.to_datetime(d["entrada"], format="%H:%M", errors="coerce")
    ent_prog = pd.to_datetime(d["entrada_hf"], format="%H:%M", errors="coerce")

    d["tarde_estricta"] = (
        d["es_fijo"] &
        (d["entrada_estricta"] == 1) &
        ent_real.notna() & ent_prog.notna() &
        (ent_real > ent_prog)
    )

    d["comida_ok"] = True
    mask = d["es_fijo"] & (d["comida_minutos"] > 0)
    # ✅ FIX de índices
    d.loc[mask, "comida_ok"] = (
        d.loc[mask, "minutos_comida"].notna() &
        (d.loc[mask, "minutos_comida"] <= d.loc[mask, "comida_minutos"])
    )

    d["dia_premio"] = d["dia_valido"] & (~d["tarde_estricta"]) & (d["comida_ok"])

    def _razon(r):
        if not bool(r["dia_valido"]):
            return f"Faltan {int(r['faltan'])} checada(s)"
        if bool(r["tarde_estricta"]):
            return "Retardo (estricto)"
        if not bool(r["comida_ok"]):
            return "Comida excedida / no detectada"
        return "Cumple horario"

    d["razon"] = d.apply(_razon, axis=1)
    d["dia_premio_txt"] = d["dia_premio"].map({True: "Sí", False: "No"})
    return d


# =========================
# 5) Rotativos por depto+día (solo NO fijos)
# =========================

def aplicar_rotativos_depto_dia(diario: pd.DataFrame, emp: pd.DataFrame, tur: pd.DataFrame, ventana_entrada_min: int = 30) -> pd.DataFrame:
    d = diario.copy()
    d = d.merge(emp, on="No. de Usuario", how="left")

    d["Fecha_dt"] = pd.to_datetime(d["Fecha"], errors="coerce")
    d["dia_semana"] = d["Fecha_dt"].dt.day_name(locale="es_ES").fillna("")
    mapa = {
        "Monday": "Lunes", "Tuesday": "Martes", "Wednesday": "Miercoles",
        "Thursday": "Jueves", "Friday": "Viernes", "Saturday": "Sabado", "Sunday": "Domingo",
        "Miércoles": "Miercoles", "Sábado": "Sabado",
    }
    d["dia_semana"] = d["dia_semana"].replace(mapa)
    d["dia_semana"] = d["dia_semana"].astype(str).str.strip().str.capitalize()
    d["dia_semana"] = d["dia_semana"].replace({"Miércoles": "Miercoles", "Sábado": "Sabado"})

    tur2 = tur.copy()
    tur2["dia"] = tur2["dia"].astype(str).str.strip().str.capitalize()
    tur2["dia"] = tur2["dia"].replace({"Miércoles": "Miercoles", "Sábado": "Sabado"})

    # solo NO fijos
    mask_nf = ~d.get("es_fijo", False).fillna(False)

    entrada_real_min = d["entrada"].apply(_to_min)

    d["turno_id_asignado"] = ""
    d["turno_nombre"] = ""
    d["entrada_turno"] = ""
    d["salida_turno"] = ""
    d["asignacion_confianza"] = ""

    # para reglas
    d["conteo_ok_rot"] = True
    d["tarde_rot"] = False
    d["comida_ok_rot"] = True
    d["es_descanso_prog"] = False

    for i in d.index[mask_nf]:
        depto = str(d.at[i, "id_departamento"]) if "id_departamento" in d.columns else ""
        dia = str(d.at[i, "dia_semana"])
        td = tur2[(tur2["id_departamento"] == depto) & (tur2["dia"] == dia)]
        if td.empty:
            d.at[i, "asignacion_confianza"] = "SIN TURNO"
            continue

        # elige el turno más cercano a la entrada real
        diffs = []
        for idx, r in td.iterrows():
            ent = _to_min(str(r.get("entrada", "")).strip())
            diffs.append((idx, _delta_minutes(entrada_real_min.at[i], ent)))
        diffs.sort(key=lambda x: x[1])
        idx_turno, best = diffs[0]
        r = tur2.loc[int(idx_turno)]

        d.at[i, "turno_id_asignado"] = str(int(idx_turno))
        d.at[i, "turno_nombre"] = str(r.get("turno_nombre", "")).strip()
        d.at[i, "entrada_turno"] = str(r.get("entrada", "")).strip()
        d.at[i, "salida_turno"] = str(r.get("salida", "")).strip()
        d.at[i, "asignacion_confianza"] = "ALTA" if best <= 30 else ("MEDIA" if best <= 90 else "BAJA")

        ent_prog = str(r.get("entrada", "")).strip().upper()
        sal_prog = str(r.get("salida", "")).strip().upper()

        if ent_prog == "DESCANSO" or sal_prog == "DESCANSO":
            d.at[i, "es_descanso_prog"] = True
            continue

        chec_prog = _safe_int(r.get("checadas_requeridas", 0))
        if chec_prog > 0:
            d.at[i, "conteo_ok_rot"] = int(d.at[i, "total_checadas"]) >= chec_prog

        # tarde por ventana (si quisieras estricta en rotativo, aquí se activa)
        ent_real_dt = pd.to_datetime(d.at[i, "entrada"], format="%H:%M", errors="coerce")
        ent_prog_dt = pd.to_datetime(d.at[i, "entrada_turno"], format="%H:%M", errors="coerce")
        if pd.notna(ent_real_dt) and pd.notna(ent_prog_dt):
            limite = ent_prog_dt + pd.to_timedelta(ventana_entrada_min, unit="m")
            d.at[i, "tarde_rot"] = ent_real_dt > limite

        comida_prog = _safe_int(r.get("comida_minutos", 0))
        if comida_prog > 0:
            minc = d.at[i, "minutos_comida"]
            d.at[i, "comida_ok_rot"] = (minc is not None) and (not (isinstance(minc, float) and np.isnan(minc))) and (float(minc) <= comida_prog)

    # aplica premio rotativo (solo no fijos)
    mask_desc = mask_nf & d["es_descanso_prog"].fillna(False)
    d.loc[mask_desc, "dia_premio"] = False
    d.loc[mask_desc, "razon"] = "DESCANSO"

    mask_work = mask_nf & (~d["es_descanso_prog"].fillna(False))
    d.loc[mask_work, "dia_premio"] = (
        d.loc[mask_work, "dia_valido"] &
        d.loc[mask_work, "conteo_ok_rot"] &
        (~d.loc[mask_work, "tarde_rot"]) &
        (d.loc[mask_work, "comida_ok_rot"])
    )

    def _razon_rot(r):
        if bool(r.get("es_descanso_prog", False)):
            return "DESCANSO"
        if not bool(r.get("dia_valido", True)):
            return f"Faltan {int(r.get('faltan', 0))} checada(s)"
        if not bool(r.get("conteo_ok_rot", True)):
            return "Checadas insuficientes (rotativo)"
        if bool(r.get("tarde_rot", False)):
            return "Retardo (rotativo)"
        if not bool(r.get("comida_ok_rot", True)):
            return "Comida excedida / no detectada (rotativo)"
        return "Cumple horario"

    d.loc[mask_nf, "razon"] = d.loc[mask_nf].apply(_razon_rot, axis=1)
    d["dia_premio_txt"] = d["dia_premio"].map({True: "Sí", False: "No"})
    return d.drop(columns=["Fecha_dt"], errors="ignore")


# =========================
# 6) Resumen semanal (premio estricto)
# =========================

def resumen_semanal_stricto(diario: pd.DataFrame) -> pd.DataFrame:
    d = diario.copy()

    def _premio(grp: pd.DataFrame) -> bool:
        # “un solo día incorrecto cancela el premio”
        # Si existe cualquier día con dia_premio=False => premio=False
        return bool(grp["dia_premio"].fillna(False).all())

    res = (
        d.groupby("No. de Usuario", as_index=False)
         .agg(
            Nombre=("Nombre", "first"),
            Apellido=("Apellido", "first"),
            id_departamento=("id_departamento", "first"),
            nombre_departamento=("nombre_departamento", "first"),
            dias=("Fecha", "nunique"),
            dias_premio=("dia_premio", "sum"),
            premio=("dia_premio", _premio),
         )
    )
    res["premio_txt"] = res["premio"].map({True: "Sí", False: "No"})
    return res


# =========================
# ENTRY POINT (lo llama tu app.py)
# =========================

def procesar_csv_tarjeta_tiempo(
    ruta_csv: str,
    checadas_requeridas: int = 4,
    ruta_horarios_fijos: str | None = None,
    ruta_empleados_depto: str | None = None,
    ruta_turnos_catalogo: str | None = None,
    **_kwargs
):
    diario = cargar_datos_tarjeta_tiempo(ruta_csv)

    # merge empleados (para Nombre/depto)
    if ruta_empleados_depto:
        emp = cargar_empleados_depto(ruta_empleados_depto)
        diario = diario.merge(emp, on="No. de Usuario", how="left")
    else:
        diario["Nombre"] = ""
        diario["Apellido"] = ""
        diario["id_departamento"] = ""
        diario["nombre_departamento"] = ""

    # base válido por conteo
    diario["checadas_requeridas_dia"] = int(checadas_requeridas)
    diario["dia_valido"] = diario["total_checadas"] >= diario["checadas_requeridas_dia"]
    diario["faltan"] = (diario["checadas_requeridas_dia"] - diario["total_checadas"]).clip(lower=0)

    # Ajuste nocturno (ciclos)
    diario = _ajustar_nocturnos(diario)

    # Horarios fijos
    if ruta_horarios_fijos:
        hf = cargar_horarios_fijos(ruta_horarios_fijos)
        diario = aplicar_horarios_fijos_strict(diario, hf, checadas_default=int(checadas_requeridas))
    else:
        diario["es_fijo"] = False
        diario["dia_premio"] = diario["dia_valido"]
        diario["razon"] = diario["dia_premio"].map({True: "Cumple horario", False: "Día inválido"})
        diario["dia_premio_txt"] = diario["dia_premio"].map({True: "Sí", False: "No"})

    # Rotativos para NO fijos
    if ruta_empleados_depto and ruta_turnos_catalogo:
        tur = cargar_turnos_catalogo(ruta_turnos_catalogo)
        diario = aplicar_rotativos_depto_dia(diario, emp, tur, ventana_entrada_min=30)

    semanal = resumen_semanal_stricto(diario)
    return semanal, diario
