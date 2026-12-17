#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
actualizar_clima.py
Sincroniza datos horarios y actuales desde la plataforma Omixom (https://new.omixom.com)
para las estaciones de Ganadera Valle de Anta S.A. usando credenciales en variables
de entorno (OMIXOM_USERNAME / OMIXOM_PASSWORD) o archivo local .env (excluido de Git).

Genera:
  - historico_horario.json / .csv / .xlsx (serie horaria acumulada persistente en GitHub)
  - datos_diarios.json / .csv / .xlsx (acumulado diario histórico persistente)
  - downld02.txt y downld08.txt (ventanas livianas para gráficos web)
  - NOAAMO.TXT, NOAAYR.TXT, NOAAYR_<año>.TXT y anios_disponibles.json
  - YYYY_MM.pdf e informes.json (informes PDF mensuales cerrados)
  - current.json (condiciones actuales + extremos diarios/mensuales/anuales + sol)

Variables derivadas calculadas por esta plataforma:
  - Wind Chill e Índice de Calor
  - ET0 diaria estimada mediante Hargreaves-Samani (FAO-56) al no haber piranómetro
"""

import os
import json
import math
import time
import argparse
import urllib.request
import urllib.error
import http.cookiejar
from pathlib import Path
from datetime import datetime, timedelta, timezone

import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from generar_pdf_noaa import (
    parse_noaa_txt, generar_pdf, actualizar_historial_json
)

BASE_DIR = Path(__file__).resolve().parent
TZ_LOCAL = timezone(timedelta(hours=-3))
OMIXOM_BASE = "https://new.omixom.com"

COMPASS_16 = [
    "N", "NNE", "NE", "ENE", "E", "ESE", "SE", "SSE",
    "S", "SSW", "SW", "WSW", "W", "WNW", "NW", "NNW"
]

MONTH_ABBR_EN = [
    "", "JAN", "FEB", "MAR", "APR", "MAY", "JUN",
    "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"
]

METEO_COLS = [
    "Fecha", "Hora", "Temp Aire (°C)", "Temp Máx (°C)", "Temp Mín (°C)",
    "Humedad (%)", "Punto Rocío (°C)", "Sens. Térmica (°C)", "Índice Calor (°C)",
    "Presión (hPa)", "Viento (km/h)", "Ráfaga (km/h)", "Dir (°N)", "Rumbo",
    "Delta T (°C)", "ITH", "Lluvia (mm)"
]


def load_env_file():
    env_path = BASE_DIR / ".env"
    if env_path.exists():
        with open(env_path, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if line and not line.startswith("#") and "=" in line:
                    k, v = line.split("=", 1)
                    os.environ.setdefault(k.strip(), v.strip())


def load_config():
    cfg_path = BASE_DIR / "station_config.json"
    with open(cfg_path, "r", encoding="utf-8") as f:
        return json.load(f)


def safe_float(val):
    if val is None:
        return None
    try:
        v = float(val)
        return None if math.isnan(v) or math.isinf(v) else v
    except (TypeError, ValueError):
        return None


def deg_to_compass(deg):
    if deg is None:
        return "---"
    try:
        d = float(deg) % 360.0
        idx = int((d + 11.25) // 22.5) % 16
        return COMPASS_16[idx]
    except (TypeError, ValueError):
        return "---"


def dominant_direction(dirs_deg_and_speed):
    valid = [(d, s) for d, s in dirs_deg_and_speed if d is not None]
    if not valid:
        return "---"
    sx = 0.0
    sy = 0.0
    for deg, spd in valid:
        w = max(float(spd or 1.0), 0.5)
        rad = math.radians(float(deg))
        sx += w * math.sin(rad)
        sy += w * math.cos(rad)
    if abs(sx) < 1e-9 and abs(sy) < 1e-9:
        return deg_to_compass(valid[0][0])
    ang = math.degrees(math.atan2(sx, sy)) % 360.0
    return deg_to_compass(ang)


def calc_dew_point(temp_c, hum_pct):
    if temp_c is None or hum_pct is None or hum_pct <= 0:
        return None
    a, b = 17.625, 243.04
    rh = max(min(float(hum_pct), 100.0), 1.0)
    gamma = math.log(rh / 100.0) + (a * float(temp_c)) / (b + float(temp_c))
    return round((b * gamma) / (a - gamma), 1)


def calc_wind_chill(temp_c, wind_kmh):
    if temp_c is None:
        return None
    t = float(temp_c)
    if t <= 10.0 and wind_kmh is not None and float(wind_kmh) > 4.8:
        v = float(wind_kmh)
        wc = 13.12 + 0.6215 * t - 11.37 * (v ** 0.16) + 0.3965 * t * (v ** 0.16)
        return round(wc, 1)
    return round(t, 1)


def calc_heat_index(temp_c, hum_pct):
    if temp_c is None:
        return None
    t = float(temp_c)
    if hum_pct is None or t < 20.0:
        return round(t, 1)
    rh = float(hum_pct)
    tf = t * 9.0 / 5.0 + 32.0
    hi = 0.5 * (tf + 61.0 + ((tf - 68.0) * 1.2) + (rh * 0.094))
    if (hi + tf) / 2.0 >= 80.0:
        hi = (
            -42.379
            + 2.04901523 * tf
            + 10.14333127 * rh
            - 0.22475541 * tf * rh
            - 0.00683783 * tf * tf
            - 0.05481717 * rh * rh
            + 0.00122874 * tf * tf * rh
            + 0.00085282 * tf * rh * rh
            - 0.00000199 * tf * tf * rh * rh
        )
        if rh < 13.0 and 80.0 <= tf <= 112.0:
            hi -= ((13.0 - rh) / 4.0) * math.sqrt((17.0 - abs(tf - 95.0)) / 17.0)
        elif rh > 85.0 and 80.0 <= tf <= 87.0:
            hi += ((rh - 85.0) / 10.0) * ((87.0 - tf) / 5.0)
    hi_c = (hi - 32.0) * 5.0 / 9.0
    return round(max(hi_c, t) if t >= 26.7 else t, 1)


def calc_daily_et0_hargreaves(date_iso, t_mean, t_max, t_min, lat_deg):
    """
    Estima la Evapotranspiración de Referencia diaria (ET0 en mm/día)
    mediante Hargreaves-Samani (FAO-56 Ec. 52) cuando la estación no posee piranómetro.
    """
    if t_mean is None or t_max is None or t_min is None:
        return None
    try:
        d_obj = datetime.strptime(date_iso, "%Y-%m-%d").date()
        j = d_obj.timetuple().tm_yday
        phi = math.radians(float(lat_deg))
        dr = 1.0 + 0.033 * math.cos((2.0 * math.pi / 365.0) * j)
        dec = 0.409 * math.sin((2.0 * math.pi / 365.0) * j - 1.39)
        ws = math.acos(max(-1.0, min(1.0, -math.tan(phi) * math.tan(dec))))
        gsc = 0.0820
        ra_mj = (24.0 * 60.0 / math.pi) * gsc * dr * (
            ws * math.sin(phi) * math.sin(dec) + math.cos(phi) * math.cos(dec) * math.sin(ws)
        )
        ra_mm = ra_mj * 0.408
        tr = max(0.0, float(t_max) - float(t_min))
        et0 = 0.0023 * (float(t_mean) + 17.8) * math.sqrt(tr) * ra_mm
        return round(max(0.0, et0), 2)
    except Exception:
        return None


def calc_bar_trend(records_sorted):
    if len(records_sorted) < 2:
        return "Estable"
    latest = records_sorted[-1]
    if latest.get("bar") is None:
        return "Estable"
    target_ts = latest["ts"] - 3 * 3600
    candidates = [
        r for r in records_sorted[:-1]
        if r.get("bar") is not None and abs(r["ts"] - target_ts) <= 5400
    ]
    if not candidates:
        return "Estable"
    prev = min(candidates, key=lambda r: abs(r["ts"] - target_ts))
    diff = float(latest["bar"]) - float(prev["bar"])
    if diff >= 2.0:
        return "Subiendo rápidamente"
    if diff >= 0.7:
        return "Subiendo lentamente"
    if diff <= -2.0:
        return "Bajando rápidamente"
    if diff <= -0.7:
        return "Bajando lentamente"
    return "Estable"


def calc_sunrise_sunset(lat, lon, date_obj, tz_hours=-3.0):
    try:
        n = date_obj.timetuple().tm_yday
        lng_hour = lon / 15.0

        def calc_event(is_sunrise):
            t = n + ((6.0 - lng_hour) / 24.0) if is_sunrise else n + ((18.0 - lng_hour) / 24.0)
            M = (0.9856 * t) - 3.289
            L = (M + (1.916 * math.sin(math.radians(M))) +
                 (0.020 * math.sin(math.radians(2 * M))) + 282.634) % 360.0
            RA = math.degrees(math.atan(0.91764 * math.tan(math.radians(L)))) % 360.0
            L_quadrant = (math.floor(L / 90.0)) * 90.0
            RA_quadrant = (math.floor(RA / 90.0)) * 90.0
            RA = (RA + (L_quadrant - RA_quadrant)) / 15.0
            sin_dec = 0.39782 * math.sin(math.radians(L))
            cos_dec = math.cos(math.asin(sin_dec))
            cos_h = (math.cos(math.radians(90.833)) - (sin_dec * math.sin(math.radians(lat)))) / (
                cos_dec * math.cos(math.radians(lat))
            )
            if cos_h > 1 or cos_h < -1:
                return "--:--"
            H = 360.0 - math.degrees(math.acos(cos_h)) if is_sunrise else math.degrees(math.acos(cos_h))
            H = H / 15.0
            T = H + RA - (0.06571 * t) - 6.622
            UT = (T - lng_hour) % 24.0
            local_t = (UT + tz_hours) % 24.0
            hh = int(local_t)
            mm = int(round((local_t - hh) * 60))
            if mm == 60:
                hh = (hh + 1) % 24
                mm = 0
            return f"{hh:02d}:{mm:02d}"

        return calc_event(True), calc_event(False)
    except Exception:
        return "--:--", "--:--"


class OmixomClient:
    def __init__(self, username, password):
        self.cj = http.cookiejar.CookieJar()
        self.opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(self.cj))
        self.username = username
        self.password = password

    def rpc(self, path, payload, retries=3):
        body = json.dumps({"json": payload}).encode("utf-8")
        for attempt in range(retries):
            req = urllib.request.Request(
                f"{OMIXOM_BASE}/api/web/rpc/{path}",
                data=body,
                method="POST",
                headers={
                    "User-Agent": "Mozilla/5.0 (compatible; OmixomSync/1.0)",
                    "Content-Type": "application/json",
                    "Accept": "application/json",
                    "Origin": OMIXOM_BASE,
                    "Referer": f"{OMIXOM_BASE}/login",
                },
            )
            try:
                with self.opener.open(req, timeout=35) as resp:
                    raw = resp.read().decode("utf-8", "replace").strip()
                    return json.loads(raw) if raw else {}
            except urllib.error.HTTPError as e:
                if e.code in (429, 500, 502, 503, 504) and attempt < retries - 1:
                    time.sleep(2.5 * (attempt + 1))
                    continue
                raise
            except Exception:
                if attempt < retries - 1:
                    time.sleep(2.5 * (attempt + 1))
                    continue
                raise

    def login(self):
        self.rpc("auth/login", {"username": self.username, "password": self.password})


def parse_utc_to_local(iso_str):
    s = iso_str.replace("Z", "+00:00")
    dt_utc = datetime.fromisoformat(s)
    return dt_utc.astimezone(TZ_LOCAL)


def discover_meteo_modules(station_meta):
    """Identifica automáticamente los IDs de módulos meteorológicos (omitiendo batería/panel/GPRS)."""
    by_key = {}
    for m in station_meta.get("modules", []):
        if not m.get("enabled"):
            continue
        title = ((m.get("type") or {}).get("title") or "").strip().lower()
        mid = int(m["id"])
        if title == "temperatura":
            by_key["temp"] = mid
        elif title == "humedad":
            by_key["hum"] = mid
        elif title == "punto de rocío":
            by_key["dew"] = mid
        elif title == "presión":
            by_key["bar"] = mid
        elif title == "registro de lluvia":
            by_key["rain"] = mid
        elif title == "velocidad de viento":
            by_key["wind"] = mid
        elif title == "ráfaga de viento":
            by_key["gust"] = mid
        elif title == "dirección de viento":
            by_key["dir"] = mid
        elif title == "delta t":
            by_key["delta_t"] = mid
        elif title == "ith":
            by_key["ith"] = mid
    return by_key


def fetch_hourly_window(client, modules_map, start_dt_local, end_dt_local):
    """Consulta measurements/buckets (bucket='hour') en bloques <= 85 días para todos los sensores meteo."""
    all_buckets = {k: {} for k in modules_map}
    cursor = start_dt_local
    while cursor < end_dt_local:
        chunk_end = min(cursor + timedelta(days=80), end_dt_local)
        s_iso = cursor.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        e_iso = chunk_end.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        for key, mid in modules_map.items():
            res = client.rpc("measurements/buckets", {
                "moduleId": mid,
                "start": s_iso,
                "end": e_iso,
                "bucket": "hour",
            })
            for item in res.get("json") or []:
                all_buckets[key][item["start"]] = item
        cursor = chunk_end

    # Unificar por timestamp horario
    all_ts = sorted({ts for m_dict in all_buckets.values() for ts in m_dict})
    records = []
    for utc_iso in all_ts:
        dt_loc = parse_utc_to_local(utc_iso)
        t_b = all_buckets.get("temp", {}).get(utc_iso)
        h_b = all_buckets.get("hum", {}).get(utc_iso)
        d_b = all_buckets.get("dew", {}).get(utc_iso)
        p_b = all_buckets.get("bar", {}).get(utc_iso)
        r_b = all_buckets.get("rain", {}).get(utc_iso)
        w_b = all_buckets.get("wind", {}).get(utc_iso)
        g_b = all_buckets.get("gust", {}).get(utc_iso)
        dir_b = all_buckets.get("dir", {}).get(utc_iso)
        dt_b = all_buckets.get("delta_t", {}).get(utc_iso)
        ith_b = all_buckets.get("ith", {}).get(utc_iso)

        t_out = safe_float(t_b.get("avg")) if t_b else None
        t_max = safe_float(t_b.get("max")) if t_b else t_out
        t_min = safe_float(t_b.get("min")) if t_b else t_out
        hum = safe_float(h_b.get("avg")) if h_b else None
        hum_max = safe_float(h_b.get("max")) if h_b else hum
        hum_min = safe_float(h_b.get("min")) if h_b else hum
        dew = safe_float(d_b.get("avg")) if d_b else calc_dew_point(t_out, hum)
        bar = safe_float(p_b.get("avg")) if p_b else None
        rain = safe_float(r_b.get("sum")) if r_b else 0.0
        wind = safe_float(w_b.get("avg")) if w_b else None
        gust = safe_float(g_b.get("max")) if g_b else wind
        w_deg = safe_float(dir_b.get("avg")) if dir_b else None
        w_deg_int = int(round(w_deg)) % 360 if w_deg is not None else None
        w_dir = deg_to_compass(w_deg_int)
        delta_t = safe_float(dt_b.get("avg")) if dt_b else None
        ith = safe_float(ith_b.get("avg")) if ith_b else None

        if all(x is None for x in (t_out, hum, bar, wind, gust)):
            continue

        records.append({
            "ts": int(dt_loc.timestamp()),
            "dt_iso": dt_loc.strftime("%Y-%m-%d %H:%M"),
            "date_str": dt_loc.strftime("%d/%m/%y"),
            "time_str": dt_loc.strftime("%H:%M"),
            "temp_out": round(t_out, 1) if t_out is not None else None,
            "temp_max": round(t_max, 1) if t_max is not None else None,
            "temp_min": round(t_min, 1) if t_min is not None else None,
            "hum_out": round(hum, 1) if hum is not None else None,
            "hum_max": round(hum_max, 1) if hum_max is not None else None,
            "hum_min": round(hum_min, 1) if hum_min is not None else None,
            "dew_point": round(dew, 1) if dew is not None else None,
            "wind_chill": calc_wind_chill(t_out, wind),
            "heat_index": calc_heat_index(t_out, hum),
            "bar": round(bar, 1) if bar is not None else None,
            "wind_speed": round(wind, 1) if wind is not None else None,
            "wind_gust": round(gust, 1) if gust is not None else None,
            "wind_deg": w_deg_int,
            "wind_dir": w_dir,
            "delta_t": round(delta_t, 1) if delta_t is not None else None,
            "ith": round(ith, 1) if ith is not None else None,
            "rain_mm": round(rain or 0.0, 1),
        })
    records.sort(key=lambda r: r["ts"])
    return records


def record_to_meteo_row(r):
    def fmt(v, dec=1):
        return f"{v:.{dec}f}" if v is not None else ""

    return [
        r["date_str"],
        r["time_str"],
        fmt(r.get("temp_out"), 1),
        fmt(r.get("temp_max"), 1),
        fmt(r.get("temp_min"), 1),
        fmt(r.get("hum_out"), 1),
        fmt(r.get("dew_point"), 1),
        fmt(r.get("wind_chill"), 1),
        fmt(r.get("heat_index"), 1),
        fmt(r.get("bar"), 1),
        fmt(r.get("wind_speed"), 1),
        fmt(r.get("wind_gust"), 1),
        str(r["wind_deg"]) if r.get("wind_deg") is not None else "",
        r.get("wind_dir") or "---",
        fmt(r.get("delta_t"), 1),
        fmt(r.get("ith"), 1),
        fmt(r.get("rain_mm") or 0.0, 1),
    ]


def export_excel_table(df, xlsx_path, title_text, sheet_name="Datos Meteorológicos"):
    header_fill = PatternFill(start_color="1F4E78", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    data_font = Font(name="Calibri", size=10)
    zebra_fill = PatternFill(start_color="F2F7FA", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name
    total_cols = max(len(df.columns), 1)
    last_col_letter = get_column_letter(total_cols)
    ws.merge_cells(f"A1:{last_col_letter}1")
    ws["A1"] = title_text
    ws["A1"].font = Font(name="Calibri", size=14, bold=True, color="1F4E78")

    for col_idx, col_name in enumerate(df.columns, 1):
        cell = ws.cell(row=3, column=col_idx, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for r_idx, (_, row) in enumerate(df.iterrows()):
        row_num = r_idx + 4
        fill = zebra_fill if r_idx % 2 == 1 else PatternFill(fill_type=None)
        for c_idx, val in enumerate(row, 1):
            cell = ws.cell(row=row_num, column=c_idx)
            val_str = str(val).strip() if pd.notna(val) else ""
            if val_str in ("---", ""):
                cell.value = ""
            else:
                try:
                    num_val = float(val_str)
                    cell.value = num_val
                    if "." in val_str:
                        decs = len(val_str.split(".")[1])
                        cell.number_format = "0.00" if decs >= 2 else "0.0"
                    else:
                        cell.number_format = "0"
                except (ValueError, TypeError):
                    cell.value = val_str
            cell.font = data_font
            if fill.fill_type:
                cell.fill = fill
            cell.border = thin_border
            cell.alignment = Alignment(horizontal="center", vertical="center")

    for col in ws.columns:
        ws.column_dimensions[get_column_letter(col[0].column)].width = 14
    ws.freeze_panes = "A4"
    wb.save(xlsx_path)


def export_txt_window(records, txt_path, station_title, report_label):
    txt_lines = [
        f"Estación Meteorológica {station_title} — {report_label}",
        "Fecha     Hora     Temp  TMáx  TMín   Hum  Rocío  S.Térm  I.Calor  Presión  Viento  Ráfaga  Dir°  Rumbo  DeltaT   ITH  Lluvia",
        "                  (°C)  (°C)  (°C)   (%)  (°C)    (°C)    (°C)    (hPa)   (km/h)  (km/h)  (°N)          (°C)          (mm)",
        "--------------------------------------------------------------------------------------------------------------------------------",
    ]
    for r in records:
        row = record_to_meteo_row(r)
        f_val = lambda s: s if s != "" else "---"
        line = (
            f"{row[0]:<8s}  {row[1]:>5s}  "
            f"{f_val(row[2]):>5s} {f_val(row[3]):>5s} {f_val(row[4]):>5s} "
            f"{f_val(row[5]):>5s} {f_val(row[6]):>6s} {f_val(row[7]):>6s} {f_val(row[8]):>7s} "
            f"{f_val(row[9]):>7s} {f_val(row[10]):>6s} {f_val(row[11]):>6s} {f_val(row[12]):>5s} "
            f"{row[13]:>5s} {f_val(row[14]):>6s} {f_val(row[15]):>5s} {f_val(row[16]):>6s}"
        )
        txt_lines.append(line)
    with open(txt_path, "w", encoding="utf-8") as f:
        f.write("\n".join(txt_lines) + "\n")


def summarize_day(date_iso, recs, cfg):
    temps = [(r.get("temp_max") if r.get("temp_max") is not None else r.get("temp_out"), r["time_str"])
             for r in recs if (r.get("temp_max") is not None or r.get("temp_out") is not None)]
    temps_min = [(r.get("temp_min") if r.get("temp_min") is not None else r.get("temp_out"), r["time_str"])
                 for r in recs if (r.get("temp_min") is not None or r.get("temp_out") is not None)]
    t_outs = [r["temp_out"] for r in recs if r.get("temp_out") is not None]
    if not t_outs:
        return None

    t_mean = sum(t_outs) / len(t_outs)
    t_max, t_max_time = max(temps, key=lambda x: x[0])
    t_min, t_min_time = min(temps_min, key=lambda x: x[0])

    hums = [r["hum_out"] for r in recs if r.get("hum_out") is not None]
    hums_hi = [r.get("hum_max") if r.get("hum_max") is not None else r.get("hum_out") for r in recs if r.get("hum_out") is not None]
    hums_lo = [r.get("hum_min") if r.get("hum_min") is not None else r.get("hum_out") for r in recs if r.get("hum_out") is not None]
    bars = [r["bar"] for r in recs if r.get("bar") is not None]
    rains = [r.get("rain_mm") or 0.0 for r in recs]
    dts = [r["delta_t"] for r in recs if r.get("delta_t") is not None]
    iths = [r["ith"] for r in recs if r.get("ith") is not None]
    winds = [r["wind_speed"] for r in recs if r.get("wind_speed") is not None]
    gusts = [(r.get("wind_gust") if r.get("wind_gust") is not None else r.get("wind_speed"), r["time_str"])
             for r in recs if (r.get("wind_gust") is not None or r.get("wind_speed") is not None)]
    dirs = [(r.get("wind_deg"), r.get("wind_speed")) for r in recs if r.get("wind_deg") is not None]

    dt_frac = 1.0 / 24.0
    hdd = sum(max(0.0, 18.3 - t) * dt_frac for t in t_outs)
    cdd = sum(max(0.0, t - 18.3) * dt_frac for t in t_outs)

    w_med = (sum(winds) / len(winds)) if winds else 0.0
    g_max, g_max_time = max(gusts, key=lambda x: x[0]) if gusts else (0.0, "--:--")
    et0_est = calc_daily_et0_hargreaves(date_iso, t_mean, t_max, t_min, cfg["latitude"])

    return {
        "fecha": date_iso,
        "temp_media": round(t_mean, 1),
        "temp_max": round(t_max, 1),
        "hora_max": t_max_time,
        "temp_min": round(t_min, 1),
        "hora_min": t_min_time,
        "hum_media": round(sum(hums) / len(hums), 1) if hums else None,
        "hum_max": round(max(hums_hi), 1) if hums_hi else None,
        "hum_min": round(min(hums_lo), 1) if hums_lo else None,
        "presion_med": round(sum(bars) / len(bars), 1) if bars else None,
        "lluvia_mm": round(sum(rains), 1),
        "lluvia_max_horaria": round(max(rains), 1) if rains else 0.0,
        "delta_t_med": round(sum(dts) / len(dts), 1) if dts else None,
        "ith_max": round(max(iths), 1) if iths else None,
        "et_mm": et0_est,
        "viento_med": round(w_med, 1),
        "rafaga_max": round(g_max, 1),
        "hora_rafaga": g_max_time,
        "dir_dom": dominant_direction(dirs),
        "grados_calor": round(hdd, 1),
        "grados_frio": round(cdd, 1),
        "registros": len(recs),
    }


def save_daily_files(daily_map, cfg):
    days_sorted = sorted(daily_map.values(), key=lambda x: x["fecha"])
    with open(BASE_DIR / "datos_diarios.json", "w", encoding="utf-8") as f:
        json.dump(days_sorted, f, indent=2, ensure_ascii=False)

    cols = [
        "fecha", "temp_media", "temp_max", "hora_max", "temp_min", "hora_min",
        "hum_media", "hum_max", "hum_min", "presion_med", "lluvia_mm",
        "lluvia_max_horaria", "delta_t_med", "ith_max", "et_mm",
        "viento_med", "rafaga_max", "hora_rafaga", "dir_dom",
        "grados_calor", "grados_frio", "registros"
    ]
    df = pd.DataFrame(days_sorted, columns=cols)
    df.to_csv(BASE_DIR / "datos_diarios.csv", index=False, encoding="utf-8-sig")

    col_labels = [
        "Fecha", "Temp Media (°C)", "Temp Máx (°C)", "Hora Máx", "Temp Mín (°C)", "Hora Mín",
        "Hum Media (%)", "Hum Máx (%)", "Hum Mín (%)", "Presión Media (hPa)", "Lluvia Total (mm)",
        "Máx Horaria (mm/h)", "Delta T Med (°C)", "ITH Máx", "ET0 Calc. Hargreaves (mm)",
        "Viento Med (km/h)", "Ráfaga Máx (km/h)", "Hora Ráfaga", "Dir Dom",
        "Grados Calor", "Grados Frío", "Registros (hs)"
    ]
    df_xls = df.copy()
    df_xls.columns = col_labels
    export_excel_table(
        df_xls,
        BASE_DIR / "datos_diarios.xlsx",
        f"{cfg['owner']} - {cfg['name']} - Historial Diario (ET0 Calc. Hargreaves-Samani)",
        sheet_name="Resumen Diario",
    )
    return days_sorted


def format_dms(deg_val, is_lat=True):
    hemi = ("S" if deg_val < 0 else "N") if is_lat else ("W" if deg_val < 0 else "E")
    v = abs(float(deg_val))
    d = int(v)
    m_full = (v - d) * 60.0
    m = int(m_full)
    s = int(round((m_full - m) * 60.0))
    if s == 60:
        m += 1
        s = 0
    if m == 60:
        d += 1
        m = 0
    return f"{d:2d}° {m:02d}' {s:02d}\" {hemi}"


def build_noaamo_text(year, month, days_list, cfg):
    mon_abbr = MONTH_ABBR_EN[month]
    name = cfg["short_name"].upper()[:18]
    city = cfg["city"].upper()[:18]
    state = cfg["province"].upper()[:18]
    elev = int(round(cfg["elevation_m"]))
    lat_str = format_dms(cfg["latitude"], True)
    lon_str = format_dms(cfg["longitude"], False)

    lines = [
        f"                   MONTHLY CLIMATOLOGICAL SUMMARY for {mon_abbr}. {year}",
        "",
        f"NAME: {name}   CITY: {city}   STATE: {state}",
        f"ELEV:  {elev:4d} m  LAT: {lat_str}  LONG: {lon_str}",
        "",
        "                   TEMPERATURE (°C), RAIN  (mm), WIND SPEED (km/hr)",
        "",
        "                                      HEAT  COOL        AVG",
        "    MEAN                              DEG   DEG         WIND                 DOM",
        "DAY TEMP  HIGH   TIME   LOW    TIME   DAYS  DAYS  RAIN  SPEED HIGH   TIME    DIR",
        "------------------------------------------------------------------------------------",
    ]

    days_sorted = sorted(days_list, key=lambda x: x["fecha"])
    t_means, t_his, t_los, rains, w_avgs, w_his, dirs = [], [], [], [], [], [], []
    tot_hdd, tot_cdd = 0.0, 0.0
    abs_hi, abs_hi_day = -999.0, 1
    abs_lo, abs_lo_day = 999.0, 1
    abs_w_hi, abs_w_day = -1.0, 1
    max_rain, max_rain_date = 0.0, ""
    c_ge32, c_le0_max, c_le0_min, c_lem18 = 0, 0, 0, 0
    r_02, r_2, r_20 = 0, 0, 0

    for d in days_sorted:
        day_num = int(d["fecha"].split("-")[2])
        tm = d["temp_media"]
        th = d["temp_max"] if d["temp_max"] is not None else tm
        tl = d["temp_min"] if d["temp_min"] is not None else tm
        th_t = d.get("hora_max") or "--"
        tl_t = d.get("hora_min") or "--"
        hdd = d.get("grados_calor") or 0.0
        cdd = d.get("grados_frio") or 0.0
        rn = d.get("lluvia_mm") or 0.0
        wa = d.get("viento_med") or 0.0
        wh = d.get("rafaga_max") or 0.0
        wh_t = d.get("hora_rafaga") or "--"
        wdir = d.get("dir_dom") or "---"

        lines.append(
            f"{day_num:2d}  {tm:4.1f}  {th:4.1f}  {th_t:>6s}  {tl:4.1f}  {tl_t:>6s}  "
            f"{hdd:4.1f}  {cdd:4.1f}  {rn:4.1f}  {wa:4.1f}  {wh:4.1f}  {wh_t:>6s}  {wdir:>4s}"
        )

        t_means.append(tm)
        t_his.append(th)
        t_los.append(tl)
        rains.append(rn)
        w_avgs.append(wa)
        w_his.append(wh)
        if wdir != "---":
            dirs.append(wdir)

        tot_hdd += hdd
        tot_cdd += cdd
        if th > abs_hi:
            abs_hi, abs_hi_day = th, day_num
        if tl < abs_lo:
            abs_lo, abs_lo_day = tl, day_num
        if wh > abs_w_hi:
            abs_w_hi, abs_w_day = wh, day_num
        if rn > max_rain:
            max_rain = rn
            max_rain_date = f"{day_num:02d}/{month:02d}/{str(year)[-2:]}"

        if th >= 32.0:
            c_ge32 += 1
        if th <= 0.0:
            c_le0_max += 1
        if tl <= 0.0:
            c_le0_min += 1
        if tl <= -18.0:
            c_lem18 += 1
        if rn > 0.2:
            r_02 += 1
        if rn > 2.0:
            r_2 += 1
        if rn > 20.0:
            r_20 += 1

    lines.append("-------------------------------------------------------------------------------------")

    if t_means:
        mean_all = sum(t_means) / len(t_means)
        sum_rain = sum(rains)
        mean_w = sum(w_avgs) / len(w_avgs)
        dom_mo = max(set(dirs), key=dirs.count) if dirs else "---"
        lines.append(
            f"    {mean_all:4.1f}  {abs_hi:4.1f}    {abs_hi_day:2d}    {abs_lo:4.1f}    {abs_lo_day:2d}    "
            f"{tot_hdd:4.1f} {tot_cdd:5.1f}  {sum_rain:4.1f}  {mean_w:4.1f}  {abs_w_hi:4.1f}    {abs_w_day:2d}    {dom_mo:>4s}"
        )
    else:
        lines.append("    --    --      --    --      --     0.0   0.0   0.0   0.0   0.0     --     ---")

    lines.append("")
    lines.append(f"Max >=  32.0: {c_ge32:2d}")
    lines.append(f"Max <=   0.0: {c_le0_max:2d}")
    lines.append(f"Min <=   0.0: {c_le0_min:2d}")
    lines.append(f"Min <= -18.0: {c_lem18:2d}")
    max_rain_txt = f"{max_rain:.2f} ON {max_rain_date}" if max_rain > 0 else "0.00 ON --"
    lines.append(f"Max Rain: {max_rain_txt}")
    lines.append(f"Days of Rain: {r_02} (> .2 mm) {r_2} (> 2 mm) {r_20} (> 20 mm)")
    lines.append("Heat Base:  18.3  Cool Base:  18.3  Method: Integration")
    return "\n".join(lines) + "\n"


def build_noaayr_text(year, all_days, cfg):
    name = cfg["short_name"].upper()[:18]
    city = cfg["city"].upper()[:18]
    state = cfg["province"].upper()[:18]
    elev = int(round(cfg["elevation_m"]))
    lat_str = format_dms(cfg["latitude"], True)
    lon_str = format_dms(cfg["longitude"], False)
    yr2 = year % 100

    by_mo = {m: [] for m in range(1, 13)}
    for d in all_days:
        parts = d["fecha"].split("-")
        if int(parts[0]) == year:
            by_mo[int(parts[1])].append(d)

    temp_lines = [
        "                            ANNUAL CLIMATOLOGICAL SUMMARY",
        "",
        f"NAME: {name}  CITY: {city}   STATE: {state}",
        f"ELEV:  {elev:4d} m  LAT: {lat_str}  LONG: {lon_str}",
        "",
        "               TEMPERATURE (°C), HEAT BASE 18.3, COOL BASE 18.3",
        "                          DEP.  HEAT  COOL                                          ",
        "        MEAN  MEAN        FROM  DEG   DEG                        MAX  MAX  MIN  MIN ",
        " YR MO  MAX   MIN   MEAN  NORM  DAYS  DAYS  HI  DATE  LOW  DATE  >=32 <=0  <=0  <=-18 ",
        "------------------------------------------------------------------------------------",
    ]
    rain_lines = [
        "",
        "                                PRECIPITATION (mm)",
        "",
        "               DEP.   MAX        DAYS OF RAIN ",
        "               FROM   OBS.          OVER",
        " YR MO  TOTAL  NORM   DAY  DATE  .2   2   20",
        "---------------------------------------------",
    ]
    wind_lines = [
        "",
        "                                WIND SPEED (km/hr)",
        "                          DOM",
        " YR MO   AVG.  HI   DATE  DIR",
        "---------------------------------",
    ]

    all_m_max, all_m_min, all_m_mean = [], [], []
    tot_hdd, tot_cdd = 0.0, 0.0
    yr_hi, yr_hi_mo = -999.0, "--"
    yr_lo, yr_lo_mo = 999.0, "--"
    yr_c32, yr_c0max, yr_c0min, yr_cm18 = 0, 0, 0, 0

    yr_rain_tot = 0.0
    yr_rain_max, yr_rain_mo = 0.0, "--"
    yr_r02, yr_r2, yr_r20 = 0, 0, 0

    yr_w_avgs, yr_w_dirs = [], []
    yr_w_hi, yr_w_mo = -1.0, "--"

    for m in range(1, 13):
        ds = sorted(by_mo[m], key=lambda x: x["fecha"])
        if not ds:
            temp_lines.append(f" {yr2:02d} {m:2d}")
            rain_lines.append(f" {yr2:02d} {m:2d}")
            wind_lines.append(f" {yr2:02d} {m:2d}")
            continue

        m_max = sum(d["temp_max"] for d in ds if d["temp_max"] is not None) / len(ds)
        m_min = sum(d["temp_min"] for d in ds if d["temp_min"] is not None) / len(ds)
        m_mean = sum(d["temp_media"] for d in ds) / len(ds)
        m_hdd = sum(d.get("grados_calor") or 0.0 for d in ds)
        m_cdd = sum(d.get("grados_frio") or 0.0 for d in ds)

        hi_d = max(ds, key=lambda d: d["temp_max"] if d["temp_max"] is not None else -999)
        lo_d = min(ds, key=lambda d: d["temp_min"] if d["temp_min"] is not None else 999)
        hi_day = int(hi_d["fecha"].split("-")[2])
        lo_day = int(lo_d["fecha"].split("-")[2])

        c32 = sum(1 for d in ds if (d["temp_max"] or -99) >= 32.0)
        c0max = sum(1 for d in ds if (d["temp_max"] or 99) <= 0.0)
        c0min = sum(1 for d in ds if (d["temp_min"] or 99) <= 0.0)
        cm18 = sum(1 for d in ds if (d["temp_min"] or 99) <= -18.0)

        temp_lines.append(
            f" {yr2:02d} {m:2d}  {m_max:4.1f}  {m_min:4.1f}  {m_mean:4.1f}   0.0  "
            f"{round(m_hdd):4d}  {round(m_cdd):4d}  {hi_d['temp_max']:4.1f}  {hi_day:2d}  "
            f"{lo_d['temp_min']:4.1f}  {lo_day:2d}  {c32:3d}  {c0max:3d}  {c0min:3d}  {cm18:3d}"
        )

        all_m_max.append(m_max)
        all_m_min.append(m_min)
        all_m_mean.append(m_mean)
        tot_hdd += m_hdd
        tot_cdd += m_cdd
        if hi_d["temp_max"] > yr_hi:
            yr_hi, yr_hi_mo = hi_d["temp_max"], MONTH_ABBR_EN[m]
        if lo_d["temp_min"] < yr_lo:
            yr_lo, yr_lo_mo = lo_d["temp_min"], MONTH_ABBR_EN[m]
        yr_c32 += c32
        yr_c0max += c0max
        yr_c0min += c0min
        yr_cm18 += cm18

        rn_tot = sum(d.get("lluvia_mm") or 0.0 for d in ds)
        rn_d = max(ds, key=lambda d: d.get("lluvia_mm") or 0.0)
        rn_max = rn_d.get("lluvia_mm") or 0.0
        rn_day = int(rn_d["fecha"].split("-")[2])
        r02 = sum(1 for d in ds if (d.get("lluvia_mm") or 0.0) > 0.2)
        r2 = sum(1 for d in ds if (d.get("lluvia_mm") or 0.0) > 2.0)
        r20 = sum(1 for d in ds if (d.get("lluvia_mm") or 0.0) > 20.0)

        rain_lines.append(
            f" {yr2:02d} {m:2d} {rn_tot:5.1f}    0.0  {rn_max:4.1f}  {rn_day:3d}   {r02:2d}   {r2:2d}   {r20:2d}"
        )

        yr_rain_tot += rn_tot
        if rn_max > yr_rain_max:
            yr_rain_max, yr_rain_mo = rn_max, MONTH_ABBR_EN[m]
        yr_r02 += r02
        yr_r2 += r2
        yr_r20 += r20

        w_avg = sum(d.get("viento_med") or 0.0 for d in ds) / len(ds)
        wh_d = max(ds, key=lambda d: d.get("rafaga_max") or 0.0)
        wh_val = wh_d.get("rafaga_max") or 0.0
        wh_day = int(wh_d["fecha"].split("-")[2])
        dirs_m = [d.get("dir_dom") for d in ds if d.get("dir_dom") and d.get("dir_dom") != "---"]
        dom_m = max(set(dirs_m), key=dirs_m.count) if dirs_m else "---"

        wind_lines.append(f" {yr2:02d} {m:2d}  {w_avg:4.1f}  {wh_val:4.1f}  {wh_day:3d}  {dom_m:>4s}")

        yr_w_avgs.append(w_avg)
        if dom_m != "---":
            yr_w_dirs.append(dom_m)
        if wh_val > yr_w_hi:
            yr_w_hi, yr_w_mo = wh_val, MONTH_ABBR_EN[m]

    temp_lines.append("------------------------------------------------------------------------------------")
    if all_m_mean:
        temp_lines.append(
            f"        {sum(all_m_max)/len(all_m_max):4.1f}  {sum(all_m_min)/len(all_m_min):4.1f}  "
            f"{sum(all_m_mean)/len(all_m_mean):4.1f}   0.0  {round(tot_hdd):4d}  {round(tot_cdd):4d}  "
            f"{yr_hi:4.1f} {yr_hi_mo:>3s}  {yr_lo:4.1f} {yr_lo_mo:>3s}   {yr_c32:2d}   {yr_c0max:2d}   {yr_c0min:2d}   {yr_cm18:2d}"
        )

    rain_lines.append("---------------------------------------------")
    if all_m_mean:
        rain_lines.append(
            f"       {yr_rain_tot:5.1f}   0.0  {yr_rain_max:4.1f}  {yr_rain_mo:>3s}  {yr_r02:3d}  {yr_r2:3d}  {yr_r20:3d}"
        )

    wind_lines.append("---------------------------------")
    if yr_w_avgs:
        dom_yr = max(set(yr_w_dirs), key=yr_w_dirs.count) if yr_w_dirs else "---"
        wind_lines.append(
            f"        {sum(yr_w_avgs)/len(yr_w_avgs):4.1f}  {max(0.0, yr_w_hi):4.1f}  {yr_w_mo:>3s}  {dom_yr:>4s}"
        )

    return "\n".join(temp_lines + rain_lines + wind_lines) + "\n"


def generate_missing_monthly_pdfs(daily_map, cfg, now_local, include_current=False):
    cur_ym = (now_local.year, now_local.month)
    by_ym = {}
    for d in daily_map.values():
        y, m, _ = map(int, d["fecha"].split("-"))
        by_ym.setdefault((y, m), []).append(d)

    json_path = BASE_DIR / "informes.json"
    existing = set()
    if json_path.exists():
        try:
            with open(json_path, "r", encoding="utf-8") as f:
                for it in json.load(f):
                    existing.add((int(it["anio"]), int(it["mes"])))
        except Exception:
            pass

    for (y, m), days_list in sorted(by_ym.items()):
        if not include_current and (y, m) >= cur_ym:
            continue
        pdf_name = f"{y}_{m:02d}.pdf"
        pdf_path = BASE_DIR / pdf_name
        if (y, m) in existing and pdf_path.exists():
            continue
        noaa_txt = build_noaamo_text(y, m, days_list, cfg)
        tmp_txt = BASE_DIR / f"_tmp_noaamo_{y}_{m:02d}.txt"
        with open(tmp_txt, "w", encoding="utf-8") as f:
            f.write(noaa_txt)
        try:
            parsed = parse_noaa_txt(str(tmp_txt), cfg=cfg)
            generar_pdf(parsed, str(pdf_path), cfg=cfg)
            actualizar_historial_json(str(json_path), parsed, pdf_name)
        finally:
            if tmp_txt.exists():
                tmp_txt.unlink()


def extract_live_latest(latest_json, modules_map):
    """Extrae lectura instantánea más reciente desde measurements/latest."""
    mods = latest_json.get("modules", {})
    raw_time = latest_json.get("time")

    def val(key):
        mid = str(modules_map.get(key, ""))
        return safe_float((mods.get(mid) or {}).get("value"))

    t_out = val("temp")
    hum = val("hum")
    dew = val("dew") if val("dew") is not None else calc_dew_point(t_out, hum)
    bar = val("bar")
    wind = val("wind")
    gust = val("gust")
    w_deg = val("dir")
    w_deg_int = int(round(w_deg)) % 360 if w_deg is not None else None
    delta_t = val("delta_t")
    ith = val("ith")

    dt_loc = parse_utc_to_local(raw_time) if raw_time else datetime.now(TZ_LOCAL)
    return {
        "ts": int(dt_loc.timestamp()),
        "station_date": dt_loc.strftime("%d/%m/%Y"),
        "station_time": dt_loc.strftime("%H:%M"),
        "temp_out": round(t_out, 1) if t_out is not None else None,
        "hum_out": round(hum, 1) if hum is not None else None,
        "dew_point": round(dew, 1) if dew is not None else None,
        "heat_index": calc_heat_index(t_out, hum),
        "wind_chill": calc_wind_chill(t_out, wind),
        "wind_speed": round(wind, 1) if wind is not None else None,
        "wind_gust": round(gust, 1) if gust is not None else None,
        "wind_deg": w_deg_int,
        "wind_dir": deg_to_compass(w_deg_int),
        "bar": round(bar, 1) if bar is not None else None,
        "delta_t": round(delta_t, 1) if delta_t is not None else None,
        "ith": round(ith, 1) if ith is not None else None,
    }


def build_current_json(live_cur, recent_records, daily_map, cfg, now_local):
    today_iso = datetime.fromtimestamp(live_cur["ts"], tz=TZ_LOCAL).strftime("%Y-%m-%d")
    cur_ym = today_iso[:7]
    cur_yr = today_iso[:4]

    days_list = list(daily_map.values())
    today_recs = [r for r in recent_records if r["dt_iso"].startswith(today_iso)]
    today_sum = daily_map.get(today_iso)

    month_days = [d for d in days_list if d["fecha"].startswith(cur_ym)]
    year_days = [d for d in days_list if d["fecha"].startswith(cur_yr)]

    d_tmax = today_sum["temp_max"] if today_sum else live_cur.get("temp_out")
    d_tmax_t = today_sum["hora_max"] if today_sum else live_cur["station_time"]
    d_tmin = today_sum["temp_min"] if today_sum else live_cur.get("temp_out")
    d_tmin_t = today_sum["hora_min"] if today_sum else live_cur["station_time"]
    if live_cur.get("temp_out") is not None:
        if d_tmax is None or live_cur["temp_out"] > d_tmax:
            d_tmax, d_tmax_t = live_cur["temp_out"], live_cur["station_time"]
        if d_tmin is None or live_cur["temp_out"] < d_tmin:
            d_tmin, d_tmin_t = live_cur["temp_out"], live_cur["station_time"]

    m_tmax = max((d["temp_max"] for d in month_days if d.get("temp_max") is not None), default=d_tmax)
    m_tmin = min((d["temp_min"] for d in month_days if d.get("temp_min") is not None), default=d_tmin)
    y_tmax = max((d["temp_max"] for d in year_days if d.get("temp_max") is not None), default=m_tmax)
    y_tmin = min((d["temp_min"] for d in year_days if d.get("temp_min") is not None), default=m_tmin)

    d_hmax = today_sum.get("hum_max") if today_sum else live_cur.get("hum_out")
    d_hmin = today_sum.get("hum_min") if today_sum else live_cur.get("hum_out")
    d_hmax_t, d_hmin_t = "--:--", "--:--"
    if today_recs:
        hi_r = max((r for r in today_recs if r.get("hum_max", r.get("hum_out")) is not None),
                   key=lambda r: r.get("hum_max", r.get("hum_out")), default=None)
        lo_r = min((r for r in today_recs if r.get("hum_min", r.get("hum_out")) is not None),
                   key=lambda r: r.get("hum_min", r.get("hum_out")), default=None)
        if hi_r:
            d_hmax = round(float(hi_r.get("hum_max", hi_r.get("hum_out"))), 0)
            d_hmax_t = hi_r["time_str"]
        if lo_r:
            d_hmin = round(float(lo_r.get("hum_min", lo_r.get("hum_out"))), 0)
            d_hmin_t = lo_r["time_str"]

    m_hmax = max((d["hum_max"] for d in month_days if d.get("hum_max") is not None), default=d_hmax)
    m_hmin = min((d["hum_min"] for d in month_days if d.get("hum_min") is not None), default=d_hmin)
    y_hmax = max((d["hum_max"] for d in year_days if d.get("hum_max") is not None), default=m_hmax)
    y_hmin = min((d["hum_min"] for d in year_days if d.get("hum_min") is not None), default=m_hmin)

    d_bmax, d_bmin, d_bmax_t, d_bmin_t = live_cur.get("bar"), live_cur.get("bar"), "--:--", "--:--"
    if today_recs:
        brs = [r for r in today_recs if r.get("bar") is not None]
        if brs:
            bhi = max(brs, key=lambda r: r["bar"])
            blo = min(brs, key=lambda r: r["bar"])
            d_bmax, d_bmax_t = round(bhi["bar"], 1), bhi["time_str"]
            d_bmin, d_bmin_t = round(blo["bar"], 1), blo["time_str"]
    m_bars = [d["presion_med"] for d in month_days if d.get("presion_med") is not None]
    m_bmax = round(max(m_bars + ([d_bmax] if d_bmax is not None else [])), 1) if (m_bars or d_bmax) else None
    m_bmin = round(min(m_bars + ([d_bmin] if d_bmin is not None else [])), 1) if (m_bars or d_bmin) else None

    d_wmax = today_sum.get("rafaga_max") if today_sum else live_cur.get("wind_gust")
    if live_cur.get("wind_gust") is not None and (d_wmax is None or live_cur["wind_gust"] > d_wmax):
        d_wmax = live_cur["wind_gust"]
    m_wmax = max((d["rafaga_max"] for d in month_days if d.get("rafaga_max") is not None), default=d_wmax)
    y_wmax = max((d["rafaga_max"] for d in year_days if d.get("rafaga_max") is not None), default=m_wmax)

    rain_1h = today_recs[-1].get("rain_mm", 0.0) if today_recs else 0.0
    rain_day = today_sum.get("lluvia_mm") if today_sum else 0.0
    rain_month = round(sum((d.get("lluvia_mm") or 0.0) for d in month_days), 1) if month_days else round(rain_day, 1)
    rain_year = round(sum((d.get("lluvia_mm") or 0.0) for d in year_days), 1) if year_days else round(rain_month, 1)

    et_day = today_sum.get("et_mm") if today_sum and today_sum.get("et_mm") is not None else 0.0
    et_month = round(sum((d.get("et_mm") or 0.0) for d in month_days), 1) if month_days else round(et_day, 1)
    et_year = round(sum((d.get("et_mm") or 0.0) for d in year_days), 1) if year_days else round(et_month, 1)

    dt_latest = datetime.fromtimestamp(live_cur["ts"], tz=TZ_LOCAL)
    sunrise, sunset = calc_sunrise_sunset(cfg["latitude"], cfg["longitude"], dt_latest.date(), -3.0)

    return {
        **live_cur,
        "source": "Omixom",
        "et_calculated": True,
        "bar_trend": calc_bar_trend(recent_records),
        "rain_1h": round(rain_1h or 0.0, 1),
        "rain_day": round(rain_day or 0.0, 1),
        "rain_month": round(rain_month or 0.0, 1),
        "rain_year": round(rain_year or 0.0, 1),
        "et_day": round(et_day or 0.0, 2),
        "et_month": round(et_month or 0.0, 1),
        "et_year": round(et_year or 0.0, 1),
        "sunrise": sunrise,
        "sunset": sunset,
        "low_outside_temp": d_tmin,
        "low_outside_temp_time": d_tmin_t,
        "hi_outside_temp": d_tmax,
        "hi_outside_temp_time": d_tmax_t,
        "low_monthly_outside_temp": round(m_tmin, 1) if m_tmin is not None else None,
        "hi_monthly_outside_temp": round(m_tmax, 1) if m_tmax is not None else None,
        "low_yearly_outside_temp": round(y_tmin, 1) if y_tmin is not None else None,
        "hi_yearly_outside_temp": round(y_tmax, 1) if y_tmax is not None else None,
        "low_humidity": round(d_hmin, 0) if d_hmin is not None else None,
        "low_hum_time": d_hmin_t,
        "hi_humidity": round(d_hmax, 0) if d_hmax is not None else None,
        "hi_hum_time": d_hmax_t,
        "low_monthly_humidity": round(m_hmin, 0) if m_hmin is not None else None,
        "hi_monthly_humidity": round(m_hmax, 0) if m_hmax is not None else None,
        "low_yearly_humidity": round(y_hmin, 0) if y_hmin is not None else None,
        "hi_yearly_humidity": round(y_hmax, 0) if y_hmax is not None else None,
        "low_barometer": d_bmin,
        "low_barometer_time": d_bmin_t,
        "hi_barometer": d_bmax,
        "hi_barometer_time": d_bmax_t,
        "low_monthly_barometer": m_bmin,
        "hi_monthly_barometer": m_bmax,
        "hi_wind_speed": round(d_wmax, 1) if d_wmax is not None else 0.0,
        "hi_monthly_wind_speed": round(m_wmax, 1) if m_wmax is not None else 0.0,
        "hi_yearly_wind_speed": round(y_wmax, 1) if y_wmax is not None else 0.0,
        "generated_at": now_local.strftime("%Y-%m-%d %H:%M:%S"),
    }


def run_update(days_fetch=3, include_current_pdf=False, full_backfill=False):
    load_env_file()
    cfg = load_config()
    username = os.environ.get("OMIXOM_USERNAME", "").strip()
    password = os.environ.get("OMIXOM_PASSWORD", "").strip()
    if not username or not password:
        raise RuntimeError(
            "Faltan las variables OMIXOM_USERNAME y/o OMIXOM_PASSWORD. "
            "Configuralas en GitHub (Settings -> Secrets and variables -> Actions) o en tu archivo local .env."
        )

    code = int(cfg["station_code"])
    now_local = datetime.now(TZ_LOCAL)

    hist_path = BASE_DIR / "historico_horario.json"
    history_by_iso = {}
    if hist_path.exists():
        try:
            with open(hist_path, "r", encoding="utf-8") as f:
                for r in json.load(f):
                    history_by_iso[r["dt_iso"]] = r
        except Exception:
            history_by_iso = {}

    daily_path = BASE_DIR / "datos_diarios.json"
    daily_map = {}
    if daily_path.exists():
        try:
            with open(daily_path, "r", encoding="utf-8") as f:
                for d in json.load(f):
                    daily_map[d["fecha"]] = d
        except Exception:
            daily_map = {}

    print(f"[{cfg['name']}] Autenticando en Omixom (code={code})...")
    client = OmixomClient(username, password)
    client.login()

    st_meta = client.rpc("stations/get", {"code": code}).get("json", {})
    modules_map = discover_meteo_modules(st_meta)
    latest_raw = client.rpc("measurements/latest", {"stationCode": code}).get("json", {})
    live_cur = extract_live_latest(latest_raw, modules_map)

    end_dt = now_local.replace(minute=0, second=0, microsecond=0) + timedelta(hours=1)
    if full_backfill or not history_by_iso:
        start_iso = cfg.get("history_start", "2025-09-01")
        start_dt = datetime.strptime(start_iso, "%Y-%m-%d").replace(tzinfo=TZ_LOCAL)
    else:
        start_dt = (now_local - timedelta(days=max(int(days_fetch), 1))).replace(
            hour=0, minute=0, second=0, microsecond=0
        )

    print(f"[{cfg['name']}] Descargando series horarias ({start_dt.strftime('%Y-%m-%d')} -> {end_dt.strftime('%Y-%m-%d')})...")
    fetched = fetch_hourly_window(client, modules_map, start_dt, end_dt)
    for r in fetched:
        history_by_iso[r["dt_iso"]] = r

    all_records = sorted(history_by_iso.values(), key=lambda r: r["ts"])

    with open(hist_path, "w", encoding="utf-8") as f:
        json.dump(all_records, f, ensure_ascii=False)

    rows_all = [record_to_meteo_row(r) for r in all_records]
    df_all = pd.DataFrame(rows_all, columns=METEO_COLS)
    df_all.to_csv(BASE_DIR / "historico_horario.csv", index=False, na_rep="", encoding="utf-8-sig")
    export_excel_table(
        df_all,
        BASE_DIR / "historico_horario.xlsx",
        f"{cfg['owner']} - {cfg['name']} - Historial Horario Acumulado",
    )

    recs_by_day = {}
    for r in all_records:
        d_iso = r["dt_iso"][:10]
        recs_by_day.setdefault(d_iso, []).append(r)

    today_iso = now_local.strftime("%Y-%m-%d")
    for d_iso, day_recs in recs_by_day.items():
        summary = summarize_day(d_iso, day_recs, cfg)
        if summary:
            existing = daily_map.get(d_iso)
            if existing and d_iso != today_iso and existing.get("registros", 0) > summary["registros"]:
                continue
            daily_map[d_iso] = summary

    all_days = save_daily_files(daily_map, cfg)

    latest_ts = all_records[-1]["ts"]
    recs_2d = [r for r in all_records if r["ts"] >= latest_ts - 48 * 3600]
    recs_8d = [r for r in all_records if r["ts"] >= latest_ts - 8 * 86400]
    export_txt_window(recs_2d, BASE_DIR / "downld02.txt", cfg["name"], "ÚLTIMAS 48 HORAS")
    export_txt_window(recs_8d, BASE_DIR / "downld08.txt", cfg["name"], "ÚLTIMOS 8 DÍAS")

    cur_ym_prefix = now_local.strftime("%Y-%m")
    cur_month_days = [d for d in all_days if d["fecha"].startswith(cur_ym_prefix)]
    with open(BASE_DIR / "NOAAMO.TXT", "w", encoding="utf-8") as f:
        f.write(build_noaamo_text(now_local.year, now_local.month, cur_month_days, cfg))

    with open(BASE_DIR / "NOAAYR.TXT", "w", encoding="utf-8") as f:
        f.write(build_noaayr_text(now_local.year, all_days, cfg))

    years_present = sorted({int(d["fecha"][:4]) for d in all_days}, reverse=True)
    for yr in years_present:
        with open(BASE_DIR / f"NOAAYR_{yr}.TXT", "w", encoding="utf-8") as f:
            f.write(build_noaayr_text(yr, all_days, cfg))
    with open(BASE_DIR / "anios_disponibles.json", "w", encoding="utf-8") as f:
        json.dump(years_present, f)

    generate_missing_monthly_pdfs(daily_map, cfg, now_local, include_current=include_current_pdf)

    current_data = build_current_json(live_cur, all_records, daily_map, cfg, now_local)
    with open(BASE_DIR / "current.json", "w", encoding="utf-8") as f:
        json.dump(current_data, f, indent=2, ensure_ascii=False)

    print(
        f"[OK] {cfg['name']}: Temp={current_data['temp_out']}°C | "
        f"Histórico={len(all_records)} hs | Días={len(all_days)}"
    )


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Actualizar datos meteorológicos Omixom")
    parser.add_argument("--days", type=int, default=3, help="Días recientes a refrescar desde Omixom")
    parser.add_argument("--include-current-pdf", action="store_true", help="Generar también PDF del mes en curso")
    parser.add_argument("--backfill", action="store_true", help="Descargar historial completo desde history_start")
    args = parser.parse_args()
    run_update(days_fetch=args.days, include_current_pdf=args.include_current_pdf, full_backfill=args.backfill)
