import math
import threading
from datetime import datetime, date
from dataclasses import dataclass
from typing import Dict, Tuple
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
# ----------------------------- Constants / lookups ----------------------------- #
INFIL_ACH_BASE: Dict[str, float] = {"Tight": 0.20, "Average": 0.35, "Leaky": 0.60}
DOOR_WS_MULT: Dict[str, float] = {"Good": 1.00, "Damaged": 1.07, "None": 1.15}
INTERNAL_GAINS: Dict[str, Dict[str, float]] = {
    "Low":    {"w_per_sf": 1.0, "latent_frac": 0.20},
    "Medium": {"w_per_sf": 1.8, "latent_frac": 0.25},
    "High":   {"w_per_sf": 3.0, "latent_frac": 0.30},
}
SOLAR_SDF: Dict[str, float] = {"Shaded": 80.0, "Typical": 120.0, "High Sun": 160.0}
DUCT_PERCENT: Dict[str, float] = {
    "All Ducts Inside": 0.00,
    "Semi‑Conditioned (good)": 0.05,
    "Attic/Crawl (good)": 0.10,
    "Attic/Crawl (avg)": 0.15,
    "Attic/Crawl (poor)": 0.20,
}
# ----------------------------- Psychro helper ----------------------------- #
def humidity_ratio_from_t_rh(T_F: float, RH_pct: float, P_kPa: float = 101.325) -> float:
    T_C = (T_F - 32.0) * 5.0 / 9.0
    RH = max(0.0, min(100.0, RH_pct)) / 100.0
    es_kPa = 0.61078 * math.exp((17.2694 * T_C) / (T_C + 237.3))
    e = RH * es_kPa
    e = min(e, P_kPa * 0.999)
    return 0.62198 * e / (P_kPa - e)
# ----------------------------- Data classes ----------------------------- #
@dataclass
class Inputs:
    project: str
    per_floor_area_sf: float
    floors: int
    height_ft: float
    R_wall: float
    R_ceiling: float
    U_window: float
    shgc: float
    window_w_ft: float
    window_h_ft: float
    window_count: int
    door_count: int
    door_U: float
    door_ws: str
    tin_heat_F: float
    tin_cool_F: float
    rin_cool_pct: float
    tout_heat_F: float
    tout_cool_F: float
    rout_cool_pct: float
    internal_level: str
    infiltration_level: str
    solar_exposure: str
    duct_bucket: str

@dataclass
class Results:
    heating_btuh: float
    cooling_sensible_btuh: float
    cooling_latent_btuh: float
    cooling_btuh: float

# ----------------------------- Core calc (Python mirror for quick checks) ----------------------------- #

def compute_python_quick(inp: Inputs) -> Results:
    total_area = inp.per_floor_area_sf * inp.floors
    perimeter = 4.0 * math.sqrt(max(inp.per_floor_area_sf, 0.0))
    gross_wall_area = perimeter * inp.height_ft * inp.floors
    window_area = max(inp.window_w_ft, 0.0) * max(inp.window_h_ft, 0.0) * max(inp.window_count, 0)
    door_area = 20.0 * max(inp.door_count, 0)
    opaque_wall_area = max(0.0, gross_wall_area - window_area - door_area)
    roof_area = max(inp.per_floor_area_sf, 0.0)

    U_wall = 1.0 / max(inp.R_wall, 0.001)
    U_roof = 1.0 / max(inp.R_ceiling, 0.001)
    U_win = max(inp.U_window, 0.0)
    U_door = max(inp.door_U, 0.0)

    dT_heat = max(0.0, inp.tin_heat_F - inp.tout_heat_F)
    dT_cool = max(0.0, inp.tout_cool_F - inp.tin_cool_F)

    heat_cond = U_wall*opaque_wall_area*dT_heat + U_roof*roof_area*dT_heat + U_win*window_area*dT_heat + U_door*door_area*dT_heat
    cool_cond = U_wall*opaque_wall_area*dT_cool + U_roof*roof_area*dT_cool + U_win*window_area*dT_cool + U_door*door_area*dT_cool

    sdf = SOLAR_SDF.get(inp.solar_exposure, 120.0)
    window_solar = inp.shgc * window_area * sdf

    volume = total_area * inp.height_ft
    ach_base = INFIL_ACH_BASE.get(inp.infiltration_level, 0.35)
    wwr = (window_area / gross_wall_area) if gross_wall_area > 0 else 0.0
    wwr_term = 0.0
    if wwr > 0.15:
        wwr_term = min(0.5, 0.5 * (wwr - 0.15) / 0.15)
    ach = ach_base * (1.0 + wwr_term) * DOOR_WS_MULT.get(inp.door_ws, 1.0)
    cfm = ach * volume / 60.0

    q_inf_s_heat = 1.08 * cfm * dT_heat
    q_inf_s_cool = 1.08 * cfm * dT_cool

    w_out = humidity_ratio_from_t_rh(inp.tout_cool_F, inp.rout_cool_pct)
    w_in = humidity_ratio_from_t_rh(inp.tin_cool_F, inp.rin_cool_pct)
    q_inf_l_cool = 4840.0 * cfm * max(0.0, w_out - w_in)

    ig = INTERNAL_GAINS.get(inp.internal_level, INTERNAL_GAINS["Medium"])
    total_W = ig["w_per_sf"] * total_area
    total_btuh = 3.412 * total_W
    internal_latent = total_btuh * ig["latent_frac"]
    internal_sensible = total_btuh - internal_latent

    duct_pct = DUCT_PERCENT.get(inp.duct_bucket, 0.0)

    heat_total = (heat_cond + q_inf_s_heat) * (1.0 + duct_pct)
    cool_sensible = (cool_cond + window_solar + q_inf_s_cool + internal_sensible) * (1.0 + duct_pct)
    cool_latent = q_inf_l_cool + internal_latent
    cool_total = cool_sensible + cool_latent

    return Results(heat_total, cool_sensible, cool_latent, cool_total)

# ----------------------------- Excel export with formulas ----------------------------- #

def export_to_excel_with_formulas(inp: Inputs, filepath: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Manual‑J‑Light"

    title = Font(size=14, bold=True)
    bold = Font(bold=True)

    def put(row, col, value=None, font=None, formula=None):
        c = ws.cell(row, col)
        if formula is not None:
            c.value = formula
        else:
            c.value = value
        if font:
            c.font = font
        return c

    # Resolve numeric values for selections up front
    ig = INTERNAL_GAINS[inp.internal_level]
    Wpsf = ig["w_per_sf"]
    f_lat = ig["latent_frac"]
    ACHb = INFIL_ACH_BASE[inp.infiltration_level]
    WSm  = DOOR_WS_MULT[inp.door_ws]
    SDF  = SOLAR_SDF[inp.solar_exposure]
    Duct = DUCT_PERCENT[inp.duct_bucket]

    r = 1
    put(r, 1, "Manual‑J‑Light Results", font=title)
    put(r, 3, datetime.now().strftime("%Y-%m-%d %H:%M")).alignment = Alignment(horizontal="right")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    r += 2

    put(r, 1, "Project", font=bold); put(r, 2, inp.project); r += 2

    # Inputs block — all numeric
    put(r, 1, "Inputs", font=bold); r += 1
    inputs_rows = [
        ("Per-floor area (ft²)", inp.per_floor_area_sf, 'area_pf'),
        ("Floors", inp.floors, 'floors'),
        ("Floor-to-floor height (ft)", inp.height_ft, 'height'),
        ("R-Wall", inp.R_wall, 'Rwall'),
        ("R-Ceiling", inp.R_ceiling, 'Rceil'),
        ("U-Window", inp.U_window, 'Uwin'),
        ("SHGC", inp.shgc, 'SHGC'),
        ("Window W (ft)", inp.window_w_ft, 'winW'),
        ("Window H (ft)", inp.window_h_ft, 'winH'),
        ("Window count", inp.window_count, 'winN'),
        ("Door count", inp.door_count, 'doorN'),
        ("Door U-value", inp.door_U, 'doorU'),
        ("Door weatherstripping multiplier", WSm, 'WSm'),
        ("Indoor heat setpoint (°F)", inp.tin_heat_F, 'TinH'),
        ("Indoor cool setpoint (°F)", inp.tin_cool_F, 'TinC'),
        ("Indoor RH for cooling (%)", inp.rin_cool_pct, 'RHi'),
        ("Outdoor heat DB (°F)", inp.tout_heat_F, 'ToutH'),
        ("Outdoor cool DB (°F)", inp.tout_cool_F, 'ToutC'),
        ("Outdoor cool RH (%)", inp.rout_cool_pct, 'RHo'),
        ("Internal gains W/ft²", Wpsf, 'Wpsf'),
        ("Internal gains latent fraction", f_lat, 'flat'),
        ("Infiltration base ACH", ACHb, 'ACHb'),
        ("Solar design factor SDF (Btu/h-ft²)", SDF, 'SDF'),
        ("Duct sensible add-on (fraction)", Duct, 'Duct'),
        ("Barometric pressure (kPa)", 101.325, 'PkPa'),
    ]
    cells = {}
    for label, val, key in inputs_rows:
        put(r, 1, label); put(r, 2, val)
        cells[key] = f"$B${r}"
        r += 1

    # Derived geometry
    put(r, 1, "Derived Geometry", font=bold); r += 1
    put(r, 1, "Total building area (ft²)"); put(r, 2, formula=f"={cells['area_pf']}*{cells['floors']}"); cells['area_total'] = f"$B${r}"; r += 1
    put(r, 1, "Perimeter (ft)"); put(r, 2, formula=f"=4*SQRT({cells['area_pf']})"); cells['perim'] = f"$B${r}"; r += 1
    put(r, 1, "Gross wall area (ft²)"); put(r, 2, formula=f"={cells['perim']}*{cells['height']}*{cells['floors']}"); cells['Agross'] = f"$B${r}"; r += 1
    put(r, 1, "Window area (ft²)"); put(r, 2, formula=f"={cells['winW']}*{cells['winH']}*{cells['winN']}"); cells['Awin'] = f"$B${r}"; r += 1
    put(r, 1, "Door area (ft²)"); put(r, 2, formula=f"=20*{cells['doorN']}"); cells['Adoor'] = f"$B${r}"; r += 1
    put(r, 1, "Opaque wall area (ft²)"); put(r, 2, formula=f"={cells['Agross']}-({cells['Awin']}+{cells['Adoor']})"); cells['Aopq'] = f"$B${r}"; r += 1
    put(r, 1, "Roof/Ceiling area (ft²)"); put(r, 2, formula=f"={cells['area_pf']}"); cells['Aroof'] = f"$B${r}"; r += 2

    # U-values & ΔT
    put(r, 1, "U-Wall (1/R)"); put(r, 2, formula=f"=1/MAX({cells['Rwall']},0.001)"); cells['Uwall'] = f"$B${r}"; r += 1
    put(r, 1, "U-Roof (1/R)"); put(r, 2, formula=f"=1/MAX({cells['Rceil']},0.001)"); cells['Uroof'] = f"$B${r}"; r += 1
    put(r, 1, "U-Window"); put(r, 2, formula=f"={cells['Uwin']}"); cells['Uwin_cell'] = f"$B${r}"; r += 1
    put(r, 1, "U-Door"); put(r, 2, formula=f"={cells['doorU']}"); cells['Udoor'] = f"$B${r}"; r += 1
    put(r, 1, "ΔT heating (°F)"); put(r, 2, formula=f"=MAX(0,{cells['TinH']}-{cells['ToutH']})"); cells['dTheat'] = f"$B${r}"; r += 1
    put(r, 1, "ΔT cooling (°F)"); put(r, 2, formula=f"=MAX(0,{cells['ToutC']}-{cells['TinC']})"); cells['dTcool'] = f"$B${r}"; r += 2

    # Conduction — Heating
    put(r, 1, "Component Loads — Heating (Btu/h)", font=bold); r += 1
    put(r, 1, "Opaque Walls"); put(r, 2, formula=f"={cells['Aopq']}*{cells['Uwall']}*{cells['dTheat']}"); cells['H_wall'] = f"$B${r}"; r += 1
    put(r, 1, "Roof/Ceiling"); put(r, 2, formula=f"={cells['Aroof']}*{cells['Uroof']}*{cells['dTheat']}"); cells['H_roof'] = f"$B${r}"; r += 1
    put(r, 1, "Windows"); put(r, 2, formula=f"={cells['Awin']}*{cells['Uwin_cell']}*{cells['dTheat']}"); cells['H_win'] = f"$B${r}"; r += 1
    put(r, 1, "Doors"); put(r, 2, formula=f"={cells['Adoor']}*{cells['Udoor']}*{cells['dTheat']}"); cells['H_door'] = f"$B${r}"; r += 2

    # Conduction — Cooling
    put(r, 1, "Component Loads — Cooling (Btu/h)", font=bold); r += 1
    put(r, 1, "Opaque Walls"); put(r, 2, formula=f"={cells['Aopq']}*{cells['Uwall']}*{cells['dTcool']}"); cells['C_wall'] = f"$B${r}"; r += 1
    put(r, 1, "Roof/Ceiling"); put(r, 2, formula=f"={cells['Aroof']}*{cells['Uroof']}*{cells['dTcool']}"); cells['C_roof'] = f"$B${r}"; r += 1
    put(r, 1, "Windows"); put(r, 2, formula=f"={cells['Awin']}*{cells['Uwin_cell']}*{cells['dTcool']}"); cells['C_win'] = f"$B${r}"; r += 1
    put(r, 1, "Doors"); put(r, 2, formula=f"={cells['Adoor']}*{cells['Udoor']}*{cells['dTcool']}"); cells['C_door'] = f"$B${r}"; r += 1

    # Solar through glass
    put(r, 1, "Windows — Solar (cooling)")
    put(r, 2, formula=f"={cells['SHGC']}*{cells['Awin']}*{cells['SDF']}")
    cells['C_solar'] = f"$B${r}"; r += 2

    # Volume, WWR, ACH, CFM
    put(r, 1, "Total volume (ft³)"); put(r, 2, formula=f"={cells['area_total']}*{cells['height']}")
    cells['Vol'] = f"$B${r}"; r += 1
    put(r, 1, "Window-to-wall ratio (WWR)"); put(r, 2, formula=f"=IF({cells['Agross']}>0,{cells['Awin']}/{cells['Agross']},0)")
    cells['WWR'] = f"$B${r}"; r += 1
    put(r, 1, "WWR boost term"); put(r, 2, formula=f"=IF({cells['WWR']}>0.15,MIN(0.5,0.5*({cells['WWR']}-0.15)/0.15),0)")
    cells['WWRboost'] = f"$B${r}"; r += 1
    put(r, 1, "ACH (effective)"); put(r, 2, formula=f"={cells['ACHb']}*(1+{cells['WWRboost']})*{cells['WSm']}")
    cells['ACH'] = f"$B${r}"; r += 1
    put(r, 1, "Infiltration CFM"); put(r, 2, formula=f"={cells['ACH']}*{cells['Vol']}/60")
    cells['CFM'] = f"$B${r}"; r += 2

    # Infiltration sensible
    put(r, 1, "Infiltration sensible — Heating"); put(r, 2, formula=f"=1.08*{cells['CFM']}*{cells['dTheat']}")
    cells['H_infS'] = f"$B${r}"; r += 1
    put(r, 1, "Infiltration sensible — Cooling"); put(r, 2, formula=f"=1.08*{cells['CFM']}*{cells['dTcool']}")
    cells['C_infS'] = f"$B${r}"; r += 2

    # Humidity ratios
    put(r, 1, "Indoor humidity ratio w_in (lb/lb)")
    put(r, 2, formula=(
        f"=LET(TF,{cells['TinC']},RH,{cells['RHi']}/100,PkPa,{cells['PkPa']},"
        f"TC,(TF-32)/1.8,es,0.61078*EXP((17.2694*TC)/(TC+237.3)),"
        f"e,MIN(RH*es,PkPa*0.999),0.62198*e/(PkPa-e))"))
    cells['w_in'] = f"$B${r}"; r += 1
    put(r, 1, "Outdoor humidity ratio w_out (lb/lb)")
    put(r, 2, formula=(
        f"=LET(TF,{cells['ToutC']},RH,{cells['RHo']}/100,PkPa,{cells['PkPa']},"
        f"TC,(TF-32)/1.8,es,0.61078*EXP((17.2694*TC)/(TC+237.3)),"
        f"e,MIN(RH*es,PkPa*0.999),0.62198*e/(PkPa-e))"))
    cells['w_out'] = f"$B${r}"; r += 2

    # Infiltration latent (cooling)
    put(r, 1, "Infiltration latent — Cooling"); put(r, 2, formula=f"=4840*{cells['CFM']}*MAX(0,{cells['w_out']}-{cells['w_in']})")
    cells['C_infL'] = f"$B${r}"; r += 2

    # Internal gains
    put(r, 1, "Internal total (Btu/h)"); put(r, 2, formula=f"=3.412*{cells['Wpsf']}*{cells['area_total']}")
    cells['Q_int'] = f"$B${r}"; r += 1
    put(r, 1, "Internal latent (Btu/h)"); put(r, 2, formula=f"={cells['flat']}*{cells['Q_int']}")
    cells['Q_intL'] = f"$B${r}"; r += 1
    put(r, 1, "Internal sensible (Btu/h)"); put(r, 2, formula=f"={cells['Q_int']}-{cells['Q_intL']}")
    cells['Q_intS'] = f"$B${r}"; r += 2

    # Totals
    put(r, 1, "Heating — Sensible subtotal (pre-duct)")
    put(r, 2, formula=f"=SUM({cells['H_infS']},{cells['H_wall']},{cells['H_roof']},{cells['H_win']},{cells['H_door']})")
    cells['H_sens'] = f"$B${r}"; r += 1
    put(r, 1, "Heating design load @ heat DB (Btu/h)", font=bold)
    put(r, 2, formula=f"={cells['H_sens']}*(1+{cells['Duct']})").font = bold
    r += 1

    put(r, 1, "Cooling — Sensible subtotal (post-duct)")
    put(r, 2, formula=f"=(SUM({cells['C_infS']},{cells['C_wall']},{cells['C_roof']},{cells['C_win']},{cells['C_door']},{cells['C_solar']}))*(1+{cells['Duct']})")
    cells['C_sens_tot'] = f"$B${r}"; r += 1
    put(r, 1, "Cooling — Latent subtotal")
    put(r, 2, formula=f"={cells['C_infL']}+{cells['Q_intL']}")
    cells['C_lat_tot'] = f"$B${r}"; r += 1
    put(r, 1, "Cooling design load @ cool DB,RH (Btu/h)", font=bold)
    put(r, 2, formula=f"={cells['C_sens_tot']}+{cells['C_lat_tot']}").font = bold

    ws.column_dimensions['A'].width = 48
    ws.column_dimensions['B'].width = 28

    wb.save(filepath)

# ----------------------------- Meteostat helpers ----------------------------- #

def compute_design_from_meteostat(zip_code: str, warm_months: Tuple[int, ...], years: int):
    """Return (heat_99_db_F, cool_1_db_F, coincident_rh_pct, station_id, year_range)"""
    try:
        import pandas as pd
        import numpy as np
        from meteostat import Stations, Hourly
        import pgeocode
    except Exception as e:
        raise RuntimeError("Missing dependency. Install: openpyxl meteostat pandas numpy pgeocode") from e

    nomi = pgeocode.Nominatim('us')
    rec = nomi.query_postal_code(str(zip_code))
    if rec is None or pd.isna(rec.latitude) or pd.isna(rec.longitude):
        raise ValueError("Could not resolve ZIP to coordinates. Check the ZIP code.")
    lat, lon = float(rec.latitude), float(rec.longitude)

    today = date.today()
    end_year = today.year - 1
    start_year = end_year - max(1, years) + 1
    start = datetime(start_year, 1, 1)
    end = datetime(end_year, 12, 31, 23, 59)

    stations = Stations().nearby(lat, lon).inventory('hourly', (start, end))
    st_df = stations.fetch(1)
    if st_df.empty:
        raise RuntimeError("No Meteostat hourly station with inventory near this ZIP.")
    station_id = st_df.iloc[0]['id'] if 'id' in st_df.columns else st_df.index[0]

    df = Hourly(station_id, start, end).fetch()
    if df is None or df.empty or 'temp' not in df.columns:
        raise RuntimeError("No hourly temperature data returned from Meteostat.")

    if 'rhum' not in df.columns and 'rh' in df.columns:
        df['rhum'] = df['rh']

    df = df.copy()
    df['T_F'] = df['temp'] * 9/5 + 32

    def rh_series(sub):
        if 'rhum' in sub.columns and sub['rhum'].notna().any():
            return sub['rhum']
        if 'dwpt' in sub.columns and sub['dwpt'].notna().any():
            T = sub['temp']
            Td = sub['dwpt']
            es = 6.1094 * np.exp(17.625*T/(T+243.04))
            e = 6.1094 * np.exp(17.625*Td/(Td+243.04))
            return np.clip(100.0*e/es, 0, 100)
        return sub['T_F']*0 + 50.0

    heat_99 = float(df['T_F'].quantile(0.01))

    warm = df[df.index.month.isin(warm_months)]
    if warm.empty:
        raise RuntimeError("No warm-season data available to compute cooling percentile.")
    cool_1 = float(warm['T_F'].quantile(0.99))
    warm = warm.copy(); warm['RH_pct'] = rh_series(warm)
    coincident = warm[warm['T_F'] >= cool_1]
    if coincident.empty:
        coincident = warm.nlargest(max(1, int(0.01*len(warm))), 'T_F')
    rh_coincident = float(coincident['RH_pct'].mean())

    return round(heat_99, 1), round(cool_1, 1), max(5.0, min(95.0, round(rh_coincident, 0))), str(station_id), f"{start_year}-{end_year}"

# ----------------------------- GUI ----------------------------- #

class ManualJLightApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Manual‑J‑Light — HVAC Load (Design)")
        self.geometry("1040x860")
        self.resizable(True, True)
        self._build_ui()

    def _build_ui(self) -> None:
        pad = {"padx": 6, "pady": 4}
        canvas = tk.Canvas(self)
        scroll_y = tk.Scrollbar(self, orient="vertical", command=canvas.yview)
        frame = tk.Frame(canvas)
        frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=frame, anchor="nw")
        canvas.configure(yscrollcommand=scroll_y.set)
        canvas.pack(side="left", fill="both", expand=True)
        scroll_y.pack(side="right", fill="y")

        def add_section(title: str) -> tk.LabelFrame:
            lf = tk.LabelFrame(frame, text=title, font=("Segoe UI", 10, "bold"))
            lf.pack(fill="x", expand=True, **pad)
            return lf
        def add_entry(parent, label, default="", width=14) -> tk.StringVar:
            row = tk.Frame(parent); row.pack(fill="x", expand=True, **pad)
            tk.Label(row, text=label, width=36, anchor="w").pack(side="left")
            var = tk.StringVar(value=str(default))
            ttk.Entry(row, textvariable=var, width=width).pack(side="left")
            return var
        def add_combo(parent, label, options, default=None) -> tk.StringVar:
            row = tk.Frame(parent); row.pack(fill="x", expand=True, **pad)
            tk.Label(row, text=label, width=36, anchor="w").pack(side="left")
            var = tk.StringVar(value=default or options[0])
            ttk.Combobox(row, textvariable=var, values=options, state="readonly", width=28).pack(side="left")
            return var

        # Project
        s_proj = add_section("Project")
        self.var_project = add_entry(s_proj, "Project name", "Manual‑J‑Light Run")

        # Geometry (per-floor area)
        s_geom = add_section("Geometry")
        self.var_area_pf = add_entry(s_geom, "Per-floor area (ft²)", 2000)
        self.var_floors = add_entry(s_geom, "Number of floors", 1)
        self.var_height = add_entry(s_geom, "Floor-to-floor height (ft)", 9.0)

        # Envelope
        s_env = add_section("Envelope")
        self.var_Rwall = add_entry(s_env, "R‑Value (opaque walls)", 13)
        self.var_Rceil = add_entry(s_env, "R‑Value (ceiling/roof)", 38)
        self.var_Uwin = add_entry(s_env, "U‑Value (windows)", 0.30)
        self.var_SHGC = add_entry(s_env, "SHGC (0‑1)", 0.28)
        self.var_winW = add_entry(s_env, "Window width (ft)", 3.0)
        self.var_winH = add_entry(s_env, "Window height (ft)", 4.0)
        self.var_winN = add_entry(s_env, "Number of windows", 12)
        self.var_doorN = add_entry(s_env, "Number of doors", 2)
        self.var_doorU = add_entry(s_env, "Door U‑value", 0.50)
        self.var_doorWS = add_combo(s_env, "Door weatherstripping", ["Good", "Damaged", "None"], "Good")

        # Design conditions
        s_design = add_section("Design Conditions (Manual or Meteostat)")
        self.var_TinHeat = add_entry(s_design, "Indoor heat setpoint (°F)", 70)
        self.var_TinCool = add_entry(s_design, "Indoor cool setpoint (°F)", 75)
        self.var_RHin = add_entry(s_design, "Indoor RH for cooling (%)", 50)
        self.var_ToutHeat = add_entry(s_design, "Outdoor heating DB (°F, 99%)", 15)
        self.var_ToutCool = add_entry(s_design, "Outdoor cooling DB (°F, 1%)", 92)
        self.var_RHout = add_entry(s_design, "Outdoor cooling RH (%)", 50)

        # Meteostat fetch options
        self.var_zip = add_entry(s_design, "ZIP for Meteostat (US)", "19104")
        self.var_years_choice = add_combo(s_design, "Years of history", ["10","20","30"], "20")
        self.var_months = add_entry(s_design, "Warm months for cooling (comma‑sep)", "5,6,7,8,9")
        row = tk.Frame(s_design); row.pack(fill="x", expand=True, **pad)
        ttk.Button(row, text="Fetch from Meteostat", command=self.on_fetch_meteostat).pack(side="left")
        self.lbl_station = tk.Label(row, text=""); self.lbl_station.pack(side="left", padx=10)

        # Picks
        s_picks = add_section("Operational Picks")
        self.var_internal = add_combo(s_picks, "Internal gains", ["Low", "Medium", "High"], "Medium")
        self.var_infil = add_combo(s_picks, "Infiltration (envelope)", ["Tight", "Average", "Leaky"], "Average")
        self.var_solar = add_combo(s_picks, "Solar exposure", ["Shaded", "Typical", "High Sun"], "Typical")
        self.var_ducts = add_combo(s_picks, "Duct location/leakage", list(DUCT_PERCENT.keys()), "All Ducts Inside")

        # Action
        btns = tk.Frame(frame); btns.pack(fill="x", expand=True, **pad)
        ttk.Button(btns, text="Calculate & Export (with formulas)", command=self.on_export).pack(side="left")

    # Helpers
    def _f(self, var: tk.StringVar, name: str) -> float:
        try: return float(str(var.get()).strip())
        except: raise ValueError(f"Invalid value for {name}")
    def _i(self, var: tk.StringVar, name: str) -> int:
        try: return int(float(str(var.get()).strip()))
        except: raise ValueError(f"Invalid value for {name}")

    def gather(self) -> Inputs:
        return Inputs(
            project=self.var_project.get().strip() or "Manual‑J‑Light Run",
            per_floor_area_sf=self._f(self.var_area_pf, "Per-floor area"),
            floors=max(1, self._i(self.var_floors, "Floors")),
            height_ft=self._f(self.var_height, "Height"),
            R_wall=self._f(self.var_Rwall, "R-Wall"),
            R_ceiling=self._f(self.var_Rceil, "R-Ceiling"),
            U_window=self._f(self.var_Uwin, "U-Window"),
            shgc=max(0.0, min(1.0, self._f(self.var_SHGC, "SHGC"))),
            window_w_ft=self._f(self.var_winW, "Window W"),
            window_h_ft=self._f(self.var_winH, "Window H"),
            window_count=max(0, self._i(self.var_winN, "Window count")),
            door_count=max(0, self._i(self.var_doorN, "Door count")),
            door_U=self._f(self.var_doorU, "Door U"),
            door_ws=self.var_doorWS.get(),
            tin_heat_F=self._f(self.var_TinHeat, "Indoor heat setpoint"),
            tin_cool_F=self._f(self.var_TinCool, "Indoor cool setpoint"),
            rin_cool_pct=self._f(self.var_RHin, "Indoor RH"),
            tout_heat_F=self._f(self.var_ToutHeat, "Outdoor heat DB"),
            tout_cool_F=self._f(self.var_ToutCool, "Outdoor cool DB"),
            rout_cool_pct=self._f(self.var_RHout, "Outdoor cool RH"),
            internal_level=self.var_internal.get(),
            infiltration_level=self.var_infil.get(),
            solar_exposure=self.var_solar.get(),
            duct_bucket=self.var_ducts.get(),
        )

    # Meteostat
    def on_fetch_meteostat(self) -> None:
        zip_code = self.var_zip.get().strip()
        try:
            months = tuple(int(m.strip()) for m in self.var_months.get().split(',') if m.strip())
            if not months: months = (5,6,7,8,9)
        except: months = (5,6,7,8,9)
        years = int(self.var_years_choice.get())

        prog = tk.Toplevel(self); prog.title("Fetching Meteostat…")
        ttk.Label(prog, text=f"Fetching design temps for ZIP {zip_code}…").pack(padx=12, pady=8)
        bar = ttk.Progressbar(prog, mode='indeterminate', length=280); bar.pack(padx=12, pady=8); bar.start(10)
        prog.transient(self); prog.grab_set(); prog.resizable(False, False)

        result: Dict[str, object] = {}
        def worker():
            try:
                h99, c1, rhc, stid, yr = compute_design_from_meteostat(zip_code, months, years)
                result.update(ok=True, vals=(h99,c1,rhc,stid,yr))
            except Exception as e:
                result.update(ok=False, err=str(e))
        t = threading.Thread(target=worker, daemon=True); t.start()
        def poll():
            if t.is_alive(): self.after(150, poll)
            else:
                bar.stop(); prog.grab_release(); prog.destroy()
                if result.get('ok'):
                    h99,c1,rhc,stid,yr = result['vals']  # type: ignore
                    self.var_ToutHeat.set(str(h99))
                    self.var_ToutCool.set(str(c1))
                    self.var_RHout.set(str(rhc))
                    self.lbl_station.config(text=f"Station {stid} • Years {yr}")
                    messagebox.showinfo("Meteostat", f"Heating 99%: {h99}°F\nCooling 1%: {c1}°F\nCo‑incident RH: {rhc}%\nStation: {stid} ({yr})")
                else:
                    messagebox.showerror("Meteostat Error", result.get('err','Unknown error'))
        self.after(150, poll)

    # Export
    def on_export(self) -> None:
        try:
            inp = self.gather()
        except ValueError as e:
            messagebox.showerror("Invalid Input", str(e)); return

        _ = compute_python_quick(inp)

        fpath = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
            initialfile=f"{inp.project.strip().replace('/', '_')} — Manual‑J‑Light.xlsx",
        )
        if not fpath: return
        try:
            export_to_excel_with_formulas(inp, fpath)
        except Exception as e:
            messagebox.showerror("Export Error", f"Failed to write Excel file:\n{e}"); return
        messagebox.showinfo("Export Complete", "Excel created with inputs and full formulas.")


if __name__ == "__main__":
    app = ManualJLightApp()
    app.mainloop()
