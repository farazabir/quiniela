import sys
try:
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox, scrolledtext
except ImportError as e:
    if "tk" in str(e).lower() or "_tkinter" in str(e).lower():
        print(
            "Tkinter needs Tcl/Tk on your system (missing libtk).\n\n"
            "  Arch / Manjaro:  sudo pacman -S tk\n"
            "  Debian / Ubuntu: sudo apt install python3-tk\n"
            "  Fedora:          sudo dnf install python3-tkinter\n",
            file=sys.stderr,
        )
    raise
import threading
import time
from concurrent.futures import ThreadPoolExecutor
import requests
import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
from datetime import datetime
import re
import os
import platform
import subprocess

# ══════════════════════════════════════════════════════════════════════════════
#  UI THEMES
# ══════════════════════════════════════════════════════════════════════════════
THEMES = {
    "dark": {
        "BG": "#1e1e2e", "BG2": "#2a2a3e", "ACCENT": "#4f8ef7", "ACCENT2": "#ff6b35",
        "TEXT": "#e0e0f0", "TEXT_DIM": "#888899", "SUCCESS": "#4caf50", "ERROR": "#f44336",
        "WARNING": "#ff9800", "CARD": "#252538", "BORDER": "#3a3a55",
        "LOG_BG": "#0d0d1a", "LOG_FG": "#e0e0f0", "HEADER_FG_SUB": "#d0e4ff",
        "ENTRY_BG": "#2a2a3e", "BTN_SEC_BG": "#2a2a3e", "BTN_SEC_FG": "#888899",
        "ACCENT_ACTIVE": "#3a7ae8",
        "TTK_TROUGH": "#2a2a3e",
    },
    "light": {
        "BG": "#eef1f6", "BG2": "#dde3ed", "ACCENT": "#2563eb", "ACCENT2": "#ea580c",
        "TEXT": "#1e293b", "TEXT_DIM": "#64748b", "SUCCESS": "#16a34a", "ERROR": "#dc2626",
        "WARNING": "#d97706", "CARD": "#ffffff", "BORDER": "#cbd5e1",
        "LOG_BG": "#ffffff", "LOG_FG": "#1e293b", "HEADER_FG_SUB": "#eef2ff",
        "ENTRY_BG": "#ffffff", "BTN_SEC_BG": "#f1f5f9", "BTN_SEC_FG": "#475569",
        "ACCENT_ACTIVE": "#1d4ed8",
        "TTK_TROUGH": "#e2e8f0",
    },
}

MAX_PREVIEW_ROWS = 600
MAX_PREVIEW_COLS = 48

BLUE_DARK   = "003366"
BLUE_MED    = "1F5FA6"
BLUE_LIGHT  = "EAF0FB"
ORANGE      = "FF6600"
GREEN_POS   = "C6EFCE"
RED_NEG     = "FFC7CE"
YELLOW_MID  = "FFEB9C"

BASE_URL = "https://api.eduardolosilla.es"
UTS_CANDIDATES = [0, 1, 1000, 1700000000000]

# ══════════════════════════════════════════════════════════════════════════════
#  API CALLS
# ══════════════════════════════════════════════════════════════════════════════
def _get(url, timeout):
    r = requests.get(url, timeout=timeout)
    r.raise_for_status()
    return r.json()

def fetch_escrutinios(jornada, temporada, uts, timeout):
    url = f"{BASE_URL}/escrutinios?num_jornada={jornada}&num_temporada={temporada}&uts={uts}"
    return _get(url, timeout)

def fetch_probabilidades(jornada, temporada, uts, timeout):
    url = f"{BASE_URL}/probabilidades?num_jornada={jornada}&num_temporada={temporada}&uts={int(uts)+1}"
    return _get(url, timeout)

def _is_valid_payload(data, expect_prob=False):
    partidos = data.get("partidos", None) if isinstance(data, dict) else None
    if partidos is None:
        return False
    if expect_prob:
        return isinstance(partidos, dict)
    return isinstance(partidos, list) and len(partidos) > 0

def try_fetch(fetch_fn, jornada, temporada, timeout, expect_prob=False):
    for uts in UTS_CANDIDATES:
        try:
            data = fetch_fn(jornada, temporada, uts, timeout)
            if _is_valid_payload(data, expect_prob=expect_prob):
                return data, uts
        except Exception:
            pass
        time.sleep(0.05)
    return None, None

# ══════════════════════════════════════════════════════════════════════════════
#  PARSERS
# ══════════════════════════════════════════════════════════════════════════════
def _infer_year_for_day_month(day, month, temporada):
    season_start_year = int(temporada)
    return season_start_year if month >= 7 else season_start_year + 1

def _extract_fecha_iso(day_value, temporada):
    if day_value is None:
        return ""
    s = str(day_value).strip()
    if not s:
        return ""

    m = re.search(r"(\d{4})[/-](\d{1,2})[/-](\d{1,2})", s)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        try:
            return datetime(y, mo, d).strftime("%Y-%m-%d")
        except ValueError:
            return ""

    m = re.search(r"(\d{1,2})[/-](\d{1,2})[/-](\d{4})", s)
    if m:
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        try:
            return datetime(y, mo, d).strftime("%Y-%m-%d")
        except ValueError:
            return ""

    m = re.search(r"(\d{1,2})[/-](\d{1,2})", s)
    if m:
        d, mo = int(m.group(1)), int(m.group(2))
        y = _infer_year_for_day_month(d, mo, temporada)
        try:
            return datetime(y, mo, d).strftime("%Y-%m-%d")
        except ValueError:
            return ""

    return ""

def _iso_year_week(fecha_iso):
    if not fecha_iso:
        return "", ""
    try:
        dt = datetime.strptime(fecha_iso, "%Y-%m-%d")
    except ValueError:
        return "", ""
    iso = dt.isocalendar()
    return int(iso.year), int(iso.week)

def _estimated_fecha_iso(temporada, jornada):
    # Fallback when API "dia" only contains weekday tokens (e.g. SAB/DOM/LUN).
    # Use an estimated season anchor near mid-August and advance by jornada weeks.
    season_start = datetime(int(temporada), 8, 15)
    monday = season_start - pd.Timedelta(days=season_start.weekday())
    est_date = monday + pd.Timedelta(days=(int(jornada) - 1) * 7)
    return est_date.strftime("%Y-%m-%d")

def parse_escrutinios(data, temporada, jornada):
    rows = []
    for p in data.get("partidos", []):
        fecha_iso = _extract_fecha_iso(p.get("dia", ""), temporada)
        if not fecha_iso:
            fecha_iso = _estimated_fecha_iso(temporada, jornada)
        iso_year, iso_week = _iso_year_week(fecha_iso)
        rows.append({
            "Temporada": temporada,
            "Jornada": jornada,
            "Fecha": fecha_iso,
            "Año": iso_year,
            "Semana": iso_week,
            "Num":       p.get("num", ""),
            "Local":     p.get("local", ""),
            "Visitante": p.get("visitante", ""),
            "Día":       p.get("dia", ""),
            "Hora":      p.get("hora", ""),
            "Resultado": p.get("resultado", "-"),
            "Signo":     p.get("signo", ""),
            "% 1 (LAE)": p.get("porcentaje1", ""),
            "% X (LAE)": p.get("porcentajeX", ""),
            "% 2 (LAE)": p.get("porcentaje2", ""),
        })
    df_partidos = pd.DataFrame(rows)
    jornada_fecha = ""
    jornada_year = ""
    jornada_week = ""
    for row in rows:
        if row.get("Fecha"):
            jornada_fecha = row["Fecha"]
            jornada_year = row["Año"]
            jornada_week = row["Semana"]
            break
    if not jornada_fecha:
        jornada_year = int(temporada)
        jornada_week = int(jornada)

    prize_rows = []
    for a in data.get("acertantes", []):
        prize_rows.append({
            "Temporada": temporada,
            "Jornada": jornada,
            "Fecha": jornada_fecha,
            "Año": jornada_year,
            "Semana": jornada_week,
            "Aciertos":   a.get("acierto", ""),
            "Acertantes": a.get("acertantes", 0),
            "Premio (€)": a.get("premio", 0),
        })
    df_premios = pd.DataFrame(prize_rows)
    meta = {
        "Temporada": temporada,
        "Jornada": jornada,
        "Fecha": jornada_fecha,
        "Año": jornada_year,
        "Semana": jornada_week,
        "Estado": data.get("estado", ""),
        "Bote (€)": data.get("bote", 0),
        "Recaudación (€)": data.get("recaudacion", 0),
        "Num Partidos": len(rows),
        "Num Premios": len(prize_rows),
    }
    return df_partidos, df_premios, meta

def parse_probabilidades(data, temporada, jornada):
    partidos_data = data.get("partidos", {})
    sources = ["tecnicos", "quinielista", "lae", "real"]
    dfs = {}
    for src in sources:
        entries = partidos_data.get(src, [])
        rows = []
        for e in entries:
            num = e.get("numero", e.get("orden", ""))
            base = {"Temporada": temporada, "Jornada": jornada, "Num": num}
            if num == 15:
                row = {
                    **base,
                    "L:0": e.get("porc_15L_0", ""), "L:1": e.get("porc_15L_1", ""),
                    "L:2": e.get("porc_15L_2", ""), "L:M": e.get("porc_15L_M", ""),
                    "V:0": e.get("porc_15V_0", ""), "V:1": e.get("porc_15V_1", ""),
                    "V:2": e.get("porc_15V_2", ""), "V:M": e.get("porc_15V_M", ""),
                }
                if "delta_15L_0" in e:
                    row.update({
                        "ΔL:0": e.get("delta_15L_0",""), "ΔL:1": e.get("delta_15L_1",""),
                        "ΔL:2": e.get("delta_15L_2",""), "ΔL:M": e.get("delta_15L_M",""),
                        "ΔV:0": e.get("delta_15V_0",""), "ΔV:1": e.get("delta_15V_1",""),
                        "ΔV:2": e.get("delta_15V_2",""), "ΔV:M": e.get("delta_15V_M",""),
                    })
            else:
                row = {
                    **base,
                    "%1":  e.get("porc_1", ""),
                    "%X":  e.get("porc_X", ""),
                    "%2":  e.get("porc_2", ""),
                }
                if "delta_1" in e:
                    row["Δ1"] = e.get("delta_1", "")
                    row["ΔX"] = e.get("delta_X", "")
                    row["Δ2"] = e.get("delta_2", "")
            rows.append(row)
        dfs[src] = pd.DataFrame(rows)
    return dfs

def fetch_all_history(start_season, end_season, max_jornadas, delay, timeout, stop_on_empty, max_workers, log):
    all_partidos = []
    all_premios = []
    all_summary = []
    all_prob = {"tecnicos": [], "quinielista": [], "lae": [], "real": []}

    seasons = list(range(start_season, end_season + 1))
    total = len(seasons) * max_jornadas
    done = 0

    with ThreadPoolExecutor(max_workers=max_workers) as pool:
        for season in seasons:
            consec_empty = 0
            log(f"\n{'─'*56}", "header")
            log(f"Temporada {season}", "header")
            log(f"{'─'*56}", "header")

            for jornada in range(1, max_jornadas + 1):
                done += 1
                pct = done * 100 // total
                log(f"[{pct:3d}%] T{season} J{jornada:02d}", "dim")

                fut_esc = pool.submit(try_fetch, fetch_escrutinios, jornada, season, timeout, False)
                fut_prob = pool.submit(try_fetch, fetch_probabilidades, jornada, season, timeout, True)
                esc_data, uts_used = fut_esc.result()
                prob_data, _ = fut_prob.result()

                if esc_data is None:
                    log("  ✗ escrutinios (sin datos)", "warning")
                    consec_empty += 1
                    if stop_on_empty and consec_empty >= 3:
                        log(f"  → 3 jornadas vacías seguidas, paro temporada {season}", "warning")
                        break
                    time.sleep(delay)
                    continue

                consec_empty = 0
                df_p, df_pr, meta = parse_escrutinios(esc_data, season, jornada)
                all_partidos.append(df_p)
                all_premios.append(df_pr)
                all_summary.append(meta)
                log(f"  ✓ escrutinios ({len(df_p)} partidos, uts={uts_used})", "success")

                if prob_data is not None:
                    prob_dfs = parse_probabilidades(prob_data, season, jornada)
                    for src in all_prob:
                        if not prob_dfs[src].empty:
                            all_prob[src].append(prob_dfs[src])
                    log("  ✓ probabilidades", "success")
                else:
                    log("  ✗ probabilidades (sin datos)", "warning")

                time.sleep(delay)

    def _concat(frames):
        frames = [df for df in frames if not df.empty]
        return pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()

    return (
        _concat(all_partidos),
        _concat(all_premios),
        pd.DataFrame(all_summary),
        {src: _concat(frames) for src, frames in all_prob.items()},
    )

def build_weekly_summary(df_partidos):
    if df_partidos.empty or "Fecha" not in df_partidos.columns:
        return pd.DataFrame()

    work = df_partidos.copy()
    work["Fecha_dt"] = pd.to_datetime(work["Fecha"], errors="coerce")
    work = work.dropna(subset=["Fecha_dt"])
    if work.empty:
        return pd.DataFrame()

    iso = work["Fecha_dt"].dt.isocalendar()
    work["Año"] = iso["year"].astype(int)
    work["Semana"] = iso["week"].astype(int)

    grouped = work.groupby(["Año", "Semana"], as_index=False).agg(
        Fecha_Inicio=("Fecha_dt", "min"),
        Fecha_Fin=("Fecha_dt", "max"),
        Partidos=("Num", "count"),
        Jornadas=("Jornada", lambda s: ",".join(str(x) for x in sorted(pd.unique(s)))),
        Temporadas=("Temporada", lambda s: ",".join(str(x) for x in sorted(pd.unique(s)))),
    )
    grouped["Fecha_Inicio"] = grouped["Fecha_Inicio"].dt.strftime("%Y-%m-%d")
    grouped["Fecha_Fin"] = grouped["Fecha_Fin"].dt.strftime("%Y-%m-%d")
    grouped = grouped.sort_values(["Año", "Semana"]).reset_index(drop=True)
    return grouped

# ══════════════════════════════════════════════════════════════════════════════
#  EXCEL EXPORT
# ══════════════════════════════════════════════════════════════════════════════
def cell_style(cell, bold=False, bg=None, font_color="000000", center=True, border=True):
    if bold or font_color != "000000":
        cell.font = Font(bold=bold, color=font_color, size=10 if not bold else 11)
    if bg:
        cell.fill = PatternFill("solid", fgColor=bg)
    if center:
        cell.alignment = Alignment(horizontal='center', vertical='center')
    if border:
        thin = Border(
            left=Side(style='thin'), right=Side(style='thin'),
            top=Side(style='thin'), bottom=Side(style='thin')
        )
        cell.border = thin

def write_header_row(ws, row_num, cols, bg=BLUE_DARK):
    for c_idx, col_name in enumerate(cols, 1):
        cell = ws.cell(row=row_num, column=c_idx, value=col_name)
        cell_style(cell, bold=True, bg=bg, font_color="FFFFFF")

def write_df(ws, df, start_row, delta_cols=None):
    delta_cols = delta_cols or []
    for r_idx, row in df.iterrows():
        excel_row = start_row + r_idx
        alt = BLUE_LIGHT if r_idx % 2 == 0 else None
        for c_idx, (col, val) in enumerate(row.items(), 1):
            cell_val = "" if (val is None or (isinstance(val, float) and pd.isna(val))) else val
            cell = ws.cell(row=excel_row, column=c_idx, value=cell_val)
            bg = alt
            if col in delta_cols or (isinstance(col, str) and (col.startswith("Δ") or col.startswith("delta"))):
                try:
                    v = float(cell_val)
                    bg = GREEN_POS if v > 0 else (RED_NEG if v < 0 else YELLOW_MID)
                except:
                    pass
            cell_style(cell, bg=bg)
    return start_row + len(df)

def autofit(ws):
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            try:
                if cell.value and len(str(cell.value)) > max_len:
                    max_len = len(str(cell.value))
            except:
                pass
        ws.column_dimensions[col_letter].width = max(max_len + 3, 8)

def export_excel(file_path, df_partidos, df_premios, df_summary, prob_dfs, start_season, end_season):
    wb = Workbook()
    if "Sheet" in wb.sheetnames:
        del wb["Sheet"]

    generated_at = datetime.utcnow().strftime("%Y-%m-%d %H:%M UTC")
    weekly_df = build_weekly_summary(df_partidos)

    ws = wb.create_sheet("Summary")
    summary_max = get_column_letter(max(len(df_summary.columns), 1))
    ws.merge_cells(f"A1:{summary_max}1")
    ws["A1"] = (
        f"QUINIELA — Historical Data | Seasons {start_season}-{end_season} | Generated {generated_at}"
    )
    ws["A1"].font = Font(bold=True, size=13, color=BLUE_DARK)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    if not df_summary.empty:
        write_header_row(ws, 3, list(df_summary.columns))
        write_df(ws, df_summary, 4)
    autofit(ws)

    ws2 = wb.create_sheet("Partidos_All")
    part_max = get_column_letter(max(len(df_partidos.columns), 1))
    ws2.merge_cells(f"A1:{part_max}1")
    ws2["A1"] = f"PARTIDOS — All Seasons {start_season}-{end_season}"
    ws2["A1"].font = Font(bold=True, size=12, color=BLUE_DARK)
    ws2["A1"].alignment = Alignment(horizontal="center")
    if not df_partidos.empty:
        write_header_row(ws2, 3, list(df_partidos.columns))
        write_df(ws2, df_partidos, 4)
    autofit(ws2)

    ws3 = wb.create_sheet("Premios_All")
    prem_max = get_column_letter(max(len(df_premios.columns), 1))
    ws3.merge_cells(f"A1:{prem_max}1")
    ws3["A1"] = f"PREMIOS — All Seasons {start_season}-{end_season}"
    ws3["A1"].font = Font(bold=True, size=12, color=ORANGE)
    ws3["A1"].alignment = Alignment(horizontal="center")
    if not df_premios.empty:
        write_header_row(ws3, 3, list(df_premios.columns), bg=ORANGE)
        write_df(ws3, df_premios, 4)
    autofit(ws3)

    ws4 = wb.create_sheet("Weekly_Summary")
    wk_max = get_column_letter(max(len(weekly_df.columns), 1))
    ws4.merge_cells(f"A1:{wk_max}1")
    ws4["A1"] = f"WEEKLY SUMMARY — Seasons {start_season}-{end_season}"
    ws4["A1"].font = Font(bold=True, size=12, color=BLUE_DARK)
    ws4["A1"].alignment = Alignment(horizontal="center")
    if not weekly_df.empty:
        write_header_row(ws4, 3, list(weekly_df.columns), bg=BLUE_MED)
        write_df(ws4, weekly_df, 4)
    autofit(ws4)

    src_labels = {
        "tecnicos": ("Prob_Tecnicos", BLUE_MED),
        "quinielista": ("Prob_Quinielista", BLUE_MED),
        "lae": ("Prob_LAE", BLUE_MED),
        "real": ("Prob_Real", BLUE_MED),
    }
    for src, (sheet_name, hdr_color) in src_labels.items():
        df = prob_dfs.get(src, pd.DataFrame())
        if df.empty:
            continue
        wsn = wb.create_sheet(sheet_name)
        max_col = get_column_letter(max(len(df.columns), 1))
        wsn.merge_cells(f"A1:{max_col}1")
        wsn["A1"] = f"{sheet_name.replace('_', ' ').upper()} — Seasons {start_season}-{end_season}"
        wsn["A1"].font = Font(bold=True, size=12, color=BLUE_DARK)
        wsn["A1"].alignment = Alignment(horizontal="center")
        write_header_row(wsn, 3, list(df.columns), bg=hdr_color)
        write_df(wsn, df, 4)
        autofit(wsn)

    wb.save(file_path)

# ══════════════════════════════════════════════════════════════════════════════
#  GUI APPLICATION
# ══════════════════════════════════════════════════════════════════════════════
class QuinielaApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Quiniela Fetcher v2")
        self.root.geometry("900x720")
        self.root.resizable(True, True)
        self._theme_key = "dark"
        self.th = dict(THEMES[self._theme_key])
        self._running = False
        self._style = ttk.Style()
        self._style.theme_use("clam")
        self._entry_widgets = []
        self._field_labels = []
        self._preview_labels = []
        self._build_ui()
        self._apply_ttk_styles()
        self._refresh_log_tags()

    def _apply_ttk_styles(self):
        t = self.th
        self._style.configure(
            "TProgressbar",
            troughcolor=t["TTK_TROUGH"], background=t["ACCENT"],
            bordercolor=t["TTK_TROUGH"], lightcolor=t["ACCENT"], darkcolor=t["ACCENT"],
        )
        self._style.configure(
            "Treeview",
            background=t["ENTRY_BG"],
            fieldbackground=t["ENTRY_BG"],
            foreground=t["TEXT"],
            rowheight=22,
        )
        self._style.configure(
            "Treeview.Heading",
            background=t["BG2"],
            foreground=t["TEXT"],
        )
        self._style.map(
            "Treeview",
            background=[("selected", t["ACCENT"])],
            foreground=[("selected", "white")],
        )
        self._style.configure("TNotebook", background=t["BG"], borderwidth=0)
        self._style.configure(
            "TNotebook.Tab", background=t["BG2"], foreground=t["TEXT"], padding=[10, 4]
        )
        self._style.map("TNotebook.Tab", background=[("selected", t["CARD"])])

    def _refresh_log_tags(self):
        t = self.th
        self.log.tag_config("info", foreground=t["TEXT"])
        self.log.tag_config("success", foreground=t["SUCCESS"])
        self.log.tag_config("error", foreground=t["ERROR"])
        self.log.tag_config("warning", foreground=t["WARNING"])
        self.log.tag_config("header", foreground=t["ACCENT"], font=("Consolas", 9, "bold"))
        self.log.tag_config("dim", foreground=t["TEXT_DIM"])

    def _toggle_theme(self):
        self._theme_key = "light" if self._theme_key == "dark" else "dark"
        self.th = dict(THEMES[self._theme_key])
        self._theme_btn_var.set(
            "Modo oscuro" if self._theme_key == "light" else "Modo claro"
        )
        self._apply_ttk_styles()
        self._refresh_log_tags()
        t = self.th
        self.root.configure(bg=t["BG"])
        self._header.configure(bg=t["ACCENT"])
        self._hdr_title.configure(bg=t["ACCENT"], fg="white")
        self._hdr_sub.configure(bg=t["ACCENT"], fg=t["HEADER_FG_SUB"])
        self._btn_theme.configure(
            bg=t["ACCENT"], fg="white",
            activebackground=t["ACCENT_ACTIVE"], activeforeground="white",
        )
        self._content.configure(bg=t["BG"])
        self._card.configure(bg=t["CARD"])
        self._card_title.configure(bg=t["CARD"], fg=t["ACCENT"])
        self._sep.configure(bg=t["BORDER"])
        self._fields_frame.configure(bg=t["CARD"])
        for lbl in self._field_labels:
            lbl.configure(bg=t["CARD"], fg=t["TEXT_DIM"])
        for entry in self._entry_widgets:
            entry.configure(
                bg=t["ENTRY_BG"], fg=t["TEXT"], insertbackground=t["TEXT"],
                highlightbackground=t["BORDER"], highlightcolor=t["ACCENT"],
            )
        self._browse_btn.configure(
            bg=t["BTN_SEC_BG"], fg=t["TEXT"],
            activebackground=t["BORDER"], activeforeground=t["TEXT"],
        )
        self._btn_frame.configure(bg=t["BG"])
        self.btn_fetch.configure(bg=t["ACCENT"], activebackground=t["ACCENT_ACTIVE"])
        self.btn_clear.configure(
            bg=t["BTN_SEC_BG"], fg=t["BTN_SEC_FG"],
            activebackground=t["BORDER"], activeforeground=t["TEXT"],
        )
        self.btn_open.configure(
            bg=t["BTN_SEC_BG"], fg=t["BTN_SEC_FG"],
            activebackground=t["BORDER"], activeforeground=t["TEXT"],
        )
        self._log_tab.configure(bg=t["BG"])
        self._preview_tab.configure(bg=t["BG"])
        self._log_label.configure(bg=t["BG"], fg=t["ACCENT"])
        self.log.configure(
            bg=t["LOG_BG"], fg=t["LOG_FG"], insertbackground=t["LOG_FG"],
            highlightbackground=t["BORDER"],
        )
        self._prev_top.configure(bg=t["BG"])
        for w in self._preview_labels:
            w.configure(bg=t["BG"], fg=t["TEXT_DIM"])
        self._btn_refresh_preview.configure(
            bg=t["BTN_SEC_BG"], fg=t["TEXT"],
            activebackground=t["BORDER"], activeforeground=t["TEXT"],
        )
        self._preview_status.configure(bg=t["BG"], fg=t["TEXT_DIM"])
        self._tree_frame.configure(bg=t["BG"])
        self._status_bar.configure(bg=t["BG2"], fg=t["TEXT_DIM"])

    def _build_ui(self):
        t = self.th
        self.root.configure(bg=t["BG"])

        self._header = tk.Frame(self.root, bg=t["ACCENT"], height=60)
        self._header.pack(fill="x")
        self._header.pack_propagate(False)

        self._hdr_title = tk.Label(
            self._header,
            text="\u26bd  QUINIELA FETCHER",
            font=("Segoe UI", 18, "bold"), bg=t["ACCENT"], fg="white"
        )
        self._hdr_title.pack(side="left", padx=20, pady=10)

        self._hdr_sub = tk.Label(
            self._header, text="v3  |  historical multi-season + parallel fetch",
            font=("Segoe UI", 10), bg=t["ACCENT"], fg=t["HEADER_FG_SUB"]
        )
        self._hdr_sub.pack(side="left", padx=0, pady=18)

        self._theme_btn_var = tk.StringVar(value="Modo claro")
        self._btn_theme = tk.Button(
            self._header, textvariable=self._theme_btn_var,
            command=self._toggle_theme,
            font=("Segoe UI", 9), bg=t["ACCENT"], fg="white",
            relief="flat", cursor="hand2", padx=12, pady=6,
            activebackground=t["ACCENT_ACTIVE"], activeforeground="white",
        )
        self._btn_theme.pack(side="right", padx=16, pady=12)

        self._content = tk.Frame(self.root, bg=t["BG"])
        self._content.pack(fill="both", expand=True, padx=20, pady=15)

        self._card = tk.Frame(self._content, bg=t["CARD"], relief="flat", bd=0)
        self._card.pack(fill="x", pady=(0, 12))

        self._card_title = tk.Label(
            self._card, text="PARÁMETROS DE CONSULTA",
            font=("Segoe UI", 9, "bold"), bg=t["CARD"], fg=t["ACCENT"]
        )
        self._card_title.pack(anchor="w", padx=16, pady=(12, 6))

        self._sep = tk.Frame(self._card, bg=t["BORDER"], height=1)
        self._sep.pack(fill="x", padx=16)

        self._fields_frame = tk.Frame(self._card, bg=t["CARD"])
        self._fields_frame.pack(fill="x", padx=16, pady=12)

        self.var_start_season = tk.StringVar(value="2023")
        self.var_end_season = tk.StringVar(value="2026")
        self.var_max_jornadas = tk.StringVar(value="38")
        self.var_delay_seconds = tk.StringVar(value="0.25")
        self.var_max_workers = tk.StringVar(value="2")
        self.var_excel = tk.StringVar(value="quiniela_output.xlsx")

        inputs = [
            ("Start season", self.var_start_season, False),
            ("End season", self.var_end_season, False),
            ("Max jornadas/season", self.var_max_jornadas, False),
            ("Delay seconds", self.var_delay_seconds, False),
            ("Parallel workers", self.var_max_workers, False),
            ("Fichero Excel", self.var_excel, True),
        ]

        self._browse_btn = None
        for row_i, (label, var, has_browse) in enumerate(inputs):
            lbl = tk.Label(
                self._fields_frame, text=label,
                font=("Segoe UI", 9), bg=t["CARD"], fg=t["TEXT_DIM"], width=18, anchor="w"
            )
            lbl.grid(row=row_i, column=0, pady=6, sticky="w")
            self._field_labels.append(lbl)

            entry = tk.Entry(
                self._fields_frame, textvariable=var,
                font=("Segoe UI", 10), bg=t["ENTRY_BG"], fg=t["TEXT"],
                insertbackground=t["TEXT"], relief="flat",
                highlightthickness=1, highlightbackground=t["BORDER"],
                highlightcolor=t["ACCENT"], width=38
            )
            entry.grid(row=row_i, column=1, pady=6, padx=(0, 8), sticky="ew")
            self._entry_widgets.append(entry)

            if has_browse:
                self._browse_btn = tk.Button(
                    self._fields_frame,
                    text="\U0001f4c2  Browse",
                    command=self._browse_file,
                    font=("Segoe UI", 9), bg=t["BTN_SEC_BG"], fg=t["TEXT"],
                    relief="flat", cursor="hand2",
                    activebackground=t["BORDER"], activeforeground=t["TEXT"],
                    padx=8
                )
                self._browse_btn.grid(row=row_i, column=2, pady=6)

        self._fields_frame.columnconfigure(1, weight=1)

        self._btn_frame = tk.Frame(self._content, bg=t["BG"])
        self._btn_frame.pack(fill="x", pady=(0, 10))

        self.btn_fetch = tk.Button(
            self._btn_frame, text="\u25b6  Fetch & Export Excel",
            command=self._start_fetch,
            font=("Segoe UI", 11, "bold"), bg=t["ACCENT"], fg="white",
            relief="flat", cursor="hand2", padx=24, pady=10,
            activebackground=t["ACCENT_ACTIVE"], activeforeground="white"
        )
        self.btn_fetch.pack(side="left")

        self.btn_clear = tk.Button(
            self._btn_frame, text="\U0001f5d1  Limpiar log",
            command=self._clear_log,
            font=("Segoe UI", 10), bg=t["BTN_SEC_BG"], fg=t["BTN_SEC_FG"],
            relief="flat", cursor="hand2", padx=14, pady=10,
            activebackground=t["BORDER"], activeforeground=t["TEXT"]
        )
        self.btn_clear.pack(side="left", padx=(10, 0))

        self.btn_open = tk.Button(
            self._btn_frame, text="\U0001f4ca  Abrir en aplicación",
            command=self._open_excel,
            font=("Segoe UI", 10), bg=t["BTN_SEC_BG"], fg=t["BTN_SEC_FG"],
            relief="flat", cursor="hand2", padx=14, pady=10,
            activebackground=t["BORDER"], activeforeground=t["TEXT"],
            state="disabled"
        )
        self.btn_open.pack(side="right")

        self.progress = ttk.Progressbar(
            self._content, mode="indeterminate", length=200
        )
        self.progress.pack(fill="x", pady=(0, 8))

        self.lower_nb = ttk.Notebook(self._content)
        self.lower_nb.pack(fill="both", expand=True)

        self._log_tab = tk.Frame(self.lower_nb, bg=t["BG"])
        self.lower_nb.add(self._log_tab, text="  Log  ")

        self._log_label = tk.Label(
            self._log_tab, text="SALIDA",
            font=("Segoe UI", 9, "bold"), bg=t["BG"], fg=t["ACCENT"]
        )
        self._log_label.pack(anchor="w", pady=(0, 4))

        self.log = scrolledtext.ScrolledText(
            self._log_tab, height=12, wrap="word",
            font=("Consolas", 9), bg=t["LOG_BG"], fg=t["LOG_FG"],
            insertbackground=t["LOG_FG"], relief="flat",
            highlightthickness=1, highlightbackground=t["BORDER"],
            state="disabled"
        )
        self.log.pack(fill="both", expand=True)

        self._preview_tab = tk.Frame(self.lower_nb, bg=t["BG"])
        self.lower_nb.add(self._preview_tab, text="  Vista Excel  ")

        self._prev_top = tk.Frame(self._preview_tab, bg=t["BG"])
        self._prev_top.pack(fill="x", pady=(0, 8))

        hl = tk.Label(
            self._prev_top, text="Hoja:",
            font=("Segoe UI", 9), bg=t["BG"], fg=t["TEXT_DIM"]
        )
        hl.pack(side="left")
        self._preview_labels.append(hl)

        self.sheet_var = tk.StringVar()
        self.sheet_combo = ttk.Combobox(
            self._prev_top, textvariable=self.sheet_var,
            state="readonly", width=28, font=("Segoe UI", 9)
        )
        self.sheet_combo.pack(side="left", padx=(6, 12))
        self.sheet_combo.bind("<<ComboboxSelected>>", lambda _e: self._load_preview_sheet())

        self._btn_refresh_preview = tk.Button(
            self._prev_top, text="Actualizar vista",
            command=self._refresh_excel_preview,
            font=("Segoe UI", 9), bg=t["BTN_SEC_BG"], fg=t["TEXT"],
            relief="flat", cursor="hand2", padx=10, pady=4,
            activebackground=t["BORDER"], activeforeground=t["TEXT"],
        )
        self._btn_refresh_preview.pack(side="left", padx=(0, 8))

        self._preview_status = tk.Label(
            self._prev_top, text="",
            font=("Segoe UI", 8), bg=t["BG"], fg=t["TEXT_DIM"]
        )
        self._preview_status.pack(side="left", fill="x", expand=True)

        self._tree_frame = tk.Frame(self._preview_tab, bg=t["BG"])
        self._tree_frame.pack(fill="both", expand=True)

        vsb = ttk.Scrollbar(self._tree_frame, orient="vertical")
        hsb = ttk.Scrollbar(self._tree_frame, orient="horizontal")
        self.preview_tree = ttk.Treeview(
            self._tree_frame,
            yscrollcommand=vsb.set, xscrollcommand=hsb.set,
            show="headings",
        )
        vsb.config(command=self.preview_tree.yview)
        hsb.config(command=self.preview_tree.xview)
        self.preview_tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        self._tree_frame.rowconfigure(0, weight=1)
        self._tree_frame.columnconfigure(0, weight=1)

        self.status_var = tk.StringVar(value="Listo")
        self._status_bar = tk.Label(
            self.root, textvariable=self.status_var,
            font=("Segoe UI", 8), bg=t["BG2"], fg=t["TEXT_DIM"],
            anchor="w", padx=10
        )
        self._status_bar.pack(fill="x", side="bottom")

    def _log(self, msg, tag="info"):
        self.log.configure(state="normal")
        self.log.insert("end", msg + "\n", tag)
        self.log.see("end")
        self.log.configure(state="disabled")

    def _clear_log(self):
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")

    def _set_status(self, msg):
        self.status_var.set(msg)

    def _browse_file(self):
        suggested = self._suggest_output_filename()
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
            initialfile=suggested
        )
        if path:
            self.var_excel.set(path)

    def _suggest_output_filename(self):
        start = self.var_start_season.get().strip() or "start"
        end = self.var_end_season.get().strip() or "end"
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        return f"quiniela_{start}_{end}_{stamp}.xlsx"

    def _open_excel(self):
        path = self.var_excel.get().strip()
        if not os.path.exists(path):
            messagebox.showerror("Error", f"Fichero no encontrado:\n{path}")
            return
        try:
            system = platform.system()
            if system == "Windows":
                os.startfile(path)
            elif system == "Darwin":
                subprocess.Popen(["open", path], start_new_session=True)
            else:
                subprocess.Popen(["xdg-open", path], start_new_session=True)
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo abrir el fichero:\n{e}")

    def _refresh_excel_preview(self):
        path = self.var_excel.get().strip()
        self._preview_status.configure(text="")
        if not path or not os.path.isfile(path):
            self._preview_status.configure(text="No hay fichero en esa ruta.")
            for i in self.preview_tree.get_children():
                self.preview_tree.delete(i)
            self.sheet_combo.configure(values=[])
            self.sheet_var.set("")
            return
        try:
            wb = load_workbook(path, read_only=True, data_only=True)
            names = list(wb.sheetnames)
            wb.close()
            self.sheet_combo.configure(values=names)
            if not names:
                self.sheet_var.set("")
                return
            cur = self.sheet_var.get()
            if cur not in names:
                self.sheet_var.set(names[0])
            self._load_preview_sheet()
        except Exception as e:
            self._preview_status.configure(text=f"Error al leer: {e}")

    def _load_preview_sheet(self):
        path = self.var_excel.get().strip()
        name = self.sheet_var.get()
        for i in self.preview_tree.get_children():
            self.preview_tree.delete(i)
        if not path or not name or not os.path.isfile(path):
            return
        try:
            wb = load_workbook(path, read_only=True, data_only=True)
            if name not in wb.sheetnames:
                wb.close()
                return
            ws = wb[name]
            rows = []
            sheet_truncated = False
            for row in ws.iter_rows(values_only=True):
                if len(rows) >= MAX_PREVIEW_ROWS + 1:
                    sheet_truncated = True
                    break
                rows.append(tuple(row))
            wb.close()
            if not rows:
                self._preview_status.configure(text="Hoja vacía.")
                return
            raw_cols = max((len(r) for r in rows), default=0)
            ncols = min(raw_cols, MAX_PREVIEW_COLS)
            if ncols == 0:
                return
            hdr = rows[0]
            headers = []
            for j in range(ncols):
                v = hdr[j] if j < len(hdr) else None
                headers.append("" if v is None else str(v))
            cols = tuple(f"c{i}" for i in range(ncols))
            self.preview_tree.configure(columns=cols)
            for j in range(ncols):
                cid = f"c{j}"
                htxt = headers[j][:64] + ("..." if len(headers[j]) > 64 else "")
                self.preview_tree.heading(cid, text=htxt or f"Col {j+1}")
                w = min(max(len(headers[j]) * 9, 72), 200)
                self.preview_tree.column(cid, width=w, minwidth=48, stretch=True)

            data_rows = rows[1:MAX_PREVIEW_ROWS + 1]
            for row in data_rows:
                vals = []
                for j in range(ncols):
                    v = row[j] if j < len(row) else None
                    if v is None or (isinstance(v, float) and pd.isna(v)):
                        vals.append("")
                    else:
                        vals.append(str(v))
                self.preview_tree.insert("", "end", values=tuple(vals))

            notes = []
            truncated = sheet_truncated
            for r in rows:
                if len(r) > MAX_PREVIEW_COLS:
                    truncated = True
                    break
            if truncated:
                notes.append(f"Vista: hasta {MAX_PREVIEW_ROWS} filas y {MAX_PREVIEW_COLS} columnas")
            if raw_cols > MAX_PREVIEW_COLS:
                notes.append(f"{raw_cols} columnas en total (recortadas en vista)")
            self._preview_status.configure(text=" · ".join(notes) if notes else "Vista actualizada.")
        except Exception as e:
            self._preview_status.configure(text=str(e))

    def _validate(self):
        errors = []
        start = self.var_start_season.get().strip()
        end = self.var_end_season.get().strip()
        max_j = self.var_max_jornadas.get().strip()
        delay = self.var_delay_seconds.get().strip()
        workers = self.var_max_workers.get().strip()

        if not start:
            errors.append("• Start season es obligatorio")
        if not end:
            errors.append("• End season es obligatorio")
        if not max_j:
            errors.append("• Max jornadas/season es obligatorio")
        try:
            if start and end and int(start) > int(end):
                errors.append("• Start season debe ser <= End season")
        except ValueError:
            errors.append("• Start/End season deben ser enteros")
        try:
            if max_j and int(max_j) <= 0:
                errors.append("• Max jornadas/season debe ser > 0")
        except ValueError:
            errors.append("• Max jornadas/season debe ser entero")
        try:
            if delay and float(delay) < 0:
                errors.append("• Delay seconds no puede ser negativo")
        except ValueError:
            errors.append("• Delay seconds debe ser numérico")
        try:
            if workers and int(workers) <= 0:
                errors.append("• Parallel workers debe ser > 0")
        except ValueError:
            errors.append("• Parallel workers debe ser entero")
        return errors

    def _start_fetch(self):
        if self._running:
            return
        errors = self._validate()
        if errors:
            messagebox.showerror("Campos inválidos", "\n".join(errors))
            return

        if not self.var_excel.get().strip():
            suggested = self._suggest_output_filename()
            chosen = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
                initialfile=suggested,
            )
            if chosen:
                self.var_excel.set(chosen)
            else:
                self.var_excel.set(os.path.abspath(suggested))
                self._log(f"Sin nombre elegido. Usando: {self.var_excel.get()}", "warning")

        self._running = True
        self.btn_fetch.configure(state="disabled", text="\u23f3  Procesando...")
        self.btn_open.configure(state="disabled")
        self.progress.start(10)
        self._set_status("Obteniendo datos...")

        thread = threading.Thread(target=self._fetch_worker, daemon=True)
        thread.start()

    def _fetch_worker(self):
        start_season = int(self.var_start_season.get().strip())
        end_season = int(self.var_end_season.get().strip())
        max_jornadas = int(self.var_max_jornadas.get().strip())
        delay_seconds = float(self.var_delay_seconds.get().strip())
        max_workers = int(self.var_max_workers.get().strip())
        excel = self.var_excel.get().strip()

        try:
            self._log("=" * 60, "header")
            self._log(
                f"  QUINIELA FETCHER — Seasons {start_season}-{end_season} | max jornadas {max_jornadas}",
                "header",
            )
            self._log("=" * 60, "header")

            total_requests = (end_season - start_season + 1) * max_jornadas * 2
            self._log(
                f"Will attempt up to {total_requests} requests "
                f"({end_season - start_season + 1} seasons x {max_jornadas} jornadas x 2 endpoints)",
                "dim",
            )
            self._set_status("Obteniendo histórico...")

            t0 = time.time()
            df_partidos, df_premios, df_summary, prob_dfs = fetch_all_history(
                start_season=start_season,
                end_season=end_season,
                max_jornadas=max_jornadas,
                delay=delay_seconds,
                timeout=15,
                stop_on_empty=True,
                max_workers=max_workers,
                log=self._log,
            )
            elapsed = time.time() - t0

            self._log(f"\nFetch complete in {elapsed:.1f}s", "success")
            self._log(f"  Partidos: {len(df_partidos)} rows", "info")
            self._log(f"  Premios:  {len(df_premios)} rows", "info")
            self._log(f"  Summary:  {len(df_summary)} jornadas", "info")
            for src, df in prob_dfs.items():
                self._log(f"  Prob {src:<12}: {len(df)} rows", "info")

            if df_summary.empty:
                raise RuntimeError("No data was fetched from the API.")

            self._log(f"\nExportando Excel -> {excel}", "dim")
            self._set_status("Exportando Excel...")
            export_excel(
                excel,
                df_partidos=df_partidos,
                df_premios=df_premios,
                df_summary=df_summary,
                prob_dfs=prob_dfs,
                start_season=start_season,
                end_season=end_season,
            )

            self._log(f"\nExcel guardado en: {excel}", "success")
            self._log(
                "  Hojas: Summary | Partidos_All | Premios_All | Weekly_Summary | Prob_Tecnicos | "
                "Prob_Quinielista | Prob_LAE | Prob_Real",
                "success",
            )
            self._log("=" * 60, "header")

            self.root.after(0, self._on_success, excel)

        except requests.exceptions.ConnectionError:
            self._log("\nError de conexión — verifica tu internet o la URL de la API", "error")
            self.root.after(0, self._on_error, "Error de conexión con la API")
        except requests.exceptions.Timeout:
            self._log("\nTimeout — la API tardó demasiado en responder", "error")
            self.root.after(0, self._on_error, "Timeout en la API")
        except requests.exceptions.HTTPError as e:
            self._log(f"\nError HTTP: {e}", "error")
            self.root.after(0, self._on_error, f"Error HTTP: {e}")
        except Exception as e:
            self._log(f"\nError inesperado: {e}", "error")
            self.root.after(0, self._on_error, str(e))

    def _on_success(self, excel_path):
        self._running = False
        self.progress.stop()
        self.progress["value"] = 100
        self.btn_fetch.configure(state="normal", text="\u25b6  Fetch & Export Excel")
        self.btn_open.configure(state="normal")
        self._set_status(f"\u2714  Completado — {excel_path}")
        self._refresh_excel_preview()
        try:
            self.lower_nb.select(1)
        except tk.TclError:
            pass
        messagebox.showinfo(
            "Completado",
            f"Datos exportados correctamente.\n\nFichero: {excel_path}\n\nPestaña «Vista Excel» para previsualizar.",
        )

    def _on_error(self, msg):
        self._running = False
        self.progress.stop()
        self.btn_fetch.configure(state="normal", text="\u25b6  Fetch & Export Excel")
        self._set_status(f"\u2718  Error: {msg}")
        messagebox.showerror("Error", msg)

# ══════════════════════════════════════════════════════════════════════════════
#  ENTRY POINT
# ══════════════════════════════════════════════════════════════════════════════
if __name__ == "__main__":
    root = tk.Tk()
    app = QuinielaApp(root)
    root.mainloop()
