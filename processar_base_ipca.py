#!/usr/bin/env python3
"""
processar_base_ipca.py

Gera tabelas mensais de correcao IPCA para cada LOA definida em LOA_starts.xlsx.

Para cada LOA:
  - Inicio: start_date definido em LOA_starts.xlsx
  - Fim: dezembro do ano da LOA (ex: LOA 2027 -> dez/2027)

Regra PEC dos Precatorios (corte fixo em ago/2025):
  Antes de ago/2025: usa IPCA-E (fallback IPCA)
  A partir de ago/2025: usa IPCA (fallback IPCA-E)

Meses futuros: usa projecao Focus (interpolada de IPCAE_projection_focus_*.xlsx).

Saida: tools/ipca_updater/output/LOA_detailed_YYYYMMDD_HHMMSS.xlsx
"""
from __future__ import annotations
import argparse
import os
import glob
from datetime import datetime
import sys
from typing import Optional, Dict, Tuple, Set

try:
    import pandas as pd
    import numpy as np
    import requests
    import warnings
    warnings.filterwarnings("ignore", message="Cell .* is marked as a date but the serial value .* is outside the limits for dates\\.", category=UserWarning)
    warnings.filterwarnings("ignore", message="Could not infer format, so each element will be parsed individually, falling back to `dateutil`\\.", category=UserWarning)
except Exception as e:
    print("Instale dependencias: pip install -r requirements.txt")
    print(e)
    sys.exit(1)

OUT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "output")
os.makedirs(OUT_DIR, exist_ok=True)

THIS_DIR = os.path.dirname(os.path.abspath(__file__))
FOCUS_PROJECTION_MODE = os.getenv("FOCUS_PROJECTION_MODE", "smooth").strip().lower()
VALIDATION_TOL_PCT = 1e-6


# ═══════════════════════════════════════════════════════════
#  Data fetching helpers
# ═══════════════════════════════════════════════════════════

def _cached_sgs_csv_path(series_id: int) -> Optional[str]:
    mapping = {
        433: os.path.join(OUT_DIR, "ipca_sgs_433.csv"),
        10764: os.path.join(OUT_DIR, "ipcae_sgs_10764.csv"),
    }
    path = mapping.get(int(series_id))
    if path and os.path.exists(path):
        return path
    return None


def _load_cached_sgs(series_id: int) -> pd.DataFrame:
    cached_path = _cached_sgs_csv_path(series_id)
    if not cached_path:
        return pd.DataFrame()

    df = pd.read_csv(cached_path)
    if df.empty or "data" not in df.columns or "valor" not in df.columns:
        return pd.DataFrame()

    df["data"] = pd.to_datetime(df["data"], errors="coerce")
    df["valor"] = pd.to_numeric(df["valor"], errors="coerce")
    df = df.dropna(subset=["data", "valor"]).set_index("data").sort_index()
    print(f"  Aviso: usando cache local para SGS {series_id}: {os.path.basename(cached_path)}")
    return df[["valor"]]


def fetch_sgs(series_id: int) -> pd.DataFrame:
    """Busca serie temporal do BCB SGS."""
    base = f"https://api.bcb.gov.br/dados/serie/bcdata.sgs.{series_id}/dados"
    try:
        r = requests.get(base, params={"formato": "json"}, timeout=30)
        r.raise_for_status()
        data = r.json()
    except Exception:
        cached = _load_cached_sgs(series_id)
        if not cached.empty:
            return cached
        raise

    df = pd.DataFrame(data)
    if df.empty:
        return df
    df["data"] = pd.to_datetime(df["data"], dayfirst=True, errors="coerce")
    df["valor"] = pd.to_numeric(df["valor"].astype(str).str.replace(",", "."), errors="coerce")
    df = df.set_index("data").sort_index()
    return df[["valor"]]


def fetch_sidra_ipca_table(table_id: str = "1419") -> pd.DataFrame:
    """Fetch IPCA series from SIDRA (IBGE) table 1419."""
    url = f"https://apisidra.ibge.gov.br/values/t/{table_id}/n1/all/v/all/p/all"
    r = requests.get(url, timeout=30)
    r.raise_for_status()
    data = r.json()
    if len(data) < 2:
        return pd.DataFrame()
    df = pd.DataFrame(data[1:], columns=data[0])
    period_col = None
    value_col = None
    for c in df.columns:
        lc = c.lower()
        if any(k in lc for k in ("periodo", "mes", "trimestre", "ano")) and period_col is None:
            period_col = c
        if any(k in lc for k in ("valor", "v")) and value_col is None:
            value_col = c
    if value_col is None:
        value_col = df.columns[-1]
    try:
        df[value_col] = pd.to_numeric(df[value_col].astype(str).str.replace(",", "."), errors="coerce")
    except Exception:
        df[value_col] = pd.to_numeric(df[value_col], errors="coerce")
    if period_col:
        ser = df[period_col].astype(str)
        def parse_period(s):
            s = s.strip()
            if len(s) == 6 and s.isdigit():
                return pd.to_datetime(s + "01", format="%Y%m%d", errors="coerce")
            try:
                return pd.to_datetime(s, errors="coerce")
            except Exception:
                return pd.NaT
        df["_period"] = ser.apply(parse_period)
        df = df.set_index("_period").sort_index()
        return df[[value_col]].rename(columns={value_col: "valor"})
    else:
        return df[[value_col]].rename(columns={value_col: "valor"})


def load_latest_local_projection(year: int = None) -> Dict:
    """Carrega projecoes mensais dos arquivos IPCAE_projection_focus_*.xlsx.
    Retorna dict {Timestamp -> adjusted_rate_decimal}."""
    try:
        pats = glob.glob(os.path.join(OUT_DIR, "IPCAE_projection_focus_*.xlsx"))
        all_mapping = {}

        if pats:
            pats = sorted(pats, key=lambda p: os.path.getmtime(p), reverse=True)
            for p in pats:
                try:
                    df = pd.read_excel(p, sheet_name="projection", engine="openpyxl")
                    if df is None or df.empty:
                        continue
                    if "Month" not in df.columns or "Adjusted_rate" not in df.columns:
                        continue
                    for _, r in df.iterrows():
                        try:
                            m = pd.to_datetime(r["Month"])
                            if m not in all_mapping:
                                all_mapping[m] = float(r["Adjusted_rate"])
                        except Exception:
                            continue
                except Exception:
                    continue

        csv_path = os.path.join(THIS_DIR, "ipca_fim_por_ano.csv")
        targets_percent_map, focus_date = read_ipca_fim_por_ano_details(csv_path)

        if year is not None:
            projection_years: Set[int] = {int(year)}
        elif targets_percent_map:
            projection_years = set(targets_percent_map.keys())
        else:
            projection_years = set(k.year for k in all_mapping.keys())

        annual_fallback = build_annual_interpolated_projection(targets_percent_map, projection_years)
        for month_ts, monthly_dec in annual_fallback.items():
            all_mapping.setdefault(month_ts, monthly_dec)

        if FOCUS_PROJECTION_MODE == "monthly":
            monthly_focus = fetch_focus_monthly_projection(focus_date or "", years=projection_years, base_calculo=0)
            for month_ts, monthly_dec in monthly_focus.items():
                all_mapping[month_ts] = monthly_dec

        if year is not None:
            return {k: v for k, v in all_mapping.items() if k.year == int(year)}
        return all_mapping
    except Exception:
        return {}


def read_ipca_fim_por_ano_csv(path: str) -> Dict[int, float]:
    if not os.path.exists(path):
        return {}

    df = pd.read_csv(path, dtype=str).fillna("")
    if df.empty:
        return {}

    cols = [c.strip().lower() for c in df.columns]
    if "ano" in cols:
        ano_col = df.columns[cols.index("ano")]
    else:
        ano_col = df.columns[0]
    if "ipca_fim" in cols:
        ipca_col = df.columns[cols.index("ipca_fim")]
    else:
        ipca_col = df.columns[1] if len(df.columns) > 1 else df.columns[0]

    out: Dict[int, float] = {}
    for _, r in df.iterrows():
        try:
            year = int(float(str(r.get(ano_col, "")).strip()))
        except Exception:
            continue
        raw = str(r.get(ipca_col, "")).replace("%", "").replace(",", ".").strip()
        if not raw:
            continue
        try:
            out[year] = float(raw)
        except Exception:
            continue
    return out


def read_ipca_fim_por_ano_details(path: str) -> Tuple[Dict[int, float], Optional[str]]:
    """Le targets anuais e recupera a data Focus mais recente registrada no CSV."""
    if not os.path.exists(path):
        return {}, None

    df = pd.read_csv(path, dtype=str).fillna("")
    if df.empty:
        return {}, None

    cols = [c.strip().lower() for c in df.columns]
    if "ano" in cols:
        ano_col = df.columns[cols.index("ano")]
    else:
        ano_col = df.columns[0]
    if "ipca_fim" in cols:
        ipca_col = df.columns[cols.index("ipca_fim")]
    else:
        ipca_col = df.columns[1] if len(df.columns) > 1 else df.columns[0]
    data_col = df.columns[cols.index("data_focus")] if "data_focus" in cols else None

    out: Dict[int, float] = {}
    latest_focus_date: Optional[pd.Timestamp] = None

    for _, r in df.iterrows():
        try:
            year = int(float(str(r.get(ano_col, "")).strip()))
        except Exception:
            continue

        raw = str(r.get(ipca_col, "")).replace("%", "").replace(",", ".").strip()
        if raw:
            try:
                out[year] = float(raw)
            except Exception:
                pass

        if data_col:
            raw_date = str(r.get(data_col, "")).strip()
            if raw_date:
                parsed = pd.to_datetime(raw_date, errors="coerce")
                if not pd.isna(parsed):
                    if latest_focus_date is None or parsed > latest_focus_date:
                        latest_focus_date = parsed

    return out, (latest_focus_date.strftime("%Y-%m-%d") if latest_focus_date is not None else None)


def build_annual_interpolated_projection(
    targets_percent_map: Dict[int, float],
    years: Set[int],
) -> Dict[pd.Timestamp, float]:
    """Fallback mensal por interpolacao linear entre os targets anuais do Focus."""
    if not targets_percent_map or not years:
        return {}

    out: Dict[pd.Timestamp, float] = {}
    for year in sorted(years):
        if year not in targets_percent_map:
            continue
        annual_end_dec = float(targets_percent_map[year]) / 100.0
        annual_start_dec = float(targets_percent_map.get(year - 1, targets_percent_map[year])) / 100.0
        for month_num in range(1, 13):
            month_ts = pd.Timestamp(year=year, month=month_num, day=1)
            annual_interp_dec = annual_start_dec + ((annual_end_dec - annual_start_dec) / 11.0) * (month_num - 1)
            out[month_ts] = float(annual_interp_dec / 12.0)
    return out


def fetch_focus_monthly_projection(
    focus_date: str,
    years: Optional[Set[int]] = None,
    base_calculo: int = 0,
) -> Dict[pd.Timestamp, float]:
    """Busca a expectativa mensal oficial do Focus (coluna Hoje) via Olinda."""
    if not focus_date:
        return {}

    endpoint = (
        "https://olinda.bcb.gov.br/olinda/servico/Expectativas/versao/v1/odata/"
        "ExpectativaMercadoMensais"
    )
    flt = f"Indicador eq 'IPCA' and Data eq '{focus_date}' and baseCalculo eq {int(base_calculo)}"
    try:
        url = (
            f"{endpoint}?$top=500&$orderby=DataReferencia asc"
            f"&$filter={flt}&$format=json"
        )
        r = requests.get(url, timeout=30)
        r.raise_for_status()
        payload = r.json()
    except Exception:
        return {}

    out: Dict[pd.Timestamp, float] = {}
    for row in payload.get("value", []):
        ref = str(row.get("DataReferencia", "")).strip()
        mediana = row.get("Mediana")
        if not ref or mediana in (None, ""):
            continue
        try:
            month_str, year_str = ref.split("/")
            month_num = int(month_str)
            year_num = int(year_str)
            if years and year_num not in years:
                continue
            out[pd.Timestamp(year=year_num, month=month_num, day=1)] = float(mediana) / 100.0
        except Exception:
            continue
    return out


# ═══════════════════════════════════════════════════════════
#  Utility helpers
# ═══════════════════════════════════════════════════════════

def build_month_list(start: datetime, end: datetime):
    """Gera lista de primeiros-dias-do-mes entre start e end."""
    months = []
    cur = datetime(start.year, start.month, 1)
    while cur <= end:
        months.append(cur)
        if cur.month == 12:
            cur = datetime(cur.year + 1, 1, 1)
        else:
            cur = datetime(cur.year, cur.month + 1, 1)
    return months


def normalize_to_decimal(val):
    """Normaliza valor em % (ex: 3.97) ou decimal (0.0397) para decimal."""
    try:
        if val is None or (isinstance(val, float) and pd.isna(val)):
            return None
        v = float(val)
        if abs(v) > 0.01:
            return v / 100.0
        return v
    except Exception:
        return None


def format_percent_ptbr(value: Optional[float], scale: float = 1.0, decimals: int = 2) -> str:
    """Formata percentual com virgula para exibicao no Excel."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    formatted = f"{float(value) * scale:.{decimals}f}%"
    return formatted.replace(".", ",")


def format_decimal_ptbr(value: Optional[float], decimals: int = 4, trim: bool = True) -> str:
    """Formata decimal com virgula para exibicao, preservando ate 4 casas."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    formatted = f"{float(value):.{decimals}f}"
    if trim:
        formatted = formatted.rstrip("0").rstrip(".")
    return formatted.replace(".", ",")


def build_validacao_ipca_df(proj_adjustments: Dict[pd.Timestamp, float]) -> pd.DataFrame:
    csv_path = os.path.join(THIS_DIR, "ipca_fim_por_ano.csv")
    targets_percent_map, focus_date = read_ipca_fim_por_ano_details(csv_path)
    years = sorted(set(k.year for k in proj_adjustments.keys()))
    focus_monthly_map = fetch_focus_monthly_projection(focus_date or "", years=set(years), base_calculo=0)
    rows = []

    for year in years:
        if year not in targets_percent_map:
            continue
        annual_end_pct = float(targets_percent_map[year])
        annual_start_pct = float(targets_percent_map.get(year - 1, annual_end_pct))

        for month_num in range(1, 13):
            month_ts = pd.Timestamp(year=year, month=month_num, day=1)
            if month_ts not in proj_adjustments:
                continue

            monthly_dec = float(proj_adjustments[month_ts])
            annual_interp_pct = annual_start_pct + ((annual_end_pct - annual_start_pct) / 11.0) * (month_num - 1)
            annual_monthly_pct = annual_interp_pct / 12.0

            official_monthly_dec = focus_monthly_map.get(month_ts)
            official_monthly_pct = official_monthly_dec * 100.0 if official_monthly_dec is not None else None

            if FOCUS_PROJECTION_MODE == "monthly" and official_monthly_dec is not None:
                expected_monthly_pct = official_monthly_pct
                diff_pct = (monthly_dec - official_monthly_dec) * 100.0
                expected_source = "FOCUS MENSAL"
            else:
                expected_monthly_pct = annual_monthly_pct
                diff_pct = (monthly_dec * 100.0) - expected_monthly_pct
                expected_source = "INTERPOLAÇÃO ANUAL"

            diff_official_pct = None if official_monthly_pct is None else (monthly_dec * 100.0) - official_monthly_pct

            rows.append(
                {
                    "Ano": year,
                    "Mês": month_ts.strftime("%Y-%m"),
                    "Mês Nº": month_num,
                    "Fonte Esperada": expected_source,
                    "IPCA Início Focus": format_percent_ptbr(annual_start_pct / 100.0, scale=100.0, decimals=4),
                    "IPCA Fim Focus": format_percent_ptbr(annual_end_pct / 100.0, scale=100.0, decimals=4),
                    "IPCA Anual Interpolado": format_percent_ptbr(annual_interp_pct / 100.0, scale=100.0, decimals=4),
                    "IPCA Mensal Projetado": format_percent_ptbr(monthly_dec, scale=100.0, decimals=6),
                    "IPCA Mensal Esperado": format_percent_ptbr(expected_monthly_pct / 100.0, scale=100.0, decimals=6),
                    "IPCA Mensal Focus Oficial": format_percent_ptbr(None if official_monthly_pct is None else official_monthly_pct / 100.0, scale=100.0, decimals=6),
                    "Mês * 12": format_percent_ptbr(monthly_dec * 12.0, scale=100.0, decimals=4),
                    "Diferença": format_percent_ptbr(diff_pct / 100.0, scale=100.0, decimals=6),
                    "Diferença Focus Oficial": format_percent_ptbr(None if diff_official_pct is None else diff_official_pct / 100.0, scale=100.0, decimals=6),
                    "Status": "OK" if abs(diff_pct) <= VALIDATION_TOL_PCT else "REVISAR",
                    "Status Focus Oficial": "" if diff_official_pct is None else ("OK" if abs(diff_official_pct) <= VALIDATION_TOL_PCT else "INFO"),
                }
            )

    return pd.DataFrame(rows)


def pick_v2_rate(
    month: pd.Timestamp,
    monthly_decimal: float,
    observed: bool,
    selic_rate_m: Optional[float],
    selic_cutoff: pd.Timestamp,
    monthly_spread: float,
) -> tuple[float, str]:
    """Aplica a regra final da curva V2.

    - até jul/2025: SELIC
    - meses realizados após o corte: IPCA + 2%
    - meses projetados: Focus direto
    """
    if month < selic_cutoff:
        return (selic_rate_m if selic_rate_m is not None else float(monthly_decimal)), "SELIC"

    if observed:
        ipca_plus_spread = (1 + float(monthly_decimal)) * (1 + monthly_spread) - 1
        return ipca_plus_spread, "IPCA + 2%"

    return float(monthly_decimal), "PROJ FOCUS"


# ═══════════════════════════════════════════════════════════
#  Core: load LOA definitions
# ═══════════════════════════════════════════════════════════

def load_loa_starts() -> Dict[int, pd.Timestamp]:
    """Le LOA_starts.xlsx e retorna {loa_year: start_date}."""
    loa_starts_path = os.path.join(THIS_DIR, "LOA_starts.xlsx")
    if not os.path.exists(loa_starts_path):
        print(f"ERRO: {loa_starts_path} nao encontrado.")
        print("Crie o arquivo com colunas: LOA, start_date")
        sys.exit(1)

    df = pd.read_excel(loa_starts_path, sheet_name="LOA_starts", engine="openpyxl")
    mapping = {}
    for _, row in df.iterrows():
        try:
            loa = int(float(row.get("LOA", 0)))
            sd = row.get("start_date")
            if pd.isna(sd):
                continue
            dt = pd.to_datetime(sd, dayfirst=False, errors="coerce")
            if not pd.isna(dt):
                mapping[loa] = dt
        except Exception:
            continue

    if not mapping:
        print("ERRO: Nenhuma LOA valida encontrada em LOA_starts.xlsx")
        sys.exit(1)

    return mapping


# ═══════════════════════════════════════════════════════════
#  Main
# ═══════════════════════════════════════════════════════════

def main():
    p = argparse.ArgumentParser(description="Gera tabelas de correcao IPCA por LOA")
    p.add_argument("--process-col", help="(deprecated, ignorado)")
    p.add_argument("--process-file", help="(deprecated, ignorado)")
    p.add_argument("--process-url-template", help="(deprecated, ignorado)", action="append")
    args = p.parse_args()

    # ── 1. Load LOA definitions ────────────────────────────
    loa_starts = load_loa_starts()
    print(f"LOAs encontradas: {sorted(loa_starts.keys())}")
    for loa, start in sorted(loa_starts.items()):
        print(f"  LOA {loa}: inicio {start.strftime('%Y-%m-%d')} -> fim {loa}-12")

    # ── 2. Fetch IPCA & IPCA-E series ─────────────────────
    print("\nBaixando series IPCA (SIDRA 1419) e IPCA-E (SGS 10764)...")
    ipca = fetch_sidra_ipca_table("1419")
    if ipca.empty:
        print("SIDRA vazia, usando SGS 433 como fallback.")
        ipca = fetch_sgs(433)

    ipcae = fetch_sgs(10764)

    try:
        selic_df = fetch_sgs(4189)
    except Exception:
        selic_df = pd.DataFrame()

    # Validate SIDRA data
    try:
        if not ipca.empty:
            ipca.index = pd.to_datetime(ipca.index, errors="coerce")
            ipca = ipca[~ipca.index.isna()]
        sidra_usable = False
        if not ipca.empty:
            recent_dates = ipca.index[ipca.index >= pd.Timestamp("2000-01-01")]
            sidra_usable = len(recent_dates) >= 10
        if not sidra_usable:
            print("SIDRA sem dados validos. Usando SGS 433 como fallback.")
            ipca = fetch_sgs(433)
        if ipcae is not None and not ipcae.empty:
            ipcae.index = pd.to_datetime(ipcae.index, errors="coerce")
            ipcae = ipcae[~ipcae.index.isna()]
    except Exception:
        pass

    # Save CSVs
    try:
        ipca.to_csv(os.path.join(OUT_DIR, "ipca_sgs_433.csv"))
        ipcae.to_csv(os.path.join(OUT_DIR, "ipcae_sgs_10764.csv"))
        if not selic_df.empty:
            selic_df.to_csv(os.path.join(OUT_DIR, "selic_sgs_4189.csv"))
    except Exception:
        pass

    # Prepare monthly resampled series
    ipca_monthly = ipca.copy()
    ipca_monthly = ipca_monthly[~ipca_monthly.index.duplicated(keep="first")]
    ipca_monthly = ipca_monthly.resample("MS").last()

    ipcae_monthly = ipcae.copy() if (ipcae is not None and not ipcae.empty) else pd.DataFrame()
    if not ipcae_monthly.empty:
        ipcae_monthly = ipcae_monthly[~ipcae_monthly.index.duplicated(keep="first")]
        ipcae_monthly = ipcae_monthly.resample("MS").last()

    # Ensure values are in percentage form (e.g., 0.56 means 0.56%)
    def ensure_pct_form(df):
        """If median > 50, the series is likely index-level (e.g., 100.x) -> convert to pct_change."""
        if df is None or df.empty:
            return df
        vals = df["valor"].dropna()
        if vals.empty:
            return df
        if float(vals.median()) > 50.0:
            df = df.copy()
            df["valor"] = df["valor"].pct_change().fillna(0.0).map(lambda x: float(x))
        return df

    ipca_monthly = ensure_pct_form(ipca_monthly)
    ipcae_monthly = ensure_pct_form(ipcae_monthly)

    # ── Prepare SELIC monthly equivalent rates for V2 curve ──
    selic_monthly_rates = pd.Series(dtype=float)
    if not selic_df.empty:
        selic_temp = selic_df.copy()
        selic_temp = selic_temp[~selic_temp.index.duplicated(keep="first")]
        selic_temp = selic_temp.resample("MS").last()
        selic_monthly_rates = (1 + selic_temp["valor"] / 100) ** (1.0 / 12) - 1

    # Constants for V2 correction curve
    V_SELIC_CUTOFF = pd.Timestamp("2025-08-01")  # V2: SELIC before this (inclusive July), IPCA+2% after
    ANNUAL_SPREAD = 0.02  # 2% ao ano for V2 after cutoff
    MONTHLY_SPREAD = (1 + ANNUAL_SPREAD) ** (1.0 / 12) - 1

    # ── 3. Load Focus projections ──────────────────────────
    proj_adjustments = load_latest_local_projection()
    if proj_adjustments:
        years_available = sorted(set(k.year for k in proj_adjustments.keys()))
        print(f"Projecoes Focus carregadas para: {years_available}")
        print(f"Modo de projecao Focus: {FOCUS_PROJECTION_MODE}")
    else:
        print("Nenhuma projecao Focus encontrada em output/")

    # ── 4. Generate LOA detailed sheets ────────────────────
    current_month_start = pd.Timestamp(datetime.now().replace(day=1, hour=0, minute=0, second=0, microsecond=0))
    # PEC dos Precatorios: antes de ago/2025 = IPCA-E, a partir de ago/2025 = IPCA
    PEC_IPCA_START = pd.Timestamp("2025-08-01")

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    detailed_path = os.path.join(OUT_DIR, f"LOA_detailed_{ts}.xlsx")

    with pd.ExcelWriter(detailed_path, engine="openpyxl") as writer:
        # Index sheet
        index_df = pd.DataFrame({"LOA": sorted(loa_starts.keys())})
        index_df.to_excel(writer, sheet_name="Index", index=False)

        validation_df = build_validacao_ipca_df(proj_adjustments)
        if not validation_df.empty:
            validation_df.to_excel(writer, sheet_name="validacao_ipca", index=False)

        for loa_year in sorted(loa_starts.keys()):
            start_date = loa_starts[loa_year]
            end_date = datetime(int(loa_year), 12, 1)  # fim = dezembro do ano LOA
            months = build_month_list(start_date, end_date)

            if not months:
                continue

            v2_acc_index = 1.0  # starts at 100%
            rows = []

            for m in months:
                m_dt = pd.to_datetime(m)
                source = None
                monthly_decimal = None
                observed = False

                # Check real data for this month
                ipca_val = None
                if not ipca_monthly.empty and m_dt in ipca_monthly.index:
                    v = ipca_monthly["valor"].get(m_dt)
                    if pd.notna(v):
                        ipca_val = v

                ipcae_val = None
                if not ipcae_monthly.empty and m_dt in ipcae_monthly.index:
                    v = ipcae_monthly["valor"].get(m_dt)
                    if pd.notna(v):
                        ipcae_val = v

                is_future = (m_dt >= current_month_start)
                # PEC dos Precatorios - corte fixo:
                #   Antes de ago/2025: usa IPCA-E
                #   A partir de ago/2025: usa IPCA
                uses_ipca = (m_dt >= PEC_IPCA_START)

                if not is_future:
                    # ===== MES REALIZADO =====
                    if uses_ipca:
                        # A partir de ago/2025: prefere IPCA, fallback IPCA-E
                        if ipca_val is not None:
                            monthly_decimal = normalize_to_decimal(ipca_val)
                            source = "IPCA"
                            observed = True
                        elif ipcae_val is not None:
                            monthly_decimal = normalize_to_decimal(ipcae_val)
                            source = "IPCA-E"
                            observed = True
                        else:
                            if proj_adjustments and m_dt in proj_adjustments and not pd.isna(proj_adjustments.get(m_dt)):
                                monthly_decimal = normalize_to_decimal(proj_adjustments.get(m_dt))
                                source = "PROJ IPCA"
                            else:
                                monthly_decimal = 0.003
                                source = "PROJ IPCA"
                            observed = False
                    else:
                        # Antes de ago/2025: prefere IPCA-E, fallback IPCA
                        if ipcae_val is not None:
                            monthly_decimal = normalize_to_decimal(ipcae_val)
                            source = "IPCA-E"
                            observed = True
                        elif ipca_val is not None:
                            monthly_decimal = normalize_to_decimal(ipca_val)
                            source = "IPCA"
                            observed = True
                        else:
                            if proj_adjustments and m_dt in proj_adjustments and not pd.isna(proj_adjustments.get(m_dt)):
                                monthly_decimal = normalize_to_decimal(proj_adjustments.get(m_dt))
                                source = "PROJ IPCA-E"
                            else:
                                monthly_decimal = 0.003
                                source = "PROJ IPCA-E"
                            observed = False
                else:
                    # ===== MES FUTURO (projecao) =====
                    if proj_adjustments and m_dt in proj_adjustments and not pd.isna(proj_adjustments.get(m_dt)):
                        monthly_decimal = normalize_to_decimal(proj_adjustments.get(m_dt))
                    else:
                        obs_ipca_vals = ipca_monthly["valor"].dropna()
                        mean3 = obs_ipca_vals.tail(3).mean() / 100.0 if len(obs_ipca_vals) >= 1 else None
                        if mean3 is not None:
                            monthly_decimal = float(mean3)
                        else:
                            monthly_decimal = 0.003
                    if uses_ipca:
                        source = "PROJ IPCA"
                    else:
                        source = "PROJ IPCA-E"
                    observed = False

                # Safety
                if monthly_decimal is None:
                    monthly_decimal = 0.003
                    source = source or "PROJ IPCA"

                # Cap unreasonable values (> 20% monthly)
                if abs(float(monthly_decimal)) > 0.20:
                    obs_ipca_vals = ipca_monthly["valor"].dropna()
                    mean3 = obs_ipca_vals.tail(3).mean() / 100.0 if len(obs_ipca_vals) >= 1 else 0.003
                    monthly_decimal = float(mean3) if mean3 is not None else 0.003
                    source = "PROJ IPCA (cap)"

                # Acumulado no formato indice (100%, 101.07%, 102.19%, ...)
                # Equivalente ao Excel: linha_atual = linha_anterior * (1 + V2_atual)

                # ── V2 correction curve ──────────────────────────────
                # Get SELIC monthly equivalent rate for this month
                selic_rate_m = None
                if not selic_monthly_rates.empty:
                    if m_dt in selic_monthly_rates.index:
                        selic_rate_m = float(selic_monthly_rates[m_dt])
                    else:
                        avail = selic_monthly_rates.loc[:m_dt]
                        if not avail.empty:
                            selic_rate_m = float(avail.iloc[-1])

                v2_rate, v2_src = pick_v2_rate(
                    month=m_dt,
                    monthly_decimal=float(monthly_decimal),
                    observed=observed,
                    selic_rate_m=selic_rate_m,
                    selic_cutoff=V_SELIC_CUTOFF,
                    monthly_spread=MONTHLY_SPREAD,
                )

                v2_acc_index = v2_acc_index * (1.0 + v2_rate)

                rows.append({
                    "Month": m_dt.strftime("%Y-%m"),
                    "V2_decimal": float(v2_rate) if v2_rate is not None else None,
                    # monthly percent rate for V2 (in percent points, e.g., 0.32 -> 0.32%)
                    "V2_percent_num": float(v2_rate * 100.0) if v2_rate is not None else None,
                    "Source": v2_src,
                    "Acumulado_index": float(v2_acc_index),
                })

            months_df = pd.DataFrame(rows)
            if months_df.empty:
                continue

            # Format output columns for LOA sheets
            months_df["MêsAno"] = months_df["Month"].map(
                lambda x: f"{pd.to_datetime(x).month}{pd.to_datetime(x).year}"
            )
            months_df["INDICE"] = months_df["V2_decimal"].map(
                lambda x: format_percent_ptbr(x, scale=100.0, decimals=4)
            )
            months_df["Acumulado"] = months_df["Acumulado_index"].map(
                lambda x: format_percent_ptbr(x, scale=100.0, decimals=4)
            )
            months_df["AcumuladoNum"] = months_df["Acumulado_index"].map(
                lambda x: format_decimal_ptbr(x, decimals=6, trim=False)
            )

            # Clean source labels
            def map_source_label(s):
                if s is None:
                    return ""
                s = str(s).upper()
                if s == "IPCA":
                    return "IPCA"
                if s in ("IPCA-E", "IPCAE"):
                    return "IPCA-E"
                if "FOCUS" in s:
                    return "PROJ IPCA"
                if "PROJ TARGET" in s or "TARGET" in s:
                    return "PROJ IPCA"
                if "IPCA-E" in s or "IPCAE" in s:
                    return "PROJ IPCA-E"
                if s.startswith("PROJ"):
                    return "PROJ IPCA"
                return s

            months_df["Source"] = months_df["Source"].apply(map_source_label)

            # Select output columns
            desired_cols = ["Month", "MêsAno", "INDICE", "Source", "Acumulado", "AcumuladoNum"]
            months_df = months_df[[c for c in desired_cols if c in months_df.columns]]

            sheet_name = f"LOA_{loa_year}"[:31]
            months_df.to_excel(writer, sheet_name=sheet_name, index=False)
            print(f"  LOA {loa_year}: {len(months_df)} meses ({months_df['Month'].iloc[0]} a {months_df['Month'].iloc[-1]})")

    print(f"\nLOA detailed escrito em: {detailed_path}")

    # Apply formatting
    try:
        from openpyxl import load_workbook
        from openpyxl.styles import PatternFill
        wb = load_workbook(detailed_path)
        proj_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
        for sh in wb.sheetnames:
            if not sh.startswith("LOA_"):
                continue
            ws = wb[sh]
            headers = {ws.cell(row=1, column=c).value: c for c in range(1, ws.max_column + 1)}
            obs_col = headers.get("Observed")
            if obs_col:
                for r in range(2, ws.max_row + 1):
                    obs_val = ws.cell(row=r, column=obs_col).value
                    if obs_val in (False, "False", 0):
                        for c in range(1, ws.max_column + 1):
                            ws.cell(row=r, column=c).fill = proj_fill
        wb.save(detailed_path)
    except Exception as e:
        print(f"Aviso: nao foi possivel aplicar formatacao: {e}")


if __name__ == "__main__":
    main()
