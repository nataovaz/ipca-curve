#!/usr/bin/env python3
"""
gerar_projecao_extensa.py

Gera uma projeção mensal (Month -> Adjusted_rate) usando "IPCA Fim" por ano (Focus/Olinda),
seguindo a convenção operacional usada na validação do Gabriel:

- interpola linearmente o IPCA anual entre o IPCA Início e o IPCA Fim do ano
- converte o IPCA anual interpolado para mensal por divisão simples por 12

Exemplo:
  2026: IPCA Início = 4,30% / IPCA Fim = 3,91%
  jan/2026 = 4,30% / 12
  dez/2026 = 3,91% / 12

Uso:
  python tools/ipca_updater/gerar_projecao_extensa.py --year 2026 --extend-to-year 2029

Saída:
  tools/ipca_updater/output/IPCAE_projection_focus_{YEAR}.xlsx
"""
from __future__ import annotations

import argparse
import os
from datetime import datetime
from typing import Dict, Optional

import pandas as pd
import requests

THIS_DIR = os.path.dirname(__file__)
OUT_DIR = os.path.join(THIS_DIR, "output")
os.makedirs(OUT_DIR, exist_ok=True)

DEFAULT_IPCA_FIM_CSV = os.path.join(THIS_DIR, "ipca_fim_por_ano.csv")
PROJECTION_METHOD = "annual_linear_v2"


def _to_month_start(ts) -> pd.Timestamp:
    t = pd.to_datetime(ts, errors="coerce")
    if pd.isna(t):
        raise ValueError(f"Timestamp inválido: {ts}")
    return pd.Timestamp(year=t.year, month=t.month, day=1)


def _normalize_target_decimal(x: Optional[float]) -> Optional[float]:
    if x is None:
        return None
    v = float(x)
    if abs(v) > 1.0:
        return v / 100.0
    return v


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
        a_raw = str(r.get(ano_col, "")).strip()
        v_raw = str(r.get(ipca_col, "")).strip()
        if not a_raw:
            continue
        try:
            ano = int(float(a_raw))
        except Exception:
            continue
        if not v_raw:
            continue
        v_raw = v_raw.replace("%", "").strip().replace(",", ".")
        try:
            ipca_percent = float(v_raw)
        except Exception:
            continue
        out[ano] = ipca_percent
    return out


def build_year_targets(
    start_year: int,
    end_year: int,
    targets_percent: Dict[int, float],
    *,
    tail_target_percent: float = 3.0,
    fill_mode: str = "ffill",
) -> Dict[int, float]:
    out: Dict[int, float] = {}
    last_known: Optional[float] = None
    for y in range(start_year, end_year + 1):
        if y in targets_percent:
            last_known = float(targets_percent[y]) / 100.0
            out[y] = last_known
        else:
            if fill_mode == "ffill" and last_known is not None:
                out[y] = float(last_known)
            else:
                out[y] = float(tail_target_percent) / 100.0
    return out


def fetch_sgs(series_id: int) -> pd.DataFrame:
    base = f"https://api.bcb.gov.br/dados/serie/bcdata.sgs.{series_id}/dados"
    r = requests.get(base, params={"formato": "json"}, timeout=30)
    r.raise_for_status()
    data = r.json()
    df = pd.DataFrame(data)
    if df.empty:
        return df
    df["data"] = pd.to_datetime(df["data"], dayfirst=True, errors="coerce")
    df["valor"] = pd.to_numeric(df["valor"].astype(str).str.replace(",", "."), errors="coerce")
    df = df.set_index("data").sort_index()
    return df[["valor"]]


def get_year_start_target_dec(year: int, targets_percent: Dict[int, float], year_targets_dec: Dict[int, float]) -> float:
    prev_year = year - 1
    if prev_year in targets_percent:
        return float(targets_percent[prev_year]) / 100.0
    if prev_year in year_targets_dec:
        return float(year_targets_dec[prev_year])
    return float(year_targets_dec[year])


def build_projection_rows(
    base_year: int,
    extend_to: int,
    targets_percent_map: Dict[int, float],
    year_targets_dec: Dict[int, float],
) -> tuple[pd.DataFrame, pd.DataFrame]:
    projection_rows = []
    validation_rows = []

    for year in range(base_year, extend_to + 1):
        annual_start_dec = get_year_start_target_dec(year, targets_percent_map, year_targets_dec)
        annual_end_dec = float(year_targets_dec[year])

        for month_num in range(1, 13):
            month = pd.Timestamp(datetime(year, month_num, 1))
            annual_interp_dec = annual_start_dec + ((annual_end_dec - annual_start_dec) / 11.0) * (month_num - 1)
            monthly_dec = annual_interp_dec / 12.0

            projection_rows.append(
                {
                    "Month": month.strftime("%Y-%m"),
                    "Adjusted_rate": float(monthly_dec),
                    "Source": "PROJ LINEAR ANUAL",
                    "Year_target_percent": float(annual_end_dec) * 100.0,
                    "Annual_start_percent": float(annual_start_dec) * 100.0,
                    "Annual_end_percent": float(annual_end_dec) * 100.0,
                    "Annual_interp_percent": float(annual_interp_dec) * 100.0,
                }
            )

            validation_rows.append(
                {
                    "Ano": year,
                    "Mês": month.strftime("%Y-%m"),
                    "Mês Nº": month_num,
                    "IPCA Início Focus": float(annual_start_dec) * 100.0,
                    "IPCA Fim Focus": float(annual_end_dec) * 100.0,
                    "IPCA Anual Interpolado": float(annual_interp_dec) * 100.0,
                    "IPCA Mensal Projetado": float(monthly_dec) * 100.0,
                    "Mês * 12": float(monthly_dec) * 1200.0,
                    "Diferença": (float(monthly_dec) * 1200.0) - (float(annual_interp_dec) * 100.0),
                    "Dezembro vs Focus Final": (
                        (float(monthly_dec) * 1200.0) - (float(annual_end_dec) * 100.0) if month_num == 12 else None
                    ),
                }
            )

    return pd.DataFrame(projection_rows), pd.DataFrame(validation_rows)


def main() -> None:
    p = argparse.ArgumentParser()
    p.add_argument("--year", "-y", type=int, required=True, help="Ano inicial da projeção (Jan/ano).")
    p.add_argument(
        "--extend-to-year",
        "-e",
        type=int,
        required=True,
        help="Estender projeção até Dez deste ano (inclusive).",
    )
    p.add_argument(
        "--target",
        "-t",
        type=float,
        default=None,
        help="Alvo anual para o ano base (decimal ou %). Ex: 0.0430 ou 4.30. Se omitido, lê do CSV.",
    )
    p.add_argument(
        "--ipca-fim-csv",
        type=str,
        default=DEFAULT_IPCA_FIM_CSV,
        help=f"CSV com targets anuais (default: {DEFAULT_IPCA_FIM_CSV}).",
    )
    p.add_argument("--fill-mode", choices=["ffill", "tail"], default="ffill", help="Como preencher anos sem target no CSV.")
    p.add_argument("--tail-target", type=float, default=3.0, help="Target (%) para anos faltantes quando fill-mode=tail.")
    p.add_argument("--out", type=str, default="", help="Caminho do XLSX de saída.")
    args = p.parse_args()

    base_year = int(args.year)
    extend_to = int(args.extend_to_year)
    if extend_to < base_year:
        raise SystemExit("extend-to-year precisa ser >= year")

    targets_percent_map = read_ipca_fim_por_ano_csv(args.ipca_fim_csv)
    base_target_dec = _normalize_target_decimal(args.target)
    if base_target_dec is not None:
        targets_percent_map[base_year] = float(base_target_dec) * 100.0

    year_targets_dec = build_year_targets(
        base_year,
        extend_to,
        targets_percent_map,
        tail_target_percent=float(args.tail_target),
        fill_mode=str(args.fill_mode),
    )

    df_out, validation_df = build_projection_rows(
        base_year=base_year,
        extend_to=extend_to,
        targets_percent_map=targets_percent_map,
        year_targets_dec=year_targets_dec,
    )
    if df_out.empty:
        raise SystemExit("Nada gerado. Verifique CSV/SGS e argumentos.")
    df_out["Adjusted_rate_pct"] = df_out["Adjusted_rate"] * 100.0
    out_path = args.out.strip()
    if not out_path:
        # Nome estavel (sem timestamp) para permitir reutilizacao
        out_path = os.path.join(OUT_DIR, f"IPCAE_projection_focus_{base_year}.xlsx")

    # Target do ano-base em % (usado pelo main.py para verificar se precisa regerar)
    base_target_pct = float(year_targets_dec.get(base_year, 0.0)) * 100.0

    meta = pd.DataFrame(
        {
            "base_year": [base_year],
            "extended_to_year": [extend_to],
            "base_year_target_pct": [base_target_pct],
            "projection_method": [PROJECTION_METHOD],
            "ipca_fim_csv": [os.path.abspath(args.ipca_fim_csv)],
            "fill_mode": [args.fill_mode],
            "tail_target_percent": [float(args.tail_target)],
            "last_obs_month": [None],
            "created_at": [datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
        }
    )

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        df_out.to_excel(writer, index=False, sheet_name="projection")
        validation_df.to_excel(writer, index=False, sheet_name="validacao_ipca")
        meta.to_excel(writer, index=False, sheet_name="meta")

    print(f"[OK] Projection extended written to: {out_path}")
    print(df_out.head(12)[["Month", "Adjusted_rate_pct", "Source", "Year_target_percent"]].to_string(index=False))


if __name__ == "__main__":
    main()

