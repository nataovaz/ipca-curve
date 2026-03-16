#!/usr/bin/env python3
"""
Gera IPCA "Fim" por ano a partir do Focus (BCB/Olinda - ExpectativasMercadoAnuais)
e salva em: tools/ipca_updater/ipca_fim_por_ano.csv

O que é "IPCA Fim" aqui:
- Mediana do Focus para o indicador IPCA no ano (DataReferencia = 'YYYY').
- Para cada ano, pegamos o registro mais recente (orderby Data desc, top 1).

Fonte:
- https://olinda.bcb.gov.br/olinda/servico/Expectativas/versao/v1/odata/ExpectativasMercadoAnuais

IMPORTANTE (motivo do seu 400):
- Neste endpoint, DataReferencia é STRING. Então o filtro precisa ser:
  DataReferencia eq '2026' (com aspas)
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional

import requests
import re
import io
import os

BCB_EXPECTATIVAS_ANUAIS = (
    "https://olinda.bcb.gov.br/olinda/servico/Expectativas/versao/v1/odata/ExpectativasMercadoAnuais"
)


@dataclass
class IpcaFimRow:
    ano: int
    ipca_fim: Optional[float]  # em % (ex.: 4.30)
    data_focus: Optional[str]  # YYYY-MM-DD (quando disponível)


def _short_date(s: Optional[str]) -> Optional[str]:
    if not s:
        return None
    # Geralmente vem ISO: "2026-02-10T00:00:00Z" -> "2026-02-10"
    if isinstance(s, str) and len(s) >= 10:
        return s[:10]
    return str(s)


def fetch_ipca_fim_focus_by_year(
    ano: int,
    session: requests.Session,
    *,
    base_calculo: int = 0,
    timeout: int = 30,
    retries: int = 2,
    retry_sleep_s: float = 0.8,
    debug: bool = False,
) -> IpcaFimRow:
    """
    Busca a mediana mais recente do Focus para IPCA no ano (DataReferencia='YYYY').

    NOTA: a API Olinda quebra com requests params encoding, entao construimos a URL manualmente.
    """
    # Build URL manually to avoid OData filter encoding issues with requests library
    flt = f"Indicador%20eq%20%27IPCA%27%20and%20DataReferencia%20eq%20%27{ano}%27%20and%20baseCalculo%20eq%20{base_calculo}"
    url = (
        f"{BCB_EXPECTATIVAS_ANUAIS}"
        f"?$filter={flt}"
        f"&$select=Data,DataReferencia,Mediana,baseCalculo"
        f"&$orderby=Data%20desc"
        f"&$top=1"
        f"&$format=json"
    )

    last_err: Optional[Exception] = None

    for attempt in range(retries + 1):
        try:
            r = session.get(url, timeout=timeout)

            if r.status_code >= 400:
                msg = r.text.strip().replace("\n", " ")
                if debug:
                    raise RuntimeError(
                        f"BCB HTTP {r.status_code} ao consultar ano={ano}, baseCalculo={base_calculo}. "
                        f"Resposta (ate 400 chars): {msg[:400]}"
                    )
                return IpcaFimRow(ano=ano, ipca_fim=None, data_focus=None)

            payload = r.json()
            values = payload.get("value") or []
            if not values:
                return IpcaFimRow(ano=ano, ipca_fim=None, data_focus=None)

            row = values[0]
            mediana = row.get("Mediana")
            data_focus = _short_date(row.get("Data"))

            if mediana is None:
                return IpcaFimRow(ano=ano, ipca_fim=None, data_focus=data_focus)

            # Round to 2 decimal places for consistency with Focus report
            return IpcaFimRow(ano=ano, ipca_fim=round(float(mediana), 2), data_focus=data_focus)

        except (requests.exceptions.RequestException, ValueError, RuntimeError) as e:
            last_err = e
            if attempt < retries:
                time.sleep(retry_sleep_s * (attempt + 1))
                continue
            if debug and last_err is not None:
                raise
            return IpcaFimRow(ano=ano, ipca_fim=None, data_focus=None)

    if debug and last_err is not None:
        raise last_err
    return IpcaFimRow(ano=ano, ipca_fim=None, data_focus=None)


def fill_missing(
    rows: List[IpcaFimRow],
    mode: str = "glide",
    long_term_target: float = 3.0,
) -> List[IpcaFimRow]:
    """
    Preenche anos sem dado (None) de acordo com o modo:
      - blank: deixa em branco
      - ffill: forward-fill
      - glide: interpola entre pontos conhecidos e "desce" até o target no horizonte final
    """
    if mode == "blank":
        return rows

    anos = [r.ano for r in rows]
    vals: Dict[int, Optional[float]] = {r.ano: r.ipca_fim for r in rows}
    data_focus_map: Dict[int, Optional[str]] = {r.ano: r.data_focus for r in rows}

    known_years = [a for a in anos if vals[a] is not None]
    if not known_years:
        return rows

    first_known = min(known_years)
    last_known = max(known_years)

    if mode == "ffill":
        last_val: Optional[float] = None
        for a in anos:
            if vals[a] is not None:
                last_val = float(vals[a])  # type: ignore[arg-type]
            else:
                if last_val is not None:
                    vals[a] = float(last_val)
        return [
            IpcaFimRow(ano=a, ipca_fim=vals[a], data_focus=data_focus_map.get(a))
            for a in anos
        ]

    if mode == "glide":
        pts = sorted([(a, float(vals[a])) for a in known_years])  # type: ignore[arg-type]
        # Interpola entre conhecidos
        for (a0, v0), (a1, v1) in zip(pts, pts[1:]):
            if a1 <= a0 + 1:
                continue
            step = (v1 - v0) / (a1 - a0)
            for k in range(a0 + 1, a1):
                if vals[k] is None:
                    vals[k] = float(v0 + step * (k - a0))

        # Cauda: converge até long_term_target
        tail_years = [a for a in anos if a > last_known]
        if tail_years and vals[last_known] is not None:
            v0 = float(vals[last_known])
            a0 = last_known
            aN = max(tail_years)
            vN = float(long_term_target)
            if aN != a0:
                step = (vN - v0) / (aN - a0)
                for a in tail_years:
                    if vals[a] is None:
                        vals[a] = float(v0 + step * (a - a0))

        # Cabeça: repete o primeiro conhecido
        head_years = [a for a in anos if a < first_known]
        if head_years and vals[first_known] is not None:
            v_first = float(vals[first_known])
            for a in head_years:
                if vals[a] is None:
                    vals[a] = v_first

        return [
            IpcaFimRow(ano=a, ipca_fim=vals[a], data_focus=data_focus_map.get(a))
            for a in anos
        ]

    raise ValueError(f"fill mode inválido: {mode}")


def write_csv(out_path: Path, rows: List[IpcaFimRow]) -> None:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with out_path.open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["ano", "ipca_fim", "data_focus"])
        for r in rows:
            w.writerow(
                [
                    r.ano,
                    "" if r.ipca_fim is None else r.ipca_fim,
                    "" if r.data_focus is None else r.data_focus,
                ]
            )


def main() -> None:
    now = dt.datetime.now()
    default_start = now.year - 4
    default_end = now.year + 12

    parser = argparse.ArgumentParser()
    parser.add_argument("--start", type=int, default=default_start)
    parser.add_argument("--end", type=int, default=default_end)
    parser.add_argument("--fill", choices=["blank", "ffill", "glide"], default="glide")
    parser.add_argument("--target", type=float, default=3.0)
    parser.add_argument("--focus-url", type=str, help="URL do PDF do Boletim Focus (opcional).")
    parser.add_argument("--base-calculo", type=int, choices=[0, 1], default=0)
    parser.add_argument("--timeout", type=int, default=30)
    parser.add_argument("--retries", type=int, default=2)
    parser.add_argument("--debug", action="store_true")
    parser.add_argument(
        "--out",
        type=str,
        default=str(Path(__file__).parent / "ipca_fim_por_ano.csv"),
    )
    args = parser.parse_args()

    start_year = int(args.start)
    end_year = int(args.end)
    anos = list(range(start_year, end_year + 1))

    headers = {
        "Accept": "application/json",
        "User-Agent": "ipca-updater/1.0 (+python requests)",
    }
    # If user provided a Focus PDF URL (or env FOCUS_URL), try parsing the PDF directly
    focus_url = os.getenv("FOCUS_URL") or None
    if hasattr(args, "focus_url") and args.focus_url:
        focus_url = args.focus_url

    # ── STEP 1: Always query Olinda API first (most reliable source) ──
    rows: List[IpcaFimRow] = []
    print("Consultando API Olinda (ExpectativasMercadoAnuais) para todos os anos...")
    with requests.Session() as s:
        s.headers.update(headers)
        for a in anos:
            row = fetch_ipca_fim_focus_by_year(
                a,
                s,
                base_calculo=args.base_calculo,
                timeout=args.timeout,
                retries=args.retries,
                debug=args.debug,
            )
            rows.append(row)
            if row.ipca_fim is not None:
                print(f"  API Olinda {a}: {row.ipca_fim}%  (Data={row.data_focus})")

    # ── STEP 2: Supplement with Focus PDF if URL provided ──
    # Only fills years where API returned None
    if focus_url:
        api_map = {r.ano: r.ipca_fim for r in rows}
        missing_years = [a for a in anos if api_map.get(a) is None]
        if missing_years:
            print(f"\nBaixando PDF do Focus para {len(missing_years)} ano(s) sem dados na API...")
            try:
                resp = requests.get(focus_url, headers=headers, timeout=args.timeout)
                resp.raise_for_status()
                pdf_bytes = resp.content
                text = ""
                try:
                    import pdfplumber
                    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
                        for page in pdf.pages:
                            try:
                                text += (page.extract_text() or "") + "\n"
                            except Exception:
                                continue
                except Exception:
                    try:
                        from PyPDF2 import PdfReader
                        reader = PdfReader(io.BytesIO(pdf_bytes))
                        for p in reader.pages:
                            try:
                                text += (p.extract_text() or "") + "\n"
                            except Exception:
                                continue
                    except Exception:
                        text = pdf_bytes.decode("latin1", errors="ignore")

                text = re.sub(r"\s+", " ", text)
                today_str = dt.datetime.now().strftime("%Y-%m-%d")

                for i, r in enumerate(rows):
                    if r.ipca_fim is not None:
                        continue
                    ys = str(r.ano)
                    # Try to find "YYYY ... Hoje ... N.NN" pattern
                    m = re.search(rf"{ys}.*?Hoje.*?(\d{{1,2}}[,\.]\d{{1,2}})", text, flags=re.IGNORECASE)
                    if m:
                        try:
                            val = float(m.group(1).replace(",", "."))
                            if 0.0 < val < 30.0:
                                rows[i] = IpcaFimRow(ano=r.ano, ipca_fim=val, data_focus=today_str)
                                print(f"  PDF Focus {r.ano}: {val}%")
                        except Exception:
                            pass
            except Exception as e:
                print(f"Aviso: falha ao baixar/parsear PDF: {e}")
        else:
            print("API Olinda retornou dados para todos os anos. PDF nao necessario.")

    rows = fill_missing(rows, mode=args.fill, long_term_target=float(args.target))
    out_path = Path(args.out)
    write_csv(out_path, rows)

    print(f"[OK] Gerado: {out_path.as_posix()} ({len(rows)} linhas)")
    # print opcional para conferir rápido no terminal
    for r in rows[: min(5, len(rows))]:
        print(f"  {r.ano}: {r.ipca_fim}  (Data={r.data_focus})")


if __name__ == "__main__":
    main()

