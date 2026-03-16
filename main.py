#!/usr/bin/env python3
"""
main.py

Interface simples para o usuario:
 - Usa a API Olinda como fonte primaria do Focus
 - Usa o PDF apenas como fallback opcional (via FOCUS_URL)
 - Gera projecoes Focus mensais (interpoladas) para cada ano futuro
   * Reutiliza planilhas existentes se o target nao mudou (evita recriar arquivos)
 - Executa processar_base_ipca.py (PEC dos Precatorios: IPCA-E antes de ago, IPCA depois)
 - Valida automaticamente a saida final contra a aba validacao_ipca

Uso:
  python tools/ipca_updater/main.py
"""
from __future__ import annotations
import csv
import subprocess
import sys
import os
from datetime import datetime

THIS_DIR = os.path.dirname(os.path.abspath(__file__))
OUT_DIR = os.path.join(THIS_DIR, "output")
PY = sys.executable
EXPECTED_PROJECTION_METHOD = "annual_linear_v2"


def run_script(script_name: str, args=None):
    path = os.path.join(THIS_DIR, script_name)
    cmd = [PY, path]
    if args:
        cmd += args
    print(f"\n{'='*60}")
    print("Executando:", " ".join(cmd))
    print('='*60)
    try:
        subprocess.run(cmd, check=True)
    except subprocess.CalledProcessError as e:
        print(f"ERRO ao executar {script_name}: {e}")
        return False
    return True


def read_targets_csv(csv_path: str) -> dict:
    """Le ipca_fim_por_ano.csv e retorna {ano: target_percent}."""
    targets = {}
    try:
        with open(csv_path, "r", encoding="utf-8") as f:
            reader = csv.DictReader(f)
            for row in reader:
                try:
                    ano = int(float(row.get("ano", 0)))
                    ipca_fim = row.get("ipca_fim", "").strip()
                    if ipca_fim:
                        targets[ano] = float(ipca_fim)
                except Exception:
                    continue
    except Exception as e:
        print(f"Aviso: nao foi possivel ler {csv_path}: {e}")
    return targets


def read_targets_csv_details(csv_path: str) -> dict:
    """Le ipca_fim_por_ano.csv e retorna {ano: {'target': float, 'data_focus': str|None}}."""
    targets = {}
    try:
        with open(csv_path, "r", encoding="utf-8") as f:
            reader = csv.DictReader(f)
            for row in reader:
                try:
                    ano = int(float(row.get("ano", 0)))
                    ipca_fim = row.get("ipca_fim", "").strip()
                    if not ipca_fim:
                        continue
                    targets[ano] = {
                        "target": float(ipca_fim),
                        "data_focus": (row.get("data_focus", "") or "").strip() or None,
                    }
                except Exception:
                    continue
    except Exception as e:
        print(f"Aviso: nao foi possivel ler {csv_path}: {e}")
    return targets


def projection_path(year: int) -> str:
    """Caminho estavel para a projecao de um ano (sem timestamp)."""
    return os.path.join(OUT_DIR, f"IPCAE_projection_focus_{year}.xlsx")


def existing_projection_target(year: int) -> float | None:
    """Le o target armazenado em uma projecao existente. Retorna None se nao existe."""
    path = projection_path(year)
    if not os.path.exists(path):
        return None
    try:
        import pandas as pd
        meta = pd.read_excel(path, sheet_name="meta", engine="openpyxl")
        if "projection_method" not in meta.columns:
            return None
        projection_method = str(meta["projection_method"].iloc[0]).strip()
        if projection_method != EXPECTED_PROJECTION_METHOD:
            return None
        if "base_year" in meta.columns and int(meta["base_year"].iloc[0]) != int(year):
            return None
        if "extended_to_year" in meta.columns and int(meta["extended_to_year"].iloc[0]) != int(year):
            return None
        if "base_year_target_pct" in meta.columns:
            return round(float(meta["base_year_target_pct"].iloc[0]), 4)
        # fallback: ler do sheet projection
        proj = pd.read_excel(path, sheet_name="projection", engine="openpyxl")
        if "Year_target_percent" in proj.columns:
            return round(float(proj["Year_target_percent"].iloc[0]), 4)
    except Exception:
        pass
    return None


def latest_generated_loa_path() -> str | None:
    try:
        import glob
        loa_files = sorted(
            glob.glob(os.path.join(OUT_DIR, "LOA_detailed_*.xlsx")),
            key=os.path.getmtime,
            reverse=True,
        )
        loa_files = [f for f in loa_files if "_focus_applied_" not in os.path.basename(f)]
        return loa_files[0] if loa_files else None
    except Exception:
        return None


def validate_generated_output(workbook_path: str) -> bool:
    """Valida a aba validacao_ipca e retorna True quando a curva operacional esta consistente."""
    try:
        import pandas as pd

        df = pd.read_excel(workbook_path, sheet_name="validacao_ipca", engine="openpyxl")
        if df is None or df.empty or "Status" not in df.columns:
            print("AVISO: aba validacao_ipca ausente ou vazia; validacao automatica nao executada.")
            return False

        total_rows = len(df)
        operational_bad = df[df["Status"] != "OK"]
        official_bad = pd.DataFrame()
        official_df = pd.DataFrame()
        if "Status Focus Oficial" in df.columns:
            status_official = df["Status Focus Oficial"].fillna("").astype(str).str.strip()
            official_df = df[status_official != ""].copy()
            official_bad = official_df[official_df["Status Focus Oficial"] != "OK"]

        print("\n[Validacao] Resumo da aba validacao_ipca")
        print(f"  Linhas totais: {total_rows}")
        print(f"  Curva operacional: {total_rows} linha(s), {len(operational_bad)} divergencia(s)")
        if not official_df.empty:
            print(f"  Referencia Focus mensal oficial: {len(official_df)} linha(s), {len(official_bad)} diferenca(s) informativa(s)")

        if not operational_bad.empty:
            preview_cols = [c for c in ["Ano", "Mês", "Fonte Esperada", "IPCA Mensal Projetado", "IPCA Mensal Esperado", "Diferença"] if c in operational_bad.columns]
            print("\n  Divergencias operacionais detectadas:")
            print(operational_bad[preview_cols].head(10).to_string(index=False))
            return False

        if not official_bad.empty:
            preview_cols = [c for c in ["Ano", "Mês", "IPCA Mensal Projetado", "IPCA Mensal Focus Oficial", "Diferença Focus Oficial"] if c in official_bad.columns]
            print("\n  Diferencas frente ao Focus mensal oficial:")
            print(official_bad[preview_cols].head(10).to_string(index=False))

        print("  Validacao operacional: OK")
        return True
    except Exception as e:
        print(f"AVISO: falha na validacao automatica: {e}")
        return False


def main():
    print("=" * 60)
    print("  IPCA Updater - Pipeline Completo")
    print("  PEC dos Precatorios: IPCA-E (jan-jul do ano LOA) / IPCA (ago-dez)")
    print("=" * 60)
    # Pergunta se deseja limpar a pasta output/ antes de gerar (mover limpeza antes de gerar DI)
    try:
        clean_ans = input("\nDeseja limpar a pasta output/ antes de rodar? [n/S]: ").strip().lower() or "n"
    except Exception:
        clean_ans = "n"
    if clean_ans.startswith("s"):
        print("Limpando pasta output/ ...")
        import glob
        for f in glob.glob(os.path.join(OUT_DIR, "*")):
            try:
                os.remove(f)
            except Exception:
                try:
                    import shutil
                    shutil.rmtree(f)
                except Exception:
                    pass
        print("Pasta output/ limpa.")

    # Pergunta se deseja exportar a base bruta DI/CDI (opcional)
    try:
        ans = input("\\nDeseja exportar a base bruta DI/CDI agora? [S/n]: ").strip().lower() or "s"
    except Exception:
        ans = "s"
    if ans.startswith("s"):
        print("\\n[Opcional] Exportando base bruta DI/CDI (di_curve.py)...")
        run_script("di_curve.py")
    else:
        print("\\n[Opcional] Pulando exportacao da base bruta DI/CDI.")
    # --- 1. Fonte do Focus ---
    focus_url = os.getenv("FOCUS_URL", "").strip()
    print("\nFonte primaria do Focus: API Olinda (BCB).")
    print("Curva operacional padrao: distribuicao mensal suave por interpolacao anual.")
    if focus_url:
        print(f"PDF configurado via FOCUS_URL e sera usado apenas como fallback: {focus_url}")
    else:
        print("PDF de fallback nao configurado. O pipeline seguira apenas com Olinda.")

    # Optionally clean output folder before running
    # Nota: a limpeza da pasta output/ já foi perguntada/realizada no inicio do main.

    # --- 2. Gerar ipca_fim_por_ano.csv ---
    csv_path = os.path.join(THIS_DIR, "ipca_fim_por_ano.csv")
    gerar_args = ["--out", csv_path]
    if focus_url:
        gerar_args += ["--focus-url", focus_url]

    print("\n[Etapa 1/3] Extraindo targets anuais de IPCA via API Olinda...")
    if not run_script("gerar_ipca_fim_por_ano.py", args=gerar_args):
        print("FALHA na extracao. Abortando.")
        sys.exit(1)

    # Mostrar targets extraidos
    target_details = read_targets_csv_details(csv_path)
    targets = {ano: info["target"] for ano, info in target_details.items()}
    if targets:
        latest_focus_date = max((info["data_focus"] for info in target_details.values() if info.get("data_focus")), default=None)
        print("\nTargets extraidos do Focus:")
        if latest_focus_date:
            print(f"  Data Focus mais recente: {latest_focus_date}")
        for ano in sorted(targets.keys()):
            info = target_details[ano]
            suffix = f"  (Data={info['data_focus']})" if info.get("data_focus") else ""
            print(f"  {ano}: {targets[ano]}%{suffix}")
    else:
        print("AVISO: Nenhum target extraido. Verifique a API Olinda/PDF.")

    # --- 3. Gerar projecoes mensais (somente se target mudou) ---
    current_year = datetime.now().year
    future_targets = {y: t for y, t in targets.items() if y >= current_year}

    if future_targets:
        print(f"\n[Etapa 2/3] Verificando projecoes Focus mensais para {len(future_targets)} ano(s)...")
        generated = 0
        skipped = 0
        for year in sorted(future_targets.keys()):
            target = future_targets[year]
            out_path = projection_path(year)
            existing_target = existing_projection_target(year)

            if existing_target is not None and round(existing_target, 4) == round(target, 4):
                print(f"  {year}: target {target}% inalterado -> reutilizando {os.path.basename(out_path)}")
                skipped += 1
                continue

            reason = "novo" if existing_target is None else f"target mudou ({existing_target}% -> {target}%)"
            print(f"  {year}: target {target}% ({reason}) -> gerando projecao...")
            run_script("gerar_projecao_extensa.py", args=[
                "--year", str(year),
                "--extend-to-year", str(year),
                "--target", str(target),
                "--out", out_path,
            ])
            generated += 1

        print(f"\n  Resumo: {generated} gerada(s), {skipped} reutilizada(s)")
    else:
        print("\n[Etapa 2/3] Nenhum ano futuro para projetar. Pulando.")

    # --- 4. Rodar processar_base_ipca.py ---
    print(f"\n[Etapa 3/3] Processando base IPCA (series BCB + projecoes Focus)...")
    print("  Fonte: LOA_starts.xlsx")
    print("  As projecoes futuras usam curva mensal suave, fechando nos targets anuais do Focus.")

    if not run_script("processar_base_ipca.py"):
        print("FALHA ao processar base IPCA.")
        sys.exit(1)

    loa_path = latest_generated_loa_path()
    if loa_path:
        print(f"\n[Validacao] Conferindo arquivo gerado: {os.path.basename(loa_path)}")
        if not validate_generated_output(loa_path):
            print("FALHA na validacao automatica.")
            sys.exit(1)
    else:
        print("AVISO: nao foi possivel localizar o LOA_detailed gerado para validar.")

    # --- Resumo ---
    print("\n" + "=" * 60)
    print("  CONCLUIDO!")
    print("  Verifique a pasta output/ para o arquivo gerado:")
    try:
        latest = latest_generated_loa_path()
        if latest:
            print(f"  > {os.path.basename(latest)}")
    except Exception:
        pass
    print("=" * 60)


if __name__ == "__main__":
    main()
