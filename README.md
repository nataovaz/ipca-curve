# IPCA Curve — Correção Monetária de Precatórios

Scripts Python para calcular correção monetária (IPCA/IPCA-E) de precatórios, mês a mês por LOA, respeitando a regra da PEC dos Precatórios.

## Scripts

| Arquivo | O que faz |
|---------|-----------|
| `main.py` | Orquestrador — roda o pipeline completo |
| `gerar_ipca_fim_por_ano.py` | Busca metas anuais de IPCA via Focus (BCB Olinda) |
| `gerar_projecao_extensa.py` | Gera projeção mensal por interpolação linear |
| `processar_base_ipca.py` | Aplica regra PEC + projeções Focus → gera planilha LOA |
| `LOA_starts.xlsx` | Input: definição das LOAs (ano + data início) |

## Como rodar

```bash
pip install pandas openpyxl requests pdfplumber

python main.py
```

## APIs utilizadas

### IPCA realizado — IBGE SIDRA (tabela 1419)
```
https://apisidra.ibge.gov.br/values/t/1419/n1/all/v/all/p/all
```

### IPCA realizado — BCB SGS série 433 (fallback)
```
https://api.bcb.gov.br/dados/serie/bcdata.sgs.433/dados
```

### IPCA-E realizado — BCB SGS série 10764
```
https://api.bcb.gov.br/dados/serie/bcdata.sgs.10764/dados
```

### IPCA projetado — BCB Olinda / Focus (ExpectativasMercadoAnuais)
```
https://olinda.bcb.gov.br/olinda/servico/Expectativas/versao/v1/odata/ExpectativasMercadoAnuais
```

### SELIC realizada — BCB SGS série 4189
```
https://api.bcb.gov.br/dados/serie/bcdata.sgs.4189/dados
```

Todas as APIs são públicas e sem autenticação.

## Regra PEC dos Precatórios

- **Janeiro–Julho**: usa IPCA-E
- **Agosto–Dezembro**: usa IPCA oficial

## Dependências

```
Python 3.8+
pandas openpyxl requests pdfplumber
```
