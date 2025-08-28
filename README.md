⚖️ Reconciliação de Operadoras (Excel ↔ Excel/CSV)

Compare planilhas da Operadora com seu PARA (ex.: SigSaúde), normalize tudo por YAML, gere um CANÔNICO por competência e receba um Excel final pronto com divergências destacadas — sem OCR, sem serviços externos, só puro Python.

✨ Destaques

Config-driven (YAML): mapeie colunas por regex/sinônimos, selecione abas por regex, defina separadores pt-BR, agregação, tolerâncias.

Normalização inteligente: competência → YYYY-MM (aceita ago/24, 08/2024, 2024-08, dd/mm/yyyy), números pt-BR com milhar/vírgula.

Crosswalk de Estipulantes (DE→PARA): usa crosswalk_estips.csv para formar a chave estipulante_canon + competencia (+ subfatura se houver).

CANÔNICO oficial (fonte Operadora): persistência em state/canonico.csv + retroativa mês a mês.

Excel final com 5 abas: Detalhe_Operadora, Detalhe_Para, Canonico, Resumo_Excel, Resumo_Retro — com formatação condicional.

Mensagem padronizada de divergência:
Verificar diferença no YYYY-MM com a operadora

Robusto e prático: idempotente, logs claros, escrita atômica, filtros por estipulante, modo sum/first.

🗂️ Estrutura
.
├─ reconcile_pro.py
├─ operators/
│  └─ example.yaml
├─ crosswalk_estips.csv
├─ requirements.txt
├─ .env.sample
└─ README.md


O script cria output/ (Excel final) e state/ (canônico).

🚀 Comece em 1 minuto

Windows (PowerShell)

py -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt

# seus arquivos de entrada (exemplos)
# .\dados\operadora.xlsx   (sempre .xlsx)
# .\dados\para.csv         (csv ou xlsx)

python .\reconcile_pro.py `
  --operadora ".\dados\operadora.xlsx" `
  --para ".\dados\para.csv" `
  --config ".\operators\example.yaml" `
  --crosswalk ".\crosswalk_estips.csv" `
  --canon-path ".\state\canonico.csv" `
  --output ".\output\resultado_2025-08.xlsx" `
  --tolerance 0.01 `
  --default-estip 101 `
  --log-level INFO


macOS/Linux

python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt

python3 reconcile_pro.py \
  --operadora ./dados/operadora.xlsx \
  --para ./dados/para.csv \
  --config operators/example.yaml \
  --crosswalk crosswalk_estips.csv \
  --canon-path state/canonico.csv \
  --output output/resultado_2025-08.xlsx \
  --tolerance 0.01 \
  --default-estip 101 \
  --log-level INFO


Dicas rápidas:
• --default-estip 101 injeta um estipulante padrão quando a planilha não tem essa coluna.
• Use aspas em caminhos com espaço.
• Feche o Excel antes de gerar o resultado_*.xlsx.

⚙️ YAML (exemplo comentado)

operators/example.yaml

---
# Quais abas ler (regex); para testar, leia todas:
sheets: ["(?i).*"]
sheets_regex: true

# Cabeçalho: procurado nas primeiras N linhas
header_must_contain: ["compet", "receit|premi", "despesa\\s*oper|sinistr"]
header_search_rows: 30
header_row_fallback: 0

# Se true, o nome da aba vira coluna subfatura (chave inclui subfatura)
sheet_as_subfatura: false

# Separadores pt-BR
decimal_sep: ","
thousand_sep: "."
decimal_sep_para: ","
thousand_sep_para: "."

# Mapeamento por regex (sem acentos)
column_map_regex:
  competencia:   ["compet", "datacompet", "comp"]
  beneficiarios: ["benefici", "vidas"]
  receita:       ["\\breceita\\b", "premi"]
  despesa_oper:  ["despesa\\s*oper", "\\bsinistr"]
  perc_sinistr:  ["^%\\s*sinistr", "sinistralidade\\s*%", "%sinistr"]
  estipulante:   ["\\bestip", "estipulante", "cod\\.?\\s*estip", "contrat", "grupo", "empresa", "cliente"]

# Canônico a partir da Operadora: pegue a primeira ou some o mês
agregacao_operadora: first    # ou "sum"

# Tolerâncias
tolerance:
  default: 0.01
  por_campo:
    vidas: 0.0
    premio: 0.1
    sinistro: 0.05
  por_estipulante:
    "101":
      premio: 0.2

# Se faltar 'estipulante' na planilha
default_estipulante: "101"

🧪 Receitas úteis

1) Teste “arquivos iguais” (espera 0 divergências)
Use o mesmo arquivo nos dois lados e agregue por sum:

agregacao_operadora: sum


Rode com --tolerance 0.00 (ou 0.01 para ruídos).

2) Consolidar subfaturas por aba

sheet_as_subfatura: true


A chave passa a incluir subfatura.

3) Filtrar só alguns estipulantes

--only-estips 101,103


4) Crosswalk “estrito”

--strict-crosswalk


Registros sem mapeamento são ignorados.

5) PARA “sugerido” a partir do canônico (bootstrap)
Depois da primeira execução, gere um CSV de PARA com os mesmos meses:

python - << 'PY'
import pandas as pd, os
os.makedirs('dados', exist_ok=True)
df = pd.read_csv('state/canonico.csv', dtype=object)
cols = ['competencia','beneficiarios','receita','despesa_oper']
keep = [c for c in cols if c in df.columns]
if 'subfatura' in df.columns:
    out = df[['estipulante_canon','subfatura']+keep].rename(columns={'estipulante_canon':'estipulante'})
else:
    out = df[['estipulante_canon']+keep].rename(columns={'estipulante_canon':'estipulante'})
out.to_csv('dados/para_sugerido.csv', index=False, encoding='utf-8')
print('Criado dados/para_sugerido.csv')
PY

✅ Checklist de Aceite

Gera output/resultado_YYYY-MM.xlsx com 5 abas exigidas.

Mensagem exata de divergência por competência:
Verificar diferença no YYYY-MM com a operadora

Persiste e usa state/canonico.csv na retroativa.

Lê múltiplas abas por regex, detecta cabeçalho, mapeia colunas por sinônimos.

Funciona com vários estipulantes via crosswalk/filtros.

Aplica tolerância corretamente (global e por campo/estipulante).

🧯 Troubleshooting

FileNotFoundError → confirme caminhos (Test-Path no PowerShell).

.xls não abre → salve como .xlsx (openpyxl).

Cabeçalho não encontrado → ajuste header_must_contain, header_search_rows, header_row_fallback.

Coluna não mapeada → inclua o sinônimo no column_map_regex.

Diferenças com arquivos “iguais” → use agregacao_operadora: sum.

Excel em uso → feche o arquivo antes de salvar a saída.

Nada de ‘estipulante’ → --default-estip 101 ou default_estipulante no YAML.

🧹 .gitignore sugerido
.venv/
__pycache__/
*.xlsx
*.tmp
output/
state/
.env

📄 Licença

Uso interno/experimental. Adapte conforme a sua organização.
