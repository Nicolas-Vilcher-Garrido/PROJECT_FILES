# Reconciliação de dados de operadoras de saúde (Excel ↔ Excel)

Este projeto contém um script completo em Python para reconciliar dados financeiros e de
beneficiários entre arquivos exportados de operadoras de planos de saúde e planilhas
provenientes de outros sistemas (por exemplo, SigSaúde). A solução foi desenhada para
funcionar inteiramente sobre arquivos `Excel` e `CSV`, sem qualquer dependência de OCR ou
PDF; você converte o PDF para Excel previamente e deixa o script fazer o restante.

## Estrutura do projeto

```
.
├── reconcile_pro.py        # Script principal de reconciliação
├── operators/
│   └── example.yaml        # Perfil de configuração para a operadora (personalizável)
├── crosswalk_estips.csv    # Mapeamento DE→PARA de estipulantes
├── requirements.txt        # Dependências Python necessárias
├── .env.sample             # Arquivo de exemplo para variáveis de ambiente futuras
└── README.md               # Este arquivo
```

## Instalação

1. **Pré‑requisitos:**
   - Python 3.9+ instalado.
   - Ter `virtualenv` ou `venv` disponível é recomendável.

2. **Crie e ative um ambiente virtual (opcional, mas recomendável):**

   ```bash
   python3 -m venv venv
   source venv/bin/activate  # Linux/Mac
   # ou, no Windows:
   # venv\Scripts\activate
   ```

3. **Instale as dependências:**

   ```bash
   pip install -r requirements.txt
   ```

4. **Configure variáveis de ambiente (opcional):**

   Copie `.env.sample` para `.env` e ajuste conforme necessário. Atualmente o script
   não utiliza variáveis de ambiente, mas este arquivo serve para futuras integrações
   (notificações, webhooks, etc.).

## Preparando os dados

1. **Planilha da Operadora:**
   - Converta o PDF da operadora para Excel antes de executar o script (por exemplo,
     utilizando o Acrobat ou outro conversor). O script suporta múltiplas abas e
     múltiplos estipulantes.
   - Ajuste o arquivo `operators/example.yaml` ou crie um YAML específico para sua
     operadora. Este YAML define quais abas devem ser lidas, como detectar o
     cabeçalho, como mapear colunas para nomes canônicos e como interpretar
     separadores numéricos.

2. **Planilha/CSV do PARA:**
   - Pode ser um arquivo Excel ou CSV exportado de outro sistema. Pelo script, as
     colunas **competência**, **vidas**, **prêmio** e **sinistro** são detectadas
     automaticamente por nomes (ou sinônimos) e normalizadas.

3. **Crosswalk de estipulantes:**
   - O arquivo `crosswalk_estips.csv` define o relacionamento entre os códigos de
     estipulantes da operadora (`operadora_estipulante`), do PARA
     (`para_estipulante`) e um código canônico comum (`canon_estipulante`).
   - Ajuste ou expanda este CSV conforme sua realidade. É possível fornecer outro
     arquivo via parâmetro `--crosswalk`.

## Uso básico

```bash
python reconcile_pro.py \
  --operadora dados_operadora.xlsx \
  --para dados_para.xlsx \
  --config operators/example.yaml \
  --crosswalk crosswalk_estips.csv \
  --output output/resultado_2025-08.xlsx
```

Opcionalmente você pode filtrar por estipulantes específicos:

```bash
python reconcile_pro.py \
  --operadora dados_operadora.xlsx \
  --para dados_para.xlsx \
  --config operators/example.yaml \
  --crosswalk crosswalk_estips.csv \
  --only-estips 101,103 \
  --output output/resultado_2025-08.xlsx
```

### Parâmetros mais comuns

| Parâmetro              | Descrição |
|------------------------|-----------|
| `--operadora`          | Caminho para o arquivo Excel da operadora (convertido do PDF) |
| `--para`               | Caminho para o arquivo Excel ou CSV com dados do PARA |
| `--config`             | Caminho para o YAML de configuração da operadora |
| `--crosswalk`          | Caminho para o arquivo CSV de mapeamento de estipulantes |
| `--only-estips`        | (Opcional) Lista de códigos canônicos de estipulantes a filtrar (separados por vírgula) |
| `--strict-crosswalk`   | (Opcional) Ignora registros cujo estipulante não esteja no crosswalk |
| `--canon-path`         | Caminho para o arquivo CSV em que o canônico será persistido (padrão `state/canonico.csv`) |
| `--output`             | Caminho para o arquivo Excel de saída (obrigatório) |
| `--tolerance`          | (Opcional) Sobrescreve a tolerância global do YAML |
| `--log-level`          | (Opcional) Nível de log: DEBUG, INFO (padrão), WARNING, ERROR |

### Entendendo a configuração YAML

O arquivo YAML de configuração da operadora controla como as planilhas de entrada são
lidas. Os principais campos são:

#### `sheets` e `sheets_regex`

Define quais abas do Excel devem ser processadas. Quando `sheets_regex: true`, cada
elemento da lista `sheets` é interpretado como uma expressão regular. Isso permite
selecionar abas por padrão (ex.: `"(?i)analise|component"` captura abas chamadas
"Análise", "Componente", etc.).

#### `header_must_contain` e `header_search_rows`

O script procura a linha de cabeçalho varrendo as primeiras `header_search_rows`
linhas em busca de uma linha que contenha todas as expressões listadas em
`header_must_contain` (uma palavra de cada). Se nada for encontrado, usa a
`header_row_fallback` (linha zero por padrão).

#### `column_map_regex`

Especifica sinônimos/regex para detectar colunas e atribuir um nome canônico a elas.
Por exemplo, a chave `competencia` inclui padrões como `"compet"`, `"datacompet"`
e `"comp"`. A primeira coluna cujo nome case com um desses padrões é renomeada
para `competencia`. Se o YAML não especificar uma entrada para `estipulante`, o
script acrescenta alguns padrões padrão ("estip", "contrato", "cliente").

#### `agregacao_operadora`

Determina como consolidar múltiplas subfaturas (abas) da operadora para uma mesma
competência:

* `first` – pega apenas a primeira ocorrência por competência.
* `sum`   – soma as subfaturas. Útil quando é preciso consolidar todas as subfaturas
  em um único canônico.

#### `decimal_sep` e `thousand_sep`

Define os separadores de decimais e de milhar usados nas planilhas da operadora.
Para números no padrão brasileiro, deixe `decimal_sep: ","` e `thousand_sep: "."`.

#### `decimal_sep_para` e `thousand_sep_para`

Analogamente aos anteriores, definem como interpretar os números das planilhas do
PARA. Se não forem informados, herdam os valores de `decimal_sep` e
`thousand_sep`.

#### `tolerance`

Permite ajustar a tolerância de divergência entre os valores do PARA e do
canônico. Os níveis podem ser:

* `default` – valor de tolerância aplicado a todos os campos (ex.: `0.01` = 1%).
* `por_campo` – permite especificar tolerâncias distintas para cada campo (`vidas`,
  `premio`, `sinistro`).
* `por_estipulante` – especifica tolerâncias particulares para um ou mais
  estipulantes canônicos. Dentro dessa seção você pode, inclusive, definir
  tolerâncias por campo.

**Observação:** ao passar o argumento `--tolerance` na linha de comando, esse valor
sobrepõe o campo `default` do YAML.

## Saídas geradas

Após a execução, o script produz um arquivo Excel com cinco abas:

1. **Detalhe_Operadora** – dados detalhados da operadora, uma linha por subfatura
   lida (ou consolidada) por competência. Contém as colunas canônicas e campos
   adicionais como `src_arquivo` e `src_aba` (para rastreamento).
2. **Detalhe_Para** – dados detalhados do PARA, agrupados por estipulante,
   competência e campos numéricos.
3. **Canonico** – conjunto canônico atual, resultante da consolidação das
   subfaturas da operadora. Este conjunto é também persistido em
   `state/canonico.csv` para uso em execuções futuras.
4. **Resumo_Excel** – comparação entre o canônico e o PARA. Para cada
   estipulante/competência a planilha indica os valores de cada fonte, flags
   booleanas (`ok_vidas`, `ok_premio`, `ok_sinistro`) e, quando houver qualquer
   divergência acima da tolerância, a mensagem **"Verificar diferença no YYYY‑MM
   com a operadora"**.
5. **Resumo_Retro** – comparação retroativa entre o novo canônico e o canônico
   persistido anteriormente. Útil para detectar ajustes realizados pela
   operadora ao longo do tempo.

No Resumo_Excel e Resumo_Retro há uma formatação condicional simples que colore a
célula da coluna `message` sempre que houver uma mensagem (indicando divergências).

## Troubleshooting

**Não encontrou cabeçalho** – Ajuste as expressões de `header_must_contain` ou
aumente `header_search_rows`. Se a estrutura da planilha for muito diferente, você
também pode definir explicitamente a linha de cabeçalho via `header_row_fallback`.

**Colunas não reconhecidas** – Amplie os padrões em `column_map_regex` (por
exemplo, incluir novas variantes de "premio" ou "sinistro"). Lembre‑se que o
script remove acentos e ignora maiúsculas/minúsculas ao comparar.

**Divergências inesperadas** – Verifique se a conversão de PDF para Excel
resultou em números no formato correto. O script tenta interpretar números
seguindo os separadores definidos no YAML; qualquer valor estranho (por exemplo
contendo outros caracteres) pode ser interpretado como zero.

**Persistência do canônico** – O canônico é salvo em `state/canonico.csv`. Caso
você queira resetar o histórico, basta remover esse arquivo antes de rodar o
script novamente.

## Contribuindo

Este projeto foi desenvolvido como um exemplo de reconciliação de dados para
operadoras de saúde, mas pode ser estendido ou adaptado para outros cenários.
Sugestões de melhorias, correções ou outras contribuições são bem‑vindas.#   P R O J E C T _ F I L E S  
 #   P R O J E C T _ F I L E S  
 #   P R O J E C T _ F I L E S  
 