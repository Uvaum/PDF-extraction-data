# ConferenciaPDF — Extrator de DANFE

Script em Python para **extração em lote** de dados de DANFEs (Documento Auxiliar da Nota Fiscal Eletrônica) a partir de arquivos PDF e exportação para planilha Excel (.xlsx), com **uma aba por Destinatário/Remetente**.

Ideal para conferência de notas fiscais, consolidação de dados fiscais e análise por cliente/fornecedor.

---

## Funcionalidades

- **Processamento em lote** — Processa todos os PDFs de uma pasta de uma vez
- **Uma aba por destinatário** — Dados agrupados por Destinatário/Remetente no Excel
- **Resiliência** — Se um PDF falhar, o script registra o erro e segue para o próximo
- **Formatação automática** — Excel gerado com cabeçalhos estilizados, formatos de data, moeda e percentual (padrão BR)
- **PIS e COFINS** — Cálculo automático (1,65% e 7,60%) sobre o valor total da nota
- **Nomes de abas válidos** — Sanitização de caracteres proibidos no Excel e limite de 31 caracteres

---

## Dados extraídos

| Campo | Descrição |
|-------|-----------|
| DATA | Data de emissão da NF |
| Nº NF | Número da nota fiscal |
| EMITENTE | Razão social do emitente |
| UF (Emitente / Destinatário) | Estado do emitente e do destinatário |
| CHAVE DE ACESSO | Chave de 44 dígitos da NF-e |
| CFOP | Código Fiscal da Operação |
| DESTINATÁRIO / REMETENTE | Razão social do destinatário |
| CNPJ | CNPJ/CPF do destinatário |
| IE | Inscrição Estadual |
| ALÍQ_ICMS, BC_ICMS, VL_ICMS | Alíquota, base e valor do ICMS |
| Produto, NCM, QTD, VL UNITÁRIO | Dados dos itens |
| PIS, COFINS | Valores calculados |
| INFOS COMPLEMENTARES | Informações adicionais da nota |

---

## Requisitos

- **Python** 3.10+
- Dependências listadas em `requirements.txt`:
  - `pdfplumber` — extração de texto e tabelas do PDF
  - `pandas` — manipulação de dados
  - `openpyxl` — geração e formatação do Excel
  - `tqdm` — barra de progresso no terminal

---

## Instalação

```bash
# Clone ou acesse a pasta do projeto
cd ConferenciaPDF

# Crie um ambiente virtual (recomendado)
python -m venv .venv
source .venv/bin/activate   # Linux/macOS
# .venv\Scripts\activate     # Windows

# Instale as dependências
pip install -r requirements.txt
```

---

## Uso

### Processamento em lote (recomendado)

Processa **todos** os arquivos `.pdf` (ou `.PDF`) de uma pasta e gera um único Excel com múltiplas abas:

```bash
python extrator_danfe.py --pasta-pdfs /caminho/para/pdfs --output resultado.xlsx
```

**Argumentos:**

| Argumento | Obrigatório | Descrição |
|------------|-------------|-----------|
| `--pasta-pdfs` | Sim | Pasta onde estão os arquivos PDF (origem) |
| `--output` | Não | Caminho do arquivo Excel de saída (padrão: `consolidado_danfe.xlsx`) |
| `--debug` | Não | Ativa logs detalhados (nível DEBUG) |

### Exemplos

```bash
# Caminhos absolutos
python extrator_danfe.py --pasta-pdfs /home/usuario/Downloads/NFs --output /home/usuario/planilhas/consolidado.xlsx

# Caminhos relativos
python extrator_danfe.py --pasta-pdfs ./meus_pdfs --output ./saida/consolidado.xlsx

# Usar nome padrão de saída (consolidado_danfe.xlsx na pasta atual)
python extrator_danfe.py --pasta-pdfs ./pdfs

# Com logs em modo debug
python extrator_danfe.py --pasta-pdfs ./pdfs --output resultado.xlsx --debug
```

### Observações

- A pasta informada em `--pasta-pdfs` é varrida apenas no primeiro nível (não entra em subpastas).
- O caminho em `--output` define **pasta + nome do arquivo**. Pastas intermediárias são criadas automaticamente quando possível.

---

## Estrutura do projeto

```
ConferenciaPDF/
├── extrator_danfe.py   # Script principal
├── requirements.txt    # Dependências Python
└── README.md           # Este arquivo
```

---

## Comportamento das abas no Excel

- Os dados são **agrupados** pela coluna **DESTINATÁRIO / REMETENTE**.
- Cada grupo vira **uma aba** no arquivo .xlsx.
- Nomes de abas são **sanitizados**: removidos caracteres `\ / ? * [ ] :`, truncados a 31 caracteres e sufixos `(2)`, `(3)` etc. em caso de duplicatas.

---

## Solução de problemas

- **Nenhum PDF encontrado** — Confirme que a pasta em `--pasta-pdfs` existe e contém arquivos `.pdf` ou `.PDF`.
- **Nenhum item extraído** — O script tenta primeiro extrair a tabela de produtos; se falhar, usa fallback por regex no texto. DANFEs com layout muito diferente podem ter itens incompletos.
- **Erro ao abrir PDF** — Verifique se o arquivo não está corrompido ou protegido por senha. O script segue para o próximo PDF e registra o erro no console.

---

## Licença e autor

Extrator DANFE v2.0 — Uso interno / conferência de notas fiscais.
