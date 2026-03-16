"""
extrator_danfe.py
=================
Script para extração de dados de DANFE (Nota Fiscal Eletrônica) em PDF
e exportação para planilha Excel (.xlsx) com processamento em lote.

- Processa todos os PDFs de uma pasta (batch).
- Consolida os dados e exporta um Excel com uma aba por Destinatário/Remetente.
- Nomes das abas são sanitizados (caracteres proibidos, máx. 31 caracteres, sem duplicatas).

Uso (lote):
    python extrator_danfe.py --pasta-pdfs /caminho/para/pdfs --output resultado.xlsx

Instruções para definir caminhos:
    --pasta-pdfs  Pasta de origem onde estão os arquivos .pdf (obrigatório).
    --output      Caminho do arquivo Excel de saída (pasta de destino + nome do arquivo).
                  Ex.: --output /home/user/planilhas/consolidado_nf.xlsx

Dependências:
    pip install -r requirements.txt

Autor: Extrator DANFE v2.0
"""

import re
import logging
import argparse
from pathlib import Path
from typing import Optional

from datetime import datetime

import pdfplumber
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from tqdm import tqdm

# Formatos numéricos (igual "para analise (1).xlsx")
FMT_DATA = "dd/mm/yyyy"  # data no padrão BR
FMT_PERCENT = "0%"  # alíquota (ex: 0,12 → 12%)
FMT_MOEDA = '_-"R$"* #,##0.00_-;-"R$"* #,##0.00_-;-"R$"* "-"??_-;_-@_-'  # R$ 1.031,43
FMT_QUANTIDADE = "#,##0.00"  # QTD (ex: 41.600,00)
FMT_VL_UNIT = "#,##0.0000"  # valor unitário (ex: 1,5027)

# ---------------------------------------------------------------------------
# Configuração de logging
# ---------------------------------------------------------------------------
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# Ordem exata das colunas de saída (internamente; na exportação adiciona col. vazia e renomeia UF)
# ---------------------------------------------------------------------------
COLUNAS_SAIDA = [
    "DATA",
    "Nº NF",
    "EMITENTE",
    "UF_EMITENTE",
    "CHAVE DE ACESSO",
    "CFOP",
    "DESTINATÁRIO / REMETENTE",
    "CNPJ",
    "UF_DESTINATARIO",
    "IE",
    "ALÍQ_ICMS",
    "BC_ICMS",
    "VL_ICMS",
    "Produto",
    "NCM",
    "QTD",
    "VL UNITÁRIO",
    "PIS",
    "COFINS",
    "INFOS COMPLEMENTARES",
]

# ---------------------------------------------------------------------------
# Sanitização de nomes de abas (Excel)
# ---------------------------------------------------------------------------

# Caracteres proibidos em nomes de abas no Excel (\, /, ?, *, [, ], :)
_CARACTERES_PROIBIDOS_ABA = re.compile(r'[\\/?*\[\]:]')
_MAX_CARACTERES_NOME_ABA = 31


def sanitize_sheet_name(name: str, seen: Optional[set] = None) -> str:
    """
    Prepara o nome do Destinatário/Remetente para uso como nome de aba no Excel.

    O Excel não permite: \\ / ? * [ ] : e limita a 31 caracteres. Esta função
    remove esses caracteres, trunca ao limite e garante unicidade (evita duplicatas).

    Args:
        name: Nome bruto (ex.: "3021 - INGREDION BRASIL INGREDIENTES LTDA").
        seen: Set de nomes já utilizados; será atualizado com o nome retornado.
              Use o mesmo set em todas as chamadas durante uma exportação.

    Returns:
        Nome seguro para a aba, único e com no máximo 31 caracteres.

    Exemplo:
        >>> seen = set()
        >>> sanitize_sheet_name("Empresa A/S Ltda.", seen)
        'Empresa A S Ltda.'
        >>> sanitize_sheet_name("Empresa A/S Ltda.", seen)
        'Empresa A S Ltda. (2)'
    """
    if seen is None:
        seen = set()
    if not name or not isinstance(name, str):
        base = "Sem nome"
    else:
        base = _CARACTERES_PROIBIDOS_ABA.sub(" ", name)
        base = re.sub(r"\s+", " ", base).strip()
        base = base[: _MAX_CARACTERES_NOME_ABA] if len(base) > _MAX_CARACTERES_NOME_ABA else base
    if not base:
        base = "Sem nome"
    candidate = base
    suffix = 1
    while candidate in seen:
        suffix += 1
        # Reserva espaço para " (N)" no limite de 31 caracteres
        tail = f" ({suffix})"
        candidate = (base[: _MAX_CARACTERES_NOME_ABA - len(tail)] + tail).strip()
    seen.add(candidate)
    return candidate


# ---------------------------------------------------------------------------
# Utilitários de conversão
# ---------------------------------------------------------------------------


def parse_currency(value: str) -> float:
    """
    Converte uma string monetária no formato brasileiro para float.

    Exemplos aceitos:
        "R$ 1.234,56"  → 1234.56
        "1.234,56"     → 1234.56
        "62.510,95"    → 62510.95
        "1,50"         → 1.50
        "  12%  "      → 12.0  (para alíquotas percentuais)

    Args:
        value: String com o valor monetário ou percentual.

    Returns:
        Valor numérico como float, ou 0.0 em caso de falha.
    """
    if not value:
        return 0.0
    try:
        cleaned = str(value).strip()
        # Remove símbolo de moeda, espaços e o sinal de %
        cleaned = re.sub(r"[R$\s%]", "", cleaned)
        # Formato brasileiro: pontos como separador de milhar, vírgula como decimal
        if "," in cleaned:
            cleaned = cleaned.replace(".", "").replace(",", ".")
        return float(cleaned)
    except (ValueError, AttributeError):
        return 0.0


def clean_spaces(text: str) -> str:
    """
    Remove espaços múltiplos e quebras de linha desnecessárias de uma string.

    Args:
        text: Texto bruto extraído do PDF.

    Returns:
        Texto normalizado.
    """
    return re.sub(r"\s+", " ", text).strip()


# ---------------------------------------------------------------------------
# Extração de texto bruto
# ---------------------------------------------------------------------------


def extract_full_text(pdf_path: str) -> str:
    """
    Extrai e concatena o texto de todas as páginas do PDF.

    Usa pdfplumber com configurações padrão. O texto resultante é usado
    como base para as extrações via Regex dos campos de cabeçalho.

    Args:
        pdf_path: Caminho absoluto ou relativo para o arquivo PDF.

    Returns:
        String com o texto completo do PDF.

    Raises:
        FileNotFoundError: Se o arquivo PDF não for encontrado.
        Exception: Para outros erros de leitura do PDF.
    """
    logger.info("Lendo texto bruto do PDF: %s", pdf_path)
    pages_text = []
    with pdfplumber.open(pdf_path) as pdf:
        for i, page in enumerate(pdf.pages):
            text = page.extract_text(x_tolerance=2, y_tolerance=3) or ""
            pages_text.append(text)
            logger.debug("  Página %d: %d caracteres extraídos", i + 1, len(text))
    return "\n".join(pages_text)


# ---------------------------------------------------------------------------
# Extração de campos de cabeçalho
# ---------------------------------------------------------------------------


def _search(pattern: str, text: str, group: int = 1, flags: int = re.IGNORECASE) -> str:
    """
    Auxilia a busca com Regex retornando o grupo capturado ou string vazia.

    Args:
        pattern: Padrão Regex.
        text: Texto onde buscar.
        group: Índice do grupo de captura desejado.
        flags: Flags do re (default: IGNORECASE).

    Returns:
        String capturada ou "".
    """
    try:
        match = re.search(pattern, text, flags)
        if match:
            return clean_spaces(match.group(group))
    except Exception:
        pass
    return ""


def extract_data_emissao(text: str) -> str:
    """
    Extrai a DATA DE EMISSÃO da nota fiscal.

    No DANFE a data pode estar na linha do destinatário (ex: após CNPJ "23/09/2025")
    ou logo após "DATA DA EMISSÃO".

    Args:
        text: Texto completo do PDF.

    Returns:
        Data no formato DD/MM/AAAA ou "".
    """
    patterns = [
        r"DATA\s+(?:DA|DE)\s+EMISS[AÃ]O\s*[:\-]?\s*(\d{2}/\d{2}/\d{4})",
        r"DATA\s+(?:DA|DE)\s+EMISS[AÃ]O\s*\n[^\n]*?(\d{2}/\d{2}/\d{4})",
        r"EMISS[AÃ]O\s*[:\-]?\s*(\d{2}/\d{2}/\d{4})",
        # Data na mesma linha que o bloco destinatário (ex: "...01.730.520/0011-94 23/09/2025")
        r"\d{2}\.\d{3}\.\d{3}/?\d{4}-?\d{2}\s+(\d{2}/\d{2}/\d{4})",
        r"\bDATA\b[^\n]*?(\d{2}/\d{2}/\d{4})",
    ]
    for p in patterns:
        result = _search(p, text)
        if result:
            return result
    return ""


def extract_numero_nf(text: str) -> str:
    """
    Extrai o número da Nota Fiscal (campo Nº no cabeçalho do DANFE).

    O número da NF geralmente aparece como:
        "Nº 000.005.611"  ou  "No. 561"  ou  "NÚMERO 561"

    Args:
        text: Texto completo do PDF.

    Returns:
        Número da NF sem formatação (somente dígitos) ou "".
    """
    patterns = [
        r"N[ºo°]\s*[:\.]?\s*([\d.]+)",
        r"NÚMERO\s*[:\-]?\s*([\d.]+)",
        r"NF[:\s\-]+([\d.]+)",
    ]
    for p in patterns:
        result = _search(p, text)
        if result:
            # Remove pontos de formatação do número
            return result.replace(".", "")
    return ""


def extract_emitente(text: str) -> str:
    """
    Extrai a Razão Social do emitente (primeira linha significativa do DANFE).

    Em DANFEs padrão aparece "RECEBEMOS DE [RAZÃO SOCIAL], OS PRODUTOS CONSTANTES...".
    Também pode aparecer no bloco "BA - BRASILIDER COMERCIO DE CEREAIS LTDA".

    Args:
        text: Texto completo do PDF.

    Returns:
        Razão Social do emitente ou "".
    """
    # Padrão 1: "RECEBEMOS DE BA - BRASILIDER COMERCIO DE CEREAIS LTDA, OS PRODUTOS"
    match = re.search(
        r"RECEBEMOS\s+DE\s+(.+?),\s*OS\s+PRODUTOS",
        text,
        re.IGNORECASE,
    )
    if match:
        return clean_spaces(match.group(1))

    # Padrão 2: Bloco que começa com EMITENTE e captura a linha seguinte.
    match1 = re.search(r"EMITENTE\s*\n\s*(.+)", text, re.IGNORECASE)
    if match1:
        result = match1.group(1).strip()
        if "CNPJ" not in result and len(result) > 5:
            return result

    # Padrão 3: Linha no topo com razão social (ex: "BA - BRASILIDER COMERCIO DE CEREAIS LTDA")
    for line in text.split("\n"):
        line = line.strip()
        if len(line) > 10 and re.search(
            r"(LTDA|S\.?A\.?|ME|EIRELI|COMERCIO|INDUSTRIA)", line, re.IGNORECASE
        ):
            line = re.sub(r"RECEBEMOS DE\s*", "", line, flags=re.IGNORECASE).strip()
            line = re.sub(r",\s*OS PRODUTOS CONSTANTES.*", "", line, flags=re.IGNORECASE).strip()
            if line and "DANFE" not in line and "CHAVE" not in line:
                return line

    return ""


def extract_uf_emitente(text: str) -> str:
    """
    Extrai a UF (estado) do endereço do emitente.

    Busca pelo padrão de UF (2 letras maiúsculas) no bloco do emitente,
    geralmente após a cidade e antes do CEP ou próximo ao campo UF.

    Args:
        text: Texto completo do PDF.

    Returns:
        Sigla da UF (2 letras) ou "".
    """
    patterns = [
        r"UF\s*[:\-]?\s*([A-Z]{2})\b",
        # Padrão cidade-UF: "Salvador - BA" ou "Salvador/BA"
        r"[A-ZÀÁÂÃÉÊÍÓÔÕÚÜ][a-zàáâãéêíóôõúü]+(?:\s+[A-ZÀÁÂÃÉÊÍÓÔÕÚÜ][a-zàáâãéêíóôõúü]+)*\s*[-/]\s*([A-Z]{2})\b",
    ]
    for p in patterns:
        result = _search(p, text)
        if result and len(result) == 2:
            return result.upper()
    return ""


def _format_chave_com_espacos(chave: str) -> str:
    """Formata chave de 44 dígitos com espaço a cada 4 dígitos (padrão DANFE)."""
    if not chave or len(chave) < 44:
        return chave
    c = chave[:44].replace(" ", "")
    return " ".join(c[i : i + 4] for i in range(0, 44, 4))


def extract_chave_acesso(text: str) -> str:
    """
    Extrai a Chave de Acesso (44 dígitos) e retorna formatada com espaços a cada 4 dígitos,
    conforme padrão do DANFE (ex: 2925 0935 6315 6200 ...).

    Args:
        text: Texto completo do PDF.

    Returns:
        Chave de acesso com 44 dígitos e espaços a cada 4 ou "".
    """
    try:
        # Se já vier com espaços no PDF, normalizar e formatar
        match = re.search(
            r"((?:\d[\s]*){44})",
            text,
            re.IGNORECASE,
        )
        if match:
            chave = re.sub(r"\s+", "", match.group(1))
            if len(chave) >= 44:
                return _format_chave_com_espacos(chave[:44])

        match = re.search(r"\b(\d{44})\b", text)
        if match:
            return _format_chave_com_espacos(match.group(1))
    except Exception:
        pass
    return ""


def extract_cfop(text: str) -> str:
    """
    Extrai o CFOP do campo "NATUREZA DA OPERAÇÃO".

    Prioriza o código que aparece logo após "NATUREZA DA OPERAÇÃO" (ex: 6102),
    para não confundir com outros números de 4 dígitos (ex: parte da chave).

    Args:
        text: Texto completo do PDF.

    Returns:
        Código CFOP (4 dígitos) ou "".
    """
    # Primeiro: CFOP na mesma linha ou linha seguinte a NATUREZA DA OPERAÇÃO (ex: "6102- VENDA")
    patterns = [
        r"NATUREZA\s+DA\s+OPERA[CÇ][AÃ]O\s*[\n\s\-]*(\d{4})",
        r"NATUREZA\s+DA\s+OPERA[CÇ][AÃ]O[^\d]*?(\d{4})",
        r"CFOP\s*[:\-]?\s*(\d{4})",
        r"\b(6\d{3})\b",  # CFOP de venda comum 6xxx
        r"\b([1-7]\d{3})\b",
    ]
    for p in patterns:
        result = _search(p, text)
        if result and len(result) == 4:
            return result
    return ""


def extract_destinatario(text: str) -> str:
    """
    Extrai a Razão Social do Destinatário/Remetente.

    No DANFE a linha após "NOME / RAZÃO SOCIAL" contém o nome (ex: "3021 - INGREDION BRASIL...").
    Pode vir também em célula única "NOME / RAZÃO SOCIAL\n3021 - INGREDION...".

    Args:
        text: Texto completo do PDF.

    Returns:
        Nome/Razão Social do destinatário ou "".
    """
    # Padrão: "NOME / RAZÃO SOCIAL" seguido de newline e linha com código - nome (ex: 3021 - INGREDION...)
    match = re.search(
        r"NOME\s*/\s*RAZ[AÃ]O\s+SOCIAL\s*\n\s*(\d+\s*-\s*[^\n]+?)(?:\s+\d{2}\.\d{3}\.\d{3}|$)",
        text,
        re.IGNORECASE,
    )
    if match:
        return clean_spaces(match.group(1))

    # Célula única no PDF: "NOME / RAZÃO SOCIAL\n3021 - INGREDION BRASIL..."
    match = re.search(
        r"NOME\s*/\s*RAZ[AÃ]O\s+SOCIAL\s*\n\s*([^\n]+)",
        text,
        re.IGNORECASE,
    )
    if match:
        line = clean_spaces(match.group(1))
        if "CNPJ" not in line and "CPF" not in line and len(line) > 5:
            return line

    # Fallback: linha que contém padrão "NNNN - NOME LTDA/SA" após DESTINATÁRIO
    match = re.search(
        r"DESTINAT[AÁ]RIO[^\n]*\n(?:[^\n]*\n)?\s*(\d{4}\s*-\s*[A-Z][^\n]*(?:LTDA|S\.?A\.?|ME)\s*)",
        text,
        re.IGNORECASE,
    )
    if match:
        return clean_spaces(match.group(1))

    return ""


def extract_cnpj_destinatario(text: str) -> str:
    """
    Extrai o CNPJ ou CPF do destinatário/remetente.

    Busca no bloco do destinatário por padrões de CNPJ (14 dígitos formatados)
    ou CPF (11 dígitos formatados).

    Args:
        text: Texto completo do PDF.

    Returns:
        CNPJ/CPF formatado como encontrado no documento, ou "".
    """
    patterns = [
        # CNPJ no formato XX.XXX.XXX/XXXX-XX
        r"CNPJ\s*/\s*CPF\s*[:\-]?\s*([\d.\-/]+)",
        r"CNPJ\s*[:\-]?\s*([\d.\-/]+)",
        r"CPF\s*[:\-]?\s*([\d.\-]+)",
    ]
    # Garante pegar o segundo CNPJ (destino), não o do emitente
    try:
        all_cnpjs = re.findall(
            r"\b(\d{2}\.?\d{3}\.?\d{3}/?\d{4}-?\d{2})\b", text
        )
        if len(all_cnpjs) >= 2:
            return all_cnpjs[1]  # Segundo CNPJ = destinatário
        elif len(all_cnpjs) == 1:
            return all_cnpjs[0]
    except Exception:
        pass

    for p in patterns:
        result = _search(p, text)
        if result:
            return result
    return ""


def extract_uf_destinatario(text: str) -> str:
    """
    Extrai a UF do destinatário/remetente.

    No bloco destinatário a UF pode vir como "UF INSCRIÇÃO ESTADUAL\nPE 001731424"
    (duas letras + espaço + IE). Extrai apenas a UF (ex: PE).

    Args:
        text: Texto completo do PDF.

    Returns:
        Sigla da UF (2 letras) ou "".
    """
    try:
        block_match = re.search(
            r"DESTINAT[AÁ]RIO.+?(?=FATURA|CÁLCULO|CALCULO|TRANSPORTE|DADOS DOS PRODUTOS|DADOS ADICIONAIS)",
            text,
            re.IGNORECASE | re.DOTALL,
        )
        if block_match:
            block = block_match.group(0)
            # Padrão "PE 001731424" (UF + espaço + IE) no bloco do destinatário
            uf_ie = re.search(r"\b([A-Z]{2})\s+\d{6,}\b", block)
            if uf_ie:
                return uf_ie.group(1).upper()
            uf_match = re.search(r"\bUF\b\s*[:\-]?\s*([A-Z]{2})\b", block, re.IGNORECASE)
            if uf_match:
                return uf_match.group(1).upper()
            city_uf = re.search(
                r"[A-ZÀ-Ú][a-zà-ú]+(?:\s+[A-ZÀ-Ú][a-zà-ú]+)*\s*[-/]\s*([A-Z]{2})\b",
                block,
            )
            if city_uf:
                return city_uf.group(1).upper()
    except Exception:
        pass
    return ""


def extract_ie_destinatario(text: str):
    """
    Extrai a Inscrição Estadual (IE) do Destinatário (não do emitente nem do protocolo).

    Retorna como número (int) quando for apenas dígitos (ex: 1731424).

    Args:
        text: Texto completo do PDF.

    Returns:
        IE como int ou string.
    """
    # Restringir ao bloco destinatário: "UF INSCRIÇÃO ESTADUAL\nPE 001731424"
    block_match = re.search(
        r"DESTINAT[AÁ]RIO.+?(?=FATURA|CÁLCULO|CALCULO|TRANSPORTE|DADOS DOS PRODUTOS|DADOS ADICIONAIS)",
        text,
        re.IGNORECASE | re.DOTALL,
    )
    if block_match:
        block = block_match.group(0)
        uf_ie = re.search(r"[A-Z]{2}\s+(\d{6,})", block)
        if uf_ie:
            raw = uf_ie.group(1).lstrip("0") or "0"
            try:
                return int(raw)
            except ValueError:
                return uf_ie.group(1)

    try:
        all_ie = re.findall(
            r"(?:INSCRI[CÇ][AÃ]O ESTADUAL|INSC\.?\s*EST\.?)\s*[:\-]?\s*([\d.\-/]+)",
            text,
            re.IGNORECASE,
        )
        # Pegar a segunda IE (destinatário); a primeira costuma ser do emitente
        if len(all_ie) >= 2:
            val = clean_spaces(all_ie[1])
        elif len(all_ie) == 1:
            val = clean_spaces(all_ie[0])
        else:
            val = ""
        if val:
            cleaned = re.sub(r"[\s.]", "", val)
            if cleaned.isdigit() and len(cleaned) < 15:  # evitar protocolo (15+ dígitos)
                return int(cleaned)
            return val
    except Exception:
        pass
    return ""


def extract_infos_complementares(text: str) -> str:
    """
    Extrai o conteúdo de INFORMAÇÕES COMPLEMENTARES (não o título).

    No DANFE o texto pode vir após "RESERVADO AO FISCO" (ex: "RESERVADO AO FISCO\\n2% DE CARGA...").

    Args:
        text: Texto completo do PDF.

    Returns:
        Texto das informações complementares ou "".
    """
    # Conteúdo após "RESERVADO AO FISCO" até próximo quadro (RECEBEMOS) ou fim
    match = re.search(
        r"RESERVADO\s+AO\s+FISCO\s*\n\s*(.+?)(?=RECEBEMOS|PÁGINAS\s*\d|$)",
        text,
        re.IGNORECASE | re.DOTALL,
    )
    if match:
        result = match.group(1).strip()
        # Normalizar espaços mas preservar quebras de linha no texto
        result = re.sub(r"[ \t]+", " ", result)
        if result and len(result) > 5:
            return result

    match = re.search(
        r"INFORMA[CÇ][OÕ]ES\s+COMPLEMENTARES\s*[:\-]?\s*\n\s*(.*?)(?=RESERVADO AO FISCO|$)",
        text,
        re.IGNORECASE | re.DOTALL,
    )
    if match:
        result = match.group(1).strip()
        result = re.sub(r"\s+", " ", result)
        if result and "INFORMA" not in result.upper()[:20]:
            return result
    return ""


def extract_valor_total(text: str) -> float:
    """
    Extrai o VALOR TOTAL DA NOTA FISCAL.

    No DANFE pode aparecer "VALOR TOTAL DA NOTA\n62.510,95" ou
    "VALOR TOTAL DOS PRODUTOS\n62.510,95".

    Args:
        text: Texto completo do PDF.

    Returns:
        Valor total como float, ou 0.0.
    """
    patterns = [
        r"VALOR\s+TOTAL\s+DA\s+NOTA\s*[:\-]?\s*\n?\s*([\d.,]+)",
        r"VALOR\s+TOTAL\s+DOS\s+PRODUTOS\s*[:\-]?\s*\n?\s*([\d.,]+)",
        r"VL\.\s*TOTAL\s+DA\s+NF\s*[:\-]?\s*([\d.,]+)",
        r"TOTAL\s+DA\s+NOTA\s*[:\-]?\s*([\d.,]+)",
        r"VALOR\s+TOTAL\s*[:\-]?\s*([\d.,]+)",
    ]
    for p in patterns:
        result = _search(p, text)
        if result:
            value = parse_currency(result)
            if value > 0:
                return value
    return 0.0


# ---------------------------------------------------------------------------
# Extração de cabeçalho consolidado
# ---------------------------------------------------------------------------


def extract_header(pdf_path: str) -> dict:
    """
    Extrai todos os campos de cabeçalho do DANFE.

    Orquestra a chamada de todas as funções de extração individuais e
    retorna um dicionário com os campos mapeados nos nomes das colunas
    de saída do Excel.

    Args:
        pdf_path: Caminho para o arquivo PDF.

    Returns:
        Dicionário com os campos de cabeçalho ou valores vazios/"" em caso
        de falha em algum campo específico.
    """
    logger.info("Extraindo campos de cabeçalho...")
    text = extract_full_text(pdf_path)

    header = {}

    extractors = {
        "DATA": lambda t: extract_data_emissao(t),
        "Nº NF": lambda t: extract_numero_nf(t),
        "EMITENTE": lambda t: extract_emitente(t),
        "UF_EMITENTE": lambda t: extract_uf_emitente(t),
        "CHAVE DE ACESSO": lambda t: extract_chave_acesso(t),
        "CFOP": lambda t: extract_cfop(t),
        "DESTINATÁRIO / REMETENTE": lambda t: extract_destinatario(t),
        "CNPJ": lambda t: extract_cnpj_destinatario(t),
        "UF_DESTINATARIO": lambda t: extract_uf_destinatario(t),
        "IE": lambda t: extract_ie_destinatario(t),
        "INFOS COMPLEMENTARES": lambda t: extract_infos_complementares(t),
        "_VALOR_TOTAL": lambda t: extract_valor_total(t),
    }

    for campo, fn in extractors.items():
        try:
            header[campo] = fn(text)
            if campo != "_VALOR_TOTAL":
                logger.info("  %-30s → %s", campo, str(header[campo])[:80])
        except Exception as e:
            logger.warning("  %-30s → FALHA: %s", campo, e)
            header[campo] = "" if campo != "_VALOR_TOTAL" else 0.0

    return header


# ---------------------------------------------------------------------------
# Extração de itens (tabela de produtos)
# ---------------------------------------------------------------------------


def _normalize_header_col(col: str) -> str:
    """Normaliza o nome de uma coluna de tabela removendo acentos e espaços extras."""
    if not col:
        return ""
    col = re.sub(r"\s+", " ", str(col)).strip().upper()
    # Mapa simples de normalização
    replacements = {
        "Á": "A", "À": "A", "Â": "A", "Ã": "A",
        "É": "E", "Ê": "E", "Í": "I", "Ó": "O",
        "Ô": "O", "Õ": "O", "Ú": "U", "Ç": "C",
    }
    for src, dst in replacements.items():
        col = col.replace(src, dst)
    return col


def _find_col_index(headers: list, keywords: list[str]) -> int:
    """
    Encontra o índice da coluna cujo cabeçalho contém uma das palavras-chave.

    Args:
        headers: Lista de nomes de colunas normalizados.
        keywords: Lista de palavras-chave para busca (busca parcial, qualquer).

    Returns:
        Índice da coluna encontrada ou -1.
    """
    for kw in keywords:
        kw_norm = _normalize_header_col(kw)
        for i, h in enumerate(headers):
            if kw_norm in _normalize_header_col(str(h)):
                return i
    return -1


def extract_items(pdf_path: str) -> list[dict]:
    """
    Extrai as linhas da tabela de produtos do DANFE.

    Itera todas as páginas do PDF buscando tabelas com `pdfplumber.extract_table()`.
    A tabela de produtos é identificada pelos cabeçalhos padrão DANFE. Suporta
    DANFEs de múltiplas páginas onde a tabela de produtos se estende.

    Mapeamento de colunas (busca por palavras-chave parciais, case-insensitive):
        PRODUTO   ← "DESCRICAO", "PRODUTO", "SERVICO"
        NCM       ← "NCM", "SH"
        QTD       ← "QTD", "QUANTIDADE", "QDE"
        UNITÁRIO  ← "UNIT", "VLR UNIT", "VALOR UNIT"
        BC_ICMS   ← "BC ICMS", "BASE CALC", "VBC"
        VL_ICMS   ← "VALOR ICMS", "VL ICMS", "V ICMS"
        ALÍQ_ICMS ← "ALIQ", "% ICMS", "ICMS %"

    Args:
        pdf_path: Caminho para o arquivo PDF.

    Returns:
        Lista de dicionários, um por linha de produto válida.
    """
    logger.info("Extraindo tabela de produtos...")
    items = []

    with pdfplumber.open(pdf_path) as pdf:
        for page_num, page in enumerate(pdf.pages):
            # Tenta com configurações mais permissivas para DANFEs com linhas finas
            tables = page.extract_tables(
                table_settings={
                    "vertical_strategy": "lines",
                    "horizontal_strategy": "lines",
                    "snap_tolerance": 3,
                    "join_tolerance": 3,
                    "min_words_vertical": 1,
                    "min_words_horizontal": 1,
                }
            )

            if not tables:
                # Fallback: estratégia de texto
                tables = page.extract_tables(
                    table_settings={
                        "vertical_strategy": "text",
                        "horizontal_strategy": "text",
                        "snap_tolerance": 5,
                    }
                )

            for table in (tables or []):
                if not table or len(table) < 2:
                    continue

                # Encontrar linha de cabeçalho da tabela de produtos (ex: "COD. PROD", "DESCRIÇÃO", "NCM", "QUANTIDADE")
                header_row_idx = None
                for row_idx, row in enumerate(table):
                    row_text = " ".join(_normalize_header_col(str(c or "")) for c in row)
                    has_ncm = "NCM" in row_text or "SH" in row_text
                    has_prod = any(
                        kw in row_text for kw in ["DESCRICAO", "PRODUTO", "SERVICO", "DESCR "]
                    )
                    has_qtd = "QUANTIDADE" in row_text or "QTD" in row_text
                    # Exige NCM + descrição para não confundir com outras tabelas (ex. transporte)
                    if has_ncm and has_prod and (has_qtd or len([c for c in row if c]) >= 5):
                        header_row_idx = row_idx
                        break

                if header_row_idx is None:
                    continue

                col_headers = [str(c or "").strip() for c in table[header_row_idx]]
                logger.debug(
                    "  Página %d: cabeçalhos localizados → %s", page_num + 1, col_headers
                )

                # Mapear índices das colunas de interesse
                idx_produto = _find_col_index(col_headers, ["DESCRICAO", "PRODUTO", "SERVICO", "DESCR", "PRODUTO/SERVIÇO"])
                idx_ncm = _find_col_index(col_headers, ["NCM", "SH"])
                idx_qtd = _find_col_index(col_headers, ["QTD", "QUANTIDADE", "QDE", "QUANT"])
                idx_unit = _find_col_index(col_headers, ["UNIT", "VLR UNIT", "VALOR UNIT", "VL UNIT"])
                idx_bc = _find_col_index(col_headers, ["BC ICMS", "BASE CALC", "VBC", "BASE DE CALC"])
                idx_vl_icms = _find_col_index(col_headers, ["VALOR ICMS", "VL ICMS", "V ICMS", "VICMS"])
                idx_aliq = _find_col_index(col_headers, ["ALIQ", "% ICMS", "ICMS %", "ALIQUOTA"])

                logger.debug(
                    "  Índices → prod=%d ncm=%d qtd=%d unit=%d bc=%d icms=%d aliq=%d",
                    idx_produto, idx_ncm, idx_qtd, idx_unit, idx_bc, idx_vl_icms, idx_aliq,
                )

                # Iterar linhas de produto (após o cabeçalho)
                for row in table[header_row_idx + 1:]:
                    if not row or all(c is None or str(c).strip() == "" for c in row):
                        continue

                    def safe_get(idx: int) -> str:
                        """Retorna o valor da célula ou '' se índice inválido."""
                        if idx < 0 or idx >= len(row):
                            return ""
                        return str(row[idx] or "").strip()

                    produto = safe_get(idx_produto)

                    # Pular linhas sem descrição de produto (cabeçalhos, totais, seções ISSQN, etc.)
                    skip_keywords = [
                        "DESCRICAO", "PRODUTO", "TOTAL", "SUB-TOTAL", "SUBTOTAL",
                        "ISSQN", "VALOR DO ISSQN", "INSCRIÇÃO MUNICIPAL", "INSCRICAO MUNICIPAL",
                        "CÁLCULO DE ISSQN", "CALCULO DE ISSQN", "VL PIS", "VL COFINS",
                    ]
                    if not produto or any(
                        skip in _normalize_header_col(produto)
                        for skip in skip_keywords
                    ):
                        continue

                    # Alíquota: se for só número (ex: "12"), converter para decimal 0.12
                    aliq_raw = safe_get(idx_aliq)
                    if aliq_raw and re.match(r"^\d+(?:[.,]\d+)?$", aliq_raw):
                        aliq_val = parse_currency(aliq_raw)
                        aliq_icms = (aliq_val / 100.0) if aliq_val >= 1 and aliq_val <= 100 else aliq_val
                    else:
                        aliq_icms = aliq_raw

                    item = {
                        "Produto": produto,
                        "NCM": safe_get(idx_ncm),
                        "QTD": parse_currency(safe_get(idx_qtd)),
                        "VL UNITÁRIO": parse_currency(safe_get(idx_unit)),
                        "BC_ICMS": parse_currency(safe_get(idx_bc)),
                        "VL_ICMS": parse_currency(safe_get(idx_vl_icms)),
                        "ALÍQ_ICMS": aliq_icms,
                    }
                    items.append(item)
                    logger.info("  Item encontrado: %s", produto[:60])

    if not items:
        logger.warning(
            "Nenhum item encontrado via extração de tabelas. "
            "Tentando extração via texto bruto..."
        )
        items = _extract_items_fallback(pdf_path)
    else:
        # Garantir chave "Produto" (P maiúsculo) nos itens
        for it in items:
            if "PRODUTO" in it and "Produto" not in it:
                it["Produto"] = it.pop("PRODUTO", "")

    logger.info("Total de itens extraídos: %d", len(items))
    return items


def _extract_items_fallback(pdf_path: str) -> list[dict]:
    """
    Estratégia de fallback para extração de produtos via texto bruto.

    Usado quando a extração de tabelas não localiza a tabela de produtos.
    Busca por padrões de linha de produto no texto completo usando Regex.

    Args:
        pdf_path: Caminho para o arquivo PDF.

    Returns:
        Lista de dicionários com os produtos encontrados (pode ser vazia).
    """
    items = []
    text = extract_full_text(pdf_path)

    # Padrão genérico de linha de produto DANFE:
    # [código] DESCRIÇÃO ... NCM QTD VL_UNIT ...
    # Esta regex captura linhas que parecem itens de NF
    pattern = re.compile(
        r"(\d+)\s+"                               # Código do item
        r"(.{5,60}?)\s+"                          # Descrição do produto
        r"(\d{8})\s+"                             # NCM (8 dígitos)
        r"([\d.,]+)\s+"                           # QTD
        r"([\d.,]+)",                             # VL Unitário
        re.MULTILINE,
    )

    for match in pattern.finditer(text):
        try:
            item = {
                "Produto": clean_spaces(match.group(2)),
                "NCM": match.group(3),
                "QTD": parse_currency(match.group(4)),
                "VL UNITÁRIO": parse_currency(match.group(5)),
                "BC_ICMS": 0.0,
                "VL_ICMS": 0.0,
                "ALÍQ_ICMS": 0.0,
            }
            items.append(item)
        except Exception:
            continue

    return items


# ---------------------------------------------------------------------------
# Cálculos de PIS e COFINS
# ---------------------------------------------------------------------------


def calculate_pis_cofins(total_nota: float) -> tuple[float, float]:
    """
    Calcula os valores de PIS e COFINS sobre o Valor Total da Nota.

    Alíquotas aplicadas (regime não-cumulativo padrão):
        PIS    = 1,65% = 0.0165
        COFINS = 7,60% = 0.0760

    Args:
        total_nota: Valor total da nota fiscal como float.

    Returns:
        Tupla (pis, cofins) com os valores calculados como float.
    """
    pis = round(total_nota * 0.0165, 2)
    cofins = round(total_nota * 0.0760, 2)
    logger.info(
        "PIS: R$ %.2f (1,65%%) | COFINS: R$ %.2f (7,60%%) sobre Total: R$ %.2f",
        pis, cofins, total_nota,
    )
    return pis, cofins


# ---------------------------------------------------------------------------
# Montagem do DataFrame
# ---------------------------------------------------------------------------


def build_dataframe(
    header: dict,
    items: list[dict],
    pis: float,
    cofins: float,
) -> pd.DataFrame:
    """
    Monta o DataFrame final com relação 1 NF : N produtos.

    Para cada item encontrado, cria uma linha completa combinando os dados
    de cabeçalho (repetidos) com os dados do produto. Garante a ordem exata
    das colunas definidas em COLUNAS_SAIDA.

    Args:
        header: Dicionário com os campos de cabeçalho extraídos.
        items: Lista de dicionários com os dados dos produtos.
        pis: Valor calculado do PIS.
        cofins: Valor calculado do COFINS.

    Returns:
        DataFrame pandas pronto para exportação ao Excel.

    Raises:
        ValueError: Se a lista de itens estiver vazia.
    """
    if not items:
        logger.warning("Nenhum item encontrado. Gerando linha vazia com cabeçalho.")
        items = [{
            "Produto": "",
            "NCM": "",
            "QTD": 0.0,
            "VL UNITÁRIO": 0.0,
            "BC_ICMS": 0.0,
            "VL_ICMS": 0.0,
            "ALÍQ_ICMS": 0.0,
        }]

    def _parse_data(s: str):
        if not s:
            return ""
        try:
            return datetime.strptime(s.strip(), "%d/%m/%Y")
        except ValueError:
            return s

    def _num(s, default=None):
        if s is None or s == "":
            return default if default is not None else ""
        if isinstance(s, (int, float)):
            return int(s) if isinstance(s, float) and s == int(s) else s
        try:
            return int(str(s).replace(".", "").replace(",", "").strip())
        except ValueError:
            return s

    rows = []
    for item in items:
        data_str = header.get("DATA", "")
        row = {
            "DATA": _parse_data(data_str) if isinstance(data_str, str) else data_str,
            "Nº NF": _num(header.get("Nº NF", "")),
            "EMITENTE": header.get("EMITENTE", ""),
            "UF_EMITENTE": header.get("UF_EMITENTE", ""),
            "CHAVE DE ACESSO": header.get("CHAVE DE ACESSO", ""),
            "CFOP": _num(header.get("CFOP", "")),
            "DESTINATÁRIO / REMETENTE": header.get("DESTINATÁRIO / REMETENTE", ""),
            "CNPJ": header.get("CNPJ", ""),
            "UF_DESTINATARIO": header.get("UF_DESTINATARIO", ""),
            "IE": header.get("IE", ""),
            "ALÍQ_ICMS": item.get("ALÍQ_ICMS", 0.0),
            "BC_ICMS": item.get("BC_ICMS", 0.0),
            "VL_ICMS": item.get("VL_ICMS", 0.0),
            "Produto": item.get("Produto", "") or item.get("PRODUTO", ""),
            "NCM": _num(item.get("NCM", "")),
            "QTD": item.get("QTD", 0.0),
            "VL UNITÁRIO": item.get("VL UNITÁRIO", 0.0),
            "PIS": pis,
            "COFINS": cofins,
            "INFOS COMPLEMENTARES": header.get("INFOS COMPLEMENTARES", ""),
        }
        rows.append(row)

    df = pd.DataFrame(rows, columns=COLUNAS_SAIDA)
    logger.info("DataFrame montado: %d linha(s) × %d colunas", len(df), len(df.columns))
    return df


# ---------------------------------------------------------------------------
# Processamento de um único PDF (retorna DataFrame para uso em lote)
# ---------------------------------------------------------------------------


def process_single_danfe(pdf_path: str) -> Optional[pd.DataFrame]:
    """
    Extrai dados de um único DANFE (PDF) e retorna um DataFrame pronto para concatenação.

    Não gera arquivo; apenas retorna os dados. Usado pelo processamento em lote.
    Em caso de falha (arquivo inválido, não-DANFE, erro de leitura), retorna None.

    Args:
        pdf_path: Caminho absoluto ou relativo para o arquivo PDF.

    Returns:
        DataFrame com colunas COLUNAS_SAIDA ou None se falhar.
    """
    try:
        path = Path(pdf_path).resolve()
        if not path.exists():
            logger.warning("Arquivo não encontrado: %s", pdf_path)
            return None
        pdf_path = str(path)

        header = extract_header(pdf_path)
        items = extract_items(pdf_path)
        total_nota = header.pop("_VALOR_TOTAL", 0.0)
        pis, cofins = calculate_pis_cofins(total_nota)
        df = build_dataframe(header, items, pis, cofins)

        if df.empty:
            logger.warning("Nenhum dado extraído de: %s", path.name)
            return None
        return df
    except Exception as e:
        logger.error(
            "Erro ao processar PDF [%s]: %s",
            Path(pdf_path).name if pdf_path else "?",
            e,
            exc_info=False,
        )
        return None


# ---------------------------------------------------------------------------
# Exportação para Excel
# ---------------------------------------------------------------------------


def _prepare_df_for_sheet(df: pd.DataFrame) -> pd.DataFrame:
    """
    Ajusta o DataFrame para o layout de exportação (coluna vazia, UF renomeada).

    Args:
        df: DataFrame com colunas COLUNAS_SAIDA.

    Returns:
        Cópia com coluna __vazio__ e colunas UF renomeadas.
    """
    col_map = {"UF_EMITENTE": "UF", "UF_DESTINATARIO": "UF"}
    out = df.rename(columns=col_map)
    out.insert(0, "__vazio__", None)
    return out


def _apply_sheet_formatting(ws) -> None:
    """
    Aplica formatação visual e numérica a uma planilha já preenchida (cabeçalho linha 2).

    Altera in-place: estilo do cabeçalho, formatos numéricos das colunas de dados,
    largura das colunas e freeze panes.
    """
    if ws.cell(row=2, column=1).value == "__vazio__":
        ws.cell(row=2, column=1).value = None

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for cell in ws[2]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align

    col_formats = {
        2: FMT_DATA,
        12: FMT_PERCENT,
        13: FMT_MOEDA,
        14: FMT_MOEDA,
        17: FMT_QUANTIDADE,
        18: FMT_VL_UNIT,
        19: FMT_MOEDA,
        20: FMT_MOEDA,
    }
    max_row = ws.max_row
    for col_idx, fmt in col_formats.items():
        for row_idx in range(3, max_row + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            if cell.value is not None:
                cell.number_format = fmt

    for col_idx, column_cells in enumerate(ws.columns, start=1):
        col_letter = get_column_letter(col_idx)
        max_length = max(
            (len(str(cell.value or "")) for cell in column_cells),
            default=10,
        )
        ws.column_dimensions[col_letter].width = max(10, min(60, max_length + 2))
    ws.freeze_panes = "A3"


def export_to_excel(df: pd.DataFrame, output_path: str) -> None:
    """
    Exporta um único DataFrame para um arquivo Excel com uma planilha.

    Layout: linha 1 vazia, cabeçalho na linha 2, dados a partir da linha 3.
    Coluna A vazia e colunas UF renomeadas.

    Args:
        df: DataFrame com os dados a exportar.
        output_path: Caminho de saída para o arquivo .xlsx.
    """
    logger.info("Exportando para Excel: %s", output_path)
    df_export = _prepare_df_for_sheet(df)
    df_export.to_excel(output_path, index=False, engine="openpyxl", startrow=1)
    try:
        wb = load_workbook(output_path)
        _apply_sheet_formatting(wb.active)
        wb.save(output_path)
        logger.info("Formatação aplicada com sucesso.")
    except Exception as e:
        logger.warning("Formatação do Excel falhou (dados foram salvos): %s", e)


# ---------------------------------------------------------------------------
# Exportação multi-abas (uma aba por Destinatário/Remetente)
# ---------------------------------------------------------------------------


def export_multi_sheet(df_consolidado: pd.DataFrame, output_path: str) -> None:
    """
    Exporta o DataFrame consolidado para um único arquivo Excel com múltiplas abas.

    Agrupa os dados pela coluna 'DESTINATÁRIO / REMETENTE'. Cada grupo vira uma aba
    com nome sanitizado (sem caracteres proibidos, máx. 31 caracteres, sem duplicatas).
    Abre o ExcelWriter uma única vez (with) e, em seguida, aplica formatação a cada aba.

    Args:
        df_consolidado: DataFrame com todos os registros e coluna COLUNAS_SAIDA.
        output_path: Caminho do arquivo .xlsx de saída.
    """
    if df_consolidado.empty:
        logger.warning("Nenhum dado para exportar. Arquivo não será gerado.")
        return

    col_grupo = "DESTINATÁRIO / REMETENTE"
    if col_grupo not in df_consolidado.columns:
        logger.error("Coluna '%s' não encontrada no DataFrame.", col_grupo)
        return

    # Garantir que o diretório de destino exista (evita OSError ao salvar)
    path_saida = Path(output_path).resolve()
    path_saida.parent.mkdir(parents=True, exist_ok=True)

    logger.info("Exportando Excel com uma aba por Destinatário/Remetente: %s", output_path)
    seen_names: set = set()

    with pd.ExcelWriter(path_saida, engine="openpyxl") as writer:
        for destinatario, group in df_consolidado.groupby(col_grupo, sort=False):
            sheet_name = sanitize_sheet_name(str(destinatario), seen_names)
            df_sheet = _prepare_df_for_sheet(group.reset_index(drop=True))
            df_sheet.to_excel(
                writer,
                sheet_name=sheet_name,
                index=False,
                startrow=1,
            )

    try:
        wb = load_workbook(path_saida)
        for sheet in wb.worksheets:
            _apply_sheet_formatting(sheet)
        wb.save(path_saida)
        logger.info("Formatação aplicada em %d aba(s).", len(wb.worksheets))
    except Exception as e:
        logger.warning("Formatação do Excel falhou (dados foram salvos): %s", e)


# ---------------------------------------------------------------------------
# Orquestrador principal
# ---------------------------------------------------------------------------


def run_batch(pasta_pdfs: str, output_path: str) -> None:
    """
    Processa em lote todos os PDFs de uma pasta e gera um Excel com múltiplas abas.

    Itera sobre cada .pdf na pasta, extrai os dados (com resiliência: falha em um
    arquivo não interrompe o lote), consolida em um único DataFrame e exporta com
    uma aba por Destinatário/Remetente.

    Args:
        pasta_pdfs: Caminho da pasta que contém os arquivos .pdf.
        output_path: Caminho do arquivo Excel de saída (.xlsx).
    """
    pasta = Path(pasta_pdfs).resolve()
    if not pasta.is_dir():
        raise NotADirectoryError(f"Pasta não encontrada ou inválida: {pasta}")

    pdf_files = sorted(pasta.glob("*.pdf")) + sorted(pasta.glob("*.PDF"))
    if not pdf_files:
        logger.warning("Nenhum arquivo .pdf encontrado em: %s", pasta)
        return

    logger.info("=" * 60)
    logger.info("DANFE Extractor — processamento em lote")
    logger.info("Pasta de origem: %s", pasta)
    logger.info("Arquivo de saída: %s", output_path)
    logger.info("Total de PDFs encontrados: %d", len(pdf_files))
    logger.info("=" * 60)

    list_dfs: list[pd.DataFrame] = []
    for pdf_path in tqdm(pdf_files, desc="Processando PDFs", unit="arquivo"):
        try:
            df = process_single_danfe(str(pdf_path))
            if df is not None:
                list_dfs.append(df)
        except Exception as e:
            logger.error(
                "Falha ao processar [%s]: %s — continuando para o próximo.",
                pdf_path.name,
                e,
            )

    if not list_dfs:
        logger.warning("Nenhum DANFE válido extraído. Arquivo Excel não será gerado.")
        return

    df_consolidado = pd.concat(list_dfs, ignore_index=True)
    export_multi_sheet(df_consolidado, output_path)

    logger.info("=" * 60)
    logger.info("Processamento em lote concluído.")
    logger.info("  PDFs processados com sucesso: %d", len(list_dfs))
    logger.info("  Total de linhas consolidadas: %d", len(df_consolidado))
    logger.info("  Arquivo gerado: %s", output_path)
    logger.info("=" * 60)


def process_danfe(pdf_path: str, output_path: str) -> None:
    """
    Orquestra o fluxo completo de extração de um único DANFE e exportação ao Excel.

    Sequência: extrair cabeçalho, itens, PIS/COFINS, montar DataFrame e exportar.
    Utilizado quando se deseja processar um único arquivo (compatibilidade).

    Args:
        pdf_path: Caminho para o arquivo PDF do DANFE.
        output_path: Caminho de saída para o arquivo Excel.

    Raises:
        FileNotFoundError: Se o arquivo PDF não for encontrado.
    """
    pdf_path = str(Path(pdf_path).resolve())
    if not Path(pdf_path).exists():
        raise FileNotFoundError(f"Arquivo PDF não encontrado: {pdf_path}")

    logger.info("DANFE Extractor — processamento de arquivo único: %s", pdf_path)
    header = extract_header(pdf_path)
    items = extract_items(pdf_path)
    total_nota = header.pop("_VALOR_TOTAL", 0.0)
    pis, cofins = calculate_pis_cofins(total_nota)
    df = build_dataframe(header, items, pis, cofins)
    export_to_excel(df, output_path)
    logger.info("Processamento concluído. Linhas exportadas: %d", len(df))


# ---------------------------------------------------------------------------
# Ponto de entrada CLI
# ---------------------------------------------------------------------------


def main() -> None:
    """
    Ponto de entrada da linha de comando (processamento em lote).

    Uso:
        python extrator_danfe.py --pasta-pdfs /caminho/para/pdfs --output resultado.xlsx

    Definição de caminhos:
        --pasta-pdfs  Pasta de origem: onde estão os arquivos .pdf (obrigatório).
        --output      Pasta de destino + nome do arquivo Excel (ex.: /home/user/saida.xlsx).
    """
    parser = argparse.ArgumentParser(
        description="Extrai dados de DANFE (PDF) em lote e exporta para Excel com uma aba por Destinatário.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Exemplos:
  python extrator_danfe.py --pasta-pdfs ./meus_pdfs --output consolidado.xlsx
  python extrator_danfe.py --pasta-pdfs /home/user/Downloads/NFs --output /tmp/saida_nf.xlsx
  python extrator_danfe.py --pasta-pdfs ./pdfs --output resultado.xlsx --debug
        """,
    )
    parser.add_argument(
        "--pasta-pdfs",
        required=True,
        metavar="PASTA_ORIGEM",
        help="Pasta contendo os arquivos .pdf a processar.",
    )
    parser.add_argument(
        "--output",
        default="consolidado_danfe.xlsx",
        metavar="ARQUIVO_XLSX",
        help="Caminho do arquivo Excel de saída (padrão: consolidado_danfe.xlsx).",
    )
    parser.add_argument(
        "--debug",
        action="store_true",
        help="Ativa logs detalhados (nível DEBUG).",
    )

    args = parser.parse_args()

    if args.debug:
        logging.getLogger().setLevel(logging.DEBUG)

    try:
        run_batch(pasta_pdfs=args.pasta_pdfs, output_path=args.output)
    except NotADirectoryError as e:
        logger.error("%s", e)
        raise SystemExit(1)
    except Exception as e:
        logger.error("Erro durante o processamento: %s", e, exc_info=True)
        raise SystemExit(1)


if __name__ == "__main__":
    main()
