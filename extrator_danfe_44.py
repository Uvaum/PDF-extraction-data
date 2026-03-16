"""
extrator_danfe_44.py
===================
Extrator de dados de DANFE no **layout modelo 44** (folha única, estrutura compacta).
Extrai as mesmas informações do extrator genérico, com padrões de regex e tabela
ajustados para o formato típico "DANFE 44 - NFe_...".

Estrutura esperada do PDF (exemplo):
- Cabeçalho: emitente (primeira linha), endereço, SÉRIE, Nº, CNPJ, CHAVE DE ACESSO
- Bloco DESTINATÁRIO/REMETENTE: NOME/RAZÃO SOCIAL, CNPJ/CPF, DATA DA EMISSÃO na mesma linha
- Tabela: COD. PROD, DESCRIÇÃO DOS PRODUTOS, NCM/SH, CFOP, QUANTIDADE, VALOR UNITÁRIO, VALOR TOTAL, ALÍQUOTA ICMS
- CÁLCULO DO IMPOSTO: BASE DE CÁLCULO DO ICMS, VALOR DO ICMS, VALOR TOTAL DA NOTA
- DADOS ADICIONAIS / RESERVADO AO FISCO

Uso (lote):
    python extrator_danfe_44.py --pasta-pdfs /caminho/para/pdfs --output resultado_44.xlsx

Arquivo único:
    python extrator_danfe_44.py --pdf "Pdfs/DANFE 44 - NFe_4113_Serie_6_CNPJ_01551272000908.pdf" --output saida.xlsx
"""

import re
import logging
import argparse
from pathlib import Path
from typing import Optional

import pdfplumber
import pandas as pd

# Reutiliza colunas, formatação e funções comuns do extrator genérico
from extrator_danfe import (
    COLUNAS_SAIDA,
    parse_currency,
    clean_spaces,
    build_dataframe,
    calculate_pis_cofins,
    export_multi_sheet,
    sanitize_sheet_name,
)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger(__name__)


# ---------------------------------------------------------------------------
# Extração de texto
# ---------------------------------------------------------------------------

def extract_full_text(pdf_path: str) -> str:
    """Extrai texto de todas as páginas do PDF (mesmo comportamento do extrator genérico)."""
    logger.info("Lendo texto bruto do PDF: %s", pdf_path)
    pages_text = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text(x_tolerance=2, y_tolerance=3) or ""
            pages_text.append(text)
    return "\n".join(pages_text)


def _search(pattern: str, text: str, group: int = 1, flags: int = re.IGNORECASE) -> str:
    """Busca regex e retorna o grupo capturado ou string vazia."""
    try:
        match = re.search(pattern, text, flags)
        if match:
            return clean_spaces(match.group(group))
    except Exception:
        pass
    return ""


# ---------------------------------------------------------------------------
# Extração de cabeçalho — layout DANFE 44
# ---------------------------------------------------------------------------

def extract_data_emissao_44(text: str) -> str:
    """Layout 44: 'NOME / RAZÃO SOCIAL CNPJ / CPF DATA DA EMISSÃO' na linha seguinte: '... 13/03/2020'."""
    # Linha com DATA DA EMISSÃO no cabeçalho e data no fim (DD/MM/AAAA)
    m = re.search(
        r"NOME\s*/\s*RAZ[AÃ]O\s+SOCIAL\s+CNPJ\s*/\s*CPF\s+DATA\s+DA\s+EMISS[AÃ]O\s*\n\s*[^\n]*?(\d{2}/\d{2}/\d{4})",
        text,
        re.IGNORECASE,
    )
    if m:
        return m.group(1)
    # DATA DA SAÍDA/ENTRADA na linha seguinte
    m = re.search(
        r"DATA\s+DA\s+SA[ÍI]DA\s*/\s*ENTRADA\s*\n\s*[^\n]*?(\d{2}/\d{2}/\d{4})",
        text,
        re.IGNORECASE,
    )
    if m:
        return m.group(1)
    m = re.search(r"\b(\d{2}/\d{2}/\d{4})\b", text)
    return m.group(1) if m else ""


def extract_numero_nf_44(text: str) -> str:
    """Layout 44: 'Nº: 4113' ou 'Nº 4113' ou 'NFE: 4113'."""
    for pattern in [
        r"N[ºo°]\s*:?\s*(\d+)",
        r"NFE\s*:\s*(\d+)",
        r"FOLHA\s+UNICA\s*\n.*?N[ºo°]\s*(\d+)",
    ]:
        result = _search(pattern, text)
        if result:
            return result.replace(".", "")
    return ""


def extract_emitente_44(text: str) -> str:
    """Layout 44: emitente é a primeira linha significativa após o título 'DANFE - DOCUMENTO AUXILIAR...'."""
    lines = text.split("\n")
    for line in lines:
        line = line.strip()
        # Pular título e linha de código de barras
        if "DANFE" in line and "DOCUMENTO AUXILIAR" in line:
            continue
        if "CÓDIGO DE BARRAS" in line or "CONTROLE DO FISCO" in line:
            continue
        # Primeira linha com aspecto de razão social (LTDA, S.A., etc.) e sem ser só sigla
        if len(line) > 8 and re.search(
            r"(LTDA|S\.?A\.?|EIRELI|ME\b|COMERCIO|INDUSTRIA)", line, re.IGNORECASE
        ):
            if "RECEBEMOS" not in line and "CHAVE" not in line and "CNPJ" not in line:
                return clean_spaces(line)
    return ""


def extract_uf_emitente_44(text: str) -> str:
    """Layout 44: 'CAMPINA GRANDE - PB' ou 'CIDADE - UF' na sequência do emitente (pode ser maiúsculas)."""
    # Cidade - UF (nome pode estar em maiúsculas no PDF)
    m = re.search(
        r"[A-ZÀÁÂÃÉÊÍÓÔÕÚÜ][a-zàáâãéêíóôõúüA-ZÀÁÂÃÉÊÍÓÔÕÚÜ\s]+[-–]\s*([A-Z]{2})\b",
        text,
    )
    if m:
        return m.group(1).upper()
    m = re.search(r"\bUF\s*[:\-]?\s*([A-Z]{2})\b", text, re.IGNORECASE)
    return m.group(1).upper() if m else ""


def _format_chave_44(chave: str) -> str:
    """Formata chave de 44 dígitos com espaço a cada 4."""
    if not chave or len(chave) < 44:
        return chave
    c = chave[:44].replace(" ", "")
    return " ".join(c[i : i + 4] for i in range(0, 44, 4))


def extract_chave_acesso_44(text: str) -> str:
    """Layout 44: chave na linha que contém CNPJ do emitente + 44 dígitos (evita pegar final do CNPJ)."""
    # Linha tipo: "01.551.272/0009-08 2520 0301 5512 7200 0908 5500 6000 0041 1317 3320 8442"
    # Capturar os 44 dígitos que vêm após o espaço (não o "08" do CNPJ): exige que comece com 25 (ano) ou 35 (ano)
    m = re.search(
        r"CNPJ\s+CHAVE\s+DE\s+ACESSO\s*\n\s*\d{2}\.\d{3}\.\d{3}/?\d{4}-?\d{2}\s+([\d\s]+)",
        text,
        re.IGNORECASE,
    )
    if m:
        chave = re.sub(r"\s+", "", m.group(1))[:44]
        if len(chave) >= 44:
            return _format_chave_44(chave)
    m = re.search(r"\b(\d{44})\b", text)
    if m:
        return _format_chave_44(m.group(1))
    return ""


def extract_cfop_44(text: str) -> str:
    """Layout 44: CFOP pode estar na tabela de produtos (ex: 6201) ou após NATUREZA DA OPERAÇÃO."""
    # Na tabela: "NCM/SH CFOP S.T." e linha "10059010 6201 0"
    m = re.search(
        r"DADOS\s+DO\s+PRODUTO\s*\n.*?NCM/SH\s+CFOP\s.*?\n\s*\d+\s+[^\n]+\s+(\d{4})\s",
        text,
        re.IGNORECASE | re.DOTALL,
    )
    if m:
        return m.group(1)
    m = re.search(r"NATUREZA\s+DA\s+OPERA[CÇ][AÃ]O\s*[^\n]*?(\d{4})", text, re.IGNORECASE)
    if m:
        return m.group(1)
    # Qualquer 4 dígitos 6xxx após bloco de produto
    m = re.search(r"\b(6\d{3})\b", text)
    return m.group(1) if m else ""


def extract_destinatario_44(text: str) -> str:
    """Layout 44: linha após 'NOME / RAZÃO SOCIAL CNPJ / CPF DATA DA EMISSÃO' contém nome + CNPJ + data."""
    m = re.search(
        r"NOME\s*/\s*RAZ[AÃ]O\s+SOCIAL\s+CNPJ\s*/\s*CPF\s+DATA\s+DA\s+EMISS[AÃ]O\s*\n\s*([^\n]+)",
        text,
        re.IGNORECASE,
    )
    if m:
        line = m.group(1).strip()
        # Remover CNPJ e data do fim para ficar só a razão social (ex: "BRASILIDER COMERCIO DE CEREAIS LTDA 35.631.562/0001-18 13/03/2020")
        line = re.sub(r"\s+\d{2}\.\d{3}\.\d{3}/?\d{4}-?\d{2}\s+\d{2}/\d{2}/\d{4}\s*$", "", line)
        return clean_spaces(line)
    return ""


def extract_cnpj_destinatario_44(text: str) -> str:
    """Layout 44: segundo CNPJ no texto (primeiro é emitente)."""
    all_cnpj = re.findall(r"\b(\d{2}\.?\d{3}\.?\d{3}/?\d{4}-?\d{2})\b", text)
    if len(all_cnpj) >= 2:
        return all_cnpj[1]
    if len(all_cnpj) == 1:
        return all_cnpj[0]
    return ""


def extract_uf_destinatario_44(text: str) -> str:
    """Layout 44: no bloco destinatário 'MUNICÍPIO ... UF INSCRIÇÃO' temos 'SIMAO DIAS ... SE 271676353'."""
    block = re.search(
        r"DESTINAT[AÁ]RIO.+?(?=FATURA|DADOS DO PRODUTO|CÁLCULO)",
        text,
        re.IGNORECASE | re.DOTALL,
    )
    if block:
        block = block.group(0)
        # Padrão UF seguido de número (IE)
        m = re.search(r"\b([A-Z]{2})\s+\d{6,}\b", block)
        if m:
            return m.group(1).upper()
        m = re.search(r"\bUF\s*[:\-]?\s*([A-Z]{2})\b", block, re.IGNORECASE)
        if m:
            return m.group(1).upper()
    return ""


def extract_ie_destinatario_44(text: str):
    """Layout 44: IE no bloco destinatário após 'UF INSCRIÇÃO ESTADUAL' (ex: 'SE 271676353'). Evita CEP (8 dígitos)."""
    block = re.search(
        r"DESTINAT[AÁ]RIO.+?(?=FATURA|DADOS DO PRODUTO|CÁLCULO)",
        text,
        re.IGNORECASE | re.DOTALL,
    )
    if block:
        block = block.group(0)
        # Preferir número que vem logo após "UF" no contexto de IE (não CEP)
        m = re.search(r"UF\s+INSCRI[CÇ][AÃ]O\s+ESTADUAL[^\n]*\n[^\n]*?[A-Z]{2}\s+(\d{6,9})\b", block, re.IGNORECASE)
        if m:
            raw = m.group(1).lstrip("0") or "0"
            try:
                return int(raw)
            except ValueError:
                return m.group(1)
        # Último "UF NNNNNN" no bloco (IE 6–9 dígitos; evita telefone 10+ e CEP)
        matches = list(re.finditer(r"\b([A-Z]{2})\s+(\d{6,9})\b", block))
        for match in reversed(matches):
            if len(match.group(2)) <= 9:  # IE típica (evita telefone 10 dígitos)
                raw = match.group(2).lstrip("0") or "0"
                try:
                    return int(raw)
                except ValueError:
                    return match.group(2)
    return ""


def extract_infos_complementares_44(text: str) -> str:
    """Layout 44: texto após 'RESERVADO AO FISCO' até RECEBI ou fim."""
    m = re.search(
        r"RESERVADO\s+AO\s+FISCO\s*\n?(.+?)(?=RECEBI|DATA DO RECEBIMENTO|FOLHA ÚNICA|$)",
        text,
        re.IGNORECASE | re.DOTALL,
    )
    if m:
        result = re.sub(r"\s+", " ", m.group(1).strip())
        if len(result) > 5:
            return result
    return ""


def extract_valor_total_44(text: str) -> float:
    """Layout 44: 'VALOR TOTAL DA NOTA' na mesma linha ou próxima com valor."""
    m = re.search(
        r"VALOR\s+TOTAL\s+DA\s+NOTA\s*[:\-]?\s*([\d.,]+)",
        text,
        re.IGNORECASE,
    )
    if m:
        v = parse_currency(m.group(1))
        if v > 0:
            return v
    m = re.search(
        r"VALOR\s+TOTAL\s+DOS\s+PRODUTOS\s*\n?[^\d]*([\d.,]+)",
        text,
        re.IGNORECASE,
    )
    if m:
        v = parse_currency(m.group(1))
        if v > 0:
            return v
    return 0.0


def extract_header_44(pdf_path: str) -> dict:
    """Extrai todos os campos de cabeçalho do DANFE 44."""
    logger.info("Extraindo cabeçalho (layout DANFE 44)...")
    text = extract_full_text(pdf_path)

    extractors = {
        "DATA": extract_data_emissao_44,
        "Nº NF": extract_numero_nf_44,
        "EMITENTE": extract_emitente_44,
        "UF_EMITENTE": extract_uf_emitente_44,
        "CHAVE DE ACESSO": extract_chave_acesso_44,
        "CFOP": extract_cfop_44,
        "DESTINATÁRIO / REMETENTE": extract_destinatario_44,
        "CNPJ": extract_cnpj_destinatario_44,
        "UF_DESTINATARIO": extract_uf_destinatario_44,
        "IE": extract_ie_destinatario_44,
        "INFOS COMPLEMENTARES": extract_infos_complementares_44,
        "_VALOR_TOTAL": extract_valor_total_44,
    }

    header = {}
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
# Extração da tabela de produtos — layout DANFE 44
# ---------------------------------------------------------------------------

def _normalize_header_col(col: str) -> str:
    """Normaliza nome de coluna para comparação."""
    if not col:
        return ""
    col = re.sub(r"\s+", " ", str(col)).strip().upper()
    for old, new in [("Á", "A"), ("É", "E"), ("Í", "I"), ("Ó", "O"), ("Ú", "U"), ("Ç", "C")]:
        col = col.replace(old, new)
    return col


def _find_col_index(headers: list, keywords: list[str]) -> int:
    """Retorna o índice da coluna cujo cabeçalho contém uma das palavras-chave."""
    for kw in keywords:
        kw_norm = _normalize_header_col(kw)
        for i, h in enumerate(headers):
            if kw_norm in _normalize_header_col(str(h)):
                return i
    return -1


def extract_items_44(pdf_path: str) -> list[dict]:
    """
    Extrai itens da tabela de produtos do DANFE 44.
    Cabeçalhos típicos: COD. PROD, DESCRIÇÃO DOS PRODUTOS, NCM/SH, CFOP, QUANTIDADE, VALOR UNITÁRIO, VALOR TOTAL, ALÍQUOTA ICMS.
    BC_ICMS e VL_ICMS vêm do bloco CÁLCULO DO IMPOSTO (totais da nota); para um único item são aplicados ao item.
    """
    logger.info("Extraindo tabela de produtos (layout 44)...")
    items = []
    text = extract_full_text(pdf_path)

    # Valores totais da nota para atribuir ao item quando houver só um
    bc_total = 0.0
    vl_icms_total = 0.0
    m_bc = re.search(
        r"BASE\s+DE\s+C[ÁA]LCULO\s+DO\s+ICMS\s+([\d.,]+)",
        text,
        re.IGNORECASE,
    )
    if m_bc:
        bc_total = parse_currency(m_bc.group(1))
    m_icms = re.search(
        r"VALOR\s+DO\s+ICMS\s+([\d.,]+)",
        text,
        re.IGNORECASE,
    )
    if m_icms:
        vl_icms_total = parse_currency(m_icms.group(1))

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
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
                tables = page.extract_tables(
                    table_settings={
                        "vertical_strategy": "text",
                        "horizontal_strategy": "text",
                        "snap_tolerance": 5,
                    }
                )

            for table in tables or []:
                if not table or len(table) < 2:
                    continue

                # Cabeçalho: COD. PROD, DESCRIÇÃO DOS PRODUTOS, NCM/SH, CFOP, QUANTIDADE, VALOR UNITÁRIO, VALOR TOTAL, ALÍQUOTA
                header_row_idx = None
                for row_idx, row in enumerate(table):
                    row_text = " ".join(_normalize_header_col(str(c or "")) for c in row)
                    if ("NCM" in row_text or "SH" in row_text) and (
                        "DESCRI" in row_text or "PRODUTO" in row_text
                    ) and ("QUANTIDADE" in row_text or "VALOR" in row_text):
                        header_row_idx = row_idx
                        break

                if header_row_idx is None:
                    continue

                col_headers = [str(c or "").strip() for c in table[header_row_idx]]
                idx_produto = _find_col_index(
                    col_headers,
                    ["DESCRIÇÃO DOS PRODUTOS", "DESCRICAO", "PRODUTO", "SERVICO"],
                )
                idx_ncm = _find_col_index(col_headers, ["NCM", "NCM/SH", "SH"])
                idx_qtd = _find_col_index(col_headers, ["QUANTIDADE", "QTD", "QDE"])
                idx_unit = _find_col_index(
                    col_headers,
                    ["VALOR UNITÁRIO", "VALOR UNIT", "VL UNIT", "UNIT"],
                )
                idx_vl_total = _find_col_index(col_headers, ["VALOR TOTAL", "VL TOTAL"])
                idx_bc = _find_col_index(
                    col_headers,
                    ["BASE DE CÁLCULO", "BC ICMS", "VBC"],
                )
                idx_vl_icms = _find_col_index(
                    col_headers,
                    ["VALOR DO ICMS", "VL ICMS", "V ICMS"],
                )
                idx_aliq = _find_col_index(
                    col_headers,
                    ["ALÍQUOTA", "ALIQ", "% ICMS", "ICMS %"],
                )

                def safe_get(row: list, idx: int) -> str:
                    if idx < 0 or idx >= len(row):
                        return ""
                    return str(row[idx] or "").strip()

                for row in table[header_row_idx + 1 :]:
                    if not row or all(c is None or str(c).strip() == "" for c in row):
                        continue

                    produto = safe_get(row, idx_produto)
                    skip = [
                        "DESCRICAO", "PRODUTO", "TOTAL", "SUB-TOTAL",
                        "CÁLCULO", "TRANSPORTE", "DADOS",
                    ]
                    if not produto or any(
                        s in _normalize_header_col(produto) for s in skip
                    ):
                        continue

                    aliq_raw = safe_get(row, idx_aliq)
                    if aliq_raw and re.match(r"^\d+(?:[.,]\d+)?$", aliq_raw):
                        aliq_val = parse_currency(aliq_raw)
                        aliq_icms = (
                            (aliq_val / 100.0)
                            if 1 <= aliq_val <= 100
                            else aliq_val
                        )
                    else:
                        aliq_icms = parse_currency(aliq_raw) if aliq_raw else 0.0

                    bc = parse_currency(safe_get(row, idx_bc))
                    vl_icms = parse_currency(safe_get(row, idx_vl_icms))
                    # Se a tabela não trouxer BC/VL ICMS por item, usar totais da nota quando for o único item
                    if bc == 0 and vl_icms == 0 and bc_total and vl_icms_total and len(items) == 0:
                        bc = bc_total
                        vl_icms = vl_icms_total

                    item = {
                        "Produto": produto,
                        "NCM": safe_get(row, idx_ncm),
                        "QTD": parse_currency(safe_get(row, idx_qtd)),
                        "VL UNITÁRIO": parse_currency(safe_get(row, idx_unit)),
                        "BC_ICMS": bc,
                        "VL_ICMS": vl_icms,
                        "ALÍQ_ICMS": aliq_icms,
                    }
                    items.append(item)
                    logger.info("  Item: %s", produto[:60])

    # Fallback: linha de produto no texto (ex: "31110501 MILHO EM GRAO 10059010 6201 0 KG 37.800,0000 0,902 34.084,26 12 0 0,00")
    if not items:
        logger.warning("Tentando fallback por regex no texto...")
        # Linha de dados após "DADOS DO PRODUTO" / "COD. PROD DESCRIÇÃO": cod desc NCM CFOP ST UNID qtd vl_unit vl_total aliq ...
        pattern = re.compile(
            r"(?:DADOS\s+DO\s+PRODUTO|COD\.\s*PROD\s+DESCRI[CÇ][AÃ]O\s+.*?)\s*\n\s*"
            r"(\d+)\s+"  # cod
            r"(.{5,80}?)\s+"
            r"(\d{8})\s+"  # NCM
            r"\d{4}\s+"  # CFOP
            r"\d+\s+\w+\s+"  # ST UNID
            r"([\d.,]+)\s+"  # QTD
            r"([\d.,]+)\s+"  # VL UNIT
            r"([\d.,]+)\s+"  # VL TOTAL
            r"(\d+)\s+(?:\d+\s+)?[\d.,]+",  # alíq e resto (VALOR IPI)
            re.MULTILINE | re.IGNORECASE,
        )
        for m in pattern.finditer(text):
            try:
                aliq = int(m.group(7))
                aliq_icms = (aliq / 100.0) if 1 <= aliq <= 100 else float(aliq)
                items.append({
                    "Produto": clean_spaces(m.group(2)),
                    "NCM": m.group(3),
                    "QTD": parse_currency(m.group(4)),
                    "VL UNITÁRIO": parse_currency(m.group(5)),
                    "BC_ICMS": bc_total,
                    "VL_ICMS": vl_icms_total,
                    "ALÍQ_ICMS": aliq_icms,
                })
            except Exception:
                continue
        # Fallback mais permissivo: qualquer linha com 8dig desc 8dig 4dig ... qtd vl_unit vl_total aliq
        if not items:
            pattern2 = re.compile(
                r"(\d{6,8})\s+(.{5,80}?)\s+(\d{8})\s+\d{4}\s+\d+\s+\w+\s+"
                r"([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)\s+(\d+)\s+",
                re.MULTILINE,
            )
            for m in pattern2.finditer(text):
                try:
                    aliq = int(m.group(7))
                    aliq_icms = (aliq / 100.0) if 1 <= aliq <= 100 else float(aliq)
                    items.append({
                        "Produto": clean_spaces(m.group(2)),
                        "NCM": m.group(3),
                        "QTD": parse_currency(m.group(4)),
                        "VL UNITÁRIO": parse_currency(m.group(5)),
                        "BC_ICMS": bc_total,
                        "VL_ICMS": vl_icms_total,
                        "ALÍQ_ICMS": aliq_icms,
                    })
                except Exception:
                    continue

    logger.info("Total de itens (layout 44): %d", len(items))
    return items


# ---------------------------------------------------------------------------
# Processamento e lote
# ---------------------------------------------------------------------------

def process_single_danfe_44(pdf_path: str) -> Optional[pd.DataFrame]:
    """Processa um único PDF no layout DANFE 44 e retorna DataFrame ou None."""
    try:
        path = Path(pdf_path).resolve()
        if not path.exists():
            logger.warning("Arquivo não encontrado: %s", pdf_path)
            return None
        pdf_path = str(path)

        header = extract_header_44(pdf_path)
        items = extract_items_44(pdf_path)
        total_nota = header.pop("_VALOR_TOTAL", 0.0)
        pis, cofins = calculate_pis_cofins(total_nota)
        df = build_dataframe(header, items, pis, cofins)

        if df.empty:
            logger.warning("Nenhum dado extraído de: %s", path.name)
            return None
        return df
    except Exception as e:
        logger.error("Erro ao processar [%s]: %s", Path(pdf_path).name if pdf_path else "?", e)
        return None


def run_batch_44(pasta_pdfs: str, output_path: str) -> None:
    """Processa em lote todos os PDFs da pasta (considerados como layout 44) e gera Excel multi-abas."""
    from tqdm import tqdm

    pasta = Path(pasta_pdfs).resolve()
    if not pasta.is_dir():
        raise NotADirectoryError(f"Pasta não encontrada ou inválida: {pasta}")

    pdf_files = sorted(pasta.glob("*.pdf")) + sorted(pasta.glob("*.PDF"))
    if not pdf_files:
        logger.warning("Nenhum arquivo .pdf em: %s", pasta)
        return

    logger.info("DANFE 44 — processamento em lote | Pasta: %s | Saída: %s", pasta, output_path)
    list_dfs = []
    for pdf_path in tqdm(pdf_files, desc="Processando PDFs", unit="arquivo"):
        try:
            df = process_single_danfe_44(str(pdf_path))
            if df is not None:
                list_dfs.append(df)
        except Exception as e:
            logger.error("Falha [%s]: %s", pdf_path.name, e)

    if not list_dfs:
        logger.warning("Nenhum DANFE 44 válido extraído.")
        return

    df_consolidado = pd.concat(list_dfs, ignore_index=True)
    export_multi_sheet(df_consolidado, output_path)
    logger.info("Concluído. PDFs: %d | Linhas: %d | Saída: %s", len(list_dfs), len(df_consolidado), output_path)


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Extrator de DANFE no layout modelo 44 (mesma estrutura de dados, padrões específicos).",
    )
    parser.add_argument("--pasta-pdfs", metavar="PASTA", help="Pasta com arquivos .pdf a processar (lote).")
    parser.add_argument("--pdf", metavar="ARQUIVO", help="Arquivo PDF único a processar.")
    parser.add_argument("--output", "-o", default="consolidado_danfe_44.xlsx", help="Arquivo Excel de saída.")
    parser.add_argument("--debug", action="store_true", help="Log em nível DEBUG.")
    args = parser.parse_args()

    if args.debug:
        logging.getLogger().setLevel(logging.DEBUG)

    if args.pdf:
        # Modo arquivo único: exportar uma planilha
        from extrator_danfe import export_to_excel
        df = process_single_danfe_44(args.pdf)
        if df is not None:
            export_to_excel(df, args.output)
            logger.info("Arquivo único exportado: %s", args.output)
        else:
            raise SystemExit(1)
    elif args.pasta_pdfs:
        try:
            run_batch_44(pasta_pdfs=args.pasta_pdfs, output_path=args.output)
        except NotADirectoryError as e:
            logger.error("%s", e)
            raise SystemExit(1)
    else:
        parser.error("Informe --pasta-pdfs ou --pdf.")


if __name__ == "__main__":
    main()
