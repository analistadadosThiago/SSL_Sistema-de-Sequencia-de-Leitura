"""
Processador CEMIG — Seqüência de Leitura Executada -> Matriz_ControleDeSequenciaLeitura.xlsx
Replica fielmente as 3 macros VBA:
  - Etapa 1: ParteUm_Tratamento (Ctrl+Shift+F)
  - Etapa 2: ParteDois_UlMatr (Ctrl+Shift+T)
  - Etapa 3: ParteTrês_RelatórioFinal (Ctrl+Shift+V)

Saída com as 17 colunas exatas:
  INSTALAÇÃO, MEDIDOR, REGISTRO, RZ_UL_LV, MATRÍCULA, COD, DATA (dd/mm/aaaa),
  HORA, ENDEREÇO, Leit. Anterior, Leit. Executada, CONSUMO,
  NOSB´IMPEDIMENTO, DIGITAÇÃO, CONSISTÊNCIA, NOSB´SIMULAÇÃO, FOTOS.
Ordenado por Leiturista (MATRÍCULA) -> DATA -> HORA crescentes.
"""

from __future__ import annotations

import io
import re
import unicodedata
import zipfile
from dataclasses import dataclass, field
from datetime import datetime, timedelta
from typing import Any, Optional
from xml.sax.saxutils import escape as xml_escape

import openpyxl
import pandas as pd
try:
    import pdfplumber
except ImportError:  # pragma: no cover
    pdfplumber = None  # type: ignore[assignment]
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

DEFAULT_ALLOWED_LEITURISTAS: list[str] = [
    "Leiturista: 4MW",
    "Leiturista: 4NI",
    "Leiturista: 51O",
    "Leiturista: 56A",
    "Leiturista: 58A",
    "Leiturista: 5GL",
    "Leiturista: 5HL",
    "Leiturista: 5IL",
    "Leiturista: 5JL",
    "Leiturista: 5LL",
    "Leiturista: 5UL",
    "Leiturista: 5ZP",
    "Leiturista: 80J",
    "Leiturista: 80L",
    "Leiturista: 89O",
]

FINAL_HEADERS: list[str] = [
    "INSTALAÇÃO",
    "MEDIDOR",
    "REGISTRO",
    "RZ_UL_LV",
    "UL",
    "MATRÍCULA",
    "TIPO",
    "COD",
    "DATA",
    "HORA",
    "ENDEREÇO",
    "Leit. Anterior",
    "Leit. Executada",
    "CONSUMO",
    "NOSB´IMPEDIMENTO",
    "DIGITAÇÃO",
    "Apres.",
    "CONSISTÊNCIA",
    "NOSB´SIMULAÇÃO",
    "FOTOS",
]

CONTROLE_HORARIO_HEADERS: list[str] = [
    "Matricula",
    "Data",
    "Hora inicial",
    "Hora Final",
    "Tempo de Serviço",
]

RELATORIO_GERAL_HEADERS: list[str] = [
    "INSTALAÇÃO",
    "MEDIDOR",
    "REG.",
    "RZ UL LV",
    "UL",
    "Foto?",
    "Tipo",
    "MATR",
    "NL",
    "DATA",
    "HORA",
    "ENDEREÇO",
    "ANTERIOR",
    "ATUAL",
    "CONSUMO",
    "IMPEDIMENTO",
    "SIMULAÇÃO",
    "DIG",
    "CNA",
    "CONSISTENCIA",
]


def _is_excluded_extra_col(header_name: str) -> bool:
    norm = _norm(header_name).rstrip(".").strip()
    return norm in ("c", "a exec", "exec", "leiturista")


def normalize_apres_value(raw: str) -> str:
    return "00" if str(raw or "").strip() == "00" else "N00"


def extract_ul_from_rz_ul_lv(rz_ul_lv: str) -> str:
    """
    Regra da coluna UL (a partir de RZ_UL_LV):
    - Extrair do 3º ao 6º caractere contando da esquerda para a direita:
      substring(RZ_UL_LV, 3, 4) em base 1 (índices 2..5 em base 0);
    - Contabilizar zeros à esquerda normalmente (não ignorar zeros iniciais);
    - Se tiver menos de 6 caracteres, pegar do 3º caractere até o final.
    """
    clean = str(rz_ul_lv or "").strip()
    if len(clean) < 3:
        return ""
    return clean[2:6]


def classify_tipo_from_rz_ul_lv(rz_ul_lv: str) -> str:
    """
    Classificação da coluna TIPO pelos 2 últimos dígitos de RZ_UL_LV:
    - 00 a 79 -> "Urbano"
    - 80 a 89 -> "Povoado"
    - 90 a 99 -> "Rural"
    - Vazio ou inválido -> ""
    """
    digits = re.sub(r"\D", "", rz_ul_lv or "")
    if len(digits) < 2:
        return ""
    last_two = int(digits[-2:])
    if last_two <= 79:
        return "Urbano"
    if last_two <= 89:
        return "Povoado"
    return "Rural"


class CemigValidationError(ValueError):
    """Erro claro de validação quando a planilha de entrada não segue o layout CEMIG."""


class PdfConversionError(CemigValidationError):
    """Erro claro de validação/conversão quando o arquivo PDF não possui tabela extraível ou não segue o layout esperado."""


_REQUIRED_MATRIZ_PDF_HEADERS: list[tuple[str, tuple[str, ...]]] = [
    ("Unidade", ("unidade",)),
    ("Medidor", ("medidor",)),
    ("T. Reg", ("t. reg", "t.reg", "t reg")),
    ("OC", ("oc",)),
    ("Data", ("data",)),
    ("Hora", ("hora",)),
    ("Leit. Ant.", ("leit. ant", "leit ant")),
    ("Leit. Exec", ("leit. exec", "leit exec")),
    ("Qtd Dig.", ("qtd dig", "qtd. dig")),
    ("Apres.", ("apres.", "apres")),
]


def _is_pdf_bytes(file_bytes: bytes, filename: str = "") -> bool:
    if filename.lower().strip().endswith(".pdf"):
        return True
    return len(file_bytes) >= 5 and file_bytes[:5] == b"%PDF-"


def _extract_pdf_tables_with_pdfplumber(
    pdf_bytes: bytes, filename: str
) -> tuple[list[list[list[str]]], list[list[list[tuple[float, str]]]]]:
    if not pdf_bytes:
        raise PdfConversionError(
            f"Arquivo PDF vazio (0 bytes): {filename}. Envie um arquivo .pdf válido."
        )
    if not pdf_bytes[:5].startswith(b"%PDF-"):
        raise PdfConversionError(
            f"O arquivo enviado ({filename}) não possui assinatura %PDF- válida."
        )
    if pdfplumber is None:
        raise PdfConversionError(
            "Biblioteca pdfplumber não instalada no ambiente Python para conversão de PDF."
        )
    table_grids: list[list[list[str]]] = []
    page_token_rows: list[list[list[tuple[float, str]]]] = []
    total_text_chars = 0
    total_images = 0

    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            for page in pdf.pages:
                total_images += len(getattr(page, "images", []) or [])
                words = page.extract_words(keep_blank_chars=False, use_text_flow=False) or []
                for w in words:
                    total_text_chars += len((w.get("text") or "").strip())

                raw_tables = page.extract_tables() or []
                for tbl in raw_tables:
                    cleaned_tbl = [
                        [(cell or "").replace("\n", " ").strip() for cell in row]
                        for row in tbl
                        if row and any((cell or "").strip() for cell in row)
                    ]
                    if cleaned_tbl:
                        table_grids.append(cleaned_tbl)

                # Agrupar words por linha Y para fallback e mapeamento posicional do relatório CEMIG
                sorted_words = sorted(words, key=lambda w: (round(float(w["top"]), 1), float(w["x0"])))
                row_buckets: list[dict[str, Any]] = []
                for w in sorted_words:
                    top = float(w["top"])
                    txt = (w.get("text") or "").strip()
                    if not txt:
                        continue
                    if row_buckets and abs(row_buckets[-1]["y"] - top) <= 3.0:
                        row_buckets[-1]["items"].append(w)
                    else:
                        row_buckets.append({"y": top, "items": [w]})

                rows_tokens: list[list[tuple[float, str]]] = []
                for bkt in row_buckets:
                    items = sorted(bkt["items"], key=lambda w: float(w["x0"]))
                    merged: list[list[Any]] = []
                    for it in items:
                        x0 = float(it["x0"])
                        x1 = float(it["x1"])
                        txt = (it.get("text") or "").strip()
                        if merged and (x0 - merged[-1][1]) <= 3.8:
                            merged[-1][2] = f"{merged[-1][2]} {txt}".strip()
                            merged[-1][1] = max(merged[-1][1], x1)
                        else:
                            merged.append([x0, x1, txt])
                    rows_tokens.append([(m[0], m[2]) for m in merged])
                if rows_tokens:
                    page_token_rows.append(rows_tokens)
    except PdfConversionError:
        raise
    except Exception as exc:
        raise PdfConversionError(
            f"Não foi possível extrair a tabela do PDF ({filename}): {exc}"
        ) from exc

    if total_text_chars == 0:
        if total_images > 0:
            raise PdfConversionError(
                "Não foi possível extrair a tabela do PDF. Verifique se o PDF contém uma tabela de texto (não escaneada). Para PDFs escaneados, realize OCR antes da importação."
            )
        raise PdfConversionError(
            "Não foi possível extrair a tabela do PDF. Verifique se o PDF contém uma tabela de texto (não escaneada)."
        )

    return table_grids, page_token_rows


def _extract_matriz_pdf_to_010_grid(
    pdf_bytes: bytes, filename: str = "Matriz.pdf"
) -> list[list[str]]:
    print(f"[PDF] Arquivo: {filename}, {len(pdf_bytes)} bytes, card: matriz")
    _, page_token_rows = _extract_pdf_tables_with_pdfplumber(pdf_bytes, filename)
    all_lines = [
        " ".join(txt for _, txt in row)
        for page_rows in page_token_rows
        for row in page_rows
    ]
    full_norm = _norm(" | ".join(all_lines))
    for _, aliases in _REQUIRED_MATRIZ_PDF_HEADERS:
        if not any(al in full_norm for al in aliases):
            raise PdfConversionError(
                "O PDF enviado não parece ser o relatório 'Seqüência de Leitura Executada' da CEMIG."
            )

    anchors: dict[int, float] = {}
    for page_rows in page_token_rows:
        for row in page_rows:
            joined = _norm(" ".join(t for _, t in row))
            if not (
                ("unidade" in joined and "medidor" in joined)
                or ("cliente" in joined and "endereco" in joined)
                or "consumidora" in joined
            ):
                continue
            for x, tok in row:
                nt = _norm(tok).rstrip(":").strip()
                mapping = {
                    "unidade": 0, "consumidora": 0, "cliente": 0,
                    "medidor": 1, "t. reg": 2, "t.reg": 2, "t reg": 2,
                    "oc": 3, "c": 4, "data": 5, "hora": 6, "endereco": 6,
                    "a exec.": 7, "a exec": 7, "exec.": 8, "exec": 8,
                    "imp.": 11, "imp": 11, "apres.": 12, "apres": 12,
                    "qtd dig.": 12, "qtd dig": 12, "qtd. dig.": 12,
                }
                if nt in mapping and mapping[nt] not in anchors:
                    anchors[mapping[nt]] = x
                elif nt in ("data leitura", "dt.", "dt") and 5 not in anchors:
                    anchors[5] = x
                elif nt in ("data hora", "data/hora"):
                    anchors.setdefault(5, x)
                    anchors.setdefault(6, x + 48)
                elif nt.startswith("leit. ant") or nt.startswith("leit ant"):
                    anchors.setdefault(9, x)
                elif nt.startswith("leit. exec") or nt.startswith("leit exec"):
                    anchors.setdefault(10, x)

    if len(anchors) < 6:
        raise PdfConversionError(
            "O PDF enviado não parece ser o relatório 'Seqüência de Leitura Executada' da CEMIG."
        )

    anchor_items = sorted(anchors.items(), key=lambda kv: kv[1])

    def closest_col(x: float) -> int:
        return min(anchor_items, key=lambda kv: abs(x - kv[1]))[0]

    grid: list[list[str]] = []
    for page_rows in page_token_rows:
        for row in page_rows:
            out_row = [""] * 13
            joined = _norm(" ".join(t for _, t in row))
            if (
                "cemig distribuicao" in joined
                or "sequencia de leitura executada" in joined
                or joined.startswith("unidade de leitura")
                or joined.startswith("leiturista")
                or "tipo de leitura" in joined
                or joined.startswith("data inicio")
                or "data termino" in joined
                or joined.startswith("contrato")
                or ("contrato" in joined and "mes/ano" in joined)
            ):
                left_tokens = []
                for _, txt in row:
                    if re.match(r"^pag\.\s*\d+/\d+", _norm(txt)):
                        out_row[11] = txt
                    else:
                        left_tokens.append(txt)
                left_txt = " ".join(left_tokens).strip()
                ul_m = re.search(r"Unidade\s+de\s+Leitura:\s*([^\s]+)", left_txt, re.I)
                leit_m = re.search(r"Leiturista:\s*([^\s]+)", left_txt, re.I)
                if ul_m and joined.startswith("unidade de leitura"):
                    out_row[0] = f"Unidade de Leitura: {ul_m.group(1)}"
                elif leit_m and joined.startswith("leiturista"):
                    out_row[0] = f"Leiturista: {leit_m.group(1)}"
                elif left_txt:
                    out_row[0] = left_txt
                if any(c != "" for c in out_row):
                    grid.append(out_row)
                continue

            if "unidade" in joined and "medidor" in joined:
                grid.append([
                    "Unidade", "Medidor", "T. Reg", "OC", "C", "Data",
                    "Hora", "A Exec.", "Exec.", "Leit. Ant.", "Leit. Exec", "Imp.", "Apres.",
                ])
                continue
            if joined == "consumidora":
                out_row[0] = "Consumidora"
                grid.append(out_row)
                continue
            if "cliente" in joined and "endereco" in joined:
                out_row[0] = "Cliente"
                out_row[6] = "Endereço"
                out_row[12] = "Qtd Dig."
                grid.append(out_row)
                continue

            mapped = [(closest_col(x), txt) for x, txt in row]
            has_med = 1 in anchors and any(c == 1 and t.strip() != "" for c, t in mapped)
            has_treg = 2 in anchors and any(c == 2 and t.strip() != "" for c, t in mapped)
            for col_idx, txt in mapped:
                target_col = col_idx
                if (
                    has_med
                    and has_treg
                    and target_col in (4, 6)
                    and (
                        re.match(r"^\d{1,2}[/\-.]\d{1,2}[/\-.]\d{2,4}$", txt.strip())
                        or re.match(r"^\d{4}[/\-]\d{1,2}[/\-]\d{1,2}$", txt.strip())
                    )
                    and not out_row[5]
                ):
                    target_col = 5
                out_row[target_col] = f"{out_row[target_col]} {txt}".strip() if out_row[target_col] else txt
            if any(c != "" for c in out_row):
                grid.append(out_row)

    matriz_cols = [
        "Unidade", "Medidor", "T. Reg", "OC", "C", "Data", "Hora",
        "A Exec.", "Exec.", "Leit. Ant.", "Leit. Exec", "Imp.", "Apres.",
    ]
    print(f"[PDF] Tabelas extraídas: {len(page_token_rows)}")
    print(f"[PDF] Linhas iniciais: {len(grid)}, colunas: {matriz_cols}")
    print("[PDF] Rotina VBA equivalente aplicada: layout_010_matriz")
    print(f"[PDF] Linhas finais: {len(grid)}, colunas: {matriz_cols}")
    return grid


def _extract_aux_pdf_raw_grid(
    pdf_bytes: bytes, kind: str, filename: str
) -> list[list[str]]:
    print(f"[PDF] Arquivo: {filename}, {len(pdf_bytes)} bytes, card: {kind}")
    try:
        table_grids, page_token_rows = _extract_pdf_tables_with_pdfplumber(pdf_bytes, filename)

        raw_rows: list[list[str]] = []
        if table_grids:
            for tbl in table_grids:
                raw_rows.extend(tbl)
            tables_count = len(table_grids)
        else:
            # Alinhar âncoras X globalmente entre todas as páginas sem borda
            all_rows = [row for page_rows in page_token_rows for row in page_rows]
            anchors_x: list[float] = []
            for row in all_rows:
                for x, _ in row:
                    if not anchors_x or all(abs(x - ax) > 6.5 for ax in anchors_x):
                        anchors_x.append(x)
            anchors_x.sort()
            if len(anchors_x) >= 2:
                for row in all_rows:
                    cells = [""] * len(anchors_x)
                    for x, txt in row:
                        idx = min(range(len(anchors_x)), key=lambda i: abs(x - anchors_x[i]))
                        cells[idx] = f"{cells[idx]} {txt}".strip() if cells[idx] else txt
                    if any(c != "" for c in cells):
                        raw_rows.append(cells)
            elif kind in ("consistencia", "fotos"):
                for row in all_rows:
                    line_txt = " ".join(txt.strip() for _, txt in row if txt.strip()).strip()
                    if line_txt:
                        raw_rows.append([line_txt])
            tables_count = len(page_token_rows)

        raw_max_cols = max((len(r) for r in raw_rows), default=0)
        looks_like_single_col_aux = (
            kind in ("consistencia", "fotos")
            and len(raw_rows) > 0
            and any(re.search(r"\bmedidor\b|[A-Za-z]{3}\s*\d{6,12}", " ".join(r), re.I) for r in raw_rows)
        )
        if not raw_rows or (raw_max_cols < 2 and not looks_like_single_col_aux):
            raise PdfConversionError(
                "A tabela do PDF não pôde ser lida corretamente. Verifique se o PDF contém uma tabela de texto com pelo menos 2 colunas."
            )

        max_cols = max(raw_max_cols, 2)
        initial_cols = [f"Col{i + 1}" for i in range(max_cols)]
        print(f"[PDF] Tabelas extraídas: {tables_count}")
        print(f"[PDF] Linhas iniciais: {len(raw_rows)}, colunas: {initial_cols}")
        return [r + [""] * (max_cols - len(r)) for r in raw_rows]
    except PdfConversionError:
        raise
    except Exception as exc:
        raise PdfConversionError(
            f"A tabela do PDF não pôde ser lida corretamente. Detalhe ({filename}): {exc}"
        ) from exc


def _extract_aux_pdf_to_pair_grid(
    pdf_bytes: bytes, kind: str, filename: str
) -> list[list[str]]:
    raw_rows = _extract_aux_pdf_raw_grid(pdf_bytes, kind, filename)
    df = pd.DataFrame(raw_rows, dtype=str).fillna("")
    rows_before = len(df)

    if kind == "consistencia":
        print("[PDF] Rotina VBA equivalente aplicada: Sub Consistencia()")
        if df.shape[1] > 0:
            df = df.drop(df.columns[0], axis=1)
        if df.shape[1] > 1:
            df = df.drop(df.columns[1 : min(10, df.shape[1])], axis=1)
        if df.shape[1] > 2:
            df = df.drop(df.columns[2 : min(5, df.shape[1])], axis=1)
        if len(df) >= 4:
            df = df.drop(df.index[2:4]).reset_index(drop=True)
        df = df.drop_duplicates(keep="first").reset_index(drop=True)
        df = df.iloc[:, :2] if df.shape[1] >= 2 else df
    elif kind == "nosb":
        print("[PDF] Rotina VBA equivalente aplicada: Sub nosb()")
        if df.shape[1] > 0:
            df = df.drop(df.columns[0], axis=1)
        if df.shape[1] > 1:
            df = df.drop(df.columns[1 : min(7, df.shape[1])], axis=1)
        if df.shape[1] > 2:
            df = df.drop(df.columns[2:3], axis=1)
        df = df.drop_duplicates(keep="first").reset_index(drop=True)
        df = df.iloc[:, :2] if df.shape[1] >= 2 else df
    else:
        print("[PDF] Rotina VBA equivalente aplicada: Sub Fotos()")
        if df.shape[1] > 0:
            df = df.drop(df.columns[0], axis=1)
        if df.shape[1] > 1:
            df = df.drop(df.columns[1 : min(10, df.shape[1])], axis=1)
        df = df.iloc[:, :2] if df.shape[1] >= 2 else df
        pairs = []
        ok_count = 0
        for idx, row_vals in enumerate(df.values.tolist()):
            col_a = str(row_vals[0]).strip() if len(row_vals) > 0 else ""
            col_b = str(row_vals[1]).strip() if len(row_vals) > 1 else ""
            if not col_a:
                continue
            if idx == 0 and _is_aux_header_row(col_a, col_b):
                pairs.append([col_a, col_b or "Fotos"])
            else:
                pairs.append([col_a, "OK"])
                ok_count += 1
        df = pd.DataFrame(pairs, dtype=str)

    out_rows = [
        [str(row[0]).strip() if len(row) > 0 else "", str(row[1]).strip() if len(row) > 1 else ""]
        for row in df.values.tolist()
        if (len(row) > 0 and str(row[0]).strip()) or (len(row) > 1 and str(row[1]).strip())
    ]

    if kind == "consistencia":
        print(
            f"[PDF-Consistencia] linhas antes: {rows_before}, linhas depois: {len(out_rows)}, colunas: [A,B], destino: Filtros D/E"
        )
    elif kind == "nosb":
        print(
            f"[PDF-Nosb] linhas antes: {rows_before}, linhas depois: {len(out_rows)}, colunas: [A,B], destino: Filtros G/H"
        )
    else:
        print(
            f"[PDF-Fotos] linhas antes: {rows_before}, linhas depois: {len(out_rows)}, colunas: [A,B], preenchidas com OK: {ok_count}, destino: Filtros J/K"
        )

    col_labels = (
        ["D (Consistencia)", "E (Valor)"]
        if kind == "consistencia"
        else (["G (Nosb)", "H (Valor)"] if kind == "nosb" else ["J (Fotos)", "K (OK)"])
    )
    print(f"[PDF] Linhas finais: {len(out_rows)}, colunas: {col_labels}")
    return out_rows



@dataclass
class ProcessingReport:
    raw_rows: int
    raw_cols: int
    after_deduplication_rows: int
    after_filter_rows: int
    final_rows: int
    unique_units_count: int
    unique_instalacoes_count: int = 0
    rural_count: int = 0
    povoado_count: int = 0
    urbano_count: int = 0
    warnings: list[str] = field(default_factory=list)


def _norm(text: str) -> str:
    nfkd = unicodedata.normalize("NFD", str(text or ""))
    return "".join(ch for ch in nfkd if not unicodedata.combining(ch)).lower().strip()


def _format_cell_as_text(cell: openpyxl.cell.Cell) -> str:
    val = cell.value
    if val is None:
        return ""
    if isinstance(val, str):
        return val
    fmt = (cell.number_format or "").strip()
    if isinstance(val, (int, float)) and fmt and set(fmt) == {"0"}:
        return str(int(val)).zfill(len(fmt))
    if hasattr(val, "strftime"):
        if "AM/PM" in fmt.upper():
            return val.strftime("%I:%M:%S %p").lstrip("0")
        if hasattr(val, "year") and hasattr(val, "month") and hasattr(val, "day"):
            return f"{val.day:02d}/{val.month:02d}/{val.year:04d}"
        return val.strftime("%H:%M:%S")
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val)


def read_sheet_as_text_grid(
    file_bytes: bytes,
    filename: str = "Matriz.xlsx",
    preferred_sheet: Optional[str] = None,
) -> tuple[str, list[list[str]], Optional[list[list[str]]]]:
    lower = filename.lower()
    if lower.endswith(".xls") and not lower.endswith(".xlsx"):
        xls = pd.ExcelFile(io.BytesIO(file_bytes), engine="xlrd")
        target = preferred_sheet if preferred_sheet in xls.sheet_names else xls.sheet_names[0]
        df = pd.read_excel(xls, sheet_name=target, header=None, dtype=str).fillna("")
        grid = df.values.tolist()
        p3_grid = None
        for s in xls.sheet_names:
            if _norm(s) in ("filtros", "planilha3") and s != target:
                df_p3 = pd.read_excel(xls, sheet_name=s, header=None, dtype=str).fillna("")
                p3_grid = df_p3.values.tolist()
                break
        return target, grid, p3_grid

    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=False)
    if not wb.sheetnames:
        raise CemigValidationError("O arquivo Excel não possui abas.")

    target = preferred_sheet if preferred_sheet in wb.sheetnames else wb.sheetnames[0]

    def extract_ws(ws: openpyxl.worksheet.worksheet.Worksheet) -> list[list[str]]:
        max_r = ws.max_row or 0
        max_c = ws.max_column or 0
        if max_r == 0 or max_c == 0:
            return []

        merged_ranges = list(ws.merged_cells.ranges)
        for m_range in merged_ranges:
            top_left_val = _format_cell_as_text(ws.cell(m_range.min_row, m_range.min_col))
            ws.unmerge_cells(str(m_range))
            ws.cell(m_range.min_row, m_range.min_col).value = top_left_val
            for r in range(m_range.min_row, m_range.max_row + 1):
                for c in range(m_range.min_col, m_range.max_col + 1):
                    if not (r == m_range.min_row and c == m_range.min_col):
                        ws.cell(r, c).value = ""

        rows: list[list[str]] = []
        for r in range(1, max_r + 1):
            rows.append([_format_cell_as_text(ws.cell(r, c)) for c in range(1, max_c + 1)])

        while rows and all(cell == "" for cell in rows[-1]):
            rows.pop()
        return rows

    main_grid = extract_ws(wb[target])
    p3_grid = None
    for s in wb.sheetnames:
        if _norm(s) in ("filtros", "planilha3") and s != target:
            p3_grid = extract_ws(wb[s])
            break

    return target, main_grid, p3_grid


def validate_cemig_layout(grid: list[list[str]]) -> None:
    if len(grid) < 12:
        raise CemigValidationError(
            f"Layout inválido: apenas {len(grid)} linha(s) encontrada(s). Mínimo esperado: 12."
        )
    max_cols = max((len(r) for r in grid), default=0)
    if max_cols < 10:
        raise CemigValidationError(
            f"Layout inválido: apenas {max_cols} coluna(s). Esperado >= 10."
        )

    markers = set()
    for row in grid[:250]:
        for cell in row:
            n = _norm(cell)
            if "cemig" in n:
                markers.add("cemig")
            if "sequencia de leitura" in n:
                markers.add("sequencia")
            if "unidade de leitura" in n:
                markers.add("unidade")
            if "leiturista:" in n:
                markers.add("leiturista")
            if "medidor" in n:
                markers.add("medidor")
            if "leit. ant" in n or "leit. exec" in n:
                markers.add("leituras")

    if len(markers) < 2:
        raise CemigValidationError(
            "A planilha enviada não corresponde ao relatório bruto CEMIG 'Seqüência de Leitura Executada'."
        )


def _ensure_rect(grid: list[list[str]], min_cols: int) -> None:
    width = max(min_cols, max((len(r) for r in grid), default=0))
    for row in grid:
        if len(row) < width:
            row.extend([""] * (width - len(row)))


def _delete_cols(grid: list[list[str]], start_col1: int, count: int = 1) -> None:
    idx = start_col1 - 1
    for row in grid:
        if idx < len(row):
            del row[idx : idx + count]


def _insert_cols(grid: list[list[str]], col1: int, count: int = 1) -> None:
    idx = col1 - 1
    for row in grid:
        while len(row) < idx:
            row.append("")
        for _ in range(count):
            row.insert(idx, "")


def _copy_col(grid: list[list[str]], src_col1: int, dst_col1: int) -> None:
    _ensure_rect(grid, max(src_col1, dst_col1))
    s_idx, d_idx = src_col1 - 1, dst_col1 - 1
    for row in grid:
        row[d_idx] = row[s_idx]


def _delete_cells_shift_up(grid: list[list[str]], col1: int, start_row1: int, count: int) -> None:
    _ensure_rect(grid, col1)
    c_idx = col1 - 1
    r_idx = start_row1 - 1
    n_rows = len(grid)
    for r in range(r_idx, n_rows):
        src_r = r + count
        grid[r][c_idx] = grid[src_r][c_idx] if src_r < n_rows else ""


def _insert_cells_shift_down(grid: list[list[str]], col1: int, start_row1: int, count: int) -> None:
    _ensure_rect(grid, col1)
    width = len(grid[0]) if grid else col1
    for _ in range(count):
        grid.append([""] * width)
    c_idx = col1 - 1
    r_idx = start_row1 - 1
    for r in range(len(grid) - 1, r_idx + count - 1, -1):
        grid[r][c_idx] = grid[r - count][c_idx]
    for r in range(r_idx, min(r_idx + count, len(grid))):
        grid[r][c_idx] = ""


def _extract_date_pattern(raw: str) -> str:
    trimmed = (raw or "").strip()
    if not trimmed:
        return ""
    if re.match(r"^\d{5}(\.\d+)?$", trimmed):
        return trimmed
    m_iso = re.search(r"(\d{4})[/-](\d{1,2})[/-](\d{1,2})", trimmed)
    if m_iso:
        return m_iso.group(0)
    m_slash = re.search(r"(\d{1,2})\s*[/\-.]\s*(\d{1,2})\s*[/\-.]\s*(\d{2,4})", trimmed)
    if m_slash:
        return f"{m_slash.group(1)}/{m_slash.group(2)}/{m_slash.group(3)}"
    return ""


def _is_valid_calendar_date(day: int, month: int, year: int) -> bool:
    if year < 1900 or year > 2100:
        return False
    try:
        datetime(year, month, day)
        return True
    except ValueError:
        return False


def _convert_date_smart_ddmmyyyy(raw: str) -> tuple[str, str, bool]:
    """
    Retorna (data_formatada, formato_detectado, convertida_de_americano).
    Regra inteligente (dayfirst=True primeiro):
      - Se válida em DD/MM/YYYY (ex.: 28/11/2026 ou ambos <= 12 como 11/12/2026) -> mantém brasileiro.
      - Se falhar em DD/MM/YYYY e for válida em MM/DD/YYYY (ex.: 11/28/2026) -> converte de americano para DD/MM/YYYY.
      - Se inválida em ambos (ex.: 13/13/2026) -> mantém sem quebrar.
    """
    trimmed = (raw or "").strip()
    if not trimmed:
        return "", "vazio", False
    if re.match(r"^\d{5}(\.\d+)?$", trimmed):
        serial = int(float(trimmed))
        if 25000 <= serial <= 80000:
            dt = datetime(1899, 12, 30) + timedelta(days=serial)
            return f"{dt.day:02d}/{dt.month:02d}/{dt.year:04d}", "brasileiro", False
    m_iso = re.search(r"(\d{4})[/-](\d{1,2})[/-](\d{1,2})", trimmed)
    if m_iso:
        y_num, m_num, d_num = int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3))
        if not _is_valid_calendar_date(d_num, m_num, y_num):
            return trimmed, "invalido", False
        return f"{d_num:02d}/{m_num:02d}/{y_num:04d}", "brasileiro", False
    m = re.search(r"(\d{1,2})\s*[/\-.]\s*(\d{1,2})\s*[/\-.]\s*(\d{2,4})", trimmed)
    if not m:
        return trimmed, "invalido", False
    p1, p2 = int(m.group(1)), int(m.group(2))
    yyyy = f"20{m.group(3)}" if len(m.group(3)) == 2 else m.group(3).zfill(4)
    y_num = int(yyyy)
    if _is_valid_calendar_date(p1, p2, y_num):
        return f"{p1:02d}/{p2:02d}/{yyyy}", "brasileiro", False
    if _is_valid_calendar_date(p2, p1, y_num):
        return f"{p2:02d}/{p1:02d}/{yyyy}", "americano", True
    return trimmed, "invalido", False


def _format_date_ddmmyyyy(raw: str) -> str:
    return _convert_date_smart_ddmmyyyy(raw)[0]


def _format_hora_hhmm(raw: str) -> str:
    trimmed = raw.strip()
    if not trimmed:
        return ""
    if re.match(r"^0?\.\d+$", trimmed):
        frac = float(trimmed)
        if 0 <= frac < 1:
            total_mins = round(frac * 24 * 60) % (24 * 60)
            return f"{total_mins // 60:02d}:{total_mins % 60:02d}"
    return trimmed


def _date_sort_key(ddmmyyyy: str) -> int:
    m = re.match(r"^(\d{2})/(\d{2})/(\d{4})$", ddmmyyyy.strip())
    if not m:
        return 99999999
    return int(m.group(3)) * 10000 + int(m.group(2)) * 100 + int(m.group(1))


def _time_sort_seconds(raw_time: str) -> int:
    trimmed = raw_time.strip().upper()
    m = re.match(r"^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?$", trimmed)
    if not m:
        return 999999
    hours = int(m.group(1))
    minutes = int(m.group(2))
    seconds = int(m.group(3)) if m.group(3) else 0
    meridiem = m.group(4)
    if meridiem == "AM" and hours == 12:
        hours = 0
    elif meridiem == "PM" and hours < 12:
        hours += 12
    return hours * 3600 + minutes * 60 + seconds


def _parse_time_to_minutes_hhmm(raw_time: str) -> Optional[int]:
    trimmed = (raw_time or "").strip().upper()
    if not trimmed:
        return None
    if re.match(r"^0?\.\d+$", trimmed):
        frac = float(trimmed)
        if 0 <= frac < 1:
            return round(frac * 24 * 60) % (24 * 60)
    m = re.match(r"^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?$", trimmed)
    if not m:
        return None
    hours = int(m.group(1))
    minutes = int(m.group(2))
    meridiem = m.group(4)
    if minutes < 0 or minutes > 59:
        return None
    if meridiem == "AM" and hours == 12:
        hours = 0
    elif meridiem == "PM" and hours < 12:
        hours += 12
    if hours < 0 or hours > 23:
        return None
    return hours * 60 + minutes


def _format_minutes_to_hhmm(total_minutes: int) -> str:
    safe = max(0, int(total_minutes))
    return f"{safe // 60:02d}:{safe % 60:02d}"


def build_controle_horario_rows(records: list[dict[str, Any]]) -> list[dict[str, str]]:
    groups: dict[tuple[str, str], dict[str, Any]] = {}
    for rec in records:
        matr = str(rec.get("matr") or "").strip() or "Sem Leiturista"
        data = str(rec.get("data") or "").strip()
        key = (matr, data)
        mins = _parse_time_to_minutes_hhmm(str(rec.get("hora") or ""))
        grp = groups.get(key)
        if grp is None:
            groups[key] = {
                "matricula": matr,
                "data": data,
                "date_sort_key": _date_sort_key(data),
                "min_mins": mins,
                "max_mins": mins,
            }
        elif mins is not None:
            if grp["min_mins"] is None or mins < grp["min_mins"]:
                grp["min_mins"] = mins
            if grp["max_mins"] is None or mins > grp["max_mins"]:
                grp["max_mins"] = mins

    sorted_groups = sorted(
        groups.values(),
        key=lambda g: (g["matricula"].lower(), g["date_sort_key"]),
    )
    rows: list[dict[str, str]] = []
    for grp in sorted_groups:
        min_m = grp["min_mins"]
        max_m = grp["max_mins"]
        has_times = min_m is not None and max_m is not None
        hora_ini = _format_minutes_to_hhmm(min_m) if has_times else ""
        hora_fim = _format_minutes_to_hhmm(max_m) if has_times else ""
        diff = (max_m - min_m) if (has_times and max_m > min_m) else 0
        tempo = _format_minutes_to_hhmm(diff)
        rows.append(
            {
                "matricula": grp["matricula"],
                "data": grp["data"],
                "hora_inicial": hora_ini,
                "hora_final": hora_fim,
                "tempo_servico": tempo,
            }
        )
    return rows


def parte_um_tratamento(
    grid: list[list[str]],
    allowed_leituristas: list[str],
) -> tuple[
    list[str],
    list[list[str]],
    list[tuple[str, str]],
    int,
    int,
    list[list[str]],
    list[int],
    int,
]:
    _ensure_rect(grid, 16)
    raw_original_grid = [list(r) for r in grid]

    _delete_cols(grid, 5, 1)
    _delete_cols(grid, 7, 2)
    _copy_col(grid, 10, 11)
    _delete_cells_shift_up(grid, 10, 3, 2)
    _insert_cols(grid, 6, 1)
    _copy_col(grid, 7, 6)
    _delete_cells_shift_up(grid, 7, 5, 2)
    _insert_cols(grid, 4, 2)
    _copy_col(grid, 1, 4)
    _copy_col(grid, 1, 5)
    _insert_cells_shift_down(grid, 4, 1, 5)
    _insert_cells_shift_down(grid, 5, 2, 4)

    dedup_cols = max(16, max((len(r) for r in grid), default=16))
    _ensure_rect(grid, dedup_cols)

    seen_keys: set[tuple[str, ...]] = set()
    dedup_grid: list[list[str]] = []
    dedup_orig_indices: list[int] = []
    for r_idx, row in enumerate(grid):
        key = tuple(row[:dedup_cols])
        if key not in seen_keys:
            seen_keys.add(key)
            dedup_grid.append(list(row))
            dedup_orig_indices.append(r_idx if r_idx < len(raw_original_grid) else -1)
    after_dedup = len(dedup_grid)
    print(f"[DIAG] Após deduplicação: {after_dedup} linhas")

    def _norm_leiturista(v: str) -> str:
        collapsed = " ".join(v.strip().split())
        if collapsed.lower().startswith("leiturista:"):
            return "Leiturista: " + collapsed[11:].strip()
        return collapsed

    allowed_set = {_norm_leiturista(x) for x in allowed_leituristas}

    def is_header_candidate(row: list[str]) -> bool:
        norm_cells = [_norm(c) for c in row]
        has_medidor = any("medidor" in c for c in norm_cells)
        has_second = any(
            ("t. reg" in c or "t reg" in c or "leit. exec" in c or "leit exec" in c or c == "consumidora")
            for c in norm_cells
        )
        return has_medidor and has_second

    header_row_1based = 11
    matches_after_11 = sum(
        1 for row in dedup_grid[11:] if _norm_leiturista(row[4]) in allowed_set
    )
    if matches_after_11 == 0 or (len(dedup_grid) > 10 and not is_header_candidate(dedup_grid[10])):
        for idx, row in enumerate(dedup_grid):
            if is_header_candidate(row):
                header_row_1based = idx + 1
                break

    h_idx = header_row_1based - 1
    header_row = list(dedup_grid[h_idx]) if h_idx < len(dedup_grid) else [""] * dedup_cols
    orig_header_idx = dedup_orig_indices[h_idx] if h_idx < len(dedup_orig_indices) else -1

    filtered_rows: list[list[str]] = []
    filtered_orig_indices: list[int] = []
    for r_idx, row in enumerate(dedup_grid[h_idx + 1 :], start=h_idx + 1):
        if _norm_leiturista(row[4]) in allowed_set and "cemig distribuicao" not in " ".join(_norm(c) for c in row):
            filtered_rows.append(list(row))
            filtered_orig_indices.append(dedup_orig_indices[r_idx])

    if not filtered_rows:
        raise CemigValidationError(
            "Nenhuma linha restou após o filtro de leituristas na Etapa 1 (Coluna E)."
        )

    print(f"[DIAG] Após filtro leiturista: {len(filtered_rows)} linhas")
    print(f"[DIAG] Etapa 1 concluída: {len(filtered_rows)} linhas")

    intermediate_de = [(row[3], row[4]) for row in filtered_rows]
    return (
        header_row,
        filtered_rows,
        intermediate_de,
        after_dedup,
        len(filtered_rows),
        raw_original_grid,
        filtered_orig_indices,
        orig_header_idx,
    )


def parte_dois_ul_matr(intermediate_de: list[tuple[str, str]]) -> list[tuple[str, str]]:
    unique_pairs: list[tuple[str, str]] = []
    seen_units: set[str] = set()

    for raw_d, raw_e in intermediate_de:
        unidade = (raw_d[19:] if len(raw_d) > 19 else "").strip()
        matricula = (raw_e[11:] if len(raw_e) > 11 else "").strip()
        if unidade and unidade not in seen_units:
            seen_units.add(unidade)
            unique_pairs.append((unidade, matricula))

    print(f"[DIAG] Etapa 2 concluída: {len(unique_pairs)} linhas")
    return unique_pairs


def parte_tres_relatorio_final(
    header_row: list[str],
    filtered_rows: list[list[str]],
    ul_matr_pairs: list[tuple[str, str]],
    planilha3_grid: Optional[list[list[str]]],
    warnings: list[str],
    raw_original_grid: Optional[list[list[str]]] = None,
    filtered_orig_indices: Optional[list[int]] = None,
    orig_header_idx: int = -1,
    is_pdf_source: bool = False,
) -> tuple[bytes, dict[str, int]]:
    grid = [list(header_row), *[list(r) for r in filtered_rows]]
    _ensure_rect(grid, max(16, max((len(r) for r in grid), default=16)))

    _insert_cols(grid, 5, 1)
    for r in range(len(grid)):
        if r == 0:
            grid[r][4] = "Unidade_2"
            grid[r][3] = ""
        else:
            raw_d = grid[r][3]
            grid[r][4] = (raw_d[20:] if len(raw_d) > 20 else "").strip()
            grid[r][3] = raw_d[:20]
    _delete_cols(grid, 4, 1)

    _insert_cols(grid, 5, 2)
    grid[0][4] = "Coluna_Aux"
    grid[0][5] = "Matrícula"
    if len(grid) > 1 and grid[1][6].strip().startswith("Leiturista:"):
        grid[0][6] = "Leiturista"

    _insert_cols(grid, 13, 1)
    grid[0][12] = "Consumo"

    def find_col(primary: list[str], secondary: list[str], fallback: int) -> int:
        for group in (primary, secondary):
            for c, h_val in enumerate(grid[0]):
                nh = _norm(h_val)
                if nh and any(cand in nh for cand in group):
                    return c
        return fallback

    src_medidor = find_col(["medidor"], [], 1)
    src_registro = find_col(["t. reg", "t reg", "registro"], [], 2)
    src_cod = find_col(["oc", "cod"], ["sequencia"], 7)
    src_data = find_col(["data"], [], 8)
    src_hora = find_col(["hora"], [], 9)
    src_endereco = find_col(["endereco", "endereço"], ["apres"], 15)
    src_ant = find_col(["leit. ant", "leit ant"], ["coluna6"], 10)
    src_exec = find_col(["leit. exec", "leit exec"], ["coluna7"], 11)
    src_imp = find_col(["imp.", "imp"], ["coluna8"], 13)
    src_dig = find_col(["qtd dig", "qtd. dig", "digitacao"], [], 14)
    src_apres = find_col(["apres.", "apres"], [], -1)

    consumed_cols = {
        0,
        src_medidor,
        src_registro,
        3,
        4,
        5,
        6,  # Leiturista excluída da tabela final (mantida apenas na ordenação)
        src_cod,
        src_data,
        src_hora,
        src_endereco,
        src_ant,
        src_exec,
        12,
        src_imp,
        src_dig,
    }
    if src_apres >= 0:
        consumed_cols.add(src_apres)

    used_headers_lower = {h.lower() for h in FINAL_HEADERS}

    def make_unique_header(candidate: str) -> str:
        clean = re.sub(r"[\r\n\t]+", " ", candidate).strip()[:255] or "Coluna_Extra"
        if clean.lower() not in used_headers_lower:
            used_headers_lower.add(clean.lower())
            return clean
        suffix = 2
        while f"{clean}_{suffix}".lower() in used_headers_lower:
            suffix += 1
        final_name = f"{clean}_{suffix}"[:255]
        used_headers_lower.add(final_name.lower())
        return final_name

    extra_specs: list[tuple[str, str, int]] = []
    for c, raw_h in enumerate(grid[0]):
        if c in consumed_cols:
            continue
        if raw_h.strip() and _is_excluded_extra_col(raw_h):
            continue
        has_data = any((row[c] or "").strip() != "" for row in grid[1:])
        if not raw_h.strip() and not has_data:
            continue
        extra_specs.append((make_unique_header(raw_h or f"Coluna_Bruta_{c + 1}"), "stage3", c))

    if raw_original_grid and filtered_orig_indices:
        orig_cols_count = max((len(r) for r in raw_original_grid), default=0)
        raw_h_row = (
            raw_original_grid[orig_header_idx]
            if 0 <= orig_header_idx < len(raw_original_grid)
            else []
        )
        for orig_c in (4, 7, 8):
            if orig_c >= orig_cols_count:
                continue
            raw_h = raw_h_row[orig_c].strip() if orig_c < len(raw_h_row) else ""
            if raw_h and _is_excluded_extra_col(raw_h):
                continue
            has_data = any(
                orig_r >= 0
                and orig_c < len(raw_original_grid[orig_r])
                and raw_original_grid[orig_r][orig_c].strip() != ""
                for orig_r in filtered_orig_indices
            )
            if not raw_h and not has_data:
                continue
            extra_specs.append(
                (make_unique_header(raw_h or f"Coluna_Original_{orig_c + 1}"), "raw", orig_c)
            )

    final_headers = [*FINAL_HEADERS, *[s[0] for s in extra_specs]]

    p3_ab: dict[str, str] = {}
    p3_de: dict[str, str] = {}
    p3_gh: dict[str, str] = {}
    p3_jk: dict[str, str] = {}

    if planilha3_grid is not None:
        for r_i, row in enumerate(planilha3_grid[:50000]):
            if len(row) >= 2 and row[0].strip() and _norm(row[0]) != "rz_ul_lv" and row[0].strip() not in p3_ab:
                p3_ab[row[0].strip()] = row[1].strip()
            if (
                r_i > 0
                and len(row) >= 5
                and row[3].strip()
                and _norm(row[3]) not in ("consistencia", "medidor", "cons. medio", "cons medio")
                and row[3].strip() not in p3_de
            ):
                p3_de[row[3].strip()] = row[4].strip()
            if len(row) >= 8 and row[6].strip() and _norm(row[6]) != "nosb" and row[6].strip() not in p3_gh:
                p3_gh[row[6].strip()] = row[7].strip()
            if len(row) >= 11 and row[9].strip() and _norm(row[9]) not in ("fotos", "medidor") and row[9].strip() not in p3_jk:
                p3_jk[row[9].strip()] = row[10].strip()
    else:
        for u, m in ul_matr_pairs:
            if u not in p3_ab:
                p3_ab[u] = m
        warnings.append("Tabela completa do tratamento.")

    first_raw_date = ""
    first_detected_format = ""
    first_converted_date = ""
    american_converted_count = 0
    brazilian_kept_count = 0

    records = []
    for idx, row in enumerate(grid[1:]):
        orig_r = filtered_orig_indices[idx] if filtered_orig_indices and idx < len(filtered_orig_indices) else -1
        inst = row[0].strip()
        medidor = row[src_medidor].strip()
        registro = row[src_registro].strip()
        rz = row[3].strip()
        ul = extract_ul_from_rz_ul_lv(rz)
        leit_fallback = row[6].replace("Leiturista:", "").strip()
        matr = p3_ab.get(rz) or leit_fallback
        tipo = classify_tipo_from_rz_ul_lv(rz)
        cod = row[src_cod].strip()
        raw_date_cell = row[src_data].strip()
        data, detected_fmt, converted_from_us = _convert_date_smart_ddmmyyyy(raw_date_cell)
        if raw_date_cell:
            if not first_raw_date:
                first_raw_date = raw_date_cell
                first_detected_format = detected_fmt
                first_converted_date = data
            if converted_from_us:
                american_converted_count += 1
            elif detected_fmt == "brasileiro":
                brazilian_kept_count += 1
        hora = row[src_hora].strip()
        endereco = row[src_endereco].strip()
        ant_raw = row[src_ant].strip()
        exec_raw = row[src_exec].strip()
        imp = row[src_imp].strip() or "Faturada"
        dig = row[src_dig].strip() or "N00"
        apres = normalize_apres_value(row[src_apres].strip() if src_apres >= 0 else "")

        extra_vals: list[str] = []
        for _, src_kind, col_i in extra_specs:
            if src_kind == "stage3":
                extra_vals.append(row[col_i].strip() if col_i < len(row) else "")
            else:
                if raw_original_grid and orig_r >= 0 and col_i < len(raw_original_grid[orig_r]):
                    extra_vals.append(raw_original_grid[orig_r][col_i].strip())
                else:
                    extra_vals.append("")

        records.append(
            {
                "inst": inst,
                "medidor": medidor,
                "registro": registro,
                "rz": rz,
                "ul": ul,
                "matr": matr,
                "tipo": tipo,
                "cod": cod,
                "data": data,
                "hora": hora,
                "endereco": endereco,
                "ant_raw": ant_raw,
                "exec_raw": exec_raw,
                "imp": imp,
                "dig": dig,
                "apres": apres,
                "extra_vals": extra_vals,
                "sort_key": (matr.lower(), _date_sort_key(data), _time_sort_seconds(hora), idx),
            }
        )

    records.sort(key=lambda x: x["sort_key"])
    print(f"[DATA] Data original lida: {first_raw_date or '(vazio)'}")
    print(f"[DATA] Formato detectado: {first_detected_format or '(vazio)'}")
    print(f"[DATA] Data após conversão: {first_converted_date or '(vazio)'}")
    print(f"[DATA] Total de datas convertidas (americanas): {american_converted_count}")
    print(f"[DATA] Total de datas mantidas (brasileiras): {brazilian_kept_count}")
    print(f"[DIAG] Etapa 3 concluída: {len(records)} linhas")
    print(f"[DIAG] Tabela final montada: {len(records)} linhas x {len(final_headers)} colunas")

    return _build_output_workbook(
        final_headers=final_headers,
        records=records,
        ul_matr_pairs=ul_matr_pairs,
        planilha3_grid=planilha3_grid,
        imported_meters_count=len(records),
    )


def _is_aux_header_row(col_a: str, col_b: str) -> bool:
    a_trim = col_a.strip()
    b_trim = col_b.strip()
    a_norm = _norm(a_trim)
    b_norm = _norm(b_trim)
    if not a_norm and not b_norm:
        return False
    if re.search(r"\d", a_trim):
        return False
    keywords = (
        "instalacao", "instalacoes", "unidade", "chave", "codigo", "cod",
        "consistencia", "nosb", "simulacao", "fotos", "foto",
        "valor", "resultado", "status", "descricao", "situacao",
        "medidor", "cliente", "observacao",
    )
    if any(kw == a_norm or kw in a_norm or kw == b_norm or kw in b_norm for kw in keywords):
        return True
    known_vals = {"ok", "n-ok", "nok", "faturada", "nao faturada", "sim", "nao", "pendente", "divergente"}
    a_words = [w for w in a_norm.split() if w]
    if re.search(r"[a-zA-Z]", a_norm) and not re.search(r"\d", a_norm) and len(a_words) <= 2 and b_norm not in known_vals:
        return True
    return False


def _clean_aux_string(raw: str) -> str:
    txt = re.sub(r"[\u200B-\u200D\uFEFF\u00AD\r\n\t]+", " ", str(raw or ""))
    txt = txt.replace("\u00A0", " ")
    return re.sub(r"\s+", " ", txt).strip()


def _is_page_noise_row(row: list[str]) -> bool:
    joined = " ".join(_norm(c) for c in row)
    if not joined.strip():
        return True
    if (
        "cemig distribuicao" in joined
        or re.search(r"\bpag\.\s*\d+\s*/", joined) is not None
        or "unidade de leitura final" in joined
    ):
        return True
    return False


def _clean_nosb_grid(
    raw_grid: list[list[str]], from_pdf: bool
) -> tuple[Optional[str], list[tuple[str, str]]]:
    cleaned_grid = [[_clean_aux_string(c) for c in r] for r in raw_grid]
    max_cols = max((len(r) for r in cleaned_grid), default=0)

    hdr_row = -1
    key_col = 0
    val_col = 1
    col_b_header: Optional[str] = None

    val_keywords = (
        "cod. ocor", "cod ocor", "ocor", "simulacao", "nosb",
        "imp", "valor", "resultado", "status", "descricao",
    )
    for r_idx, row in enumerate(cleaned_grid):
        for c_idx, cell in enumerate(row):
            nc = _norm(cell)
            if (nc == "medidor" or nc.startswith("medidor")) and not re.search(r"\d", cell):
                matched_val = -1
                for c2 in range(len(row)):
                    if c2 == c_idx:
                        continue
                    nv = _norm(row[c2])
                    if nv and any(kw in nv for kw in val_keywords):
                        matched_val = c2
                        break
                if matched_val < 0:
                    for c2 in range(c_idx + 1, len(row)):
                        if row[c2] != "":
                            matched_val = c2
                            break
                if matched_val < 0 and max_cols >= 9 and c_idx == 1:
                    matched_val = 8
                if matched_val >= 0:
                    hdr_row = r_idx
                    key_col = c_idx
                    val_col = matched_val
                    col_b_header = row[matched_val] or "Cod. Ocor. Imp."
                    break
        if hdr_row >= 0:
            break

    if hdr_row >= 0:
        start_idx = hdr_row + 1
    else:
        if max_cols >= 9:
            key_col = 1
            val_col = 8
        first_non_empty_idx = next(
            (
                idx for idx, r in enumerate(cleaned_grid)
                if (r[key_col] if key_col < len(r) else "") != ""
                or (r[val_col] if val_col < len(r) else "") != ""
            ),
            -1,
        )
        if first_non_empty_idx >= 0:
            f_a = cleaned_grid[first_non_empty_idx][key_col] if key_col < len(cleaned_grid[first_non_empty_idx]) else ""
            f_b = cleaned_grid[first_non_empty_idx][val_col] if val_col < len(cleaned_grid[first_non_empty_idx]) else ""
            if _is_aux_header_row(f_a, f_b):
                start_idx = first_non_empty_idx + 1
                col_b_header = f_b or "Cod. Ocor. Imp."
            else:
                start_idx = first_non_empty_idx
                col_b_header = "Valor"
        else:
            start_idx = 0
            col_b_header = "Cod. Ocor. Imp."

    is_wide = max_cols >= 9 and key_col == 1 and val_col >= 6
    seen: set[tuple[str, str]] = set()
    rows: list[tuple[str, str]] = []

    for row in cleaned_grid[start_idx:]:
        if _is_page_noise_row(row):
            continue
        a = _clean_aux_string(row[key_col] if key_col < len(row) else "")
        if is_wide:
            b_raw = row[val_col] if val_col < len(row) else ""
        else:
            b_raw = row[val_col] if val_col < len(row) else next(
                (x for x in row[key_col + 1 :] if x != ""), ""
            )
        b = _clean_aux_string(b_raw)

        if a == "" and b == "":
            continue
        if _norm(a) == "medidor":
            continue
        if a == "":
            continue

        key = (a, b)
        if key not in seen:
            seen.add(key)
            rows.append(key)

    if from_pdf and len(rows) == 0:
        raise PdfConversionError("Tabela não encontrada no PDF. Verifique o arquivo.")

    print(
        f"[NOSB] Linhas lidas: {len(raw_grid)}. Linhas após limpeza e deduplicação: {len(rows)}. Colunas: [Medidor, Cod. Ocor. Imp.]"
    )
    print(
        f"[DIAG] Planilha auxiliar Nosb: {len(rows)} linhas carregadas (cabeçalho={'sim' if (hdr_row >= 0 or col_b_header != 'Valor') else 'não'})"
    )
    return (col_b_header or "Cod. Ocor. Imp."), rows


_NON_METER_3LETTER_PREFIXES = {
    "RUA", "AVE", "CEP", "CPF", "TEL", "FAX", "DOC", "PAG", "LOT", "EST", "ROD", "FAZ",
    "TRA", "PCA", "MOD", "CON", "OBS", "MOT", "DIF", "END", "INS",
}


def _is_real_meter_id(val: str) -> bool:
    t = _clean_aux_string(val)
    return re.match(r"^[a-zA-Z]{2,}[a-zA-Z0-9_-]*\d{3,}", t) is not None


def _normalize_consistencia_medidor_cell(val: str) -> str:
    t = _clean_aux_string(val)
    if not t:
        return ""
    m_attached = re.match(r"^(?:\d[\d.\-/]*\s*)?([A-Za-z]{2,4}\d{5,12})(?:\s+.*)?$", t)
    if m_attached:
        code = m_attached.group(1)
        if code[:3].upper() not in _NON_METER_3LETTER_PREFIXES and re.match(r"^(cx|ap|cs)\d", code, re.I) is None:
            return code
    m_split = re.match(r"^(?:\d[\d.\-/]*\s+)*([A-Za-z]{3})\s+(\d{6,12})(?:\s+.*)?$", t)
    if m_split and m_split.group(1).upper() not in _NON_METER_3LETTER_PREFIXES:
        return f"{m_split.group(1)}{m_split.group(2)}"
    return t


def _split_consistencia_glued_cell(raw: str) -> Optional[tuple[str, str]]:
    t = _clean_aux_string(raw)
    if not t:
        return None
    m_attached = re.match(r"^(?:\d[\d.\-/]*\s*)?([A-Za-z]{2,4}\d{5,12})\s+(.+)$", t)
    if m_attached:
        code = m_attached.group(1)
        if code[:3].upper() not in _NON_METER_3LETTER_PREFIXES and re.match(r"^(cx|ap|cs)\d", code, re.I) is None:
            return code, m_attached.group(2).strip()
    m_split = re.match(r"^(?:\d[\d.\-/]*\s+)*([A-Za-z]{3})\s+(\d{6,12})\s+(.+)$", t)
    if m_split and m_split.group(1).upper() not in _NON_METER_3LETTER_PREFIXES:
        return f"{m_split.group(1)}{m_split.group(2)}", m_split.group(3).strip()
    return None


def _normalize_consistencia_motivo_text(raw: str) -> str:
    t = _clean_aux_string(raw)
    if not t:
        return ""
    t = re.sub(r"\b(consumo\s+)m[ií?\-\s]+n[ií]mo\b", r"\1mínimo", t, flags=re.I)
    t = re.sub(r"\bLiga\?\?o\b", "Ligação", t)
    t = re.sub(r"\bliga\?\?o\b", "ligação", t)
    return t


def _looks_like_consistencia_address(val: str) -> bool:
    norm = _norm(val)
    if not norm:
        return False
    return re.match(
        r"^(rua|av\.?|avenida|travessa|alameda|praca|estrada|rodovia|fazenda|sitio|loteamento|condominio)\b",
        norm,
    ) is not None


def _apply_consistencia_vba_col_deletes(grid: list[list[str]]) -> list[list[str]]:
    out: list[list[str]] = []
    for r in grid:
        row = list(r)
        del row[0:1]
        del row[1:10]
        del row[2:]
        out.append(row)
    return out


def _clean_consistencia_grid(
    raw_grid: list[list[str]], from_pdf: bool
) -> tuple[Optional[str], list[tuple[str, str]]]:
    working_grid = [[_clean_aux_string(c) for c in r] for r in raw_grid]
    raw_max_cols = max((len(r) for r in working_grid), default=0)

    print(f"[CONSISTENCIA] Linhas lidas: {len(raw_grid)}.")
    before_sample = [[c for c in r if c != ""] for r in working_grid if any(c != "" for c in r)][:8]
    print(f"[CONSISTENCIA] Antes da limpeza (amostra): {before_sample}")

    has_signal_1col = any(
        re.search(r"\bmedidor\b|[A-Za-z]{3}\s*\d{6,12}", " ".join(r), re.I) for r in working_grid
    )
    if from_pdf and (len(raw_grid) == 0 or (raw_max_cols < 2 and not has_signal_1col)):
        raise PdfConversionError("A tabela do PDF não pôde ser lida corretamente.")

    if from_pdf and all(sum(1 for c in r if c != "") <= 1 for r in working_grid):
        rebuilt: list[list[str]] = []
        for r in working_grid:
            only = next((c for c in r if c != ""), "")
            if not only:
                rebuilt.append(["", ""])
                continue
            if re.match(r"^medidor\s+(motivo|observac)", _norm(only), re.I):
                rest = re.sub(r"^medidor\s+", "", only, flags=re.I).strip()
                rebuilt.append(["Medidor", rest or "Motivo"])
                continue
            glued = _split_consistencia_glued_cell(only)
            if glued:
                meter, trailing = glued
                rebuilt.append([meter, trailing if re.search(r"[a-zA-Z]{2,}", trailing) else ""])
                continue
            if (
                re.match(r"^\d{4,6}$", only)
                or (
                    re.match(r"^[a-zA-Z]", only)
                    and not re.match(r"^[A-Za-z]{3}\d{6,12}$", only)
                    and not re.match(r"^cons\.?\s*m[eé]dio$", _norm(only), re.I)
                    and not re.match(r"^medidor$", _norm(only), re.I)
                )
            ):
                rebuilt.append(["", only])
            else:
                rebuilt.append([only, ""])
        working_grid = rebuilt

    def is_medidor_text(norm_cell: str, raw_cell: str) -> bool:
        if not norm_cell or re.search(r"\d", raw_cell):
            return False
        return (
            norm_cell == "medidor"
            or norm_cell.startswith("medidor")
            or re.search(r"\binstalac[ao]+\s+medidor\b", norm_cell) is not None
        )

    def is_cons_medio_text(norm_cell: str, raw_cell: str) -> bool:
        if not norm_cell or re.search(r"\d", raw_cell):
            return False
        return (
            norm_cell in ("cons. medio", "cons medio", "consumo medio")
            or norm_cell.startswith("cons. medio")
            or norm_cell.startswith("cons medio")
        )

    if not from_pdf and raw_max_cols >= 13:
        header_scan = working_grid[:60]
        has_medidor_col_b = any(
            len(r) > 1 and is_medidor_text(_norm(r[1]), r[1])
            for r in header_scan
        )
        col_l_header_norm = " ".join(
            _norm(r[11]) if len(r) > 11 else "" for r in header_scan
        )
        col_l_is_non_motivo = (
            re.search(r"\bcte\b|\bt\.?\s*reg\b|\bdata\b|\bhora\b|\bl\.?\s*max\b", col_l_header_norm)
            is not None
        )
        other_col_has_motivo = any(
            any(
                idx >= 2 and idx != 11 and re.search(r"\b(motivo|observac|l\.?\s*min)\b", _norm(cell))
                for idx, cell in enumerate(r)
            )
            for r in header_scan
        )
        if has_medidor_col_b and not col_l_is_non_motivo and not other_col_has_motivo:
            working_grid = _apply_consistencia_vba_col_deletes(working_grid)

    max_cols = max((len(r) for r in working_grid), default=0)

    non_motivo_header_re = re.compile(
        r"^(cte|t\.?\s*reg|reg|tipo|c|oc|data|hora|leit\.?\s*ant\.?|leit\.?\s*exec\.?|consumo|l\.?\s*min(imo)?|l\.?\s*max(imo)?|l\.?\s*mi|nimo|unidade|instalac[ao]+|consumidora|cliente|endereco|a exec\.?|exec\.?|imp\.?|apres\.?)$"
    )
    exact_motivo_headers = {"motivo", "observacao", "consistencia", "retorno consistencia"}
    partial_motivo_keywords = ("motivo", "observac", "consistenc", "retorno", "descricao", "situacao", "ocorrencia")

    hdr_row = -1
    key_col = 0

    candidates: list[tuple[int, int, int]] = []
    def is_strict_meter_code(val: str) -> bool:
        return re.match(r"^[A-Za-z]{2,4}\d{5,12}$", val) is not None or (
            not re.search(r"\s", val) and _is_real_meter_id(val)
        )

    def extract_meter_from_cell(raw: str) -> Optional[str]:
        c = _clean_aux_string(raw)
        if not c or _looks_like_consistencia_address(c):
            return None
        norm_c = _norm(c)
        if re.match(r"^(cx|ap|cs)\b", c, re.I) or re.search(r"\bpag\.?\b|\bpagina\b", norm_c):
            return None
        glued = _split_consistencia_glued_cell(c)
        if glued and is_strict_meter_code(glued[0]):
            return glued[0]
        norm_m = _normalize_consistencia_medidor_cell(c)
        if is_strict_meter_code(norm_m):
            return norm_m
        return None

    for r_idx, row in enumerate(working_grid[:45]):
        for c_idx, cell in enumerate(row):
            nc = _norm(cell)
            if not is_medidor_text(nc, cell):
                continue
            meter_hits = 0
            neighbor_hits = 0
            for rr in range(r_idx + 1, min(len(working_grid), r_idx + 60)):
                cand_val = working_grid[rr][c_idx] if c_idx < len(working_grid[rr]) else ""
                if extract_meter_from_cell(cand_val) is not None:
                    meter_hits += 1
                elif (
                    (c_idx > 0 and extract_meter_from_cell(working_grid[rr][c_idx - 1]) is not None)
                    or (c_idx + 1 < len(working_grid[rr]) and extract_meter_from_cell(working_grid[rr][c_idx + 1]) is not None)
                ):
                    neighbor_hits += 1
            score = (
                (1000 if meter_hits > 0 else (500 if neighbor_hits > 0 else 0))
                + (50 if nc == "medidor" else 10)
                + min(meter_hits, 20) * 10
                + min(neighbor_hits, 20) * 4
                - r_idx * 2
            )
            candidates.append((score, r_idx, c_idx))

    if candidates:
        candidates.sort(key=lambda x: x[0], reverse=True)
        _, hdr_row, key_col = candidates[0]

    if hdr_row < 0:
        for r_idx, row in enumerate(working_grid):
            for c_idx, cell in enumerate(row):
                if is_cons_medio_text(_norm(cell), cell):
                    hdr_row = r_idx
                    key_col = c_idx
                    break
            if hdr_row >= 0:
                break

    found_medidor_or_cons_header = hdr_row >= 0

    if hdr_row < 0 and max_cols >= 2:
        best_c = 0
        best_hits = 0
        for c_idx in range(max_cols):
            hits = 0
            for r_idx in range(min(len(working_grid), 80)):
                cand_val = working_grid[r_idx][c_idx] if c_idx < len(working_grid[r_idx]) else ""
                if extract_meter_from_cell(cand_val) is not None:
                    hits += 1
            if hits > best_hits:
                best_hits = hits
                best_c = c_idx
        if best_hits > 0:
            key_col = best_c

    def select_val_col(ref_hdr_row: int, ref_key_col: int) -> tuple[int, str]:
        if max_cols <= 2:
            col = 1 if ref_key_col == 0 else 0
            h = working_grid[ref_hdr_row][col] if (ref_hdr_row >= 0 and col < len(working_grid[ref_hdr_row])) else ""
            return col, h

        h_start = max(0, ref_hdr_row - 4) if ref_hdr_row >= 0 else 0
        h_end = min(len(working_grid) - 1, ref_hdr_row + 4) if ref_hdr_row >= 0 else min(len(working_grid) - 1, 10)
        data_start = ref_hdr_row + 1 if ref_hdr_row >= 0 else 0
        data_end = min(len(working_grid), data_start + 100)

        best_col = min(ref_key_col + 1, max_cols - 1)
        best_score = float("-inf")
        best_hdr_text = ""

        for c_idx in range(ref_key_col + 1, max_cols):
            score = 0
            col_hdr_cand = ""
            penalized = False

            for r_idx in range(h_start, h_end + 1):
                raw_cell = working_grid[r_idx][c_idx] if c_idx < len(working_grid[r_idx]) else ""
                nc = _norm(raw_cell)
                if not nc or re.search(r"\d", raw_cell):
                    continue
                if non_motivo_header_re.match(nc) or (
                    re.search(r"\bl\.?\s*(max(imo)?|ant\.?|atual)\b", nc) is not None
                    and "motivo" not in nc
                    and "observac" not in nc
                ):
                    score -= 120
                    penalized = True
                elif nc in exact_motivo_headers:
                    score += 120
                    if not col_hdr_cand or nc in ("motivo", "retorno consistencia"):
                        col_hdr_cand = raw_cell
                elif any(kw in nc for kw in partial_motivo_keywords):
                    score += 60
                    if not col_hdr_cand:
                        col_hdr_cand = raw_cell

            for r_idx in range(data_start, data_end):
                raw_cell = working_grid[r_idx][c_idx] if c_idx < len(working_grid[r_idx]) else ""
                if not raw_cell:
                    continue
                nc = _norm(raw_cell)
                if (
                    "leitura confirmada" in nc
                    or "impedimento de leitura" in nc
                    or "possibilidade de erro" in nc
                    or "confirmada e acertada" in nc
                    or "campo ()" in nc
                    or nc == "desligado"
                    or nc.startswith("cons-")
                    or nc == "faturada"
                ):
                    score += 22
                elif re.match(r"^\d{4,6}$", raw_cell):
                    score += 6
                elif (
                    re.match(r"^(cx|ap|cs)\b", raw_cell, re.I)
                    or re.match(r"^\d{1,2}/\d{2,4}$", raw_cell)
                    or _looks_like_consistencia_address(raw_cell)
                    or raw_cell == "001"
                ):
                    score -= 18
                elif re.search(r"[a-zA-Z]{4,}", raw_cell) and not penalized:
                    score += 4

            if score > best_score:
                best_score = score
                best_col = c_idx
                fallback_hdr = (
                    working_grid[ref_hdr_row][c_idx]
                    if (ref_hdr_row >= 0 and c_idx < len(working_grid[ref_hdr_row]))
                    else ""
                )
                best_hdr_text = col_hdr_cand or fallback_hdr

        return best_col, best_hdr_text

    val_col = 1
    raw_col_b_header = ""

    if hdr_row >= 0:
        val_col, raw_col_b_header = select_val_col(hdr_row, key_col)
    else:
        first_non_empty_idx = next(
            (
                idx for idx, r in enumerate(working_grid)
                if (r[key_col] if key_col < len(r) else "") != ""
                or any(r[i] != "" for i in range(key_col + 1, len(r)))
            ),
            -1,
        )
        if first_non_empty_idx >= 0:
            val_col, _ = select_val_col(first_non_empty_idx, key_col)
            f_a = working_grid[first_non_empty_idx][key_col] if key_col < len(working_grid[first_non_empty_idx]) else ""
            f_b = working_grid[first_non_empty_idx][val_col] if val_col < len(working_grid[first_non_empty_idx]) else ""
            if _is_aux_header_row(f_a, f_b):
                hdr_row = first_non_empty_idx
                raw_col_b_header = f_b

    print(f"[CONSISTENCIA] Cabeçalho encontrado na linha: {hdr_row + 1 if hdr_row >= 0 else 1}.")

    def is_header_or_fragment_b(nb: str) -> bool:
        return (
            nb
            in (
                "l. min",
                "l min",
                "l. max",
                "l max",
                "l. minimo",
                "l minimo",
                "l. maximo",
                "l maximo",
                "l. mi",
                "nimo",
                "observacao",
                "cte",
            )
            or (
                re.search(r"\bl\.?\s*min\b", nb) is not None
                and re.search(r"\bl\.?\s*(max|ant|atual)\b", nb) is not None
            )
            or re.search(r"^l\.?\s*min\b.*\bobservac", nb) is not None
            or re.search(r"\bpag\.?\s*\d+|\bpagina\s+\d+|\bcontrato\b|\bunidade de leitura\b|\bmes/ano\b", nb)
            is not None
        )

    complement_cols: list[tuple[int, bool]] = []
    if max_cols > 2:
        hard_blocked_hdr_re = re.compile(
            r"^(cte|t\.?\s*reg|reg|tipo|c|oc|ml|d|classe|fases|sit|data|hora|leit\.?\s*ant\.?|leit\.?\s*exec\.?|l\.?\s*max(imo)?|l\.?\s*ant\.?|l\.?\s*atual|unidade|instalac[ao]+|consumidora|cliente|endereco|a exec\.?|exec\.?|imp\.?|apres\.?)$"
        )
        shared_numeric_hdr_re = re.compile(r"^(consumo|consumos|cons\.?\s*apur\.?|mes/ano)$")
        h_start = max(0, hdr_row - 3) if hdr_row >= 0 else 0
        h_end = min(len(working_grid) - 1, hdr_row + 2) if hdr_row >= 0 else 3
        scan_start = hdr_row + 1 if hdr_row >= 0 else 0

        candidate_adj_cols = [val_col + 1, val_col - 1]
        if from_pdf:
            if val_col - 2 > key_col:
                candidate_adj_cols.append(val_col - 2)
            if val_col + 2 < max_cols:
                candidate_adj_cols.append(val_col + 2)
                if val_col + 3 < max_cols:
                    candidate_adj_cols.append(val_col + 3)

        val_plus1_blocked_or_unknown = False
        val_plus2_blocked_or_unknown = False
        val_minus1_blocked_or_unknown = False
        for adj_col in candidate_adj_cols:
            if adj_col <= key_col or adj_col >= max_cols:
                continue
            if adj_col == val_col - 2 and val_minus1_blocked_or_unknown:
                continue
            if adj_col == val_col + 2 and val_plus1_blocked_or_unknown:
                continue
            if adj_col == val_col + 3 and (val_plus1_blocked_or_unknown or val_plus2_blocked_or_unknown):
                continue
            adj_has_explicit_min_or_motivo_hdr = False
            adj_also_had_other_code_hdr = False
            adj_has_blocked_hdr = False
            adj_has_shared_numeric_hdr = False
            adj_has_unknown_hdr = False

            for r in range(h_start, h_end + 1):
                raw_adj_hdr = working_grid[r][adj_col] if adj_col < len(working_grid[r]) else ""
                nh = _norm(raw_adj_hdr)
                if not nh or re.search(r"\d", raw_adj_hdr):
                    continue
                if re.search(
                    r"\bpag\.?\s*\d+|\bpagina\b|\bcemig\b|\bcontrato\b|\brelatorio\b|\bunidade de leitura\b|\bleiturista\b|\bsequencia\b",
                    nh,
                ):
                    continue
                is_standalone_min_or_motivo = (
                    nh in ("l. min", "l min", "l. minimo", "l minimo", "l. mi", "nimo")
                    or nh in exact_motivo_headers
                )
                is_mixed_l_min = (
                    re.search(r"\bl\.?\s*min(imo)?\b", nh) is not None
                    and re.search(r"\bl\.?\s*(max(imo)?|ant\.?|atual)\b", nh) is None
                    and "motivo" not in nh
                    and "observac" not in nh
                )
                if is_standalone_min_or_motivo:
                    adj_has_explicit_min_or_motivo_hdr = True
                elif is_mixed_l_min:
                    adj_has_explicit_min_or_motivo_hdr = True
                    adj_also_had_other_code_hdr = True
                elif hard_blocked_hdr_re.match(nh) or (
                    re.search(r"\bl\.?\s*(max(imo)?|ant\.?|atual)\b", nh) is not None
                    and "motivo" not in nh
                    and "observac" not in nh
                ):
                    adj_has_blocked_hdr = True
                    break
                elif shared_numeric_hdr_re.match(nh):
                    adj_has_shared_numeric_hdr = True
                else:
                    adj_has_unknown_hdr = True

            if adj_col == val_col - 1 and (adj_has_blocked_hdr or adj_has_unknown_hdr):
                val_minus1_blocked_or_unknown = True
            if adj_col == val_col + 1 and (adj_has_blocked_hdr or adj_has_unknown_hdr):
                val_plus1_blocked_or_unknown = True
            if adj_col == val_col + 2 and (adj_has_blocked_hdr or adj_has_unknown_hdr):
                val_plus2_blocked_or_unknown = True
            if adj_has_blocked_hdr or adj_has_unknown_hdr:
                continue
            if adj_has_shared_numeric_hdr and not adj_has_explicit_min_or_motivo_hdr:
                continue

            adj_non_empty = 0
            disjoint = 0
            reading_or_motivo_shape = 0
            reading_code_46 = 0
            for r in range(scan_start, len(working_grid)):
                v_adj = working_grid[r][adj_col] if adj_col < len(working_grid[r]) else ""
                v_curr = working_grid[r][val_col] if val_col < len(working_grid[r]) else ""
                if v_adj != "":
                    n_adj = _norm(v_adj)
                    is_repeated_hdr_or_banner = (
                        re.search(
                            r"\bpag\.?\s*\d+|\bpagina\b|\bcemig\b|\bcontrato\b|\brelatorio\b|\bunidade de leitura\b|\bleiturista\b|\bsequencia\b",
                            n_adj,
                        )
                        is not None
                        or is_header_or_fragment_b(n_adj)
                        or n_adj == "motivo"
                        or shared_numeric_hdr_re.match(n_adj) is not None
                        or hard_blocked_hdr_re.match(n_adj) is not None
                    )
                    if is_repeated_hdr_or_banner:
                        continue
                    is_46 = re.match(r"^\d{4,6}$", v_adj) is not None
                    is_motivo_shape = (
                        re.search(r"[a-zA-Z]{3,}", v_adj) is not None
                        and not re.match(r"^(cx|ap|cs)\b", v_adj, re.I)
                        and not _looks_like_consistencia_address(v_adj)
                        and not shared_numeric_hdr_re.match(n_adj)
                        and not hard_blocked_hdr_re.match(n_adj)
                    )
                    if (adj_has_shared_numeric_hdr or adj_also_had_other_code_hdr) and not is_46 and not is_motivo_shape:
                        continue
                    adj_non_empty += 1
                    if v_curr == "":
                        disjoint += 1
                    if is_46:
                        reading_code_46 += 1
                        reading_or_motivo_shape += 1
                    elif is_motivo_shape:
                        reading_or_motivo_shape += 1

            min_ratio_46 = 0.85 if adj_col >= val_col + 2 else 0.7
            passes_hdr_rule = (
                adj_has_explicit_min_or_motivo_hdr
                or (from_pdf and adj_col == val_col + 1)
                or (adj_non_empty > 0 and reading_code_46 / adj_non_empty >= min_ratio_46)
            )
            if (
                passes_hdr_rule
                and adj_non_empty > 0
                and disjoint / adj_non_empty >= 0.8
                and reading_or_motivo_shape / adj_non_empty >= 0.7
            ):
                complement_cols.append(
                    (adj_col, adj_has_shared_numeric_hdr or adj_also_had_other_code_hdr or adj_col >= val_col + 2)
                )

    key_complement_cols: list[int] = []
    if from_pdf and max_cols > 2 and key_col + 1 < val_col:
        h_start = max(0, hdr_row - 2) if hdr_row >= 0 else 0
        h_end = min(len(working_grid) - 1, hdr_row + 2) if hdr_row >= 0 else 3
        max_adj_key_col = min(val_col - 1, key_col + 2)
        for adj_key_col in range(key_col + 1, max_adj_key_col + 1):
            has_own_hdr = any(
                (raw_h := (working_grid[r][adj_key_col] if adj_key_col < len(working_grid[r]) else ""))
                and (nh := _norm(raw_h))
                and not re.search(r"\d", raw_h)
                and not is_cons_medio_text(nh, raw_h)
                and not re.search(
                    r"\bpag\.?\s*\d+|\bpagina\b|\bcemig\b|\bcontrato\b|\bunidade de leitura\b|\brelatorio\b|\bleiturista\b",
                    nh,
                )
                for r in range(h_start, h_end + 1)
            )
            if has_own_hdr:
                break
            scan_start = hdr_row + 1 if hdr_row >= 0 else 0
            non_empty_cnt = 0
            small_num_cnt = 0
            disjoint_cnt = 0
            for r in range(scan_start, len(working_grid)):
                v_adj = working_grid[r][adj_key_col] if adj_key_col < len(working_grid[r]) else ""
                nh_adj = _norm(v_adj)
                if (
                    v_adj == ""
                    or is_cons_medio_text(nh_adj, v_adj)
                    or re.search(
                        r"\bpag\.?\s*\d+|\bpagina\b|\bcemig\b|\bcontrato\b|\bunidade de leitura\b|\brelatorio\b|\bleiturista\b",
                        nh_adj,
                    )
                    is not None
                ):
                    continue
                v_key = _clean_aux_string(working_grid[r][key_col] if key_col < len(working_grid[r]) else "")
                v_key_norm = _normalize_consistencia_medidor_cell(v_key)
                non_empty_cnt += 1
                if re.match(r"^\d{1,4}$", v_adj):
                    small_num_cnt += 1
                if (
                    v_key == ""
                    or (
                        re.match(r"^[A-Za-z]{3}\d{6,12}$", v_key_norm) is None
                        and re.match(r"^\d{1,4}$", v_key) is None
                        and not is_cons_medio_text(_norm(v_key), v_key)
                    )
                ):
                    disjoint_cnt += 1
            if non_empty_cnt > 0 and small_num_cnt / non_empty_cnt >= 0.85 and disjoint_cnt / non_empty_cnt >= 0.8:
                key_complement_cols.append(adj_key_col)

    slice_start = hdr_row if hdr_row >= 0 else 0
    col_a_slice: list[str] = []
    col_b_slice: list[str] = []

    r_idx = slice_start
    while r_idx < len(working_grid):
        row = working_grid[r_idx]
        joined_row = " ".join(_norm(c) for c in row)
        key_raw = _clean_aux_string(row[key_col] if key_col < len(row) else "")
        norm_key_raw = _norm(key_raw)
        has_row_meter = any(extract_meter_from_cell(cell) is not None for cell in row)
        is_banner_noise = (
            "medidor" not in joined_row
            and not is_cons_medio_text(norm_key_raw, key_raw)
            and not has_row_meter
            and (
                "cemig distribuicao" in joined_row
                or "unidade de leitura" in joined_row
                or "relatorio de consistencia" in joined_row
                or re.search(r"\bpag\.?\s*\d+|\bpagina\s+\d+|\bcontrato\b|^leiturista:", joined_row, re.I) is not None
                or (
                    re.search(r"\bcemig\b", joined_row, re.I) is not None
                    and extract_meter_from_cell(key_raw) is None
                )
            )
        )
        if any(c != "" for c in row) and is_banner_noise:
            r_idx += 1
            continue

        if r_idx > slice_start and hdr_row >= 0 and is_medidor_text(norm_key_raw, key_raw):
            next1 = working_grid[r_idx + 1] if r_idx + 1 < len(working_grid) else None
            next2 = working_grid[r_idx + 2] if r_idx + 2 < len(working_grid) else None
            k1 = _norm(_clean_aux_string(next1[key_col] if next1 and key_col < len(next1) else "")) if next1 is not None else ""
            v1 = _norm(_clean_aux_string(next1[val_col] if next1 and val_col < len(next1) else "")) if next1 is not None else ""
            k2_raw = _clean_aux_string(next2[key_col] if next2 and key_col < len(next2) else "") if next2 is not None else ""
            k2 = _norm(k2_raw) if next2 is not None else ""
            v2 = _norm(_clean_aux_string(next2[val_col] if next2 and val_col < len(next2) else "")) if next2 is not None else ""
            if next1 is not None and k1 in ("", "endereco") and (
                v1 == "observacao" or (v1 == "" and next2 is not None and is_cons_medio_text(k2, k2_raw))
            ):
                r_idx += 1
                if next2 is not None and is_cons_medio_text(k2, k2_raw) and v2 in ("motivo", "", "observacao"):
                    r_idx += 1
            elif next1 is not None:
                k1_raw = _clean_aux_string(next1[key_col] if key_col < len(next1) else "")
                if is_cons_medio_text(_norm(k1_raw), k1_raw) and v1 in ("motivo", ""):
                    r_idx += 1
            r_idx += 1
            continue

        raw_a = key_raw
        if extract_meter_from_cell(raw_a) is None and has_row_meter:
            for offset in range(1, max_cols):
                cand_indices: list[int] = []
                if key_col - offset >= 0:
                    cand_indices.append(key_col - offset)
                if key_col + offset < max_cols:
                    cand_indices.append(key_col + offset)
                recovered: Optional[str] = None
                for sc in cand_indices:
                    if sc == val_col or sc >= len(row):
                        continue
                    m_found = extract_meter_from_cell(row[sc])
                    if m_found:
                        recovered = m_found
                        break
                if recovered:
                    raw_a = recovered
                    break
        if key_complement_cols:
            for comp_key_col in key_complement_cols:
                comp_a = _clean_aux_string(row[comp_key_col] if comp_key_col < len(row) else "")
                if re.match(r"^\d{1,4}$", comp_a) and (
                    raw_a == ""
                    or (
                        extract_meter_from_cell(raw_a) is None
                        and re.match(r"^\d{1,4}$", raw_a) is None
                        and not is_cons_medio_text(norm_key_raw, raw_a)
                    )
                ):
                    raw_a = comp_a
                    break
        raw_b = _normalize_consistencia_motivo_text(row[val_col] if val_col < len(row) else "")
        if raw_b == "" and complement_cols:
            for comp_col, strict_only in complement_cols:
                cand = _normalize_consistencia_motivo_text(row[comp_col] if comp_col < len(row) else "")
                if cand == "":
                    continue
                if strict_only:
                    cand_norm = _norm(cand)
                    if re.match(r"^\d{4,6}$", cand) is None and not (
                        re.search(r"[a-zA-Z]{3,}", cand) is not None
                        and not re.match(r"^(cx|ap|cs)\b", cand, re.I)
                        and not _looks_like_consistencia_address(cand)
                        and re.search(
                            r"\b(consumo|consumos|mes/ano|l\.?\s*min|l\.?\s*max|l\.?\s*ant|l\.?\s*atual|diferenca|endereco|instalacao)\b",
                            cand_norm,
                        )
                        is None
                    ):
                        continue
                raw_b = cand
                break
        if _looks_like_consistencia_address(raw_a):
            raw_a = ""
        col_a_slice.append(raw_a)
        col_b_slice.append(raw_b)
        r_idx += 1


    def is_descriptive_motivo(val: str) -> bool:
        return val != "" and re.search(r"[a-zA-Z]", val) is not None and re.match(r"^\d+$", val) is None

    def is_valid_consistencia_col_a(val: str) -> bool:
        if not val:
            return True
        norm = _norm(val)
        if not norm:
            return False
        if (
            _looks_like_consistencia_address(val)
            or re.match(r"^(cx|ap|cs)\b", val, re.I)
            or re.match(r"^(cx|ap|cs)\d*$", norm)
            or re.search(r"\bpag\.?\b|\bpagina\b", norm)
            or re.match(r"^\d{1,2}/\d{2,4}$", val)
            or re.match(r"^filtro:", norm)
            or re.search(
                r"\b(contrato|unidade de leitura|mes/ano|consumos|cons\.?\s*apur|diferenca|instalacao|l\.?\s*min|l\.?\s*max|l\.?\s*ant|l\.?\s*atual)\b",
                norm,
            )
            or re.match(r"^(l\.?\s*min(imo)?|l\.?\s*max(imo)?|unidade|consumidora|cliente|cte|endereco|data|hora|observacao|relatorio|cemig)\b", norm)
        ):
            return False
        if is_strict_meter_code(val):
            return True
        if is_cons_medio_text(norm, val):
            return True
        if re.match(r"^\d{1,4}$", val):
            return True
        return False

    def is_valid_consistencia_col_b(val: str) -> bool:
        if not val:
            return True
        norm = _norm(val)
        if not norm:
            return False
        if (
            _looks_like_consistencia_address(val)
            or re.match(r"^(cx|ap|cs)\b", val, re.I)
            or re.match(r"^(cx|ap|cs)\d*$", norm)
            or re.search(r"\bpag\.?\s*\d*|\bpagina\b", norm)
            or re.search(r"\bcontrato\b|\bunidade de leitura\b", norm)
            or re.match(r"^\d{1,2}/\d{2,4}$", val)
            or re.match(r"^filtro:", norm)
            or is_header_or_fragment_b(norm)
            or re.match(r"^(l\.?\s*min(imo)?|l\.?\s*max(imo)?|l\.?\s*ant\.?|l\.?\s*atual|unidade|consumidora|cliente|medidor|motivo|consistencia|endereco|diferenca|mes/ano|consumos|cons\.?\s*apur\.?|relatorio|cemig)$", norm)
        ):
            return False
        if re.match(r"^\d+$", val):
            return re.match(r"^\d{4,6}$", val) is not None
        return re.search(r"[a-zA-Z]", norm) is not None

    pre_merge_k = 2 if hdr_row >= 0 else 1
    while pre_merge_k < len(col_a_slice):
        raw_cur_a = _clean_aux_string(col_a_slice[pre_merge_k])
        cur_a = raw_cur_a if is_valid_consistencia_col_a(raw_cur_a) else ""
        cur_b = col_b_slice[pre_merge_k].strip()
        prev_b = col_b_slice[pre_merge_k - 1].strip()
        if cur_a != "" or cur_b == "" or prev_b == "":
            pre_merge_k += 1
            continue
        prev_b_norm = _norm(prev_b)
        cur_b_norm = _norm(cur_b)
        if is_header_or_fragment_b(prev_b_norm) and cur_b_norm != "nimo":
            pre_merge_k += 1
            continue
        merged = False
        if re.match(r"^n[ií]mo\.?$", cur_b, re.I) and re.search(r"(?:^|\s)(?:consumo\s+)?m[ií?\-]?$", prev_b, re.I):
            suffix_dot = "." if cur_b.endswith(".") else ""
            replaced_b = re.sub(r"m[ií?\-]?$", "mínimo", prev_b, flags=re.I)
            col_b_slice[pre_merge_k - 1] = f"{replaced_b}{suffix_dot}"
            merged = True
        elif (
            is_descriptive_motivo(prev_b)
            and prev_b_norm not in ("desligado", "motivo")
            and cur_b_norm != "desligado"
            and not is_header_or_fragment_b(cur_b_norm)
            and re.match(r"^\d+$", cur_b) is None
            and not is_strict_meter_code(cur_b)
            and (
                (prev_b_norm.endswith("consumo") and re.match(r"^m[ií]nimo\.?$", cur_b_norm, re.I) is not None)
                or (prev_b_norm.endswith("leitura a") and re.match(r"^(maior|menor)\.?$", cur_b_norm, re.I) is not None)
                or (prev_b_norm.endswith("confirmada em") and re.match(r"^campo\s*\(\)\.?$", cur_b_norm, re.I) is not None)
                or re.match(
                    r"^(em\s+campo\s*\(\)|campo\s*\(\)|acertada|leitura\s+a\s+(maior|menor)|consumo\s+m[ií]nimo)\.?$",
                    cur_b_norm,
                    re.I,
                )
                is not None
            )
        ):
            col_b_slice[pre_merge_k - 1] = f"{prev_b} {cur_b}".strip()
            merged = True
        if merged:
            del col_a_slice[pre_merge_k]
            del col_b_slice[pre_merge_k]
            continue
        pre_merge_k += 1

    if hdr_row >= 0 and len(col_a_slice) > 4:
        b_idx = 1
        while b_idx < len(col_a_slice):
            m_norm = _normalize_consistencia_medidor_cell(col_a_slice[b_idx])
            if not is_strict_meter_code(m_norm):
                b_idx += 1
                continue
            next_m = b_idx + 1
            while next_m < len(col_a_slice):
                cand_norm = _normalize_consistencia_medidor_cell(col_a_slice[next_m])
                if is_strict_meter_code(cand_norm):
                    break
                next_m += 1
            block_len = next_m - b_idx
            if block_len > 3:
                def is_row_effectively_empty(idx: int) -> bool:
                    ca = _clean_aux_string(col_a_slice[idx])
                    cb = _clean_aux_string(col_b_slice[idx])
                    ca_clean = ca if is_valid_consistencia_col_a(ca) else ""
                    cb_clean = cb if is_valid_consistencia_col_b(cb) else ""
                    return ca_clean == "" and cb_clean == ""

                has_obs_row = any(
                    (ca := _clean_aux_string(col_a_slice[j])) is not None
                    and (cb := _clean_aux_string(col_b_slice[j])) is not None
                    and (ca if is_valid_consistencia_col_a(ca) else "") == ""
                    and is_descriptive_motivo(cb if is_valid_consistencia_col_b(cb) else "")
                    for j in range(b_idx + 1, next_m)
                )
                max_empty_allowed = 0 if has_obs_row else 1
                empty_indices = [j for j in range(b_idx + 1, next_m) if is_row_effectively_empty(j)]
                to_remove = empty_indices[max_empty_allowed:]
                for del_idx in reversed(to_remove):
                    if block_len <= 3:
                        break
                    del col_a_slice[del_idx]
                    del col_b_slice[del_idx]
                    next_m -= 1
                    block_len -= 1
            b_idx = next_m

    if hdr_row >= 0 and len(col_b_slice) >= 3:
        a2 = _norm(col_a_slice[2] if len(col_a_slice) > 2 else "")
        b0 = _norm(col_b_slice[0])
        b1 = _norm(col_b_slice[1])
        b2 = _norm(col_b_slice[2])
        def is_motivo_label(n: str) -> bool:
            return n in exact_motivo_headers or "motivo" in n
        def is_top_blank_or_sub_hdr(n: str) -> bool:
            return n == "" or is_header_or_fragment_b(n)
        a2_is_cons_medio = is_cons_medio_text(a2, col_a_slice[2] if len(col_a_slice) > 2 else "")
        if is_top_blank_or_sub_hdr(b0) and (
            is_motivo_label(b2)
            or (is_top_blank_or_sub_hdr(b1) and a2_is_cons_medio)
            or (
                b0 == ""
                and b1 == ""
                and not is_strict_meter_code(col_a_slice[2] if len(col_a_slice) > 2 else "")
                and not is_descriptive_motivo(col_b_slice[2] if len(col_b_slice) > 2 else "")
            )
        ):
            del col_b_slice[0:2]
            b0_after = _clean_aux_string(col_b_slice[0] if col_b_slice else "")
            b0_after_norm = _norm(b0_after)
            if b0_after and (is_motivo_label(b0_after_norm) or is_header_or_fragment_b(b0_after_norm)):
                raw_col_b_header = b0_after
        elif is_top_blank_or_sub_hdr(b0) and is_motivo_label(b1) and not a2_is_cons_medio:
            del col_b_slice[0:1]
            b0_after = _clean_aux_string(col_b_slice[0] if col_b_slice else "")
            b0_after_norm = _norm(b0_after)
            if b0_after and (is_motivo_label(b0_after_norm) or is_header_or_fragment_b(b0_after_norm)):
                raw_col_b_header = b0_after
        elif is_top_blank_or_sub_hdr(b0) and is_motivo_label(b1) and a2_is_cons_medio:
            raw_col_b_header = _clean_aux_string(col_b_slice[1] if len(col_b_slice) > 1 else "") or raw_col_b_header
            col_b_slice[0] = ""
            col_b_slice[1] = ""

    norm_raw_b = _norm(raw_col_b_header)
    col_b_header = (
        "Motivo"
        if (not raw_col_b_header or norm_raw_b in ("consistencia", "motivo") or is_header_or_fragment_b(norm_raw_b))
        else raw_col_b_header
    )

    start_data_idx = 1 if hdr_row >= 0 else 0
    max_slice_len = max(len(col_a_slice), len(col_b_slice))
    extracted_pairs: list[list[str]] = []

    for idx in range(start_data_idx, max_slice_len):
        raw_a = col_a_slice[idx] if idx < len(col_a_slice) else ""
        b = _normalize_consistencia_motivo_text(col_b_slice[idx] if idx < len(col_b_slice) else "")
        a = _clean_aux_string(raw_a)
        if a == "" and b == "":
            continue

        glued_a = _split_consistencia_glued_cell(a)
        if glued_a:
            a, trailing = glued_a
            if b == "" and re.search(r"[a-zA-Z]{2,}", trailing):
                b = _normalize_consistencia_motivo_text(trailing)
        else:
            a = _normalize_consistencia_medidor_cell(a)

        if a == "" and b != "":
            glued_b = _split_consistencia_glued_cell(b)
            if glued_b:
                a, trailing = glued_b
                b = _normalize_consistencia_motivo_text(trailing) if re.search(r"[a-zA-Z]{2,}", trailing) else ""
            elif is_strict_meter_code(b):
                a = b
                b = ""

        na = _norm(a)
        nb = _norm(b)
        if not re.search(r"\d", a) and na == "medidor" and (nb in ("", "motivo", "cte", "observacao") or "consistencia" in nb):
            continue

        if len(extracted_pairs) == 0 and re.match(r"^filtro:", a, re.I):
            continue

        if a != "" and not is_valid_consistencia_col_a(a):
            a = ""
            if raw_max_cols <= 2 and re.match(r"^\d+$", b):
                b = ""

        a_is_blank_or_small_counter = a == "" or re.match(r"^\d{1,4}$", a) is not None
        if a_is_blank_or_small_counter and re.match(r"^n[ií]mo\.?$", b.strip(), re.I):
            if extracted_pairs and re.search(r"(?:^|\s)(?:consumo\s+)?m[ií?\-]?$", extracted_pairs[-1][1].strip(), re.I):
                suffix_dot = "." if b.strip().endswith(".") else ""
                extracted_pairs[-1][1] = re.sub(r"m[ií?\-]?$", "mínimo", extracted_pairs[-1][1].strip(), flags=re.I) + suffix_dot
            if a == "":
                continue
            b = ""
        if a_is_blank_or_small_counter and b != "" and extracted_pairs and extracted_pairs[-1][1] != "":
            prev_norm = _norm(extracted_pairs[-1][1])
            b_trim = b.strip()
            b_norm = _norm(b_trim)
            prev_is_descriptive = is_descriptive_motivo(extracted_pairs[-1][1]) and prev_norm != "desligado"
            is_known_motivo_continuation = (
                (prev_norm.endswith("consumo") and re.match(r"^m[ií]nimo\.?$", b_norm, re.I) is not None)
                or (prev_norm.endswith("leitura a") and re.match(r"^(maior|menor)\.?$", b_norm, re.I) is not None)
                or (prev_norm.endswith("confirmada em") and re.match(r"^campo\s*\(\)\.?$", b_norm, re.I) is not None)
                or (
                    prev_is_descriptive
                    and b_norm != "desligado"
                    and not is_header_or_fragment_b(b_norm)
                    and re.match(r"^\d+$", b_trim) is None
                    and not is_strict_meter_code(b_trim)
                    and (
                        re.match(
                            r"^(em\s+campo\s*\(\)|campo\s*\(\)|acertada|leitura\s+a\s+(maior|menor)|consumo\s+m[ií]nimo)\.?$",
                            b_norm,
                            re.I,
                        )
                        is not None
                        or (
                            re.match(r"^[a-záéíóúãõç]", b_trim) is not None
                            and re.match(
                                r"^(leitura\s+confirmada|impedimento|possibilidade|ligacao|cons-|faturada)",
                                b_norm,
                                re.I,
                            )
                            is None
                            and is_valid_consistencia_col_b(b_trim)
                        )
                    )
                )
            )
            if is_known_motivo_continuation:
                extracted_pairs[-1][1] = f"{extracted_pairs[-1][1].strip()} {b_trim}".strip()
                if a == "":
                    continue
                b = ""

        if b != "" and not is_valid_consistencia_col_b(b):
            b = ""

        if a == "" and b == "":
            continue

        extracted_pairs.append([a or "", b or ""])

    drop_synth = 0
    while drop_synth < len(extracted_pairs) and re.match(r"^filtro:", extracted_pairs[drop_synth][0], re.I):
        drop_synth += 1
    joined_pairs: list[list[str]] = [[p[0], p[1]] for p in extracted_pairs[drop_synth:]]

    print(f"[CONSISTENCIA] Antes do Shift Up (amostra): {joined_pairs[:12]}")

    aligned_pairs: list[tuple[str, str]] = []
    for i in range(len(joined_pairs)):
        cur_a, cur_b = joined_pairs[i]
        displaced_reading_num = ""
        needs_motivo = is_strict_meter_code(cur_a) and (cur_b == "" or re.match(r"^\d{4,6}$", cur_b) is not None)
        if needs_motivo:
            best_k = -1
            num_motivo_k = -1
            desligado_k = -1
            for k in range(i + 1, min(len(joined_pairs), i + 9)):
                cand_a, cand_b = joined_pairs[k]
                if is_strict_meter_code(cand_a) or is_cons_medio_text(_norm(cand_a), cand_a):
                    break
                if not is_descriptive_motivo(cand_b):
                    continue
                cand_b_norm = _norm(cand_b)
                if cand_a == "" or cand_a == "0":
                    if cand_b_norm == "desligado":
                        if desligado_k < 0:
                            desligado_k = k
                    else:
                        best_k = k
                        break
                elif re.match(r"^\d{1,4}$", cand_a) and cand_b_norm != "desligado":
                    if num_motivo_k < 0:
                        num_motivo_k = k
            chosen_k = best_k if best_k >= 0 else (num_motivo_k if num_motivo_k >= 0 else desligado_k)
            if chosen_k >= 0:
                if re.match(r"^\d{4,6}$", cur_b):
                    displaced_reading_num = cur_b
                cur_b = joined_pairs[chosen_k][1]
                joined_pairs[chosen_k][1] = ""
            elif re.match(r"^\d{4,6}$", cur_b):
                displaced_reading_num = cur_b
                cur_b = ""
        if is_cons_medio_text(_norm(cur_a), cur_a) and re.match(r"^\d{4,6}$", cur_b):
            aligned_pairs.append(("", cur_b))
            aligned_pairs.append((cur_a, ""))
            continue
        if cur_a != "" or cur_b != "":
            aligned_pairs.append((cur_a, cur_b))
        if displaced_reading_num != "":
            aligned_pairs.append(("", displaced_reading_num))

    print(f"[CONSISTENCIA] Depois do Shift Up (amostra): {aligned_pairs[:12]}")

    seen: set[tuple[str, str]] = set()
    rows: list[tuple[str, str]] = []
    for pair in aligned_pairs:
        if pair not in seen:
            seen.add(pair)
            rows.append(pair)

    found_valid_meter = any(is_strict_meter_code(a) for a, _ in rows)
    if (not found_medidor_or_cons_header and not found_valid_meter) or len(rows) == 0:
        msg = (
            'Não foi possível encontrar a coluna "Medidor" na planilha de Consistência. Verifique se o arquivo enviado corresponde ao relatório correto.'
            if not found_medidor_or_cons_header
            else "A tabela do PDF não pôde ser lida corretamente."
        )
        if from_pdf:
            raise PdfConversionError(msg)
        raise CemigValidationError(msg)

    print(f"[CONSISTENCIA] Depois da limpeza (amostra): {rows[:12]}")
    print(f"[CONSISTENCIA] DataFrame final (D/E) antes de colar na aba Filtros (total={len(rows)}): {rows[:20]}")
    print(f"[CONSISTENCIA] Linhas após remoção de lixo e duplicatas: {len(rows)}.")
    print(f"[CONSISTENCIA] Linhas válidas extraídas: {len(rows)}. Colunas: [Medidor, Motivo].")
    print("[CONSISTENCIA] Dados alinhados com sucesso. Colando nas colunas D e E da aba Filtros.")
    print(
        f"[DIAG] Planilha auxiliar Consistencia: {len(rows)} linhas carregadas (cabeçalho={'sim' if hdr_row >= 0 else 'não'})"
    )
    return col_b_header, rows


_FOTOS_NON_METER_KEYWORDS = {
    "cemig",
    "contrato",
    "relatorio",
    "instalacao",
    "medidor",
    "endereco",
    "coordenadas",
    "motivo",
    "data",
    "hora",
    "status",
    "fotos",
    "foto",
    "observacao",
    "leitura",
    "executada",
    "unidade",
    "pagina",
    "pag",
    "filtro",
    "reg",
    "oc",
    "ok",
    "nok",
    "pend",
    "pendente",
}


def _is_medidor_header_cell(norm_cell: str, raw_cell: str) -> bool:
    if not norm_cell or re.search(r"\d", raw_cell):
        return False
    return (
        norm_cell == "medidor"
        or norm_cell.startswith("medidor")
        or re.search(r"\binstalac[ao]+\s+medidor\b", norm_cell) is not None
    )


def _is_valid_fotos_meter_token(val: str) -> bool:
    t = _clean_aux_string(val)
    if not t or re.search(r"\s", t) or _looks_like_consistencia_address(t):
        return False
    norm_t = _norm(t)
    if not norm_t or norm_t in _FOTOS_NON_METER_KEYWORDS:
        return False
    if (
        re.match(r"^(cx|ap|cs)\b", t, re.I)
        or re.match(r"^(cx|ap|cs)\d+$", t, re.I)
        or re.match(r"^(ok|nok|pend)-", t, re.I)
    ):
        return False
    if re.search(r"\bpag\.?\b|\bpagina\b", norm_t):
        return False
    if re.match(r"^[A-Za-z]{2,4}\d{5,12}$", t):
        return t[:3].upper() not in _NON_METER_3LETTER_PREFIXES
    if re.match(r"^[A-Za-z]{2,}[A-Za-z0-9]*[_-][A-Za-z0-9_-]*\d+$", t) and len(t) >= 5:
        return t[:3].upper() not in _NON_METER_3LETTER_PREFIXES
    return False


def _extract_fotos_meter_from_cell(raw: str) -> Optional[str]:
    c = _clean_aux_string(raw)
    if not c or _looks_like_consistencia_address(c):
        return None
    norm_c = _norm(c)
    if re.match(r"^(cx|ap|cs)\b", c, re.I) or re.search(r"\bpag\.?\b|\bpagina\b", norm_c):
        return None
    if _is_valid_fotos_meter_token(c):
        return c
    glued = _split_consistencia_glued_cell(c)
    if glued and _is_valid_fotos_meter_token(glued[0]):
        return glued[0]
    norm_m = _normalize_consistencia_medidor_cell(c)
    if _is_valid_fotos_meter_token(norm_m):
        return norm_m
    if re.search(r"\s", c):
        for tok in c.split():
            if _is_valid_fotos_meter_token(tok):
                return tok
    return None


def _clean_fotos_grid(
    raw_grid: list[list[str]], from_pdf: bool
) -> tuple[Optional[str], list[tuple[str, str]]]:
    working_grid = [[_clean_aux_string(c) for c in r] for r in raw_grid]
    raw_max_cols = max((len(r) for r in working_grid), default=0)

    print(f"[FOTOS] Linhas lidas: {len(raw_grid)}.")
    before_sample = [[c for c in r if c != ""] for r in working_grid if any(c != "" for c in r)][:8]
    print(f"[FOTOS] Antes da limpeza (amostra): {before_sample}")

    has_signal_1col = any(
        re.search(r"\bmedidor\b|[A-Za-z]{3}\s*\d{6,12}", " ".join(r), re.I) for r in working_grid
    )
    if from_pdf and (len(raw_grid) == 0 or (raw_max_cols < 2 and not has_signal_1col)):
        raise PdfConversionError("A tabela do PDF não pôde ser lida corretamente.")

    if from_pdf and all(sum(1 for c in r if c != "") <= 1 for r in working_grid):
        rebuilt: list[list[str]] = []
        for r in working_grid:
            only = next((c for c in r if c != ""), "")
            if not only:
                rebuilt.append(["", ""])
                continue
            if re.match(r"^(?:instalac[ao]+\s+)?medidor\b", _norm(only), re.I):
                rebuilt.append(["Medidor", ""])
                continue
            m = _extract_fotos_meter_from_cell(only)
            if m:
                rebuilt.append([m, ""])
            else:
                rebuilt.append(["", only])
        working_grid = rebuilt

    max_cols = max((len(r) for r in working_grid), default=0)
    hdr_row = -1
    key_col = 1 if raw_max_cols >= 3 else 0

    candidates: list[tuple[int, int, int]] = []
    for r_idx, row in enumerate(working_grid[:45]):
        for c_idx, cell in enumerate(row):
            nc = _norm(cell)
            if not _is_medidor_header_cell(nc, cell):
                continue
            meter_hits = 0
            neighbor_hits = 0
            for rr in range(r_idx + 1, min(len(working_grid), r_idx + 60)):
                cand_val = working_grid[rr][c_idx] if c_idx < len(working_grid[rr]) else ""
                if _extract_fotos_meter_from_cell(cand_val) is not None:
                    meter_hits += 1
                elif (
                    (c_idx > 0 and _extract_fotos_meter_from_cell(working_grid[rr][c_idx - 1]) is not None)
                    or (
                        c_idx + 1 < len(working_grid[rr])
                        and _extract_fotos_meter_from_cell(working_grid[rr][c_idx + 1]) is not None
                    )
                ):
                    neighbor_hits += 1
            score = (
                (1000 if meter_hits > 0 else (500 if neighbor_hits > 0 else 0))
                + (50 if nc == "medidor" else 10)
                + min(meter_hits, 20) * 10
                + min(neighbor_hits, 20) * 4
                - r_idx * 2
            )
            candidates.append((score, r_idx, c_idx))

    if candidates:
        candidates.sort(key=lambda x: x[0], reverse=True)
        _, hdr_row, key_col = candidates[0]

    found_medidor_header = hdr_row >= 0

    if hdr_row < 0 and max_cols >= 1:
        best_c = key_col
        best_hits = 0
        for c_idx in range(max_cols):
            hits = 0
            for r_idx in range(min(len(working_grid), 80)):
                cand_val = working_grid[r_idx][c_idx] if c_idx < len(working_grid[r_idx]) else ""
                if _extract_fotos_meter_from_cell(cand_val) is not None:
                    hits += 1
            if hits > best_hits:
                best_hits = hits
                best_c = c_idx
        if best_hits > 0:
            key_col = best_c

    excluded_neighbor_cols: set[int] = set()
    if hdr_row >= 0 and max_cols >= 3:
        h_start = max(0, hdr_row - 2)
        h_end = min(len(working_grid) - 1, hdr_row + 2)
        for c_idx in range(max_cols):
            if c_idx == key_col:
                continue
            for r_idx in range(h_start, h_end + 1):
                raw_h = working_grid[r_idx][c_idx] if c_idx < len(working_grid[r_idx]) else ""
                nh = _norm(raw_h)
                if nh and re.search(r"\b(endereco|coordenadas|motivo|observac|situac|data|hora|leitura)\b", nh):
                    excluded_neighbor_cols.add(c_idx)
                    break

    col_b_header = "Status"
    if raw_max_cols <= 2 and hdr_row >= 0:
        val_col = 1 if key_col == 0 else 0
        raw_b = _clean_aux_string(working_grid[hdr_row][val_col] if val_col < len(working_grid[hdr_row]) else "")
        norm_b = _norm(raw_b)
        if (
            raw_b
            and not re.search(r"\d", raw_b)
            and not re.search(r"\b(cemig|contrato|pag\.?|pagina|relatorio|unidade de leitura)\b", norm_b)
        ):
            col_b_header = raw_b

    slice_start = hdr_row + 1 if hdr_row >= 0 else 0
    rows: list[tuple[str, str]] = []

    for r_idx in range(slice_start, len(working_grid)):
        row = working_grid[r_idx]
        if not any(c != "" for c in row):
            continue
        if any(_is_medidor_header_cell(_norm(c), c) for c in row):
            continue

        key_raw = _clean_aux_string(row[key_col] if key_col < len(row) else "")
        meter = _extract_fotos_meter_from_cell(key_raw)

        if not meter:
            joined_row = " ".join(_norm(c) for c in row)
            is_banner_noise = (
                "cemig distribuicao" in joined_row
                or "unidade de leitura" in joined_row
                or "relatorio" in joined_row
                or re.search(r"\bpag\.?\s*\d+|\bpagina\s+\d+|\bcontrato\b|^filtro:|^leiturista:", joined_row, re.I) is not None
                or re.search(r"\bcemig\b", joined_row, re.I) is not None
            )
            if is_banner_noise:
                continue

            for offset in range(1, max_cols):
                for sc in (key_col - offset, key_col + offset):
                    if sc < 0 or sc >= max_cols or sc in excluded_neighbor_cols:
                        continue
                    m_found = _extract_fotos_meter_from_cell(row[sc] if sc < len(row) else "")
                    if m_found:
                        meter = m_found
                        break
                if meter:
                    break

        if not meter:
            continue
        rows.append((meter, "OK"))

    if not rows:
        if from_pdf:
            raise PdfConversionError("A tabela do PDF não pôde ser lida corretamente.")
        if not found_medidor_header and any(any(c != "" for c in r) for r in working_grid):
            raise CemigValidationError(
                'Não foi possível encontrar a coluna "Medidor" na planilha de Fotos. Verifique se o arquivo enviado corresponde ao relatório correto.'
            )

    print(f"[FOTOS] Depois da limpeza (amostra): {rows[:12]}")
    print(f"[FOTOS] DataFrame final (J/K) antes de colar na aba Filtros (total={len(rows)}): {rows[:20]}")
    print(f"[FOTOS] Linhas válidas extraídas (mantendo registros repetidos): {len(rows)}. Colunas: [Medidor, Status].")
    print(
        f"[DIAG] Planilha auxiliar Fotos: {len(rows)} linhas carregadas (cabeçalho={'sim' if hdr_row >= 0 else 'não'})"
    )
    return col_b_header, rows


def _read_aux_pair_columns(aux_bytes: bytes, aux_filename: str, aux_name: str) -> tuple[Optional[str], list[tuple[str, str]]]:
    from_pdf = _is_pdf_bytes(aux_bytes, aux_filename)
    kind_norm = _norm(aux_name)
    kind = "consistencia" if "consist" in kind_norm else ("nosb" if "nosb" in kind_norm else "fotos")
    try:
        if from_pdf:
            raw_grid = _extract_aux_pdf_raw_grid(aux_bytes, kind, aux_filename)
        else:
            _, raw_grid, _ = read_sheet_as_text_grid(aux_bytes, aux_filename, preferred_sheet=None)

        if kind == "consistencia":
            return _clean_consistencia_grid(raw_grid, from_pdf)
        if kind == "fotos":
            return _clean_fotos_grid(raw_grid, from_pdf)
        return _clean_nosb_grid(raw_grid, from_pdf)
    except (PdfConversionError, CemigValidationError):
        raise
    except Exception as exc:
        if from_pdf:
            raise PdfConversionError(
                f"Tabela não encontrada no PDF. Verifique o arquivo. Detalhe: {exc}"
            ) from exc
        raise


def _build_filtros_grid_with_aux(
    base_grid: Optional[list[list[str]]],
    ul_matr_pairs: list[tuple[str, str]],
    consistencia_bytes: Optional[bytes] = None,
    nosb_bytes: Optional[bytes] = None,
    fotos_bytes: Optional[bytes] = None,
    consistencia_filename: Optional[str] = None,
    nosb_filename: Optional[str] = None,
    fotos_filename: Optional[str] = None,
) -> list[list[str]]:
    if base_grid is not None:
        p3_grid = [list(r) for r in base_grid]
    else:
        p3_grid = [
            ["RZ_UL_LV", "MATRÍCULA", "", "Consistencia", "", "", "Nosb", "", "", "Fotos", ""],
            *[[u, m] for u, m in ul_matr_pairs],
        ]
    _ensure_rect(p3_grid, 11)
    if not p3_grid:
        p3_grid.append([""] * 11)
    if not p3_grid[0][3].strip():
        p3_grid[0][3] = "Consistencia"
    if not p3_grid[0][6].strip():
        p3_grid[0][6] = "Nosb"
    if not p3_grid[0][9].strip():
        p3_grid[0][9] = "Fotos"

    def write_aux(col_b_header: Optional[str], rows: list[tuple[str, str]], key_col: int, val_col: int, fixed_hdr: str) -> None:
        p3_grid[0][key_col] = fixed_hdr
        if col_b_header:
            p3_grid[0][val_col] = col_b_header
        for r in range(1, len(p3_grid)):
            p3_grid[r][key_col] = ""
            p3_grid[r][val_col] = ""
        valid_rows = [(a, b) for a, b in rows if _clean_aux_string(a) != "" or _clean_aux_string(b) != ""]
        width = max(len(p3_grid[0]), 11)
        while len(p3_grid) < 1 + len(valid_rows):
            p3_grid.append([""] * width)
        for i, (k, v) in enumerate(valid_rows):
            p3_grid[1 + i][key_col] = k
            p3_grid[1 + i][val_col] = v

    pasted_cons = False
    pasted_nosb = False
    if consistencia_bytes:
        c_name = consistencia_filename or ("Consistencia.pdf" if _is_pdf_bytes(consistencia_bytes) else "Consistencia.xlsx")
        hdr, rows = _read_aux_pair_columns(consistencia_bytes, c_name, "Consistencia")
        if rows:
            write_aux(hdr, rows, 3, 4, "Medidor")
            pasted_cons = True
            print("[CONSISTENCIA] Dados colados com sucesso na aba Filtros (D e E).")
    if nosb_bytes:
        n_name = nosb_filename or ("Nosb.pdf" if _is_pdf_bytes(nosb_bytes) else "Nosb.xlsx")
        hdr, rows = _read_aux_pair_columns(nosb_bytes, n_name, "Nosb")
        if rows:
            write_aux(hdr, rows, 6, 7, "Nosb")
            pasted_nosb = True
    if pasted_cons or pasted_nosb:
        print("[FILTROS] Dados de Consistencia colados em D/E. Dados de Nosb colados em G/H.")
    if fotos_bytes:
        f_name = fotos_filename or ("Fotos.pdf" if _is_pdf_bytes(fotos_bytes) else "Fotos.xlsx")
        hdr, rows = _read_aux_pair_columns(fotos_bytes, f_name, "Fotos")
        write_aux(hdr, rows, 9, 10, "Fotos")

    return p3_grid


def _set_xml_attr(attrs: str, name: str, value: str) -> str:
    pattern = re.compile(rf'(\s|^){re.escape(name)}\s*=\s*(?:"[^"]*"|\'[^\']*\')')
    if pattern.search(attrs):
        return pattern.sub(rf'\1{name}="{value}"', attrs, count=1)
    trimmed = attrs.strip()
    return f'{trimmed} {name}="{value}"' if trimmed else f'{name}="{value}"'


def _patch_xlsm_zip_rgeral(
    modelo_bytes: bytes,
    records: list[dict[str, Any]],
    controle_horario: Optional[list[dict[str, str]]] = None,
) -> tuple[bytes, bool, bool, str, list[str], list[str], int, int, bool, list[dict[str, str]]]:
    text_preserving_cols = {1, 2, 3, 4, 5, 9, 10, 11, 19}
    raw_hr_rows = controle_horario if controle_horario is not None else build_controle_horario_rows(records)
    hr_rows = sorted(
        raw_hr_rows,
        key=lambda r: (str(r.get("matricula") or "").strip().lower(), _date_sort_key(str(r.get("data") or ""))),
    )
    with zipfile.ZipFile(io.BytesIO(modelo_bytes), "r") as zin:
        entries = {name: zin.read(name) for name in zin.namelist()}

    input_has_vba = "xl/vbaProject.bin" in entries
    input_pivot_count = sum(1 for n in entries if re.match(r"^xl/pivotTables/pivotTable\d+\.xml$", n, re.I))
    input_chart_count = sum(1 for n in entries if re.match(r"^xl/charts/chart\d+\.xml$", n, re.I))

    wb_xml = entries["xl/workbook.xml"].decode("utf-8")
    rels_xml = entries["xl/_rels/workbook.xml.rels"].decode("utf-8")
    ct_xml = entries["[Content_Types].xml"].decode("utf-8")

    rel_map: dict[str, str] = {}
    for m in re.finditer(r"<Relationship\b([^>]*?)/?>", rels_xml):
        attrs = m.group(1)
        rid_m = re.search(r'\bId="([^"]*)"', attrs)
        tgt_m = re.search(r'\bTarget="([^"]*)"', attrs)
        if rid_m and tgt_m:
            rel_map[rid_m.group(1)] = tgt_m.group(1)

    original_sheets: list[str] = []
    sheet_path: Optional[str] = None
    target_sheet_id: Optional[str] = None
    hr_sheet_path: Optional[str] = None
    hr_sheet_id: Optional[str] = None
    hr_sheet_name = "Hr"
    max_sid = 0
    for m in re.finditer(r"<sheet\b([^>]*?)/?>", wb_xml):
        attrs = m.group(1)
        name_m = re.search(r'\bname="([^"]*)"', attrs)
        sid_m = re.search(r'\bsheetId="(\d+)"', attrs)
        rid_m = re.search(r'\br:id="([^"]*)"', attrs)
        s_name = name_m.group(1) if name_m else ""
        if s_name:
            original_sheets.append(s_name)
        if sid_m:
            max_sid = max(max_sid, int(sid_m.group(1)))
        if s_name == "RGeral" and rid_m:
            tgt = rel_map.get(rid_m.group(1), "").lstrip("/")
            sheet_path = tgt if tgt.startswith("xl/") else f"xl/{tgt}"
            if sid_m:
                target_sheet_id = sid_m.group(1)
        if (s_name == "Hr" or s_name.strip().lower() == "hr") and rid_m and (hr_sheet_path is None or s_name == "Hr"):
            tgt = rel_map.get(rid_m.group(1), "").lstrip("/")
            hr_sheet_path = tgt if tgt.startswith("xl/") else f"xl/{tgt}"
            hr_sheet_name = s_name
            if sid_m:
                hr_sheet_id = sid_m.group(1)

    sheet_found = bool(sheet_path and sheet_path in entries)
    if sheet_found and sheet_path:
        sheet_xml = entries[sheet_path].decode("utf-8")
    else:
        n = 1
        while f"xl/worksheets/sheet{n}.xml" in entries:
            n += 1
        k = 1
        while f"rId{k}" in rel_map:
            k += 1
        next_rid = f"rId{k}"
        max_sid += 1
        next_sid = str(max_sid)
        target_sheet_id = next_sid
        sheet_path = f"xl/worksheets/sheet{n}.xml"
        rel_map[next_rid] = f"worksheets/sheet{n}.xml"
        wb_xml = wb_xml.replace("</sheets>", f'<sheet name="RGeral" sheetId="{next_sid}" r:id="{next_rid}"/></sheets>')
        rels_xml = rels_xml.replace(
            "</Relationships>",
            f'<Relationship Id="{next_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{n}.xml"/></Relationships>',
        )
        if f'PartName="/{sheet_path}"' not in ct_xml:
            ct_xml = ct_xml.replace(
                "</Types>",
                f'<Override PartName="/{sheet_path}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
            )
        entries["xl/_rels/workbook.xml.rels"] = rels_xml.encode("utf-8")
        entries["[Content_Types].xml"] = ct_xml.encode("utf-8")
        sheet_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<dimension ref="A1:T1"/>'
            '<sheetViews><sheetView workbookViewId="0">'
            '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
            '</sheetView></sheetViews><sheetData/></worksheet>'
        )
        entries[sheet_path] = sheet_xml.encode("utf-8")

    sd_m = re.search(r"(<sheetData\b[^>]*>[\s\S]*?</sheetData>|<sheetData\b[^>]*/>)", sheet_xml)
    if not sd_m:
        raise CemigValidationError("Tag <sheetData> não encontrada na aba RGeral.")

    existing_rows: dict[int, str] = {}
    for rm in re.finditer(r"<row\b([^>]*?)(?:/>|>[\s\S]*?</row>)", sd_m.group(0)):
        r_m = re.search(r'\br="(\d+)"', rm.group(1))
        if r_m:
            existing_rows[int(r_m.group(1))] = rm.group(0)

    def _extract_row_cells(row_xml: str) -> dict[int, tuple[Optional[str], str]]:
        out: dict[int, tuple[Optional[str], str]] = {}
        for cm in re.finditer(r"<c\b([^>]*?)(?:/>|>[\s\S]*?</c>)", row_xml):
            cattrs = cm.group(1)
            ref_m = re.search(r'\br="([A-Za-z]+)\d+"', cattrs)
            s_m = re.search(r'\bs="(\d+)"', cattrs)
            if ref_m:
                c_idx = openpyxl.utils.column_index_from_string(ref_m.group(1).upper())
                out[c_idx] = (s_m.group(1) if s_m else None, cm.group(0))
        return out

    rebuilt: list[str] = []
    if 1 in existing_rows and re.search(r"<(?:v|t)\b", existing_rows[1]):
        rebuilt.append(existing_rows[1])
    else:
        hdr_cells = "".join(
            f'<c r="{get_column_letter(c)}1" t="inlineStr"><is><t>{xml_escape(h)}</t></is></c>'
            for c, h in enumerate(RELATORIO_GERAL_HEADERS, start=1)
        )
        rebuilt.append(f'<row r="1" spans="1:20">{hdr_cells}</row>')

    if 2 in existing_rows:
        rebuilt.append(existing_rows[2])

    max_row_written = 2 if 2 in existing_rows else 1
    max_col_used = 20

    for i, rec in enumerate(records, start=3):
        max_row_written = i
        ant_val = (
            int(rec["ant_raw"])
            if rec["ant_raw"].isdigit() and not (len(rec["ant_raw"]) > 1 and rec["ant_raw"].startswith("0"))
            else rec["ant_raw"]
        )
        exec_val = (
            int(rec["exec_raw"])
            if rec["exec_raw"].isdigit() and not (len(rec["exec_raw"]) > 1 and rec["exec_raw"].startswith("0"))
            else rec["exec_raw"]
        )
        consumo_val: Any = exec_val - ant_val if isinstance(ant_val, int) and isinstance(exec_val, int) else ""
        row_values = [
            rec["inst"], rec["medidor"], rec["registro"], rec["rz"], rec["ul"],
            rec.get("fotos", "N-OK"), rec["tipo"], rec["matr"], rec["cod"], rec["data"],
            rec["hora"], rec["endereco"], ant_val, exec_val, consumo_val,
            rec["imp"], rec.get("simulacao", "Faturada"), rec["dig"], rec["apres"],
            rec.get("consistencia", "Faturada"),
        ]
        prev_cells = _extract_row_cells(existing_rows[i]) if i in existing_rows else {}
        cells_xml: list[str] = []
        for c_idx, val in enumerate(row_values, start=1):
            ref = f"{get_column_letter(c_idx)}{i}"
            orig_s = prev_cells.get(c_idx, (None, ""))[0]
            s_attr = f' s="{orig_s}"' if orig_s is not None else ""
            if isinstance(val, int):
                cells_xml.append(f'<c r="{ref}"{s_attr}><v>{val}</v></c>')
            else:
                sval = str(val or "")
                if sval != "":
                    _ = c_idx in text_preserving_cols
                    cells_xml.append(
                        f'<c r="{ref}"{s_attr} t="inlineStr"><is><t xml:space="preserve">{xml_escape(sval)}</t></is></c>'
                    )
                elif orig_s is not None:
                    cells_xml.append(f'<c r="{ref}"{s_attr}/>')
        for c_idx in sorted(prev_cells):
            if c_idx > 20:
                max_col_used = max(max_col_used, c_idx)
                cells_xml.append(prev_cells[c_idx][1])
        rebuilt.append(f'<row r="{i}" spans="1:20">{"".join(cells_xml)}</row>')

    # Preservar células em colunas > 20 nas linhas excedentes (limpando A..T)
    for r_num in sorted(r for r in existing_rows if r >= 3 + len(records)):
        prev_cells = _extract_row_cells(existing_rows[r_num])
        extra = [(c, prev_cells[c][1]) for c in sorted(prev_cells) if c > 20]
        if extra:
            max_row_written = max(max_row_written, r_num)
            max_col_used = max(max_col_used, extra[-1][0])
            rebuilt.append(f'<row r="{r_num}">{"".join(x[1] for x in extra)}</row>')

    new_sd = f'<sheetData>{"".join(rebuilt)}</sheetData>'
    sheet_xml = sheet_xml[: sd_m.start()] + new_sd + sheet_xml[sd_m.end() :]
    new_dim = f"A1:{get_column_letter(max_col_used)}{max(max_row_written, 3)}"
    if re.search(r"<dimension\b[^>]*/>", sheet_xml):
        sheet_xml = re.sub(
            r"<dimension\b([^>]*?)/>",
            lambda dm: f'<dimension {_set_xml_attr(dm.group(1), "ref", new_dim).strip()}/>',
            sheet_xml,
            count=1,
        )
    entries[sheet_path] = sheet_xml.encode("utf-8")

    # Helper para aplicar negrito/texto e remover preenchimento vermelho em xl/styles.xml para aba Hr
    bold_hr_header_s: Optional[str] = None
    plain_hr_text_s: Optional[str] = None
    red_style_ids: set[str] = set()
    clean_hr_style_map: dict[str, str] = {}

    def _is_red_fill_xml(fill_xml: str) -> bool:
        pf_m = re.search(r"<patternFill\b([^>]*?)(?:/>|>([\s\S]*?)</patternFill>)", fill_xml)
        if not pf_m:
            return False
        pt_m = re.search(r'\bpatternType="([^"]*)"', pf_m.group(1))
        pt = (pt_m.group(1) if pt_m else "").lower()
        if not pt or pt in {"none", "gray125"}:
            return False
        inner = pf_m.group(2) or ""
        for ct in re.findall(r"<(?:fgColor|bgColor)\b[^>]*?/?>", inner):
            rgb_m = re.search(r'\brgb="([^"]*)"', ct)
            if rgb_m:
                hx = rgb_m.group(1).strip().lstrip("#")
                hex6 = hx[2:] if len(hx) == 8 else (hx if len(hx) == 6 else "")
                if re.fullmatch(r"[0-9a-fA-F]{6}", hex6):
                    rv, gv, bv = int(hex6[0:2], 16), int(hex6[2:4], 16), int(hex6[4:6], 16)
                    if rv >= 160 and (rv - gv) >= 40 and (rv - bv) >= 40:
                        return True
            idx_m = re.search(r'\bindexed="([^"]*)"', ct)
            if idx_m and idx_m.group(1) in {"2", "10"}:
                return True
        return False

    if "xl/styles.xml" in entries:
        styles_xml = entries["xl/styles.xml"].decode("utf-8")
        xfs_m = re.search(r"(<cellXfs\b([^>]*)>)([\s\S]*?)(<\/cellXfs>)", styles_xml)
        fonts_m = re.search(r"(<fonts\b([^>]*)>)([\s\S]*?)(<\/fonts>)", styles_xml)
        fills_m = re.search(r"(<fills\b([^>]*)>)([\s\S]*?)(<\/fills>)", styles_xml)
        if xfs_m:
            xf_list = [xm.group(0) for xm in re.finditer(r"<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)", xfs_m.group(3))]
            font_list = (
                [fm.group(0) for fm in re.finditer(r"<font\b[^>]*?(?:\/>|>[\s\S]*?<\/font>)", fonts_m.group(3))]
                if fonts_m
                else []
            )
            fill_list = (
                [flm.group(0) for flm in re.finditer(r"<fill\b[^>]*?(?:\/>|>[\s\S]*?<\/fill>)", fills_m.group(3))]
                if fills_m
                else []
            )
            styles_dirty = False
            fonts_dirty = False
            for idx, xf_item in enumerate(xf_list):
                if re.search(r'\bnumFmtId="49"', xf_item) and re.search(r'\bfontId="0"', xf_item):
                    plain_hr_text_s = str(idx)
                    break
            if plain_hr_text_s is None:
                plain_hr_text_s = str(len(xf_list))
                xf_list.append('<xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>')
                styles_dirty = True

            for idx, xf_item in enumerate(xf_list):
                fid_m = re.search(r'\bfillId="(\d+)"', xf_item)
                if fid_m:
                    fidx = int(fid_m.group(1))
                    if 0 <= fidx < len(fill_list) and _is_red_fill_xml(fill_list[fidx]):
                        s_id = str(idx)
                        red_style_ids.add(s_id)
                        open_m = re.match(r"^<xf\b([^>]*?)(\/>|>)", xf_item)
                        if open_m:
                            na = _set_xml_attr(open_m.group(1), "numFmtId", "49")
                            na = _set_xml_attr(na, "applyNumberFormat", "1")
                            na = _set_xml_attr(na, "fillId", "0")
                            na = _set_xml_attr(na, "applyFill", "0")
                            rest = xf_item[open_m.end():]
                            clean_id = str(len(xf_list))
                            xf_list.append(f"<xf {na.strip()}{open_m.group(2)}{rest}")
                            clean_hr_style_map[s_id] = clean_id
                            styles_dirty = True

            if font_list:
                src_font = font_list[0]
                if re.search(r"<b(?:\s|\/|>)", src_font):
                    bold_font_id = "0"
                else:
                    bold_font_xml = (
                        "<font><b/></font>"
                        if src_font.startswith("<font/>")
                        else re.sub(r"^<font(\b[^>]*)>", r"<font\1><b/>", src_font, count=1)
                    )
                    bold_font_id = str(len(font_list))
                    font_list.append(bold_font_xml)
                    fonts_dirty = True
                bold_hr_header_s = str(len(xf_list))
                xf_list.append(
                    f'<xf numFmtId="49" fontId="{bold_font_id}" fillId="0" borderId="0" xfId="0" applyFont="1" applyNumberFormat="1"/>'
                )
                styles_dirty = True

            if styles_dirty or fonts_dirty:
                if styles_dirty:
                    new_xfs_attrs = _set_xml_attr(xfs_m.group(2), "count", str(len(xf_list))).strip()
                    styles_xml = re.sub(
                        r"<cellXfs\b[^>]*>[\s\S]*?</cellXfs>",
                        f"<cellXfs {new_xfs_attrs}>{''.join(xf_list)}</cellXfs>",
                        styles_xml,
                        count=1,
                    )
                if fonts_dirty and fonts_m:
                    new_fonts_attrs = _set_xml_attr(fonts_m.group(2), "count", str(len(font_list))).strip()
                    styles_xml = re.sub(
                        r"<fonts\b[^>]*>[\s\S]*?</fonts>",
                        f"<fonts {new_fonts_attrs}>{''.join(font_list)}</fonts>",
                        styles_xml,
                        count=1,
                    )
                entries["xl/styles.xml"] = styles_xml.encode("utf-8")

    # Nova rotina adicional: copiar "Controle Horario" para aba "Hr" a partir da linha 6
    hr_sheet_found = bool(hr_sheet_path and hr_sheet_path in entries)
    if hr_sheet_found and hr_sheet_path:
        hr_sheet_xml = entries[hr_sheet_path].decode("utf-8")
    else:
        n = 1
        while f"xl/worksheets/sheet{n}.xml" in entries:
            n += 1
        k = 1
        while f"rId{k}" in rel_map:
            k += 1
        next_rid = f"rId{k}"
        max_sid += 1
        next_sid = str(max_sid)
        hr_sheet_id = next_sid
        hr_sheet_path = f"xl/worksheets/sheet{n}.xml"
        hr_sheet_name = "Hr"
        rel_map[next_rid] = f"worksheets/sheet{n}.xml"
        wb_xml = wb_xml.replace("</sheets>", f'<sheet name="Hr" sheetId="{next_sid}" r:id="{next_rid}"/></sheets>')
        rels_xml = entries["xl/_rels/workbook.xml.rels"].decode("utf-8").replace(
            "</Relationships>",
            f'<Relationship Id="{next_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{n}.xml"/></Relationships>',
        )
        ct_xml = entries["[Content_Types].xml"].decode("utf-8")
        if f'PartName="/{hr_sheet_path}"' not in ct_xml:
            ct_xml = ct_xml.replace(
                "</Types>",
                f'<Override PartName="/{hr_sheet_path}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
            )
        entries["xl/_rels/workbook.xml.rels"] = rels_xml.encode("utf-8")
        entries["[Content_Types].xml"] = ct_xml.encode("utf-8")

        max_lens = [len(h) for h in CONTROLE_HORARIO_HEADERS]
        for ch in hr_rows:
            vals = [ch["matricula"], ch["data"], ch["hora_inicial"], ch["hora_final"], ch["tempo_servico"]]
            for i_c, v in enumerate(vals):
                max_lens[i_c] = max(max_lens[i_c], len(str(v or "")))
        cols_xml = "".join(
            f'<col min="{i_c + 1}" max="{i_c + 1}" width="{min(max(ln + 5, 14), 40)}" customWidth="1"/>'
            for i_c, ln in enumerate(max_lens)
        )
        hr_sheet_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<dimension ref="A1:E5"/>'
            '<sheetViews><sheetView workbookViewId="0"/></sheetViews>'
            '<sheetFormatPr defaultRowHeight="15"/>'
            f'<cols>{cols_xml}</cols><sheetData/></worksheet>'
        )

    hr_sd_m = re.search(r"(<sheetData\b[^>]*>[\s\S]*?</sheetData>|<sheetData\b[^>]*/>)", hr_sheet_xml)
    if not hr_sd_m:
        raise CemigValidationError("Tag <sheetData> não encontrada na aba Hr.")

    hr_existing_rows: dict[int, str] = {}
    hr_existing_attrs: dict[int, str] = {}
    for rm in re.finditer(r"<row\b([^>]*?)(?:/>|>[\s\S]*?</row>)", hr_sd_m.group(0)):
        r_m = re.search(r'\br="(\d+)"', rm.group(1))
        if r_m:
            rn = int(r_m.group(1))
            hr_existing_rows[rn] = rm.group(0)
            hr_existing_attrs[rn] = rm.group(1)

    all_hr_samples: list[tuple[str, dict[int, Optional[str]], bool]] = []
    for r_num in sorted(r for r in hr_existing_rows if r >= 6):
        c_map = _extract_row_cells(hr_existing_rows[r_num])
        col_styles: dict[int, Optional[str]] = {}
        has_any_s = False
        has_red = False
        for c_idx in range(1, len(CONTROLE_HORARIO_HEADERS) + 1):
            sa = c_map.get(c_idx, (None, ""))[0]
            if sa is not None:
                has_any_s = True
                if sa in red_style_ids:
                    has_red = True
            col_styles[c_idx] = sa
        if has_any_s:
            all_hr_samples.append((hr_existing_attrs.get(r_num, ""), col_styles, has_red))
        if len(all_hr_samples) >= 6:
            break
    non_red_hr_samples = [s for s in all_hr_samples if not s[2]]
    template_hr_samples = (non_red_hr_samples if non_red_hr_samples else all_hr_samples)[:2]

    hr_rebuilt: list[str] = []
    hr_max_row_written = 5
    hr_max_col_used = len(CONTROLE_HORARIO_HEADERS)

    if hr_sheet_found:
        for r_num in sorted(r for r in hr_existing_rows if r < 6):
            hr_rebuilt.append(hr_existing_rows[r_num])
            hr_max_row_written = max(hr_max_row_written, r_num)
            for c_idx in _extract_row_cells(hr_existing_rows[r_num]):
                hr_max_col_used = max(hr_max_col_used, c_idx)
    else:
        hr_hdr_cells: list[str] = []
        for c_idx, h_name in enumerate(CONTROLE_HORARIO_HEADERS, start=1):
            ref = f"{get_column_letter(c_idx)}5"
            s_attr = f' s="{bold_hr_header_s}"' if bold_hr_header_s is not None else ""
            hr_hdr_cells.append(f'<c r="{ref}"{s_attr} t="inlineStr"><is><t>{xml_escape(h_name)}</t></is></c>')
        hr_rebuilt.append(f'<row r="5" spans="1:5">{"".join(hr_hdr_cells)}</row>')

    for offset_ch, ch in enumerate(hr_rows):
        idx_ch = 6 + offset_ch
        hr_max_row_written = idx_ch
        row_vals = [ch["matricula"], ch["data"], ch["hora_inicial"], ch["hora_final"], ch["tempo_servico"]]
        prev_cells = _extract_row_cells(hr_existing_rows[idx_ch]) if idx_ch in hr_existing_rows else {}
        fallback_sample = template_hr_samples[offset_ch % len(template_hr_samples)] if template_hr_samples else None
        cells_xml = []
        for c_idx, val in enumerate(row_vals, start=1):
            ref = f"{get_column_letter(c_idx)}{idx_ch}"
            orig_s = prev_cells.get(c_idx, (None, ""))[0]
            if orig_s is None and fallback_sample is not None:
                orig_s = fallback_sample[1].get(c_idx)
            if orig_s is not None and orig_s in red_style_ids and fallback_sample is not None:
                fb_s = fallback_sample[1].get(c_idx)
                if fb_s is not None and fb_s not in red_style_ids:
                    orig_s = fb_s
            use_s = clean_hr_style_map.get(orig_s, orig_s) if orig_s is not None else plain_hr_text_s
            s_attr = f' s="{use_s}"' if use_s is not None else ""
            sval = str(val or "")
            if sval != "":
                cells_xml.append(
                    f'<c r="{ref}"{s_attr} t="inlineStr"><is><t xml:space="preserve">{xml_escape(sval)}</t></is></c>'
                )
            elif use_s is not None:
                cells_xml.append(f'<c r="{ref}"{s_attr}/>')
        for c_idx in sorted(prev_cells):
            if c_idx > len(CONTROLE_HORARIO_HEADERS):
                hr_max_col_used = max(hr_max_col_used, c_idx)
                cells_xml.append(prev_cells[c_idx][1])
        base_r_attrs = hr_existing_attrs.get(idx_ch) or (fallback_sample[0] if fallback_sample is not None else "")
        r_attrs = _set_xml_attr(base_r_attrs, "r", str(idx_ch)).strip() if base_r_attrs else f'r="{idx_ch}" spans="1:5"'
        hr_rebuilt.append(f'<row {r_attrs}>{"".join(cells_xml)}</row>')

    for r_num in sorted(r for r in hr_existing_rows if r >= 6 + len(hr_rows)):
        prev_cells = _extract_row_cells(hr_existing_rows[r_num])
        extra = [(c, prev_cells[c][1]) for c in sorted(prev_cells) if c > len(CONTROLE_HORARIO_HEADERS)]
        if extra:
            hr_max_row_written = max(hr_max_row_written, r_num)
            hr_max_col_used = max(hr_max_col_used, extra[-1][0])
            hr_rebuilt.append(f'<row r="{r_num}">{"".join(x[1] for x in extra)}</row>')

    new_hr_sd = f'<sheetData>{"".join(hr_rebuilt)}</sheetData>'
    hr_sheet_xml = hr_sheet_xml[: hr_sd_m.start()] + new_hr_sd + hr_sheet_xml[hr_sd_m.end() :]

    def _update_range_end(ref_str: str, target_end: int) -> Optional[str]:
        parts = ref_str.split(":")
        if len(parts) != 2:
            return None
        m1 = re.match(r"^([A-Za-z]+)(\d+)$", parts[0].strip())
        m2 = re.match(r"^([A-Za-z]+)(\d+)$", parts[1].strip())
        if not m1 or not m2:
            return None
        c1 = openpyxl.utils.column_index_from_string(m1.group(1).upper())
        r1 = int(m1.group(2))
        if c1 > 5 or r1 > 6:
            return None
        return f"{m1.group(1).upper()}{r1}:{m2.group(1).upper()}{max(target_end, r1)}"

    hr_table_end = max(5 + len(hr_rows), 6)
    hr_sheet_xml = re.sub(
        r"<autoFilter\b([^>]*?)(/?)>",
        lambda m: (
            f'<autoFilter {_set_xml_attr(m.group(1), "ref", nr).strip()}{m.group(2)}>'
            if (rm := re.search(r'\bref="([^"]*)"', m.group(1))) and (nr := _update_range_end(rm.group(1), hr_table_end))
            else m.group(0)
        ),
        hr_sheet_xml,
    )

    if "<tableParts" in hr_sheet_xml and hr_sheet_path:
        s_dir, _, s_file = hr_sheet_path.rpartition("/")
        s_rels_path = f"{s_dir}/_rels/{s_file}.rels"
        if s_rels_path in entries:
            s_rels_xml = entries[s_rels_path].decode("utf-8")
            s_rel_map: dict[str, str] = {}
            for rm in re.finditer(r"<Relationship\b([^>]*?)/?>", s_rels_xml):
                sid_m = re.search(r'\bId="([^"]*)"', rm.group(1))
                stgt_m = re.search(r'\bTarget="([^"]*)"', rm.group(1))
                if sid_m and stgt_m:
                    s_rel_map[sid_m.group(1)] = stgt_m.group(1)
            for tpm in re.finditer(r"<tablePart\b([^>]*?)/>", hr_sheet_xml):
                rid_m = re.search(r'\b(?:r:)?id="([^"]*)"', tpm.group(1))
                if not rid_m or rid_m.group(1) not in s_rel_map:
                    continue
                tgt = s_rel_map[rid_m.group(1)].lstrip("/")
                t_path = tgt if tgt.startswith("xl/") else (f"xl/{tgt[3:]}" if tgt.startswith("../") else f"{s_dir}/{tgt}")
                if t_path in entries:
                    t_xml = entries[t_path].decode("utf-8")
                    t_xml = re.sub(
                        r"<table\b([^>]*?)>",
                        lambda tm: (
                            f'<table {_set_xml_attr(tm.group(1), "ref", nr).strip()}>'
                            if (rm := re.search(r'\bref="([^"]*)"', tm.group(1))) and (nr := _update_range_end(rm.group(1), hr_table_end))
                            else tm.group(0)
                        ),
                        t_xml,
                        count=1,
                    )
                    t_xml = re.sub(
                        r"<autoFilter\b([^>]*?)(/?)>",
                        lambda am: (
                            f'<autoFilter {_set_xml_attr(am.group(1), "ref", nr).strip()}{am.group(2)}>'
                            if (rm := re.search(r'\bref="([^"]*)"', am.group(1))) and (nr := _update_range_end(rm.group(1), hr_table_end))
                            else am.group(0)
                        ),
                        t_xml,
                    )
                    entries[t_path] = t_xml.encode("utf-8")

    # Congelar linhas 1 a 5 na aba Hr (equivale a ws.freeze_panes = "A6")
    pane_xml = '<pane ySplit="5" topLeftCell="A6" activePane="bottomLeft" state="frozen"/>'
    if re.search(r"<sheetViews\b[^>]*>[\s\S]*?</sheetViews>", hr_sheet_xml):
        def _freeze_sv(sv_m: re.Match[str]) -> str:
            inner = re.sub(r"<pane\b[^>]*?(?:/>|>[\s\S]*?</pane>)", "", sv_m.group(2))
            if re.search(r"<sheetView\b([^>]*?)/>", inner):
                inner = re.sub(
                    r"<sheetView\b([^>]*?)/>",
                    rf'<sheetView\1>{pane_xml}<selection pane="bottomLeft" activeCell="A6" sqref="A6"/></sheetView>',
                    inner,
                    count=1,
                )
            elif re.search(r"<sheetView\b([^>]*?)>", inner):
                inner = re.sub(r"<sheetView\b([^>]*?)>", rf"<sheetView\1>{pane_xml}", inner, count=1)
                if "<selection" in inner:
                    inner = re.sub(
                        r"<selection\b([^>]*?)(/?)>",
                        lambda sm: f'<selection {_set_xml_attr(_set_xml_attr(_set_xml_attr(sm.group(1), "pane", "bottomLeft"), "activeCell", "A6"), "sqref", "A6").strip()}{sm.group(2)}>',
                        inner,
                        count=1,
                    )
                else:
                    inner = inner.replace("</sheetView>", '<selection pane="bottomLeft" activeCell="A6" sqref="A6"/></sheetView>', 1)
            return f"{sv_m.group(1)}{inner}{sv_m.group(3)}"
        hr_sheet_xml = re.sub(r"(<sheetViews\b[^>]*>)([\s\S]*?)(</sheetViews>)", _freeze_sv, hr_sheet_xml, count=1)
    else:
        sv_block = f'<sheetViews><sheetView workbookViewId="0">{pane_xml}<selection pane="bottomLeft" activeCell="A6" sqref="A6"/></sheetView></sheetViews>'
        if "<sheetFormatPr" in hr_sheet_xml:
            hr_sheet_xml = hr_sheet_xml.replace("<sheetFormatPr", f"{sv_block}<sheetFormatPr", 1)
        elif "<cols" in hr_sheet_xml:
            hr_sheet_xml = hr_sheet_xml.replace("<cols", f"{sv_block}<cols", 1)
        else:
            hr_sheet_xml = hr_sheet_xml.replace("<sheetData", f"{sv_block}<sheetData", 1)

    new_hr_dim = f"A1:{get_column_letter(hr_max_col_used)}{max(hr_max_row_written, 6)}"
    if re.search(r"<dimension\b[^>]*/>", hr_sheet_xml):
        hr_sheet_xml = re.sub(
            r"<dimension\b([^>]*?)/>",
            lambda dm: f'<dimension {_set_xml_attr(dm.group(1), "ref", new_hr_dim).strip()}/>',
            hr_sheet_xml,
            count=1,
        )
    entries[hr_sheet_path] = hr_sheet_xml.encode("utf-8")

    # Remover entradas de calcChain apenas para células sobrescritas em RGeral (A3:T...) e Hr (A6:E...)
    if "xl/calcChain.xml" in entries and (target_sheet_id or hr_sheet_id):
        cc_xml = entries["xl/calcChain.xml"].decode("utf-8")
        changed_cc = False

        def _filter_cc(match: re.Match[str]) -> str:
            nonlocal changed_cc
            attrs = match.group(1)
            i_m = re.search(r'\bi="([^"]*)"', attrs)
            r_m = re.search(r'\br="([A-Za-z]+)(\d+)"', attrs)
            if i_m and r_m:
                c_idx = openpyxl.utils.column_index_from_string(r_m.group(1).upper())
                r_idx = int(r_m.group(2))
                if target_sheet_id and i_m.group(1) == target_sheet_id and r_idx >= 3 and c_idx <= 20:
                    changed_cc = True
                    return ""
                if hr_sheet_id and i_m.group(1) == hr_sheet_id and r_idx >= 6 and c_idx <= 5:
                    changed_cc = True
                    return ""
            return match.group(0)

        cc_xml = re.sub(r"<c\b([^>]*?)/>", _filter_cc, cc_xml)
        if changed_cc:
            if not re.search(r"<c\b", cc_xml):
                entries.pop("xl/calcChain.xml", None)
                rels_xml = re.sub(
                    r'<Relationship\b[^>]*Target="[^"]*calcChain\.xml"[^>]*/>',
                    "",
                    entries["xl/_rels/workbook.xml.rels"].decode("utf-8"),
                )
                entries["xl/_rels/workbook.xml.rels"] = rels_xml.encode("utf-8")
                ct_xml = re.sub(
                    r'<Override\b[^>]*PartName="/xl/calcChain\.xml"[^>]*/>',
                    "",
                    entries["[Content_Types].xml"].decode("utf-8"),
                )
                entries["[Content_Types].xml"] = ct_xml.encode("utf-8")
            else:
                entries["xl/calcChain.xml"] = cc_xml.encode("utf-8")

    # Garantir recálculo automático nas demais abas (Resumo, Dashboard, etc.) ao abrir no Excel
    if re.search(r"<calcPr\b[^>]*?/?>", wb_xml):
        wb_xml = re.sub(
            r"<calcPr\b([^>]*?)(/?)>",
            lambda cm: f'<calcPr {_set_xml_attr(cm.group(1), "fullCalcOnLoad", "1").strip()}{cm.group(2)}>',
            wb_xml,
            count=1,
        )
    elif "</workbook>" in wb_xml:
        if "<extLst" in wb_xml:
            wb_xml = wb_xml.replace("<extLst", '<calcPr fullCalcOnLoad="1"/><extLst', 1)
        else:
            wb_xml = wb_xml.replace("</workbook>", '<calcPr fullCalcOnLoad="1"/></workbook>', 1)
    entries["xl/workbook.xml"] = wb_xml.encode("utf-8")

    # Se existirem caches de PivotTable, marcar refreshOnLoad="1"
    for fname in list(entries.keys()):
        if re.match(r"^xl/pivotCache/pivotCacheDefinition\d+\.xml$", fname, re.I):
            pc_xml = entries[fname].decode("utf-8")
            updated_pc = re.sub(
                r"<pivotCacheDefinition\b([^>]*?)>",
                lambda pm: f'<pivotCacheDefinition {_set_xml_attr(pm.group(1), "refreshOnLoad", "1").strip()}>',
                pc_xml,
                count=1,
            )
            entries[fname] = updated_pc.encode("utf-8")

    out_stream = io.BytesIO()
    with zipfile.ZipFile(out_stream, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            zout.writestr(name, data)

    return (
        out_stream.getvalue(),
        sheet_found,
        hr_sheet_found,
        hr_sheet_name,
        list(RELATORIO_GERAL_HEADERS),
        original_sheets,
        input_pivot_count,
        input_chart_count,
        input_has_vba,
        hr_rows,
    )


def fill_relatorio_geral_template_bytes(
    modelo_bytes: bytes,
    records: list[dict[str, Any]],
    modelo_filename: str = "Relatorio Geral.xlsx",
    controle_horario: Optional[list[dict[str, str]]] = None,
) -> bytes:
    is_xlsm = modelo_filename.lower().endswith(".xlsm")
    ext_label = ".xlsm" if is_xlsm else ".xlsx"
    out_name = f"Relatorio Geral{ext_label}"
    print(f"[RGeral] Modelo recebido: {modelo_filename}, {len(modelo_bytes)} bytes, extensão: {ext_label}")

    (
        out_bytes,
        sheet_found,
        hr_sheet_found,
        hr_sheet_name,
        hdrs,
        original_sheets,
        input_pivot_count,
        input_chart_count,
        input_has_vba,
        hr_rows,
    ) = _patch_xlsm_zip_rgeral(modelo_bytes, records, controle_horario)

    print(f"[RGeral] Abas do modelo original: {original_sheets}")
    print(f"[RGeral] Aba 'RGeral' encontrada: {'sim' if sheet_found else 'não'}")
    print(f"[RGeral] Cabeçalhos na linha 1: {hdrs}")
    print(f"[RGeral] Linhas de dados a colar: {len(records)}")
    print(f"[RGeral] Dados colados como VALORES (não fórmulas): {len(records)} linhas x 20 colunas")
    if records:
        print(f"[RGeral] Dados colados a partir de A3 até T{2 + len(records)}")
    print(f"[Hr] Aba 'Hr' encontrada: {'sim' if hr_sheet_found else 'não'}")
    print(f"[Hr] Linhas copiadas do Controle Horário (a partir da linha 2): {len(hr_rows)}")
    print("[Hr] Ordenação aplicada: Matricula (A-Z) e Data (crescente)")
    print("[Hr] Congelamento aplicado: linhas 1 a 5")
    print("[Hr] Formatação de tabela preservada: sim")
    print(f"[Hr] Dados colados a partir da linha 6 da aba 'Hr' até a linha {len(hr_rows) + 5}")
    print(f"[RGeral] Arquivo gerado: {out_name}, {len(out_bytes)} bytes (modelo enviado: {len(modelo_bytes)} bytes)")

    try:
        with zipfile.ZipFile(io.BytesIO(out_bytes), "r") as zchk:
            out_files = zchk.namelist()
            has_vba = "xl/vbaProject.bin" in out_files
            out_pivot_count = sum(1 for n in out_files if re.match(r"^xl/pivotTables/pivotTable\d+\.xml$", n, re.I))
            out_chart_count = sum(1 for n in out_files if re.match(r"^xl/charts/chart\d+\.xml$", n, re.I))
            print(f"[RGeral] PivotTables preservadas: {out_pivot_count}")
            print(f"[RGeral] Gráficos preservados: {out_chart_count}")
            if out_pivot_count < input_pivot_count:
                raise RuntimeError(f"PivotTables perdidas na gravação ({out_pivot_count} < {input_pivot_count})")
            if out_chart_count < input_chart_count:
                raise RuntimeError(f"Gráficos perdidos na gravação ({out_chart_count} < {input_chart_count})")
            if is_xlsm:
                print(f"[RGeral] vbaProject.bin preservado: {'sim' if has_vba else 'não'}")
                if input_has_vba and not has_vba:
                    raise RuntimeError("xl/vbaProject.bin ausente após gravação do .xlsm")
            else:
                print("[RGeral] vbaProject.bin preservado: não-aplicável")

        chk_wb = openpyxl.load_workbook(io.BytesIO(out_bytes), read_only=True, keep_vba=is_xlsm)
        final_sheets = list(chk_wb.sheetnames)
        missing_sheets = [s for s in original_sheets if s not in final_sheets]
        print(f"[RGeral] Abas preservadas no arquivo final: {final_sheets}")
        print(f"[RGeral] Match de abas (original = final): {'sim' if not missing_sheets else 'não'}")
        if missing_sheets:
            print(f"[RGeral] Abas perdidas: {missing_sheets}")
            for missing in missing_sheets:
                print(f"[ERRO] Aba {missing} perdida na gravação")
            chk_wb.close()
            raise RuntimeError(f"Abas originais perdidas na gravação: {', '.join(missing_sheets)}")
        if "RGeral" not in final_sheets:
            chk_wb.close()
            print("[ERRO] Aba RGeral perdida na gravação")
            raise RuntimeError("Aba RGeral ausente ao reabrir arquivo gerado.")
        if hr_sheet_name not in final_sheets:
            chk_wb.close()
            print(f"[ERRO] Aba {hr_sheet_name} perdida na gravação")
            raise RuntimeError(f"Aba {hr_sheet_name} ausente ao reabrir arquivo gerado.")
        ws_chk = chk_wb["RGeral"]
        for r_idx, row_vals in enumerate(
            ws_chk.iter_rows(min_row=3, max_row=2 + min(len(records), 50), min_col=1, max_col=20, values_only=True),
            start=3,
        ):
            for c_idx, cell_val in enumerate(row_vals, start=1):
                if isinstance(cell_val, str) and cell_val.startswith("="):
                    chk_wb.close()
                    raise RuntimeError(
                        f"Célula {get_column_letter(c_idx)}{r_idx} em RGeral contém fórmula ({cell_val}) em vez de valor estático."
                    )
        ws_hr_chk = chk_wb[hr_sheet_name]
        actual_hr_rows = 0
        for row_vals in ws_hr_chk.iter_rows(min_row=6, min_col=1, max_col=5, values_only=True):
            if any(str(v or "").strip() != "" for v in row_vals):
                actual_hr_rows += 1
        hr_match = actual_hr_rows == len(hr_rows)
        print(
            f"[Hr] Verificação pós-gravação: aba '{hr_sheet_name}' tem {actual_hr_rows} linhas de dados a partir da linha 6. Match com Controle Horário (linhas 2 a {len(hr_rows) + 1}): {'sim' if hr_match else 'não'}"
        )
        if not hr_match:
            chk_wb.close()
            raise RuntimeError(
                f"Contagem de linhas da aba '{hr_sheet_name}' ({actual_hr_rows}) difere do Controle Horário ({len(hr_rows)})."
            )
        chk_wb.close()
        print("[RGeral] Reabertura pós-gravação: sucesso")
    except Exception as exc:
        print("[ERRO] Arquivo gerado está corrompido")
        print(f"[RGeral] ERRO: {exc}")
        print("[RGeral] Reabertura pós-gravação: falha")
        raise
    return out_bytes


def _build_output_workbook(
    final_headers: list[str],
    records: list[dict[str, Any]],
    ul_matr_pairs: list[tuple[str, str]],
    planilha3_grid: Optional[list[list[str]]],
    imported_meters_count: int,
) -> tuple[bytes, dict[str, int]]:
    kpi_counts = {
        "unique_instalacoes_count": sum(1 for r in records if str(r.get("inst") or "").strip() != ""),
        "rural_count": sum(1 for r in records if r["tipo"] == "Rural"),
        "povoado_count": sum(1 for r in records if r["tipo"] == "Povoado"),
        "urbano_count": sum(1 for r in records if r["tipo"] == "Urbano"),
    }

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "ControleLeitura"
    ws.freeze_panes = "A2"

    ws_filtros = wb.create_sheet("Filtros")
    p3_rows = planilha3_grid if planilha3_grid is not None else [
        ["RZ_UL_LV", "MATRÍCULA", "", "Consistencia", "", "", "Nosb", "", "", "Fotos", ""],
        *[[u, m] for u, m in ul_matr_pairs],
    ]
    _ensure_rect(p3_rows, 11)
    for r_idx, row in enumerate(p3_rows, start=1):
        for c_idx, val in enumerate(row, start=1):
            if val != "":
                c = ws_filtros.cell(r_idx, c_idx, val)
                c.number_format = "@"
    filtros_rows = min(max(len(p3_rows), 50), 20000)

    if not ws_filtros.cell(1, 4).value:
        ws_filtros.cell(1, 4, "Consistencia")
    if not ws_filtros.cell(1, 7).value:
        ws_filtros.cell(1, 7, "Nosb")
    if not ws_filtros.cell(1, 10).value:
        ws_filtros.cell(1, 10, "Fotos")

    filtros_fills = {
        4: PatternFill("solid", fgColor="DCE6F1"),
        5: PatternFill("solid", fgColor="DCE6F1"),
        7: PatternFill("solid", fgColor="E2EFDA"),
        8: PatternFill("solid", fgColor="E2EFDA"),
        10: PatternFill("solid", fgColor="FFF2CC"),
        11: PatternFill("solid", fgColor="FFF2CC"),
    }
    for r_idx in range(1, filtros_rows + 1):
        for col_num, fill_obj in filtros_fills.items():
            cell = ws_filtros.cell(r_idx, col_num)
            cell.fill = fill_obj
            if r_idx == 1:
                cell.font = Font(name="Calibri", size=11, bold=True, color="0F172A")

    vlookup_end_row = max(50000, len(p3_rows))
    align = Alignment(horizontal="left", vertical="bottom", wrap_text=False)

    for c_idx, h_name in enumerate(final_headers, start=1):
        cell = ws.cell(1, c_idx, h_name)
        cell.alignment = align
        cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        fill_hex = "0F766E" if 18 <= c_idx <= 20 else ("1E293B" if c_idx > 20 else "0F172A")
        cell.fill = PatternFill("solid", fgColor=fill_hex)

    print(f"[DIAG] Total de linhas no DataFrame tratado (antes de gravar): {len(records)}")
    print(f"[DIAG] Total de colunas no DataFrame tratado: {len(final_headers)} — colunas: {final_headers}")
    print(f"[DIAG] Shape do DataFrame antes de gravar: {len(records)} x {len(final_headers)}")
    if records:
        print(f"[DIAG] Primeira linha: {records[0]!r}")
        print(f"[DIAG] Última linha: {records[-1]!r}")

    for idx, rec in enumerate(records, start=2):
        ant_val = (
            int(rec["ant_raw"])
            if rec["ant_raw"].isdigit() and not (len(rec["ant_raw"]) > 1 and rec["ant_raw"].startswith("0"))
            else rec["ant_raw"]
        )
        exec_val = (
            int(rec["exec_raw"])
            if rec["exec_raw"].isdigit() and not (len(rec["exec_raw"]) > 1 and rec["exec_raw"].startswith("0"))
            else rec["exec_raw"]
        )

        row_values = [
            rec["inst"],
            rec["medidor"],
            rec["registro"],
            rec["rz"],
            rec["ul"],
            f"=VLOOKUP(D{idx},Filtros!$A$1:$B${vlookup_end_row},2,0)",
            rec["tipo"],
            rec["cod"],
            rec["data"],
            rec["hora"],
            rec["endereco"],
            ant_val,
            exec_val,
            f"=SUM(M{idx}-L{idx})",
            rec["imp"],
            rec["dig"],
            rec["apres"],
            f'=IFERROR(VLOOKUP(B{idx},Filtros!$D$1:$E${vlookup_end_row},2,0),"Faturada")',
            f'=IFERROR(VLOOKUP(B{idx},Filtros!$G$1:$H${vlookup_end_row},2,0),"Faturada")',
            f'=IFERROR(VLOOKUP(B{idx},Filtros!$J$1:$K${vlookup_end_row},2,0),"N-OK")',
            *rec["extra_vals"],
        ]
        for c_idx, val in enumerate(row_values, start=1):
            cell = ws.cell(idx, c_idx, val)
            cell.alignment = align
            if c_idx in (5, 9, 17) or (
                isinstance(val, str) and val.isdigit() and len(val) > 1 and val.startswith("0")
            ):
                cell.number_format = "@"

    last_row = len(records) + 1
    last_col_letter = get_column_letter(len(final_headers))
    tab = Table(displayName="Tabela1", ref=f"A1:{last_col_letter}{last_row}")
    tab.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    ws.add_table(tab)

    for c_idx in range(1, len(final_headers) + 1):
        col_letter = get_column_letter(c_idx)
        ws.column_dimensions[col_letter].width = max(len(final_headers[c_idx - 1]) + 4, 14)
        if c_idx in (1, 2, 3, 4, 5, 9, 17):
            ws.column_dimensions[col_letter].number_format = "@"

    controle_horario = build_controle_horario_rows(records)
    ws_ch = wb.create_sheet("Controle Horario")
    ws_ch.freeze_panes = "A2"
    ws_ch.auto_filter.ref = "A1:E1"
    for c_idx, h_name in enumerate(CONTROLE_HORARIO_HEADERS, start=1):
        cell = ws_ch.cell(1, c_idx, h_name)
        cell.alignment = align
        cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="0F172A")
        ws_ch.column_dimensions[get_column_letter(c_idx)].width = max(len(h_name) + 6, 15)

    for r_idx, ch in enumerate(controle_horario, start=2):
        vals = [ch["matricula"], ch["data"], ch["hora_inicial"], ch["hora_final"], ch["tempo_servico"]]
        for c_idx, val in enumerate(vals, start=1):
            cell = ws_ch.cell(r_idx, c_idx, val)
            cell.alignment = align
            cell.number_format = "@"

    out_stream = io.BytesIO()
    wb.save(out_stream)
    out_bytes = out_stream.getvalue()

    verify_wb = openpyxl.load_workbook(io.BytesIO(out_bytes), read_only=True)
    verify_ws = verify_wb["ControleLeitura"]
    xlsx_rows = list(verify_ws.iter_rows(values_only=True))
    xlsx_headers = [str(v or "") for v in (xlsx_rows[0] if xlsx_rows else [])]
    xlsx_data_rows = max(0, len(xlsx_rows) - 1)
    xlsx_cols = len(xlsx_headers)
    match_post_write = xlsx_data_rows == len(records) and xlsx_cols == len(final_headers)
    match_meters = imported_meters_count == len(records) == xlsx_data_rows
    print(f"[DIAG] Total de linhas efetivamente gravadas no .xlsx: {xlsx_data_rows}")
    print(f"[DIAG] Total de colunas efetivamente gravadas: {xlsx_cols} — colunas: {xlsx_headers}")
    print(f"[DIAG] Shape do .xlsx após gravação: {xlsx_data_rows} x {xlsx_cols}")
    print(f"[DIAG] Tamanho do .xlsx gerado: {len(out_bytes)} bytes")
    print(f"[DIAG] Verificação pós-gravação: .xlsx tem {xlsx_data_rows} linhas; DataFrame tem {len(records)} linhas. Match: {'sim' if match_post_write else 'não'}")
    print(f"[DIAG] Total de medidores no arquivo importado: {imported_meters_count}")
    print(f"[DIAG] Total de medidores na tabela final: {len(records)}")
    print(f"[DIAG] Total de medidores no .xlsx exportado: {xlsx_data_rows}")
    print(f"[DIAG] Match (importado = final = exportado): {'sim' if match_meters else 'não'}")
    if not match_meters or not match_post_write:
        print(f"[DIAG] TRUNCAMENTO/OMISSÃO DETECTADO: importado={imported_meters_count}, final={len(records)}, exportado={xlsx_data_rows}, diferença={imported_meters_count - xlsx_data_rows}")
    verify_wb.close()

    return out_bytes, kpi_counts


def is_leitura_3line_layout(grid: list[list[str]]) -> bool:
    for row in grid[:300]:
        if len(row) < 4:
            continue
        norm_a = _norm(row[0])
        norm_b = _norm(row[1])
        norm_c = _norm(row[2])
        norm_d = _norm(row[3])
        norm_joined = " | ".join(_norm(c) for c in row)

        if norm_a == "unidade" and norm_b == "medidor" and ("t. reg" in norm_c or "t.reg" in norm_c or "t reg" in norm_c):
            return True
        if norm_b == "medidor" and norm_d == "oc" and ("a exec" in norm_joined or "exec" in norm_joined):
            return True
        if norm_a == "cliente" and "endereco" in norm_joined and ("qtd dig" in norm_joined or "qtd. dig" in norm_joined):
            return True
    return False


def _is_time_like(val: str) -> bool:
    return bool(re.match(r"^\d{1,2}:\d{2}(:\d{2})?\s*(AM|PM)?$", val.strip(), re.I))


def _is_cpf_cnpj_or_id(val: str) -> bool:
    clean = val.strip()
    if not clean or re.search(r"[a-zA-Z]", clean):
        return False
    digits = re.sub(r"\D", "", clean)
    return len(digits) >= 6 and bool(re.match(r"^[\d.\-/\s]+$", clean))


def process_leitura_3line_grid(
    raw_grid: list[list[str]],
    p3_grid: Optional[list[list[str]]],
    warnings: list[str],
    consistencia_bytes: Optional[bytes] = None,
    nosb_bytes: Optional[bytes] = None,
    fotos_bytes: Optional[bytes] = None,
    consistencia_filename: Optional[str] = None,
    nosb_filename: Optional[str] = None,
    fotos_filename: Optional[str] = None,
    is_pdf_source: bool = False,
) -> tuple[bytes, ProcessingReport]:
    raw_rows = len(raw_grid)
    raw_cols = max((len(r) for r in raw_grid), default=0)
    print(f"[DIAG] Linhas lidas no arquivo bruto: {raw_rows}")

    header_rows_ignored = 0
    aux_rows_merged = 0
    current_rz_ul_lv = ""
    current_leiturista = ""
    blocks: list[dict[str, Any]] = []
    active_block: Optional[dict[str, Any]] = None

    def flush_active() -> None:
        nonlocal active_block
        if active_block is not None:
            blocks.append(active_block)
            active_block = None

    def extract_page_context(row: list[str]) -> None:
        nonlocal current_rz_ul_lv, current_leiturista
        for c_idx, raw_cell in enumerate(row):
            cell = raw_cell.strip()
            if not cell:
                continue
            n = _norm(cell)
            if n.startswith("unidade de leitura") and "inicial" not in n and "final" not in n:
                after_colon = cell.split(":", 1)[1].strip() if ":" in cell else ""
                if after_colon:
                    current_rz_ul_lv = after_colon
                else:
                    for nxt in row[c_idx + 1 :]:
                        nxt_val = nxt.strip()
                        if nxt_val and "data" not in _norm(nxt_val):
                            current_rz_ul_lv = nxt_val
                            break
            if n.startswith("leiturista"):
                code = cell.split(":", 1)[1].strip() if ":" in cell else ""
                if not code:
                    for nxt in row[c_idx + 1 :]:
                        nxt_val = nxt.strip()
                        if nxt_val and "tipo" not in _norm(nxt_val):
                            code = nxt_val
                            break
                if code:
                    current_leiturista = code

    def is_header_or_banner(row: list[str]) -> bool:
        if not any(c.strip() for c in row):
            return False
        norm_a = _norm(row[0]) if len(row) > 0 else ""
        norm_b = _norm(row[1]) if len(row) > 1 else ""
        norm_c = _norm(row[2]) if len(row) > 2 else ""
        norm_joined = " ".join(_norm(c) for c in row)

        if (
            "cemig distribuicao" in norm_a
            or norm_a == "sequencia de leitura executada"
            or bool(re.search(r"\bpag\.\s*\d+\s*/", norm_joined))
            or "unidade de leitura final" in norm_joined
            or "unidade de leitura inicial" in norm_joined
            or norm_a.startswith("unidade de leitura")
            or "unidade de leitura:" in norm_joined
            or norm_a.startswith("leiturista:")
            or "leiturista:" in norm_joined
            or norm_a == "leiturista"
            or "tipo de leitura:" in norm_joined
            or norm_a.startswith("data inicio")
            or "data termino" in norm_joined
            or (norm_a == "contrato" and "mes/ano" in norm_joined)
            or bool(re.match(r"^[-=_]{5,}$", norm_a))
        ):
            return True

        if re.match(r"^\d{8,}$", norm_a) and re.match(r"^\d{1,2}/\d{4}$", norm_b) and not norm_c:
            return True

        if norm_a == "unidade" and norm_b == "medidor":
            return True
        if norm_b == "medidor" and ("t. reg" in norm_c or "t.reg" in norm_c or "t reg" in norm_c):
            return True
        if norm_a == "consumidora" and not norm_b and not norm_c:
            return True
        if norm_a == "cliente" and not norm_b and not norm_c and (
            "endereco" in norm_joined or "qtd dig" in norm_joined or "qtd. dig" in norm_joined
        ):
            return True
        return False

    for row in raw_grid:
        if not any(c.strip() for c in row):
            continue
        if is_header_or_banner(row):
            flush_active()
            extract_page_context(row)
            header_rows_ignored += 1
            continue

        extract_page_context(row)
        col_a = row[0].strip() if len(row) > 0 else ""
        col_b = row[1].strip() if len(row) > 1 else ""
        col_c = row[2].strip() if len(row) > 2 else ""

        if col_b != "" and col_c != "":
            flush_active()
            col5_raw = row[5].strip() if len(row) > 5 else ""
            col4_raw = row[4].strip() if len(row) > 4 else ""
            col6_raw = row[6].strip() if len(row) > 6 else ""
            raw_data_cand = col5_raw
            if not _extract_date_pattern(raw_data_cand):
                if _extract_date_pattern(col4_raw):
                    raw_data_cand = _extract_date_pattern(col4_raw)
                elif _extract_date_pattern(col6_raw):
                    raw_data_cand = _extract_date_pattern(col6_raw)
            hora_cand = _format_hora_hhmm(col6_raw)
            if (not hora_cand or _extract_date_pattern(col6_raw)) and col5_raw:
                m_time = re.search(r"(\d{1,2}:\d{2}(?::\d{2})?(?:\s*(?:AM|PM))?)", col5_raw, re.I)
                if m_time:
                    hora_cand = _format_hora_hhmm(m_time.group(1))
            active_block = {
                "inst": col_a,
                "medidor": col_b,
                "registro": col_c,
                "cod": row[3].strip() if len(row) > 3 else "",
                "raw_data": raw_data_cand,
                "hora": hora_cand,
                "a_exec": row[7].strip() if len(row) > 7 else "",
                "exec": row[8].strip() if len(row) > 8 else "",
                "ant_raw": row[9].strip() if len(row) > 9 else "",
                "exec_raw": row[10].strip() if len(row) > 10 else "",
                "imp_raw": row[11].strip() if len(row) > 11 else "",
                "apres": row[12].strip() if len(row) > 12 else "",
                "rz": current_rz_ul_lv,
                "leiturista": current_leiturista,
                "aux_full_time": "",
                "endereco": "",
                "qtd_dig": "",
                "consumidora": "",
                "cliente": "",
                "orig_order": len(blocks) + 1,
            }
            continue

        if active_block is not None:
            aux_rows_merged += 1
            for t_idx in (5, 6, 4, 7):
                if t_idx < len(row):
                    cand = row[t_idx].strip()
                    if cand and _is_time_like(cand):
                        if not active_block["aux_full_time"]:
                            active_block["aux_full_time"] = cand
                        break

            for d_idx in (12, 13, 14):
                if d_idx < len(row):
                    cand = row[d_idx].strip()
                    if cand != "":
                        active_block["qtd_dig"] = cand
                        break

            for e_idx in (6, 7):
                if e_idx < len(row):
                    cand = row[e_idx].strip()
                    if cand and not _is_time_like(cand):
                        if len(cand) > len(active_block["endereco"]):
                            active_block["endereco"] = cand

            col_d = row[3].strip() if len(row) > 3 else ""
            if col_d != "" and not active_block["cliente"]:
                active_block["cliente"] = col_d

            if col_a != "":
                if _is_cpf_cnpj_or_id(col_a):
                    if not active_block["cliente"]:
                        active_block["cliente"] = col_a
                elif not active_block["consumidora"]:
                    active_block["consumidora"] = col_a
                elif not active_block["cliente"]:
                    active_block["cliente"] = col_a

    flush_active()
    detected_meters_count = len(blocks)
    print(f"[DIAG] Linhas de cabeçalho ignoradas: {header_rows_ignored}")
    print(f"[DIAG] Medidores detectados (linhas principais): {detected_meters_count}")
    print(f"[DIAG] Linhas auxiliares mescladas: {aux_rows_merged}")

    if detected_meters_count == 0:
        raise CemigValidationError(
            "Nenhum medidor foi detectado no relatório CEMIG (nenhuma linha principal com Medidor na coluna B e T.Reg na coluna C)."
        )

    ul_matr_pairs: list[tuple[str, str]] = []
    seen_units: set[str] = set()
    for blk in blocks:
        unid = blk["rz"].strip()
        matr = (blk["leiturista"] or unid).strip()
        if unid and unid not in seen_units:
            seen_units.add(unid)
            ul_matr_pairs.append((unid, matr))

    merged_p3 = _build_filtros_grid_with_aux(
        p3_grid,
        ul_matr_pairs,
        consistencia_bytes=consistencia_bytes,
        nosb_bytes=nosb_bytes,
        fotos_bytes=fotos_bytes,
        consistencia_filename=consistencia_filename,
        nosb_filename=nosb_filename,
        fotos_filename=fotos_filename,
    )

    p3_ab: dict[str, str] = {}
    for row in merged_p3:
        if len(row) >= 2 and row[0].strip() and _norm(row[0]) != "rz_ul_lv" and row[0].strip() not in p3_ab:
            p3_ab[row[0].strip()] = row[1].strip()
    if p3_grid is None:
        warnings.append("Tabela completa do tratamento.")

    empty_endereco = 0
    empty_qtd_dig = 0
    empty_consumidora = 0
    empty_cliente = 0
    first_raw_date = ""
    first_detected_format = ""
    first_converted_date = ""
    american_converted_count = 0
    brazilian_kept_count = 0
    records: list[dict[str, Any]] = []

    for blk in blocks:
        if not blk["endereco"]:
            empty_endereco += 1
        if not blk["qtd_dig"]:
            empty_qtd_dig += 1
        if not blk["consumidora"]:
            empty_consumidora += 1
        if not blk["cliente"]:
            empty_cliente += 1

        rz = blk["rz"].strip()
        ul = extract_ul_from_rz_ul_lv(rz)
        matr = p3_ab.get(rz) or blk["leiturista"] or rz
        tipo = classify_tipo_from_rz_ul_lv(rz)
        raw_d = blk["raw_data"].strip()
        data, detected_fmt, converted_from_us = _convert_date_smart_ddmmyyyy(raw_d)
        if raw_d:
            if not first_raw_date:
                first_raw_date = raw_d
                first_detected_format = detected_fmt
                first_converted_date = data
            if converted_from_us:
                american_converted_count += 1
            elif detected_fmt == "brasileiro":
                brazilian_kept_count += 1
        hora = blk["hora"] or _format_hora_hhmm(blk["aux_full_time"])
        imp = blk["imp_raw"] or "Faturada"
        dig = blk["qtd_dig"] or "N00"
        apres = normalize_apres_value(blk["apres"])

        a_exec_k = int(blk["a_exec"]) if blk["a_exec"].isdigit() else 99999999
        exec_k = int(blk["exec"]) if blk["exec"].isdigit() else 99999999

        records.append(
            {
                "inst": blk["inst"],
                "medidor": blk["medidor"],
                "registro": blk["registro"],
                "rz": rz,
                "ul": ul,
                "matr": matr,
                "tipo": tipo,
                "cod": blk["cod"],
                "data": data,
                "hora": hora,
                "endereco": blk["endereco"],
                "ant_raw": blk["ant_raw"],
                "exec_raw": blk["exec_raw"],
                "imp": imp,
                "dig": dig,
                "apres": apres,
                "extra_vals": [],
                "sort_key": (
                    matr.lower(),
                    _date_sort_key(data),
                    _time_sort_seconds(blk["aux_full_time"] or hora),
                    a_exec_k,
                    exec_k,
                    blk["orig_order"],
                ),
            }
        )

    print(f"[DATA] Data original lida: {first_raw_date or '(vazio)'}")
    print(f"[DATA] Formato detectado: {first_detected_format or '(vazio)'}")
    print(f"[DATA] Data após conversão: {first_converted_date or '(vazio)'}")
    print(f"[DATA] Total de datas convertidas (americanas): {american_converted_count}")
    print(f"[DATA] Total de datas mantidas (brasileiras): {brazilian_kept_count}")
    print(f"[DIAG] Linhas com Endereço vazio: {empty_endereco} (deve ser 0)")
    print(f"[DIAG] Linhas com Qtd Dig. vazio: {empty_qtd_dig} (deve ser 0)")
    print(f"[DIAG] Linhas com Consumidora vazio: {empty_consumidora}")
    print(f"[DIAG] Linhas com Cliente vazio: {empty_cliente}")

    records.sort(key=lambda x: x["sort_key"])
    final_headers = [*FINAL_HEADERS]

    out_bytes, kpi_counts = _build_output_workbook(
        final_headers=final_headers,
        records=records,
        ul_matr_pairs=ul_matr_pairs,
        planilha3_grid=merged_p3,
        imported_meters_count=detected_meters_count,
    )

    report = ProcessingReport(
        raw_rows=raw_rows,
        raw_cols=raw_cols,
        after_deduplication_rows=detected_meters_count,
        after_filter_rows=detected_meters_count,
        final_rows=len(records),
        unique_units_count=len(ul_matr_pairs),
        unique_instalacoes_count=kpi_counts["unique_instalacoes_count"],
        rural_count=kpi_counts["rural_count"],
        povoado_count=kpi_counts["povoado_count"],
        urbano_count=kpi_counts["urbano_count"],
        warnings=list(dict.fromkeys(warnings)),
    )
    return out_bytes, report


def process_matriz_bytes(
    matriz_bytes: bytes,
    matriz_filename: str = "Matriz.xlsx",
    planilha3_bytes: Optional[bytes] = None,
    planilha3_filename: str = "Planilha3.xlsx",
    allowed_leituristas: Optional[list[str]] = None,
    consistencia_bytes: Optional[bytes] = None,
    nosb_bytes: Optional[bytes] = None,
    fotos_bytes: Optional[bytes] = None,
    consistencia_filename: Optional[str] = None,
    nosb_filename: Optional[str] = None,
    fotos_filename: Optional[str] = None,
) -> tuple[bytes, ProcessingReport]:
    warnings: list[str] = []
    allowed = allowed_leituristas or DEFAULT_ALLOWED_LEITURISTAS

    is_pdf_source = _is_pdf_bytes(matriz_bytes, matriz_filename)
    if is_pdf_source:
        raw_grid = _extract_matriz_pdf_to_010_grid(matriz_bytes, matriz_filename)
        embedded_p3 = None
    else:
        _, raw_grid, embedded_p3 = read_sheet_as_text_grid(matriz_bytes, matriz_filename)
    validate_cemig_layout(raw_grid)

    p3_grid = embedded_p3
    if planilha3_bytes is not None:
        _, p3_grid, _ = read_sheet_as_text_grid(planilha3_bytes, planilha3_filename, "Filtros")

    if is_leitura_3line_layout(raw_grid):
        return process_leitura_3line_grid(
            raw_grid,
            p3_grid,
            warnings,
            consistencia_bytes=consistencia_bytes,
            nosb_bytes=nosb_bytes,
            fotos_bytes=fotos_bytes,
            consistencia_filename=consistencia_filename,
            nosb_filename=nosb_filename,
            fotos_filename=fotos_filename,
            is_pdf_source=is_pdf_source,
        )

    raw_rows = len(raw_grid)
    raw_cols = max((len(r) for r in raw_grid), default=0)

    (
        header_row,
        filtered_rows,
        intermediate_de,
        after_dedup,
        after_filter,
        raw_original_grid,
        filtered_orig_indices,
        orig_header_idx,
    ) = parte_um_tratamento(raw_grid, allowed)
    ul_matr_pairs = parte_dois_ul_matr(intermediate_de)
    merged_p3 = _build_filtros_grid_with_aux(
        p3_grid,
        ul_matr_pairs,
        consistencia_bytes=consistencia_bytes,
        nosb_bytes=nosb_bytes,
        fotos_bytes=fotos_bytes,
        consistencia_filename=consistencia_filename,
        nosb_filename=nosb_filename,
        fotos_filename=fotos_filename,
    )

    out_bytes, kpi_counts = parte_tres_relatorio_final(
        header_row,
        filtered_rows,
        ul_matr_pairs,
        merged_p3,
        warnings,
        raw_original_grid=raw_original_grid,
        filtered_orig_indices=filtered_orig_indices,
        orig_header_idx=orig_header_idx,
        is_pdf_source=is_pdf_source,
    )

    report = ProcessingReport(
        raw_rows=raw_rows,
        raw_cols=raw_cols,
        after_deduplication_rows=after_dedup,
        after_filter_rows=after_filter,
        final_rows=len(filtered_rows),
        unique_units_count=len(ul_matr_pairs),
        unique_instalacoes_count=kpi_counts["unique_instalacoes_count"],
        rural_count=kpi_counts["rural_count"],
        povoado_count=kpi_counts["povoado_count"],
        urbano_count=kpi_counts["urbano_count"],
        warnings=list(dict.fromkeys(warnings)),
    )
    return out_bytes, report
