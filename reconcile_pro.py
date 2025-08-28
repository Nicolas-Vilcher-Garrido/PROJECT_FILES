#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Reconciliação Operadora (Excel) ↔ PARA (Excel/CSV), canônico e retroativa.

Recursos principais:
- Multi-aba com regex e detecção de cabeçalho (operadora e PARA)
- Column map por regex/sinônimos (pt-BR, sem acentos) via YAML
- Normalização de competência (YYYY-MM) e números pt-BR
- Crosswalk de estipulantes (operadora/para → canônico) + filtros/strict
- CANÔNICO por competência (agregação first/sum), persistido em state/canonico.csv
- Comparação PARA vs CANÔNICO e CANÔNICO novo vs antigo (retroativa)
- Mensagem exata: "Verificar diferença no YYYY-MM com a operadora" (uma por competência)
- Excel final com abas: Detalhe_Operadora, Detalhe_Para, Canonico, Resumo_Excel, Resumo_Retro
- Estipulante padrão quando a coluna não existir/estiver vazia:
  * CLI: --default-estip 101
  * YAML: default_estipulante: "101"
  (CLI tem precedência)
"""

from __future__ import annotations

import argparse
import datetime as dt
import logging
import os
import re
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional

import pandas as pd
import yaml
from dotenv import load_dotenv

# --------------------- Utilidades ---------------------

def strip_accents_lower(s: str) -> str:
    if s is None:
        return ""
    s = str(s)
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    return s.lower()

def normalize_spaces_punct(s: str) -> str:
    s = strip_accents_lower(s)
    s = re.sub(r"[^\w%]+", " ", s)  # preserva letras, números e %
    s = re.sub(r"\s+", " ", s).strip()
    return s

def ensure_dir(path: Path):
    path.parent.mkdir(parents=True, exist_ok=True)

def month_name_to_number(token: str) -> Optional[int]:
    t = strip_accents_lower(token)[:3]
    mapa = {
        "jan": 1, "fev": 2, "mar": 3, "abr": 4, "mai": 5, "jun": 6,
        "jul": 7, "ago": 8, "set": 9, "out": 10, "nov": 11, "dez": 12
    }
    return mapa.get(t)

def to_yyyy_mm(value) -> Optional[str]:
    if pd.isna(value):
        return None
    s = str(value).strip()
    if not s:
        return None
    s_norm = strip_accents_lower(s)

    # 2024-08
    m = re.match(r"^\s*(\d{4})[-_/\.](\d{1,2})\s*$", s_norm)
    if m:
        y = int(m.group(1)); mth = int(m.group(2))
        if 1 <= mth <= 12:
            return f"{y:04d}-{mth:02d}"

    # 08/2024
    m = re.match(r"^\s*(\d{1,2})[\/\.-](\d{4})\s*$", s_norm)
    if m:
        mth = int(m.group(1)); y = int(m.group(2))
        if 1 <= mth <= 12:
            return f"{y:04d}-{mth:02d}"

    # dd/mm/yyyy → usa mês/ano
    m = re.match(r"^\s*(\d{1,2})[\/\.-](\d{1,2})[\/\.-](\d{2,4})\s*$", s_norm)
    if m:
        mth = int(m.group(2)); y = int(m.group(3))
        if y < 100: y += 2000
        if 1 <= mth <= 12:
            return f"{y:04d}-{mth:02d}"

    # ago/24, set/2024
    m = re.match(r"^\s*([a-zA-Z]+)[\/\-](\d{2,4})\s*$", s_norm)
    if m:
        mon = month_name_to_number(m.group(1))
        y = int(m.group(2))
        if y < 100: y += 2000
        if mon:
            return f"{y:04d}-{mon:02d}"

    # 202408 ou 082024
    m = re.match(r"^\s*(\d{6})\s*$", s_norm)
    if m:
        s6 = m.group(1)
        y = int(s6[:4]); mth = int(s6[4:])
        if 2000 <= y <= 2099 and 1 <= mth <= 12:
            return f"{y:04d}-{mth:02d}"
        mth = int(s6[:2]); y = int(s6[2:])
        if 2000 <= y <= 2099 and 1 <= mth <= 12:
            return f"{y:04d}-{mth:02d}"

    return None

def parse_number_ptbr(val, decimal_sep=",", thousand_sep=".") -> Optional[float]:
    if pd.isna(val): return None
    s = str(val).strip()
    if s == "": return None
    s = s.replace(" ", "")
    if thousand_sep: s = s.replace(thousand_sep, "")
    if decimal_sep and decimal_sep != ".": s = s.replace(decimal_sep, ".")
    s = re.sub(r"[^0-9\-\+\.eE]", "", s)
    if s in ("", "+", "-"): return None
    try:
        return float(s)
    except Exception:
        return None

def remove_total_rows(df: pd.DataFrame) -> pd.DataFrame:
    mask = pd.Series(False, index=df.index)
    for c in df.columns:
        if df[c].dtype == object:
            mask = mask | df[c].astype(str).str.lower().str.contains(r"\btotal\b", na=False)
    return df[~mask].copy()

def detect_header_row(df_preview: pd.DataFrame, patterns: List[str]) -> int | None:
    pats = [re.compile(p, flags=re.I) for p in patterns] if patterns else []
    for row_idx in range(len(df_preview)):
        row_vals = [normalize_spaces_punct(x) for x in df_preview.loc[row_idx, :].tolist()]
        ok = True
        for pat in pats:
            if not any(bool(pat.search(cell)) for cell in row_vals):
                ok = False; break
        if ok: return row_idx
    return None

def build_colmap(columns: List[str], regex_map: Dict[str, List[str]]) -> Dict[str, str]:
    norm_cols = {normalize_spaces_punct(c): c for c in columns}
    result = {}
    for canon, pats in (regex_map or {}).items():
        found = None
        for p in pats:
            rgx = re.compile(p, flags=re.I)
            for norm, orig in norm_cols.items():
                if rgx.search(norm):
                    found = orig; break
            if found: break
        if found: result[canon] = found
    return result

def pick_default_estip_if_needed(df: pd.DataFrame, estip_col: str | None, default_estip: Optional[str]) -> pd.DataFrame:
    if default_estip is None or str(default_estip).strip() == "":
        return df
    if (estip_col is None) or (estip_col not in df.columns):
        df = df.copy(); df["estipulante"] = str(default_estip); return df
    if df[estip_col].isna().all():
        df = df.copy(); df[estip_col] = str(default_estip)
    return df

# --------------------- Config ---------------------

@dataclass
class OperadoraConfig:
    sheets: List[str]
    sheets_regex: bool
    header_must_contain: List[str]
    header_search_rows: int
    header_row_fallback: int
    sheet_as_subfatura: bool
    decimal_sep: str
    thousand_sep: str
    decimal_sep_para: str
    thousand_sep_para: str
    column_map_regex: Dict[str, List[str]]
    agregacao_operadora: str
    tolerance: Dict
    default_estipulante: Optional[str] = None

# --------------------- Leitura Operadora ---------------------

def read_operator(file_path: str, conf: OperadoraConfig, default_estip_cli: Optional[str]) -> pd.DataFrame:
    logging.info("Lendo planilha da operadora...")
    xls = pd.ExcelFile(file_path)

    # selecionar abas
    if conf.sheets_regex:
        pats = [re.compile(p, flags=re.I) for p in conf.sheets]
        sheets = [s for s in xls.sheet_names if any(rgx.search(s) for rgx in pats)]
    else:
        sheets = [s for s in conf.sheets if s in xls.sheet_names]
    if not sheets:
        logging.warning("Nenhuma aba casou com 'sheets'. Lendo todas.")
        sheets = xls.sheet_names

    frames = []
    for sname in sheets:
        preview = pd.read_excel(file_path, sheet_name=sname, header=None, nrows=conf.header_search_rows, dtype=object)
        hrow = detect_header_row(preview, conf.header_must_contain)
        if hrow is None:
            hrow = conf.header_row_fallback or 0

        df = pd.read_excel(file_path, sheet_name=sname, header=hrow, dtype=object)
        df.columns = [str(c).strip() for c in df.columns]

        colmap = build_colmap(df.columns.tolist(), conf.column_map_regex)

        df["src_arquivo"] = os.path.basename(file_path)
        df["src_aba"] = sname
        if conf.sheet_as_subfatura:
            df["subfatura"] = sname

        estip_col = colmap.get("estipulante")
        default_estip = default_estip_cli if default_estip_cli else conf.default_estipulante
        df = pick_default_estip_if_needed(df, estip_col, default_estip)

        tmp = pd.DataFrame()
        if colmap.get("competencia") in df.columns:     tmp["competencia"] = df[colmap["competencia"]]
        if colmap.get("beneficiarios") in df.columns:   tmp["beneficiarios"] = df[colmap["beneficiarios"]]
        if colmap.get("receita") in df.columns:         tmp["receita"] = df[colmap["receita"]]
        if colmap.get("despesa_oper") in df.columns:    tmp["despesa_oper"] = df[colmap["despesa_oper"]]
        if colmap.get("perc_sinistr") in df.columns:    tmp["perc_sinistr"] = df[colmap["perc_sinistr"]]
        if "estipulante" in df.columns and "estipulante" not in tmp.columns:
            tmp["estipulante"] = df["estipulante"]
        elif estip_col:
            tmp["estipulante"] = df[estip_col]

        if "subfatura" in df.columns: tmp["subfatura"] = df["subfatura"]
        tmp["src_arquivo"] = df["src_arquivo"]; tmp["src_aba"] = df["src_aba"]
        frames.append(tmp)

    if not frames:
        raise RuntimeError("Nenhuma aba lida na operadora.")

    df = pd.concat(frames, ignore_index=True)
    df = remove_total_rows(df)

    df["competencia"] = df["competencia"].apply(to_yyyy_mm)
    for col in ["beneficiarios", "receita", "despesa_oper", "perc_sinistr"]:
        if col in df.columns:
            df[col] = df[col].apply(lambda x: parse_number_ptbr(x, conf.decimal_sep, conf.thousand_sep))

    for col in ["beneficiarios", "receita", "despesa_oper"]:
        if col not in df.columns:
            df[col] = pd.NA

    logging.info(f"Registros lidos da operadora: {len(df)}")
    return df

# --------------------- Leitura PARA (ATUALIZADO) ---------------------

def read_para(file_path: str, conf: OperadoraConfig, default_estip_cli: Optional[str]) -> pd.DataFrame:
    logging.info("Lendo planilha/CSV do PARA...")
    ext = os.path.splitext(file_path)[1].lower()
    frames = []

    if ext == ".csv":
        raw = pd.read_csv(file_path, dtype=object)
        raw.columns = [str(c).strip() for c in raw.columns]
        colmap = build_colmap(raw.columns.tolist(), conf.column_map_regex)

        estip_col = colmap.get("estipulante")
        default_estip = default_estip_cli if default_estip_cli else conf.default_estipulante
        raw = pick_default_estip_if_needed(raw, estip_col, default_estip)

        df = pd.DataFrame()
        if colmap.get("competencia") in raw.columns:   df["competencia"] = raw[colmap["competencia"]]
        if colmap.get("beneficiarios") in raw.columns: df["beneficiarios"] = raw[colmap["beneficiarios"]]
        if colmap.get("receita") in raw.columns:       df["receita"] = raw[colmap["receita"]]
        if colmap.get("despesa_oper") in raw.columns:  df["despesa_oper"] = raw[colmap["despesa_oper"]]
        if colmap.get("perc_sinistr") in raw.columns:  df["perc_sinistr"] = raw[colmap["perc_sinistr"]]
        if "estipulante" in raw.columns and "estipulante" not in df.columns:
            df["estipulante"] = raw["estipulante"]
        elif estip_col:
            df["estipulante"] = raw[estip_col]
        frames.append(df)

    else:
        xls = pd.ExcelFile(file_path)
        if conf.sheets_regex:
            pats = [re.compile(p, flags=re.I) for p in conf.sheets]
            sheets = [s for s in xls.sheet_names if any(rgx.search(s) for rgx in pats)]
        else:
            sheets = [s for s in conf.sheets if s in xls.sheet_names]
        if not sheets:
            logging.warning("Nenhuma aba do PARA casou com 'sheets'. Lendo todas.")
            sheets = xls.sheet_names

        for sname in sheets:
            preview = pd.read_excel(file_path, sheet_name=sname, header=None,
                                    nrows=conf.header_search_rows, dtype=object)
            hrow = detect_header_row(preview, conf.header_must_contain)
            if hrow is None:
                hrow = conf.header_row_fallback or 0

            part = pd.read_excel(file_path, sheet_name=sname, header=hrow, dtype=object)
            part.columns = [str(c).strip() for c in part.columns]

            colmap = build_colmap(part.columns.tolist(), conf.column_map_regex)
            estip_col = colmap.get("estipulante")
            default_estip = default_estip_cli if default_estip_cli else conf.default_estipulante
            part = pick_default_estip_if_needed(part, estip_col, default_estip)

            tmp = pd.DataFrame()
            if colmap.get("competencia") in part.columns:   tmp["competencia"] = part[colmap["competencia"]]
            if colmap.get("beneficiarios") in part.columns: tmp["beneficiarios"] = part[colmap["beneficiarios"]]
            if colmap.get("receita") in part.columns:       tmp["receita"] = part[colmap["receita"]]
            if colmap.get("despesa_oper") in part.columns:  tmp["despesa_oper"] = part[colmap["despesa_oper"]]
            if colmap.get("perc_sinistr") in part.columns:  tmp["perc_sinistr"] = part[colmap["perc_sinistr"]]
            if "estipulante" in part.columns and "estipulante" not in tmp.columns:
                tmp["estipulante"] = part["estipulante"]
            elif estip_col:
                tmp["estipulante"] = part[estip_col]
            frames.append(tmp)

    if not frames:
        raise RuntimeError("Nenhuma aba válida encontrada no PARA.")

    df = pd.concat(frames, ignore_index=True)
    df = remove_total_rows(df)

    if "competencia" not in df.columns:
        raise RuntimeError(
            "Coluna de competência não encontrada no PARA. "
            "Ajuste 'column_map_regex.competencia' no YAML ou verifique o cabeçalho."
        )

    df["competencia"] = df["competencia"].apply(to_yyyy_mm)
    for col in ["beneficiarios", "receita", "despesa_oper", "perc_sinistr"]:
        if col in df.columns:
            df[col] = df[col].apply(lambda x: parse_number_ptbr(x, conf.decimal_sep_para, conf.thousand_sep_para))

    for col in ["beneficiarios", "receita", "despesa_oper"]:
        if col not in df.columns:
            df[col] = pd.NA

    return df

# --------------------- Crosswalk / Filtros ---------------------

def apply_crosswalk(df: pd.DataFrame, cw: pd.DataFrame, side: str, strict: bool) -> pd.DataFrame:
    col_side = "operadora_estipulante" if side == "operadora" else "para_estipulante"
    df = df.copy()
    df["estipulante_canon"] = pd.NA
    if "estipulante" in df.columns:
        m = df.merge(cw[[col_side, "canon_estipulante"]],
                     left_on="estipulante", right_on=col_side, how="left")
        df["estipulante_canon"] = m["canon_estipulante"]
        if strict:
            df = df[df["estipulante_canon"].notna()].copy()
    return df

def filter_only_estips(df: pd.DataFrame, only: Optional[List[str]]) -> pd.DataFrame:
    if not only or "estipulante_canon" not in df.columns:
        return df
    only = [str(x).strip() for x in only if str(x).strip()]
    return df[df["estipulante_canon"].astype(str).isin(only)].copy()

# --------------------- Canônico e Comparações ---------------------

def build_canonical(df: pd.DataFrame, agregacao: str = "first") -> pd.DataFrame:
    group_cols = ["estipulante_canon", "competencia"]
    if "subfatura" in df.columns and df["subfatura"].notna().any():
        group_cols.append("subfatura")

    if agregacao == "sum":
        agg_funcs = {"beneficiarios": "sum", "receita": "sum", "despesa_oper": "sum", "perc_sinistr": "first"}
    else:
        agg_funcs = {"beneficiarios": "first", "receita": "first", "despesa_oper": "first", "perc_sinistr": "first"}

    needed = [c for c in ["beneficiarios", "receita", "despesa_oper", "perc_sinistr"] if c in df.columns]
    agg_funcs = {k: v for k, v in agg_funcs.items() if k in needed}

    canon = df.groupby(group_cols, dropna=False).agg(agg_funcs).reset_index()
    return canon

def rel_tol_ok(a: Optional[float], b: Optional[float], tol: float) -> bool:
    if a is None or pd.isna(a): a = 0.0
    if b is None or pd.isna(b): b = 0.0
    a = float(a); b = float(b)
    base = max(abs(a), abs(b), 1.0)
    return abs(a - b) <= tol * base

def get_tolerance_for(estip: str, field: str, tol_conf: Dict, global_tol: float) -> float:
    tol = global_tol
    if tol_conf:
        if "default" in tol_conf:
            try: tol = float(tol_conf["default"])
            except Exception: pass
        if "por_campo" in tol_conf and field in tol_conf["por_campo"]:
            try: tol = float(tol_conf["por_campo"][field])
            except Exception: pass
        if "por_estipulante" in tol_conf and str(estip) in tol_conf["por_estipulante"]:
            sub = tol_conf["por_estipulante"][str(estip)]
            if field in sub:
                try: tol = float(sub[field])
                except Exception: pass
    return tol

def summarize_para_vs_canon(df_para_g, df_canon_g, tol_conf, global_tol) -> pd.DataFrame:
    keys = ["estipulante_canon", "competencia"]
    if "subfatura" in df_canon_g.columns:
        keys.append("subfatura")

    merged = df_canon_g.merge(df_para_g, on=keys, how="left", suffixes=("_canon", "_para"))

    rows = []
    for _, r in merged.iterrows():
        estip = r.get("estipulante_canon")
        comp = r.get("competencia")

        tol_vidas = get_tolerance_for(str(estip), "vidas", tol_conf, global_tol)
        tol_premio = get_tolerance_for(str(estip), "premio", tol_conf, global_tol)
        tol_sin = get_tolerance_for(str(estip), "sinistro", tol_conf, global_tol)

        vidas_ok = rel_tol_ok(r.get("beneficiarios_canon"), r.get("beneficiarios_para"), tol_vidas)
        premio_ok = rel_tol_ok(r.get("receita_canon"), r.get("receita_para"), tol_premio)
        sin_ok = rel_tol_ok(r.get("despesa_oper_canon"), r.get("despesa_oper_para"), tol_sin)

        any_bad = not (vidas_ok and premio_ok and sin_ok)
        message = f"Verificar diferença no {comp} com a operadora" if any_bad and comp else ""

        row = {
            "estipulante_canon": estip,
            "competencia": comp,
            "ok_vidas": vidas_ok,
            "ok_premio": premio_ok,
            "ok_sinistro": sin_ok,
            "beneficiarios_canon": r.get("beneficiarios_canon"),
            "beneficiarios_para": r.get("beneficiarios_para"),
            "receita_canon": r.get("receita_canon"),
            "receita_para": r.get("receita_para"),
            "despesa_oper_canon": r.get("despesa_oper_canon"),
            "despesa_oper_para": r.get("despesa_oper_para"),
            "message": message,
        }
        if "subfatura" in keys: row["subfatura"] = r.get("subfatura")
        rows.append(row)

    summary_df = pd.DataFrame(rows).drop_duplicates(subset=["estipulante_canon", "competencia"] + (["subfatura"] if "subfatura" in keys else []))
    sort_cols = [c for c in ["estipulante_canon", "competencia"] if c in summary_df.columns]
    return summary_df.sort_values(sort_cols).reset_index(drop=True)

def compare_para_canon(df_para: pd.DataFrame, df_canon: pd.DataFrame, tol_conf, global_tol) -> pd.DataFrame:
    keys = ["estipulante_canon", "competencia"]
    if "subfatura" in df_canon.columns:
        keys.append("subfatura")

    df_para_g = df_para.groupby(keys, dropna=False).agg({
        "beneficiarios": "sum",
        "receita": "sum",
        "despesa_oper": "sum",
    }).reset_index().rename(columns={
        "beneficiarios": "beneficiarios_para",
        "receita": "receita_para",
        "despesa_oper": "despesa_oper_para",
    })

    df_canon_g = df_canon.rename(columns={
        "beneficiarios": "beneficiarios_canon",
        "receita": "receita_canon",
        "despesa_oper": "despesa_oper_canon",
    })

    return summarize_para_vs_canon(df_para_g, df_canon_g, tol_conf, global_tol)

def compare_retro(canon_old: pd.DataFrame, canon_new: pd.DataFrame, tol_conf, global_tol) -> pd.DataFrame:
    keys = ["estipulante_canon", "competencia"]
    if "subfatura" in canon_new.columns or "subfatura" in canon_old.columns:
        keys.append("subfatura")

    merged = canon_new.merge(canon_old, on=keys, how="outer", suffixes=("_new", "_old"))

    rows = []
    for _, r in merged.iterrows():
        comp = r.get("competencia"); estip = r.get("estipulante_canon")

        vidas_ok = rel_tol_ok(r.get("beneficiarios_new"), r.get("beneficiarios_old"), get_tolerance_for(str(estip), "vidas", tol_conf, global_tol))
        premio_ok = rel_tol_ok(r.get("receita_new"), r.get("receita_old"), get_tolerance_for(str(estip), "premio", tol_conf, global_tol))
        sin_ok = rel_tol_ok(r.get("despesa_oper_new"), r.get("despesa_oper_old"), get_tolerance_for(str(estip), "sinistro", tol_conf, global_tol))

        any_bad = not (vidas_ok and premio_ok and sin_ok)
        message = f"Verificar diferença no {comp} com a operadora" if any_bad and comp else ""

        row = {
            "estipulante_canon": estip,
            "competencia": comp,
            "ok_vidas": vidas_ok,
            "ok_premio": premio_ok,
            "ok_sinistro": sin_ok,
            "beneficiarios_new": r.get("beneficiarios_new"),
            "beneficiarios_old": r.get("beneficiarios_old"),
            "receita_new": r.get("receita_new"),
            "receita_old": r.get("receita_old"),
            "despesa_oper_new": r.get("despesa_oper_new"),
            "despesa_oper_old": r.get("despesa_oper_old"),
            "message": message,
        }
        if "subfatura" in keys: row["subfatura"] = r.get("subfatura")
        rows.append(row)

    retro = pd.DataFrame(rows).drop_duplicates(subset=["estipulante_canon", "competencia"] + (["subfatura"] if "subfatura" in keys else []))
    sort_cols = [c for c in ["estipulante_canon", "competencia"] if c in retro.columns]
    return retro.sort_values(sort_cols).reset_index(drop=True)

# --------------------- Escrita Excel ---------------------

def write_output(output_path: str,
                 df_op: pd.DataFrame,
                 df_para: pd.DataFrame,
                 df_canon: pd.DataFrame,
                 df_resumo: pd.DataFrame,
                 df_retro: pd.DataFrame):
    from openpyxl.utils import get_column_letter
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import PatternFill

    ensure_dir(Path(output_path))
    tmp_path = output_path + ".tmp"
    if not tmp_path.lower().endswith(".xlsx"):
        tmp_path += ".xlsx"

    with pd.ExcelWriter(tmp_path, engine="openpyxl") as writer:
        df_op.to_excel(writer, index=False, sheet_name="Detalhe_Operadora")
        df_para.to_excel(writer, index=False, sheet_name="Detalhe_Para")
        df_canon.to_excel(writer, index=False, sheet_name="Canonico")
        df_resumo.to_excel(writer, index=False, sheet_name="Resumo_Excel")
        df_retro.to_excel(writer, index=False, sheet_name="Resumo_Retro")

        wb = writer.book

        def add_cf(sheet_name: str):
            ws = wb[sheet_name]
            headers = [c.value for c in ws[1]]
            if "message" not in headers:
                return
            col_idx = headers.index("message") + 1
            col_letter = get_column_letter(col_idx)
            last_row = ws.max_row
            if last_row <= 1:
                return
            formula = f'LEN(${col_letter}2)>0'
            fill = PatternFill(fill_type="solid", start_color="FFF3BF", end_color="FFF3BF")
            rule = FormulaRule(formula=[formula], stopIfTrue=False, fill=fill)
            ws.conditional_formatting.add(f"A2:{get_column_letter(ws.max_column)}{last_row}", rule)

        add_cf("Resumo_Excel")
        add_cf("Resumo_Retro")

    final_path = output_path if output_path.lower().endswith(".xlsx") else (output_path + ".xlsx")
    ensure_dir(Path(final_path))
    try:
        if os.path.exists(final_path):
            os.remove(final_path)
    except PermissionError:
        logging.error(f"Não foi possível sobrescrever {final_path}. Feche o arquivo no Excel e rode novamente.")
        raise
    os.replace(tmp_path, final_path)

# --------------------- Main ---------------------

def load_yaml_config(path: str) -> OperadoraConfig:
    with open(path, "r", encoding="utf-8") as f:
        y = yaml.safe_load(f) or {}
    return OperadoraConfig(
        sheets=y.get("sheets", ["(?i).*"]),
        sheets_regex=bool(y.get("sheets_regex", True)),
        header_must_contain=y.get("header_must_contain", ["compet", "receit|premi", "despesa|sinistr"]),
        header_search_rows=int(y.get("header_search_rows", 30)),
        header_row_fallback=int(y.get("header_row_fallback", 0)),
        sheet_as_subfatura=bool(y.get("sheet_as_subfatura", False)),
        decimal_sep=y.get("decimal_sep", ","),
        thousand_sep=y.get("thousand_sep", "."),
        decimal_sep_para=y.get("decimal_sep_para", ","),
        thousand_sep_para=y.get("thousand_sep_para", "."),
        column_map_regex=y.get("column_map_regex", {}),
        agregacao_operadora=str(y.get("agregacao_operadora", "first")).lower(),
        tolerance=y.get("tolerance", {}),
        default_estipulante=(str(y.get("default_estipulante")) if y.get("default_estipulante") is not None else None),
    )

def main():
    load_dotenv()  # opcional (.env)

    parser = argparse.ArgumentParser(description="Reconciliação Operadora (Excel) ↔ PARA (Excel/CSV)")
    parser.add_argument("--operadora", required=True, help="Arquivo .xlsx da Operadora (convertido do PDF)")
    parser.add_argument("--para", required=True, help="Arquivo .xlsx ou .csv do PARA (ex.: SigSaúde)")
    parser.add_argument("--config", required=True, help="YAML com perfil da operadora (operators/xxx.yaml)")
    parser.add_argument("--crosswalk", required=True, help="CSV com colunas: operadora_estipulante, para_estipulante, canon_estipulante")
    parser.add_argument("--only-estips", help="Lista de estipulantes canônicos a filtrar, ex.: 101,103")
    parser.add_argument("--strict-crosswalk", action="store_true", help="Ignora registros sem mapeamento no crosswalk")
    parser.add_argument("--canon-path", default="state/canonico.csv", help="Caminho do CSV do canônico")
    parser.add_argument("--output", required=True, help="Arquivo Excel de saída (ex.: output/resultado_YYYY-MM.xlsx)")
    parser.add_argument("--tolerance", type=float, default=0.01, help="Tolerância global (default=0.01)")
    parser.add_argument("--log-level", default="INFO", help="Nível de log (DEBUG, INFO, ERROR...)")
    parser.add_argument("--default-estip", help="Estipulante padrão quando a coluna não existir/estiver vazia (ex.: 101)")
    args = parser.parse_args()

    logging.basicConfig(level=getattr(logging, args.log_level.upper(), logging.INFO),
                        format="%(levelname)s: %(message)s")

    config = load_yaml_config(args.config)

    # Crosswalk
    cw = pd.read_csv(args.crosswalk, dtype=str).fillna("")
    for c in ["operadora_estipulante", "para_estipulante", "canon_estipulante"]:
        if c not in cw.columns:
            raise RuntimeError("crosswalk_estips.csv deve conter colunas: operadora_estipulante, para_estipulante, canon_estipulante")

    # Leitura
    df_op = read_operator(args.operadora, config, args.default_estip)
    df_para = read_para(args.para, config, args.default_estip)

    # Crosswalk + filtros
    df_op = apply_crosswalk(df_op, cw, side="operadora", strict=args.strict_crosswalk)
    df_para = apply_crosswalk(df_para, cw, side="para", strict=args.strict_crosswalk)

    only = [x.strip() for x in (args.only_estips.split(",") if args.only_estips else []) if x.strip()]
    df_op = filter_only_estips(df_op, only)
    df_para = filter_only_estips(df_para, only)

    logging.info(f"Registros da operadora após crosswalk/filtro: {len(df_op)}")
    logging.info(f"Registros do PARA após crosswalk/filtro: {len(df_para)}")

    # Canônico
    df_canon = build_canonical(df_op, agregacao=config.agregacao_operadora)
    logging.info(f"Registros canônicos construídos: {len(df_canon)}")

    # Carrega canônico antigo (retro)
    canon_path = Path(args.canon_path)
    if canon_path.exists():
        try:
            canon_old = pd.read_csv(canon_path, dtype=object)
            for col in ["beneficiarios", "receita", "despesa_oper", "perc_sinistr"]:
                if col in canon_old.columns:
                    canon_old[col] = pd.to_numeric(canon_old[col], errors="coerce")
            logging.info(f"Histórico de canônico carregado: {len(canon_old)} registros")
        except Exception:
            logging.warning("Não foi possível ler o canônico antigo. Iniciando histórico vazio.")
            canon_old = pd.DataFrame()
    else:
        logging.info("Nenhum canônico anterior encontrado, iniciando histórico.")
        canon_old = pd.DataFrame()

    # Persiste canônico (atômico)
    ensure_dir(canon_path)
    tmp_state = str(canon_path) + ".tmp"
    df_canon.to_csv(tmp_state, index=False)
    os.replace(tmp_state, str(canon_path))

    # Comparações
    df_resumo = compare_para_canon(df_para, df_canon, config.tolerance, args.tolerance)
    logging.info(f"Divergências encontradas (Resumo_Excel): {int((df_resumo['message']!='').sum())}")

    df_retro = compare_retro(canon_old, df_canon, config.tolerance, args.tolerance)
    logging.info(f"Divergências retroativas encontradas (Resumo_Retro): {int((df_retro['message']!='').sum())}")

    # Ordena detalhes por chave (se existir)
    def sort_detail(df: pd.DataFrame) -> pd.DataFrame:
        cols = [c for c in ["estipulante_canon", "competencia", "subfatura"] if c in df.columns]
        return df.sort_values(cols).reset_index(drop=True) if cols else df.reset_index(drop=True)

    df_op_sorted = sort_detail(df_op)
    df_para_sorted = sort_detail(df_para)

    # Saída
    logging.info(f"Gerando arquivo de saída em {args.output}...")
    write_output(args.output, df_op_sorted, df_para_sorted, df_canon, df_resumo, df_retro)
    logging.info("Processo concluído com sucesso.")

if __name__ == "__main__":
    main()
