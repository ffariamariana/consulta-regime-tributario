import argparse, glob, os, re, csv, unicodedata
from typing import List, Dict, Optional
import pandas as pd

# GUI opcional
try:
    import tkinter as tk
    from tkinter import filedialog
except Exception:
    tk = None

EXPECTED = ["ano", "cnpj", "cnpj_da_scp", "forma_de_tributacao", "quantidade_de_escrituracoes"]
ALIASES: Dict[str, List[str]] = {
    "ano": ["ano"],
    "cnpj": ["cnpj"],
    "cnpj_da_scp": ["cnpj_da_scp", "cnpj_scp", "cnpj_s/cp", "cnpj scp", "cnpj s/cp"],
    "forma_de_tributacao": ["forma_de_tributacao", "forma tributacao", "forma_tributacao"],
    "quantidade_de_escrituracoes": ["quantidade_de_escrituracoes", "quantidade escrituracoes", "quantidade_escrituracoes"],
}
ENCODINGS = ("utf-8-sig", "utf-8", "latin1", "cp1252")
DIGITS_RE = re.compile(r"\D")

# -------- utils --------
def normalize_cnpj(val) -> Optional[str]:
    """Só dígitos, 14 pos."""
    if pd.isna(val): return None
    s = DIGITS_RE.sub("", str(val))
    return s.zfill(14) if s else None

def pick_input_file() -> str:
    """Escolhe CSV/XLSX se -i não for passado."""
    if tk is None: raise RuntimeError("Tkinter indisponível.")
    root = tk.Tk(); root.withdraw(); root.wm_attributes("-topmost", 1)
    p = filedialog.askopenfilename(
        title="Selecione o arquivo de entrada (CNPJs na 1ª coluna)",
        filetypes=[("Planilhas", "*.xlsx;*.xls"), ("CSV", "*.csv"), ("Todos", "*.*")]
    )
    root.destroy()
    if not p: raise SystemExit("Cancelado pelo usuário.")
    return p

def load_input_cnpjs(path: str) -> List[str]:
    """Lê 1ª coluna e retorna CNPJs únicos (14 dígitos)."""
    ext = os.path.splitext(path)[1].lower()
    df = pd.read_csv(path, header=None, dtype=str) if ext == ".csv" else pd.read_excel(path, header=None, dtype=str)
    c = sorted(set(df.iloc[:, 0].map(normalize_cnpj).dropna()))
    if not c: raise ValueError("Nenhum CNPJ válido no arquivo de entrada.")
    return c

def sniff_sep(path: str, enc: str) -> str:
    """Descobre separador."""
    with open(path, "r", encoding=enc, errors="ignore") as f:
        sample = f.read(4096)
    try:
        return csv.Sniffer().sniff(sample).delimiter
    except Exception:
        return ";" if sample.count(";") > sample.count(",") else ","

def _norm_name(s: str) -> str:
    """Normaliza nome: sem acento, lowercase, _ e [a-z0-9_]."""
    s = "" if s is None else str(s)
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = s.strip().lower()
    s = re.sub(r"\s+", "_", s)
    s = re.sub(r"[^a-z0-9_]", "", s)
    return s

def detect_enc_and_cols(path: str):
    """Acha encoding, sep e cabeçalho (defensivo)."""
    last_err = None
    for enc in ENCODINGS:
        sep = None
        try:
            sep = sniff_sep(path, enc)
            hdr = pd.read_csv(path, nrows=0, encoding=enc, sep=sep)
            return enc, sep, list(hdr.columns)
        except Exception as e:
            last_err = e
            print(f"[AVISO] detect_enc_and_cols: arquivo='{os.path.basename(path)}' encoding='{enc}' sep='{sep or '?'}' -> {e}")
    raise last_err

def map_columns(cols: List[str]) -> Dict[str, str]:
    """Mapeia col originais -> canônicas."""
    norm = {c: _norm_name(c) for c in cols}
    inv = {}
    alias_norm = {canon: [_norm_name(a) for a in alts] for canon, alts in ALIASES.items()}
    for canon, alts in alias_norm.items():
        for orig, n in norm.items():
            if n == canon or n in alts:
                inv[canon] = orig; break
    return inv

def scan_csvs(folder: str, pattern: str) -> List[str]:
    """Lista CSVs; '**' ativa recursão."""
    recursive = "**" in pattern
    paths = glob.glob(os.path.join(folder, pattern), recursive=recursive)
    return sorted(p for p in paths if os.path.isfile(p) and p.lower().endswith(".csv"))

# -------- leitura/filtragem --------
def read_filtered_csv(path: str, cnpjs_set: set, chunksize: int = 200_000) -> pd.DataFrame:
    """Lê só colunas úteis + filtra por CNPJ (chunked)."""
    try:
        enc, sep, cols = detect_enc_and_cols(path)
    except Exception as e:
        print(f"[AVISO] Cabeçalho inválido em '{os.path.basename(path)}': {e}")
        return pd.DataFrame(columns=["fonte_arquivo"] + EXPECTED)

    colmap = map_columns(cols)
    if "cnpj" not in colmap or "ano" not in colmap:
        print(f"[AVISO] Colunas essenciais ausentes em '{os.path.basename(path)}'.")
        return pd.DataFrame(columns=["fonte_arquivo"] + EXPECTED)

    usecols = [colmap.get(k) for k in EXPECTED if colmap.get(k)]
    try:
        reader = pd.read_csv(
            path, encoding=enc, sep=sep, dtype=str, usecols=usecols,
            chunksize=chunksize, on_bad_lines="skip"
        )
    except Exception:
        reader = pd.read_csv(
            path, encoding=enc, dtype=str, usecols=usecols,
            chunksize=chunksize, on_bad_lines="skip"
        )

    chunks = []
    for ch in reader:
        ren = {v: k for k, v in colmap.items() if v in ch.columns}
        ch = ch.rename(columns=ren)
        if "cnpj" in ch.columns: ch["cnpj"] = ch["cnpj"].map(normalize_cnpj)
        if "cnpj_da_scp" in ch.columns: ch["cnpj_da_scp"] = ch["cnpj_da_scp"].map(normalize_cnpj)
        if "forma_de_tributacao" in ch.columns: ch["forma_de_tributacao"] = ch["forma_de_tributacao"].astype(str).str.strip().replace({"<NA>": pd.NA})
        ch = ch[ch["cnpj"].isin(cnpjs_set)]
        if ch.empty: continue
        for c in EXPECTED:
            if c not in ch.columns: ch[c] = pd.NA
        ch["ano"] = pd.to_numeric(ch["ano"], errors="coerce").astype("Int64")
        ch["quantidade_de_escrituracoes"] = pd.to_numeric(ch["quantidade_de_escrituracoes"], errors="coerce").astype("Int64")
        ch.insert(0, "fonte_arquivo", os.path.basename(path))
        chunks.append(ch[["fonte_arquivo"] + EXPECTED])

    if not chunks:
        return pd.DataFrame(columns=["fonte_arquivo"] + EXPECTED)
    return pd.concat(chunks, ignore_index=True)

# -------- main --------
def main():
    ap = argparse.ArgumentParser(description="Cruza CNPJs com bases .csv e gera XLSX (ano desc).")
    ap.add_argument("-i", "--entrada", help="Arquivo com CNPJs (CSV/XLSX). Se omitido, abre diálogo.")
    ap.add_argument("-d", "--pasta-dados", default=".", help="Pasta dos CSVs.")
    ap.add_argument("-g", "--glob", default="*.csv", help="Glob dos CSVs. Use '**/*.csv' para recursivo.")
    ap.add_argument("-o", "--saida", help="Arquivo xlsx de saída (opcional).")
    ap.add_argument("--chunksize", type=int, default=200_000, help="Tamanho do chunk de leitura (default: 200k).")
    args = ap.parse_args()

    entrada = args.entrada or pick_input_file()
    base = os.path.splitext(os.path.basename(entrada))[0]
    saida = args.saida or f"{base}_regimetributario.xlsx"

    cnpjs = load_input_cnpjs(entrada)
    cset = set(cnpjs)

    paths = scan_csvs(args.pasta_dados, args.glob)
    if not paths:
        print("[AVISO] Nenhum CSV encontrado.")
        not_found = sorted({normalize_cnpj(x) for x in cset} - {None})
        notdf = pd.DataFrame({"cnpj": not_found})
        try:
            with pd.ExcelWriter(saida, engine="xlsxwriter") as xw:
                notdf.to_excel(xw, index=False, sheet_name="nao_encontrados")
        except Exception:
            with pd.ExcelWriter(saida, engine="openpyxl") as xw:
                notdf.to_excel(xw, index=False, sheet_name="nao_encontrados")
        print(f"OK: {os.path.abspath(saida)} | nao_encontrados: {len(notdf)}")
        return

    dfs = []
    for p in paths:
        df = read_filtered_csv(p, cset, chunksize=args.chunksize)
        if not df.empty: dfs.append(df)

    out = pd.concat(dfs, ignore_index=True) if dfs else pd.DataFrame(columns=["fonte_arquivo"] + EXPECTED)

    # pós
    if not out.empty:
        out = out[~out["ano"].isna() & out["cnpj"].notna()].copy()
        out = out.drop_duplicates(subset=["ano","cnpj","cnpj_da_scp","forma_de_tributacao","quantidade_de_escrituracoes","fonte_arquivo"])
        out = out.sort_values(by=["ano","cnpj","forma_de_tributacao"], ascending=[False, True, True]).reset_index(drop=True)

    # resumo (último ano por CNPJ)
    if not out.empty:
        last = out[out["ano"] == out.groupby("cnpj")["ano"].transform("max")]
        def _mode(s):
            s = s.dropna()
            return s.mode().iloc[0] if not s.empty else pd.NA
        resumo = last.groupby("cnpj", as_index=False).agg(ano=("ano","max"), forma_de_tributacao=("forma_de_tributacao", _mode))
    else:
        resumo = pd.DataFrame(columns=["cnpj","ano","forma_de_tributacao"])

    # nao_encontrados
    found_set = set(out["cnpj"].dropna().unique()) if not out.empty else set()
    not_found = sorted({normalize_cnpj(x) for x in (cset - found_set)} - {None})
    nao_encontrados = pd.DataFrame({"cnpj": not_found})

    # Excel com formato
    def _auto_width(ws, df):
        widths = []
        for c in df.columns:
            vals = [c] + df[c].astype(str).tolist()
            w = max((len(v) for v in vals), default=10)
            widths.append(min(40, max(10, w)))
        for i, w in enumerate(widths):
            ws.set_column(i, i, w)

    try:
        with pd.ExcelWriter(saida, engine="xlsxwriter") as xw:
            # regimes
            out2 = out.copy()
            if out2.empty: out2 = pd.DataFrame(columns=["fonte_arquivo"] + EXPECTED)
            out2["cnpj"] = out2.get("cnpj", pd.Series(dtype=str)).fillna("").astype(str)
            out2["cnpj_da_scp"] = out2.get("cnpj_da_scp", pd.Series(dtype=str)).fillna("").astype(str)
            out2.to_excel(xw, index=False, sheet_name="regimes")
            wb = xw.book
            txt = wb.add_format({"num_format": "@"})
            ws = xw.sheets["regimes"]
            _auto_width(ws, out2)
            ws.autofilter(0, 0, max(1, len(out2)), len(out2.columns)-1)
            ws.freeze_panes(1, 0)
            if "cnpj" in out2.columns:
                c_cnpj = out2.columns.get_loc("cnpj"); ws.set_column(c_cnpj, c_cnpj, 18, txt)
            if "cnpj_da_scp" in out2.columns:
                c_cnpj_scp = out2.columns.get_loc("cnpj_da_scp"); ws.set_column(c_cnpj_scp, c_cnpj_scp, 18, txt)

            # resumo
            res2 = resumo.copy()
            res2["cnpj"] = res2.get("cnpj", pd.Series(dtype=str)).fillna("").astype(str)
            res2.to_excel(xw, index=False, sheet_name="resumo")
            ws2 = xw.sheets["resumo"]
            _auto_width(ws2, res2)
            ws2.autofilter(0, 0, max(1, len(res2)), len(res2.columns)-1)
            ws2.freeze_panes(1, 0)
            ws2.set_column(0, 0, 18, txt)

            # nao_encontrados
            nf2 = nao_encontrados.copy()
            nf2["cnpj"] = nf2["cnpj"].astype(str)
            nf2.to_excel(xw, index=False, sheet_name="nao_encontrados")
            ws3 = xw.sheets["nao_encontrados"]
            _auto_width(ws3, nf2)
            ws3.autofilter(0, 0, max(1, len(nf2)), 0)
            ws3.freeze_panes(1, 0)
            ws3.set_column(0, 0, 18, txt)
    except Exception:
        with pd.ExcelWriter(saida, engine="openpyxl") as xw:
            out.to_excel(xw, index=False, sheet_name="regimes")
            resumo.to_excel(xw, index=False, sheet_name="resumo")
            nao_encontrados.to_excel(xw, index=False, sheet_name="nao_encontrados")

    print(f"OK: {os.path.abspath(saida)} | linhas: {len(out)} | CNPJs distintos: {out['cnpj'].nunique() if 'cnpj' in out.columns else 0} | nao_encontrados: {len(nao_encontrados)}")

if __name__ == "__main__":
    main()
