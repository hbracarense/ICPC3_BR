from __future__ import annotations
import re
import pandas as pd
from pathlib import Path

IN_PATH  = Path("icpc3_api.xlsx")
OUT_PATH = Path("icpc3_final_capitulo_ajustado.xlsx")


# ----------------------------- util: leitura -----------------------------
def read_input(path: Path) -> pd.DataFrame:
    df = pd.read_excel(path)
    # normaliza colunas esperadas
    for col in ["capitulo", "trilha", "texto"]:
        if col not in df.columns:
            df[col] = ""
    return df


# ---------------------- 1) extrair seções nomeadas -----------------------
def extract_named_sections(text: str) -> dict[str, str]:
    """
    Identifica blocos precedidos por rótulos (PT/EN), agrupando por vírgula.
    Se nenhum bloco tiver rótulo, o conteúdo cai em 'descricao'.
    """
    out_keys = [
        "descricao", "inclusao", "exclusao", "termos_pesquisa",
        "cid_10", "titulo_abrev", "sugestao_codificacao", "extensao"
    ]
    if not isinstance(text, str) or not text.strip():
        return {k: "" for k in out_keys}

    headings = {
        "descricao": [r"descriç[aã]o", r"description"],
        "inclusao": [r"inclus[aã]o", r"inclusion"],
        "exclusao": [r"exclus[aã]o", r"exclusion"],
        "termos_pesquisa": [r"termos?\s*de\s*pesquisa", r"palavras?-?chave", r"keywords?"],
        "cid_10": [r"cid\s*[-_ ]?\s*10", r"icd\s*[-_ ]?\s*10"],
        "titulo_abrev": [r"short\s*title", r"t[ií]tulo\s*abreviado"],
        "sugestao_codificacao": [r"sugest[aã]o\s*de\s*codifica", r"coding\s*suggestion"],
        "extensao": [r"extens[aã]o", r"extension"],
    }

    lines = re.split(r"\n+", text.strip())
    sections = {k: [] for k in headings.keys()}
    current_key = None
    saw_any_heading = False

    for line in lines:
        clean = line.strip()
        if not clean:
            continue
        matched = False
        for key, variants in headings.items():
            for variant in variants:
                if re.match(rf"^{variant}\b[:\-]?", clean, flags=re.IGNORECASE):
                    saw_any_heading = True
                    current_key = key
                    # remove o rótulo identificado para guardar só o conteúdo
                    clean = re.sub(rf"^{variant}\b[:\-]?\s*", "", clean, flags=re.IGNORECASE).strip()
                    matched = True
                    break
            if matched:
                break
        # Se não casou um rótulo nessa linha, acumula no bucket atual
        if clean:
            if current_key is None:
                # ainda não foi visto nenhum cabeçalho; vai temporariamente para descricao
                current_key = "descricao"
            sections[current_key].append(clean)

    # Se nenhum cabeçalho foi detectado, todo o conteúdo vai para descricao
    if not saw_any_heading:
        joined = ", ".join(sections["descricao"]).strip()
        return {k: (joined if k == "descricao" else "") for k in headings.keys()}

    # junta por vírgula
    for key in sections:
        sections[key] = ", ".join([s for s in sections[key] if s]).strip()
    return sections


def build_content_columns(df: pd.DataFrame) -> pd.DataFrame:
    # agrupa campos de texto possíveis
    text_fields = [c for c in df.columns if any(k in c.lower() for k in ["texto", "nota", "considerar", "defini", "descri"])]
    if not text_fields:
        text_fields = ["texto"]

    buckets = {k: [] for k in ["descricao","inclusao","exclusao","termos_pesquisa","cid_10","titulo_abrev","sugestao_codificacao","extensao"]}
    for _, row in df.iterrows():
        parts = []
        for fld in text_fields:
            val = row.get(fld, "")
            if isinstance(val, str) and val.strip():
                parts.append(val.strip())
        combined = "\n".join(parts)
        parsed = extract_named_sections(combined)
        for k in buckets:
            buckets[k].append(parsed[k])

    for k in buckets:
        df[k] = buckets[k]
    return df


# ------------------ 2) limpeza refinada de tags (conteúdo) ----------------
OPEN_CLOSE_RE = re.compile(r"<\s*([A-Za-z][\w:\-]*)\b[^>]*>(.*?)</\s*\1\s*>", re.DOTALL)
SELF_CLOSE_RE = re.compile(r"<\s*([A-Za-z][\w:\-]*)\b[^>]*/\s*>", re.DOTALL)
ANY_TAG_RE = re.compile(r"<[^>]+>")

def replace_tags_refined(text: str) -> str:
    """
    Substitui <Tag>conteúdo</Tag> por conteúdo puro.
    Regra do prefixo ': ':
      - SOMENTE se houver texto adicional fora das tags na mesma célula.
    Remove tags auto-fechadas.
    """
    if not isinstance(text, str) or "<" not in text:
        return text

    # Há texto fora das tags?
    temp = OPEN_CLOSE_RE.sub("", text)
    temp = SELF_CLOSE_RE.sub("", temp)
    outside_text = ANY_TAG_RE.sub("", temp).strip()

    def repl_pair(m):
        inner = (m.group(2) or "").strip()
        if not inner:
            return ""
        return (": " + inner) if outside_text else inner

    out = OPEN_CLOSE_RE.sub(repl_pair, text)
    out = SELF_CLOSE_RE.sub("", out)        # remove auto-fechadas
    out = ANY_TAG_RE.sub("", out)           # remove restos de tags
    # normalizações rápidas
    out = re.sub(r"\s*\n\s*", "\n", out)
    out = re.sub(r"\s{2,}", " ", out).strip()
    out = re.sub(r"(\s*:\s*){2,}", ": ", out)
    return out


def clean_tags_in_columns(df: pd.DataFrame, cols: list[str]) -> pd.DataFrame:
    for c in cols:
        if c in df.columns:
            df[c] = df[c].apply(replace_tags_refined)
    return df


# ---------------------- 3) split da trilha -> semântico -------------------
CODE_RE = re.compile(r"\b([A-Z]{1,4}\d{0,4}[A-Z0-9]*)\b")
KIND_RE = re.compile(
    r"\b(chapter|component|symptom|complaint|diagnosis|process|procedure|preferred|cap[ií]tulo|componente|sintoma|queixa|diagn[oó]stico|processo)\b",
    re.IGNORECASE
)

def split_trilha(value: str) -> list[str]:
    """Divide por '▾' e também quebra quando encontrar 'preferred' dentro do segmento."""
    if not isinstance(value, str) or not value.strip():
        return []
    parts = [p.strip() for p in value.split("▾") if p.strip()]
    final_parts = []
    for part in parts:
        m = re.search(r"(?i)\bpreferred\b", part)
        if m:
            before = part[:m.start()].strip()
            after = part[m.start():].strip()
            if before:
                final_parts.append(before)
            if after:
                final_parts.append(after)
        else:
            final_parts.append(part)
    return final_parts


def clean_segment_to_code(seg: str) -> str:
    """
    Remove rótulos (chapter/component/...) e retorna apenas o PRIMEIRO código ICPC-like.
    Se não achar código claro, retorna o conteúdo limpo.
    """
    if not isinstance(seg, str):
        return ""
    s = KIND_RE.sub("", seg).strip()
    m = CODE_RE.search(s)
    return m.group(1) if m else s


def trilha_to_semantic_columns(df: pd.DataFrame) -> pd.DataFrame:
    splits = df["trilha"].apply(split_trilha)
    max_depth = max((len(x) for x in splits), default=0)

    # cria colunas trilha_*
    for i in range(1, max_depth+1):
        df[f"trilha_{i}"] = splits.apply(lambda lst, i=i: (lst[i-1] if i-1 < len(lst) else ""))

    # limpa para manter apenas códigos
    trilha_cols = [f"trilha_{i}" for i in range(1, max_depth+1)]
    for c in trilha_cols:
        df[c] = df[c].apply(clean_segment_to_code)

    # renomeia semanticamente
    semantic_names = ["capitulo", "componente", "categoria", "subcategoria", "item"]
    rename_map = {}
    for i, col in enumerate(trilha_cols, start=1):
        if i <= len(semantic_names):
            rename_map[col] = semantic_names[i-1]
        else:
            rename_map[col] = f"nivel{i}"
    df = df.rename(columns=rename_map)
    return df


# ----------------------- 4) ordenar e ajustar final ----------------------
def adjust_capitulo(val: str) -> str:
    if not isinstance(val, str):
        return val
    s_lower = val.lower().strip()
    if "chapter a1" in s_lower:
        return "A1"
    # remove a palavra "chapter" restante
    s = re.sub(r"(?i)\bchapter\b", "", val).strip()
    s = re.sub(r"\s{2,}", " ", s)
    return s


def build_final(df: pd.DataFrame) -> pd.DataFrame:
    # colunas de conteúdo alvo
    content_cols = [
        "titulo_abrev","descricao","inclusao","exclusao",
        "termos_pesquisa","cid_10","sugestao_codificacao","extensao"
    ]
    # limpa tags conforme regra refinada
    df = clean_tags_in_columns(df, content_cols)

    # split trilha -> colunas semânticas
    df = trilha_to_semantic_columns(df)

    # garante presença das colunas semânticas
    for col in ["capitulo","componente","categoria","subcategoria","item"]:
        if col not in df.columns:
            df[col] = ""

    # ajusta 'capitulo' conforme pedido
    df["capitulo"] = df["capitulo"].apply(adjust_capitulo)

    # ordem final
    order = [
        "capitulo","componente","categoria","subcategoria","item",
        "titulo_abrev","descricao","inclusao","exclusao","termos_pesquisa",
        "cid_10","sugestao_codificacao","extensao"
    ]
    # cria faltantes vazias para não falhar
    for col in order:
        if col not in df.columns:
            df[col] = ""
    return df[order].copy()


# --------------------------------- main ----------------------------------
def main():
    df = read_input(IN_PATH)
    # constroi colunas de conteúdo (descricao, inclusao, ...)
    df = build_content_columns(df)
    # monta tabela final e exporta
    final_df = build_final(df)
    with pd.ExcelWriter(OUT_PATH, engine="openpyxl") as writer:
        final_df.to_excel(writer, index=False, sheet_name="final")
    print(f"OK - gerado: {OUT_PATH} | linhas: {len(final_df)}")

if __name__ == "__main__":
    main()
