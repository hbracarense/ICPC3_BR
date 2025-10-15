import requests, time
import pandas as pd
from collections import deque
from typing import Any, Dict, List, Optional

BASE = "https://brasil.icpc-3.info/browse.php"
TIMEOUT = 30
SLEEP = 0.06
OUT_XLSX = "icpc3_api.xlsx"

# ---------------- HTTP/JSON helpers ----------------
def get_json(params: Dict[str, Any]) -> Any:
    for attempt in range(3):
        try:
            r = requests.get(BASE, params=params, timeout=TIMEOUT)
            r.raise_for_status()
            # algumas instalações respondem "application/json" correto,
            # outras retornam text mas é JSON
            return r.json()
        except Exception as e:
            if attempt == 2:
                raise
            time.sleep(0.4 * (attempt + 1))
    return None

def _normalize_children_payload(data: Any) -> List[Dict[str, Any]]:
    """
    Normaliza formatos comuns:
      - lista de nós
      - {children: [...]}
      - {items: [...]}
      - {results: [...]}
      - nó único (dict)
    """
    if data is None:
        return []
    if isinstance(data, list):
        # às vezes vem uma lista com um dict que tem 'children'
        if len(data) == 1 and isinstance(data[0], dict):
            d0 = data[0]
            for key in ("children", "items", "results"):
                if isinstance(d0.get(key), list):
                    return d0[key]
        return data
    if isinstance(data, dict):
        for key in ("children", "items", "results"):
            if isinstance(data.get(key), list):
                return data[key]
        # pode ser um nó único
        return [data]
    return []

def get_children(item_id: Optional[str]) -> List[Dict[str, Any]]:
    """
    Tenta várias assinaturas do endpoint de classes/filhos.
    """
    trials = []
    # operation e diferentes nomes de parâmetro
    for param_name in ("id", "parent", "classId", "conceptId"):
        params = {"operation": "getClasses"}
        if item_id is not None:
            params[param_name] = str(item_id)
        trials.append(params)
    # também tenta sem parâmetro (alguns servidores listam a root assim)
    trials.append({"operation": "getClasses"})

    for p in trials:
        try:
            data = get_json(p)
            kids = _normalize_children_payload(data)
            if kids:  # achou algo
                return kids
        except Exception:
            continue
    return []

def get_rubrics(item_id: str) -> List[Dict[str, Any]]:
    data = get_json({"operation": "getRubrics", "id": str(item_id)}) or []
    if isinstance(data, dict):
        data = [data]
    return data

def get_comments(item_id: str) -> List[Dict[str, Any]]:
    data = get_json({"operation": "getComments", "id": str(item_id)}) or []
    if isinstance(data, dict):
        data = [data]
    return data

# ---------------- parsing helpers ----------------
def label_from_rubrics(rubrics: List[Dict[str, Any]]) -> Dict[str, str]:
    # prioridade: chapter > preferred > qualquer com code > primeira
    pick = None
    for k in ("chapter", "preferred"):
        if pick: break
        for rb in rubrics:
            if (rb.get("kind") or "").lower() == k:
                pick = rb; break
    if pick is None:
        for rb in rubrics:
            if rb.get("code"):
                pick = rb; break
    if pick is None and rubrics:
        pick = rubrics[0]

    kind = (pick or {}).get("kind") or ""
    code = (pick or {}).get("code") or ""
    label = (pick or {}).get("label") or ""
    kind, code = kind.strip(), (code or "").strip()
    label = label.strip() if isinstance(label, str) else ""

    if kind and code and label:
        text = f"{kind} {code} {label}"
    elif kind and label:
        text = f"{kind} {label}"
    elif label:
        text = label
    else:
        text = f"{kind} {code}".strip()

    return {"kind": kind, "code": code, "text": text}

def join_rubrics_and_comments(rubrics: List[Dict[str, Any]], comments: List[Dict[str, Any]]) -> str:
    parts: List[str] = []
    # Rubrics
    for rb in rubrics:
        display = (rb.get("display") or "").strip()
        label = rb.get("label")
        label = label.strip() if isinstance(label, str) else ""
        if not label:
            continue
        if display and display.lower() not in {"", "main term"}:
            parts.append(f"{display}: {label}")
        else:
            parts.append(label)
    # Comments
    for cm in comments:
        title = (cm.get("title") or cm.get("display") or "Comentário").strip()
        text = cm.get("text") or cm.get("label") or ""
        text = text.strip() if isinstance(text, str) else ""
        if text:
            parts.append(f"{title}: {text}")

    cleaned = []
    for p in parts:
        if p and (not cleaned or cleaned[-1] != p):
            cleaned.append(p)
    return "\n\n".join(cleaned)

# ---------------- root discovery ----------------
def discover_root_ids() -> List[str]:
    """
    1) Tenta listar 'raiz' via getChildren(None/0/root/...) → se vier **um nó** (ex.: 2),
       assume que é um container e então lista seus filhos (capítulos de 1º nível).
    2) Se vier uma lista maior, usa direto como raízes.
    """
    probe_ids = [None, "0", "root", "", "1", "2"]
    first = []
    for pid in probe_ids:
        kids = get_children(pid)
        time.sleep(SLEEP)
        if kids:
            first = kids
            break

    roots: List[str] = []
    if not first:
        return roots

    if len(first) == 1:
        container = str(first[0].get("id"))
        print(f"[descoberta] Raiz container: {container} — buscando capítulos de 1º nível…")
        lvl1 = get_children(container)
        time.sleep(SLEEP)
        for k in lvl1:
            kid_id = str(k.get("id"))
            if kid_id:
                roots.append(kid_id)
        return roots

    # caso já venham vários na primeira listagem
    for k in first:
        kid_id = str(k.get("id"))
        if kid_id:
            roots.append(kid_id)
    return roots

# ---------------- crawl ----------------
def crawl_tree(start_ids: List[str]) -> pd.DataFrame:
    rows: List[Dict[str, str]] = []
    q = deque([(sid, []) for sid in start_ids])
    visited = set()

    while q:
        node_id, path = q.popleft()
        if node_id in visited:
            continue
        visited.add(node_id)

        rub = get_rubrics(node_id); time.sleep(SLEEP)
        try:
            cm = get_comments(node_id); time.sleep(SLEEP)
        except Exception:
            cm = []

        node_lbl = label_from_rubrics(rub)
        cur_piece = node_lbl["text"] or f"id {node_id}"
        trilha_list = path + [cur_piece]
        trilha = "▾".join(trilha_list)
        capitulo = trilha_list[0]

        texto = join_rubrics_and_comments(rub, cm)
        rows.append({"capitulo": capitulo, "trilha": trilha, "texto": texto})

        kids = get_children(node_id); time.sleep(SLEEP)
        print(f"[nó {node_id}] filhos encontrados: {len(kids)}")
        for ch in kids:
            kid_id = str(ch.get("id") or "")
            if kid_id and kid_id not in visited:
                q.append((kid_id, trilha_list))

    df = pd.DataFrame(rows, columns=["capitulo", "trilha", "texto"])
    df.drop_duplicates(inplace=True)
    return df

if __name__ == "__main__":
    #ROOT_IDS = discover_root_ids()
    #if not ROOT_IDS:
        # fallback: começar pelo exemplo que você já validou
    #    ROOT_IDS = ["3"]
    #    print("[fallback] Usando ROOT_IDS =", ROOT_IDS)

    #print("Capítulos raiz:", ROOT_IDS)
    #df = crawl_tree(ROOT_IDS)
    df.to_excel(OUT_XLSX, index=False)
    print(f"Gerado: {OUT_XLSX} | linhas: {len(df)}")
