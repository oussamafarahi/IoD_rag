# rag_core.py — Cœur RAG condensé (BM25 + rerank sémantique + LLM avec citations)
# Dépendances :
#   pip install elasticsearch sentence-transformers pdfplumber python-docx python-pptx pandas openpyxl openai
# Variables :
#   setx OPENAI_API_KEY "ta_clé"   (facultatif — sinon pas de génération LLM)

import os, json, time, re, hashlib
from pathlib import Path
from typing import List, Dict, Tuple, Optional
from elasticsearch import Elasticsearch
from elasticsearch.exceptions import NotFoundError
import pdfplumber
import docx
from pptx import Presentation
import pandas as pd

# ---- Config par défaut (surchageables par env) ----
ES_URL      = os.getenv("ES_URL", "http://localhost:9200")
INDEX_NAME  = os.getenv("ES_INDEX", "documents")
DATA_ROOT   = Path(os.getenv("RAG_DATA", r"C:\R\D"))  # dossier local synchronisé
CACHE_PATH  = Path("index_cache.json")

# ---- Rerank sémantique (Sentence Transformers) ----
from sentence_transformers import SentenceTransformer
import numpy as np
from sklearn.metrics.pairwise import cosine_similarity

class SmartVectorizer:
    def __init__(self, model_name="all-MiniLM-L6-v2"):
        self.model = SentenceTransformer(model_name)
        self.cache: Dict[str, np.ndarray] = {}

    def _encode(self, text: str) -> np.ndarray:
        t = (text or "").strip()
        if t in self.cache:
            return self.cache[t]
        vec = self.model.encode(t, normalize_embeddings=True)
        self.cache[t] = vec
        return vec

    def embed(self, text: str) -> np.ndarray:
        return self._encode(text)

    def rerank(self, question: str, docs: List[Dict], text_key="content", top_n: int = 8) -> List[Dict]:
        if not docs:
            return []
        qv = self.embed(question)
        # Choisit un extrait court pour chaque doc (évite d’encoder des romans)
        def clip(txt: str, n=1200): return (txt or "")[:n]
        X = [self.embed(clip(d.get("_source", {}).get(text_key, ""))) for d in docs]
        sims = cosine_similarity(qv.reshape(1, -1), np.vstack(X))[0]
        for d, s in zip(docs, sims):
            d["_rerank"] = float(s)
        docs.sort(key=lambda h: (h.get("_rerank", 0.0), h.get("_score", 0.0)), reverse=True)
        return docs[:top_n]

# ---- LLM (OpenAI) : réponses avec citations [S1], [S2] ----
def answer_with_openai(question: str, hits: List[Dict], model: str = "gpt-4o-mini") -> str:
    api_key = os.getenv("OPENAI_API_KEY")
    if not api_key:
        return "🔒 OPENAI_API_KEY non défini — réponse LLM désactivée.\n" + format_sources(hits)

    # Contexte avec balises [S1], [S2]…
    context, meta = build_context(hits)
    system = ("Tu es un assistant RAG francophone. Réponds brièvement et précisément, "
              "en citant les passages avec [S1], [S2], etc. Ne fais appel qu’au contexte fourni.")
    prompt = (
        f"Question: {question}\n\n"
        f"Contexte:\n{context}\n\n"
        "Consignes:\n- Réponds en français.\n- Utilise des citations [Sx] "
        "sur les phrases justifiées.\n- Si le contexte est insuffisant, dis-le.\n"
    )

    # SDK OpenAI v1
    from openai import OpenAI
    client = OpenAI()
    resp = client.responses.create(model="gpt-4o-mini", input=prompt)
    text = resp.output_text
    text += "\n\n**Sources**\n" + format_sources(meta)
    return text

def build_context(hits: List[Dict], max_chars: int = 8000) -> Tuple[str, List[Dict]]:
    chunks, meta, total = [], [], 0
    for i, h in enumerate(hits, 1):
        src = h.get("_source", {})
        text = src.get("content") or src.get("text") or ""
        text = text.strip().replace("\n", " ")
        if not text:
            continue
        sample = text[:1500]
        block = f"[S{i}] {sample}"
        if total + len(block) > max_chars:
            break
        chunks.append(block)
        meta.append({"id": f"S{i}", "title": src.get("filename") or Path(src.get("path","")).name, "path": src.get("path","")})
        total += len(block)
    return "\n\n".join(chunks), meta

def format_sources(hits_or_meta: List[Dict]) -> str:
    out = []
    for s in hits_or_meta:
        if "id" in s:  # meta
            out.append(f"- **[{s['id']}]** {s.get('title','')} — {s.get('path','')}")
        else:          # hit brut
            src = s.get("_source", {})
            title = src.get("filename") or Path(src.get("path","")).name
            out.append(f"- {title} — {src.get('path','')}")
    return "\n".join(out)

# ---- Elasticsearch utils ----
def es() -> Elasticsearch:
    return Elasticsearch(ES_URL)

def ensure_index():
    client = es()
    try:
        client.indices.get(index=INDEX_NAME)
    except NotFoundError:
        client.indices.create(
            index=INDEX_NAME,
            mappings={
                "properties": {
                    "path":     {"type": "keyword"},
                    "filename": {"type": "keyword"},
                    "ext":      {"type": "keyword"},
                    "size":     {"type": "long"},
                    "mtime":    {"type": "date"},
                    "content":  {"type": "text"},  # BM25 par défaut
                }
            }
        )

def doc_id_for(path: Path) -> str:
    return hashlib.sha1(str(path).encode("utf-8")).hexdigest()

def sig_for(path: Path) -> str:
    st = path.stat()
    return f"{int(st.st_mtime)}-{st.st_size}"

def load_cache() -> Dict[str, str]:
    if CACHE_PATH.exists():
        return json.loads(CACHE_PATH.read_text(encoding="utf-8"))
    return {}

def save_cache(d: Dict[str, str]):
    CACHE_PATH.write_text(json.dumps(d, indent=2, ensure_ascii=False), encoding="utf-8")

# ---- Extraction de texte (condensée) ----
SKIP_DIRS = {".git",".terraform","node_modules","__pycache__",".venv",".idea",".vscode"}
TEXT_EXT  = {".txt",".md",".log",".json",".yml",".yaml",".py",".csv"}
DOC_EXT   = {".pdf",".docx",".pptx",".xlsx",".xls"}

def read_text(p: Path) -> str:
    try:
        return p.read_text(encoding="utf-8", errors="ignore")
    except Exception:
        return p.read_bytes().decode("latin-1", errors="ignore")

def read_pdf(p: Path) -> str:
    out = []
    with pdfplumber.open(p) as pdf:
        for page in pdf.pages:
            out.append(page.extract_text() or "")
    return "\n".join(out)

def read_docx(p: Path) -> str:
    d = docx.Document(str(p))
    return "\n".join(par.text for par in d.paragraphs)

def read_pptx(p: Path) -> str:
    prs = Presentation(str(p))
    texts = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if hasattr(shape, "text"):
                texts.append(shape.text)
    return "\n".join(texts)

def read_xl(p: Path, max_rows=200, max_cols=40) -> str:
    try:
        if p.suffix.lower() == ".csv":
            df = pd.read_csv(p, nrows=max_rows)
        else:
            df = pd.read_excel(p, nrows=max_rows)
        df = df.iloc[:, :max_cols]
        return df.to_csv(index=False)
    except Exception:
        return ""

def extract_text(p: Path) -> str:
    ext = p.suffix.lower()
    if ext in {".pdf"}:
        return read_pdf(p)
    if ext == ".docx":
        return read_docx(p)
    if ext == ".pptx":
        return read_pptx(p)
    if ext in {".xlsx",".xls",".csv"}:
        return read_xl(p)
    return read_text(p)

# ---- Indexation incrémentale ----
def index_folder(root: Path):
    ensure_index()
    cache = load_cache()
    client = es()

    indexed = 0
    for path in root.rglob("*"):
        if not path.is_file():
            continue
        if any(part in SKIP_DIRS for part in path.parts):
            continue
        if path.suffix.lower() not in TEXT_EXT.union(DOC_EXT):
            continue  # on garde simple: indexe les formats courants

        sig = sig_for(path)
        if cache.get(str(path)) == sig:
            continue

        try:
            content = extract_text(path)
        except Exception as e:
            # on ignore silencieusement ce fichier
            continue

        body = {
            "path": str(path),
            "filename": path.name,
            "ext": path.suffix.lower(),
            "size": path.stat().st_size,
            "mtime": int(path.stat().st_mtime) * 1000,
            "content": content,
        }
        client.index(index=INDEX_NAME, id=doc_id_for(path), document=body)
        cache[str(path)] = sig
        indexed += 1

    # purge docs supprimés (facultatif, rapide)
    to_keep = set(cache.keys())
    # On pourrait comparer avec un scroll ES; pour rester simple on ne purge pas ici.
    save_cache(cache)
    return indexed

# ---- Recherche ----
def search(question: str, k: int = 8) -> List[Dict]:
    client = es()
    resp = client.search(
        index=INDEX_NAME,
        query={"match": {"content": question}},
        size=k,
        highlight={"fields": {"content": {"fragment_size": 240, "number_of_fragments": 5}}},
    )
    return resp.get("hits", {}).get("hits", [])

# ---- Pipeline complet : BM25 -> rerank -> (option) LLM ----
_vectorizer: Optional[SmartVectorizer] = None

def ensure_vectorizer():
    global _vectorizer
    if _vectorizer is None:
        _vectorizer = SmartVectorizer()
    return _vectorizer

def ask(question: str, k_bm25=12, k_final=6, use_llm=True) -> str:
    hits = search(question, k=k_bm25)
    if not hits:
        return "😕 Aucun document trouvé. Vérifie l’indexation et l’index."

    reranker = ensure_vectorizer()
    hits = reranker.rerank(question, hits, top_n=k_final)

    if use_llm:
        return answer_with_openai(question, hits)
    # Sinon : réponse extractive simple + sources
    snippets = []
    for h in hits:
        frags = h.get("highlight", {}).get("content", [])
        if frags:
            snippets.append(re.sub(r"<em>(.*?)</em>", r"**\1**", frags[0]))
    out = "\n\n".join(snippets[:5]) or "Documents trouvés, mais aucun extrait saillant."
    out += "\n\n**Sources**\n" + format_sources(hits)
    return out
