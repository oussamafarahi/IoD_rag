# app.py — Streamlit Chat RAG (BM25 + rerank sémantique + LLM avec citations)
import os
from pathlib import Path
import streamlit as st

# --- Import du cœur RAG ---
import rag_core  # assure-toi que rag_core.py est à côté

st.set_page_config(page_title="Super RAG", page_icon="🧠", layout="wide")
st.title("🧠 Super RAG — Chat")

# --- Sidebar : réglages ---
with st.sidebar:
    st.header("⚙️ Réglages")
    es_url = st.text_input("Elasticsearch URL", value=rag_core.ES_URL)
    index_name = st.text_input("Index", value=rag_core.INDEX_NAME)
    data_root = st.text_input("Dossier des documents", value=str(rag_core.DATA_ROOT))
    use_llm = st.checkbox("Réponse LLM (citations)", value=True)
    model = st.selectbox("Modèle OpenAI", ["gpt-4o-mini", "gpt-4o"], index=0)
    openai_key_set = bool(os.getenv("OPENAI_API_KEY"))
    st.caption("🔑 OPENAI_API_KEY " + ("✅ détectée" if openai_key_set else "❌ manquante"))

    # Appliquer les réglages au cœur RAG
    rag_core.ES_URL = es_url
    rag_core.INDEX_NAME = index_name
    rag_core.DATA_ROOT = Path(data_root)

    # Actions
    if st.button("📚 (Re)indexer maintenant"):
        added = rag_core.index_folder(Path(data_root))
        st.success(f"(Ré)indexés: {added} fichiers" if added else "Index à jour")

st.divider()

# --- Zone de chat ---
q = st.text_input("Ta question")
go = st.button("Poser la question")

if go and q.strip():
    with st.spinner("Recherche + rerank en cours…"):
        try:
            # ask() : BM25 → rerank → LLM (citations). Si pas de clé, message clair renvoyé.
            answer = rag_core.ask(q.strip(), k_bm25=12, k_final=6, use_llm=use_llm)
            # Si tu veux forcer un modèle : définis OPENAI_API_KEY et remplace le modèle par env:
            os.environ["OPENAI_MODEL"] = model  # optionnel, non requis par rag_core de base
        except Exception as e:
            answer = f"❌ Erreur: {e}"

    st.markdown(answer)
    st.caption(f"Index: `{index_name}` • ES: {es_url} • Dossier: {data_root}")
else:
    st.info("Entre une question puis clique sur **Poser la question**.")
