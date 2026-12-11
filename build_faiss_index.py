"""
build_faiss_index.py - Step 1 of RAG: Load documents -> Chunk text -> Create embeddings -> Save FAISS index

Every project has its own index, built from that project's uploaded files:
    projects/<name>/sources       the documents (input)
    projects/<name>/faiss_index   the saved FAISS vector store (output)

app.py calls index_is_current() on every run and rebuilds the index with build_index()
only when the files in sources/ have changed. You can also build one by hand and see every chunk:
    python build_faiss_index.py "Project 1"
"""
import os
import sys
import json
import shutil
from dotenv import load_dotenv
from docx import Document as WordDocument
from pptx import Presentation
from langchain_core.documents import Document
from langchain_community.document_loaders import PyPDFLoader
from langchain_text_splitters import RecursiveCharacterTextSplitter
from langchain_openai import OpenAIEmbeddings
from langchain_community.vectorstores import FAISS

load_dotenv()  # reads OPENAI_API_KEY from the .env file (Streamlit secrets when deployed)

# --- Config ---
PROJECTS_FOLDER = "projects"
INDEX_FOLDER_NAME = "faiss_index"
MANIFEST = "manifest.json"          # which files (and versions) the saved index was built from
EMBEDDING_MODEL = "text-embedding-3-small"  # agent.py must embed questions with the SAME model

# Chunk settings, chosen for this app's documents (news articles, reports, meeting notes):
# - 1000 characters is about 150-200 words, roughly one paragraph. That keeps a claim together
#   with the numbers and names that back it up, so a retrieved chunk can stand on its own.
#   Much smaller chunks (e.g. 150) cut sentences in half; much larger ones mix several topics
#   and make the similarity search less precise.
# - 150 characters of overlap (~15%) means a sentence that falls on a chunk boundary still
#   appears whole in at least one chunk.
CHUNK_SIZE = 1000
CHUNK_OVERLAP = 150

# Spreadsheets are NOT put in the vector store: numbers must come from the exact
# calculations in summarize_excel / query_data, never from a fuzzy text search.
TEXT_TYPES = (".pdf", ".docx", ".pptx", ".txt", ".md")


def index_folder(project_folder):
    return os.path.join(project_folder, INDEX_FOLDER_NAME)


def _source_files(source_folder):
    """{file name: [size, modified time]} for every document the index should contain."""
    files = {}
    for name in sorted(os.listdir(source_folder)):
        if name.lower().endswith(TEXT_TYPES):
            stat = os.stat(os.path.join(source_folder, name))
            files[name] = [stat.st_size, int(stat.st_mtime)]
    return files


# --- Step 1: Load documents ---
def load_documents(source_folder):
    """Turns every document into LangChain Documents tagged with their source file and page."""
    documents = []
    for name in _source_files(source_folder):
        path = os.path.join(source_folder, name)
        ext = os.path.splitext(name)[1].lower()
        try:
            if ext == ".pdf":
                docs = PyPDFLoader(path).load()  # one Document per page, page numbers start at 0
            elif ext == ".docx":
                text = "\n".join(p.text for p in WordDocument(path).paragraphs if p.text.strip())
                docs = [Document(page_content=text, metadata={"source": path})]
            elif ext == ".pptx":
                docs = []
                for number, slide in enumerate(Presentation(path).slides):  # one Document per slide
                    text = "\n".join(s.text_frame.text for s in slide.shapes if s.has_text_frame and s.text_frame.text.strip())
                    if text:
                        docs.append(Document(page_content=text, metadata={"source": path, "page": number}))
            else:  # .txt / .md
                with open(path, encoding="utf-8", errors="ignore") as f:
                    docs = [Document(page_content=f.read(), metadata={"source": path})]
        except Exception as error:  # one broken file should not stop the whole index
            print(f" Skipped: {name} ({error})")
            continue
        docs = [d for d in docs if d.page_content.strip()]
        documents.extend(docs)
        print(f" Loaded: {name} ({len(docs)} pages/sections)")
    return documents


def build_index(project_folder, show_chunks=False):
    """Builds and saves the FAISS index for one project. Returns the number of chunks."""
    source_folder = os.path.join(project_folder, "sources")
    out_folder = index_folder(project_folder)

    print(f"\n[RAG] Building index for {project_folder} ...")
    documents = load_documents(source_folder)
    if not documents:
        # nothing to search: remove any old index so stale chunks are never retrieved
        shutil.rmtree(out_folder, ignore_errors=True)
        # still save the manifest, so ensure_index doesn't retry on every rerun
        os.makedirs(out_folder, exist_ok=True)
        with open(os.path.join(out_folder, MANIFEST), "w", encoding="utf-8") as f:
            json.dump(_source_files(source_folder), f)
        print("[RAG] No readable text found in the documents; no index built.")
        return 0

    # --- Step 2: Split into chunks ---
    splitter = RecursiveCharacterTextSplitter(chunk_size=CHUNK_SIZE, chunk_overlap=CHUNK_OVERLAP)
    chunks = splitter.split_documents(documents)
    print(f"[RAG] {len(documents)} pages -> {len(chunks)} chunks (size {CHUNK_SIZE}, overlap {CHUNK_OVERLAP})")
    if show_chunks:  # here so we can see exactly what the documents were cut into
        for i, chunk in enumerate(chunks, 1):
            print(f"\n--- Chunk {i} --- Source: {chunk.metadata['source']}, Page: {chunk.metadata.get('page', '-')}")
            print(chunk.page_content)

    # --- Step 3: Create embeddings and build FAISS index ---
    vectorstore = FAISS.from_documents(chunks, OpenAIEmbeddings(model=EMBEDDING_MODEL))

    # --- Step 4: Save the index, plus a manifest of the files it was built from ---
    vectorstore.save_local(out_folder)
    with open(os.path.join(out_folder, MANIFEST), "w", encoding="utf-8") as f:
        json.dump(_source_files(source_folder), f)
    print(f"[RAG] Done. FAISS index saved to '{out_folder}'")
    return len(chunks)


def index_is_current(project_folder):
    """True if the saved index was built from exactly the documents in sources/ right now.
    app.py checks this on every rerun, so it only rebuilds when a file is added, changed or removed."""
    current = _source_files(os.path.join(project_folder, "sources"))
    try:
        with open(os.path.join(index_folder(project_folder), MANIFEST), encoding="utf-8") as f:
            built_from = json.load(f)
    except (OSError, ValueError):
        built_from = None  # never built
    return built_from == current or (not current and built_from is None)


if __name__ == "__main__":
    if len(sys.argv) != 2:
        print('Usage: python build_faiss_index.py "<project name>"')
        sys.exit(1)
    build_index(os.path.join(PROJECTS_FOLDER, sys.argv[1]), show_chunks=True)
