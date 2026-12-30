
import hashlib
from pathlib import Path

import chromadb
import streamlit as st
from google import genai
from google.genai import types
from pptx import Presentation
from pypdf import PdfReader


# ---------------- APP SETTINGS ----------------

st.set_page_config(
    page_title="PDC Study Assistant",
    page_icon="📚",
    layout="wide"
)

st.title("📚 PDC Study Assistant")
st.write("Your AI-powered study companion")

BASE_DIR = Path(__file__).parent
KNOWLEDGE_DIR = BASE_DIR / "knowledge_base"
CHROMA_DIR = BASE_DIR / "chroma_db"

CHAT_MODELS = [
    "gemini-helium",
    "gemini-3.8-flash",
    "gemini-3.5-flash-lite"
]

EMBEDDING_MODEL = "gemini-embedding-001"
EMBEDDING_DIMENSIONS = 768

CHUNK_SIZE = 1800
CHUNK_OVERLAP = 250
COLLECTION_NAME = "pdc_lectures"


# ---------------- GEMINI CLIENT ----------------

@st.cache_resource
def get_client(api_key):
    return genai.Client(api_key=api_key)


# ---------------- GEMINI ANSWER WITH FALLBACK ----------------

def generate_answer(client, prompt):

    last_error = None

    for model in CHAT_MODELS:
        try:
            response = client.models.generate_content(
                model=model,
                contents=prompt
            )

            if response.text:
                return response.text, model

        except Exception as error:
            last_error = error
            continue

    raise RuntimeError(
        f"All Gemini models failed. Last error: {last_error}"
    )


# ---------------- READ POWERPOINT FILES ----------------

def extract_pptx(path):

    presentation = Presentation(str(path))
    documents = []

    for slide_number, slide in enumerate(
        presentation.slides, start=1
    ):

        slide_text = []

        for shape in slide.shapes:

            if getattr(shape, "has_text_frame", False):
                text = shape.text.strip()

                if text:
                    slide_text.append(text)

            if getattr(shape, "has_table", False):

                for row in shape.table.rows:

                    cells = [
                        cell.text.strip()
                        for cell in row.cells
                    ]

                    row_text = " | ".join(
                        cell for cell in cells if cell
                    )

                    if row_text:
                        slide_text.append(row_text)

        if slide_text:
            documents.append({
                "text": "\n".join(slide_text),
                "source": path.name,
                "location": str(slide_number),
                "location_type": "Slide"
            })

    return documents


# ---------------- READ PDF FILES ----------------

def extract_pdf(path):

    reader = PdfReader(str(path))
    documents = []

    for page_number, page in enumerate(
        reader.pages, start=1
    ):

        page_text = (page.extract_text() or "").strip()

        if page_text:
            documents.append({
                "text": page_text,
                "source": path.name,
                "location": str(page_number),
                "location_type": "Page"
            })

    return documents


# ---------------- LOAD STUDY MATERIAL ----------------

def load_documents():

    KNOWLEDGE_DIR.mkdir(
        parents=True,
        exist_ok=True
    )

    documents = []

    for path in sorted(KNOWLEDGE_DIR.iterdir()):

        if path.suffix.lower() == ".pptx":
            documents.extend(extract_pptx(path))

        elif path.suffix.lower() == ".pdf":
            documents.extend(extract_pdf(path))

    return documents


# ---------------- TEXT CHUNKING ----------------

def split_text(text):

    text = " ".join(text.split())

    chunks = []
    start = 0

    while start < len(text):

        end = min(start + CHUNK_SIZE, len(text))

        if end < len(text):

            boundary = text.rfind(" ", start, end)

            if boundary > start + CHUNK_SIZE // 2:
                end = boundary

        chunk = text[start:end].strip()

        if chunk:
            chunks.append(chunk)

        if end >= len(text):
            break

        start = max(
            end - CHUNK_OVERLAP,
            start + 1
        )

    return chunks


# ---------------- GEMINI EMBEDDINGS ----------------

def create_embeddings(client, texts, task_type):

    vectors = []

    for start in range(0, len(texts), 80):

        batch = texts[start:start + 80]

        response = client.models.embed_content(
            model=EMBEDDING_MODEL,
            contents=batch,
            config=types.EmbedContentConfig(
                task_type=task_type,
                output_dimensionality=EMBEDDING_DIMENSIONS
            )
        )

        vectors.extend([
            item.values
            for item in response.embeddings
        ])

    return vectors


# ---------------- CHECK FILE CHANGES ----------------

def get_file_signature():

    KNOWLEDGE_DIR.mkdir(
        parents=True,
        exist_ok=True
    )

    digest = hashlib.sha256()

    for path in sorted(KNOWLEDGE_DIR.iterdir()):

        if path.is_file() and path.suffix.lower() in (
            ".pptx", ".pdf"
        ):

            digest.update(path.name.encode())
            digest.update(
                str(path.stat().st_size).encode()
            )
            digest.update(
                str(path.stat().st_mtime_ns).encode()
            )

    return digest.hexdigest()


# ---------------- BUILD RAG DATABASE ----------------

@st.cache_resource(show_spinner=False)
def build_knowledge_base(api_key, file_signature):

    client = get_client(api_key)

    documents = load_documents()

    chunks = []
    metadatas = []

    for document in documents:

        text_chunks = split_text(document["text"])

        for chunk in text_chunks:

            chunks.append(chunk)

            metadatas.append({
                "source": document["source"],
                "location": document["location"],
                "location_type": document["location_type"]
            })

    if not chunks:
        return None, 0

    vectors = create_embeddings(
        client,
        chunks,
        "RETRIEVAL_DOCUMENT"
    )

    chroma_client = chromadb.PersistentClient(
        path=str(CHROMA_DIR)
    )

    try:
        chroma_client.delete_collection(
            COLLECTION_NAME
        )
    except Exception:
        pass

    collection = chroma_client.create_collection(
        name=COLLECTION_NAME,
        metadata={"hnsw:space": "cosine"}
    )

    ids = [
        f"chunk-{i}"
        for i in range(len(chunks))
    ]

    collection.add(
        ids=ids,
        documents=chunks,
        embeddings=vectors,
        metadatas=metadatas
    )

    return collection, len(chunks)


# ---------------- API KEY ----------------

st.divider()
st.subheader("💬 Ask Your Question")

try:

    api_key = st.secrets["GOOGLE_API_KEY"]

except Exception:

    st.error(
        "Gemini API key missing. Add GOOGLE_API_KEY "
        "in Streamlit Cloud → App settings → Secrets."
    )

    st.stop()


# ---------------- PREPARE KNOWLEDGE BASE ----------------

file_signature = get_file_signature()

with st.spinner(
    "Preparing your PDC lecture database..."
):

    try:

        collection, chunk_count = build_knowledge_base(
            api_key,
            file_signature
        )

    except Exception as error:

        st.error(
            f"Could not prepare lecture database: {error}"
        )

        st.stop()


if collection is None:

    st.warning(
        "No lecture files found. Add PPTX or PDF files "
        "inside the knowledge_base folder."
    )

    st.stop()


st.success(
    f"Knowledge base ready: {chunk_count} sections indexed."
)


# ---------------- AVAILABLE LECTURES ----------------

with st.expander("📚 Available Study Material"):

    for path in sorted(KNOWLEDGE_DIR.iterdir()):

        if path.suffix.lower() in (".pptx", ".pdf"):
            st.write(f"• {path.name}")


# ---------------- ASK QUESTION ----------------

question = st.text_input(
    "Enter your question here:"
)


if st.button("Ask AI", type="primary"):

    if not question.strip():

        st.warning("Please enter your question.")

    else:

        try:

            with st.spinner(
                "Searching lectures and generating your answer..."
            ):

                client = get_client(api_key)

                query_vector = create_embeddings(
                    client,
                    [question.strip()],
                    "RETRIEVAL_QUERY"
                )[0]

                results = collection.query(
                    query_embeddings=[query_vector],
                    n_results=min(5, chunk_count),
                    include=[
                        "documents",
                        "metadatas",
                        "distances"
                    ]
                )

                retrieved_docs = (
                    results.get("documents", [[]])[0]
                )

                retrieved_metadata = (
                    results.get("metadatas", [[]])[0]
                )

                if not retrieved_docs:

                    st.warning(
                        "No relevant information found."
                    )

                    st.stop()

                context_parts = []
                sources = []

                for document, metadata in zip(
                    retrieved_docs,
                    retrieved_metadata
                ):

                    source = metadata.get(
                        "source", "Unknown"
                    )

                    location = metadata.get(
                        "location", "Unknown"
                    )

                    location_type = metadata.get(
                        "location_type", "Slide"
                    )

                    context_parts.append(
                        f"Source: {source}, "
                        f"{location_type}: {location}\n"
                        f"{document}"
                    )

                    sources.append(
                        f"{source} ({location_type} {location})"
                    )

                context = "\n\n".join(context_parts)

                prompt = f"""
You are PDC Study Assistant.

Answer the student's question using the retrieved
PDC lecture material below.

Instructions:
- Use simple and clear English.
- Explain concepts in an easy way.
- Keep technical meanings accurate.
- Do not invent information.
- If the answer is not available in the
  provided lecture context, clearly say:

"I could not find this information in the
available PDC lectures."

LECTURE CONTEXT:
{context}

STUDENT QUESTION:
{question.strip()}
"""

                answer, used_model = generate_answer(
                    client,
                    prompt
                )

            st.success("Answer generated successfully!")

            st.markdown("### 📖 AI Answer")
            st.write(answer)

            st.caption(
                f"Gemini Model: {used_model}"
            )

            with st.expander("📌 Sources Used"):

                for source in dict.fromkeys(sources):
                    st.write(f"• {source}")

        except Exception as error:

            st.error(
                f"Something went wrong: {error}"
            )


# ---------------- FOOTER ----------------

st.divider()

st.caption(
    "PDC Study Assistant | Powered by Google Gemini AI + RAG"
)
