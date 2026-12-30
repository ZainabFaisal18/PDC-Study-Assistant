import hashlib
import time
from pathlib import Path

import chromadb
import streamlit as st
from google import genai
from google.genai import types
from pptx import Presentation
from pypdf import PdfReader


# =========================================================
# APP SETTINGS
# =========================================================

st.set_page_config(
    page_title="PDC Study Assistant",
    page_icon="📘",
    layout="wide",
    initial_sidebar_state="expanded"
)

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


# =========================================================
# CUSTOM UI DESIGN — TEAL + WHITE + NAVY
# =========================================================

st.markdown("""
<style>

.stApp {
    background-color: #F5F8FA;
    color: #183B56;
}

.block-container {
    padding-top: 2rem;
    padding-bottom: 2rem;
    max-width: 1450px;
}

[data-testid="stSidebar"] {
    background: #183B56;
    border-right: 1px solid #244D68;
}

[data-testid="stSidebar"] * {
    color: #FFFFFF;
}

[data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p {
    color: #DCEAF0;
}

[data-testid="stSidebar"] .stRadio label {
    color: #FFFFFF !important;
    font-size: 15px;
    padding: 5px 0;
}

h1, h2, h3 {
    color: #183B56 !important;
    font-weight: 700 !important;
}

.stButton > button {
    background: #159A91;
    color: white;
    border: none;
    border-radius: 10px;
    padding: 0.55rem 1.2rem;
    font-weight: 600;
    transition: 0.2s ease;
}

.stButton > button:hover {
    background: #117C75;
    color: white;
    border: none;
}

.stTextInput input,
.stTextArea textarea {
    border-radius: 10px;
    border: 1px solid #D5E1E8;
    background: #FFFFFF;
}

[data-testid="stChatInput"] {
    background: white;
    border: 1px solid #D5E1E8;
    border-radius: 14px;
}

[data-testid="stExpander"] {
    background: #FFFFFF;
    border: 1px solid #E1EAF0;
    border-radius: 12px;
}

[data-testid="stMetric"] {
    background: #FFFFFF;
    border: 1px solid #E2EBF0;
    border-radius: 14px;
    padding: 18px;
    box-shadow: 0 3px 12px rgba(24, 59, 86, 0.04);
}

[data-testid="stMetricLabel"] {
    color: #668092;
}

[data-testid="stMetricValue"] {
    color: #159A91;
    font-weight: 700;
}

hr {
    border-color: #E1EAF0;
}

.hero-card {
    background: linear-gradient(120deg, #183B56, #159A91);
    padding: 32px;
    border-radius: 18px;
    color: white;
    margin-bottom: 25px;
}

.hero-card h1 {
    color: white !important;
    font-size: 30px;
    margin-bottom: 8px;
}

.hero-card p {
    color: #E5F5F4;
    font-size: 15px;
    margin-bottom: 0;
}

.info-card {
    background: #FFFFFF;
    border: 1px solid #E2EBF0;
    padding: 22px;
    border-radius: 15px;
    min-height: 145px;
    margin-bottom: 12px;
}

.info-card h3 {
    font-size: 18px;
    margin-bottom: 8px;
}

.info-card p {
    color: #668092;
    font-size: 14px;
}

.small-label {
    color: #159A91;
    font-weight: 700;
    font-size: 12px;
    letter-spacing: 1px;
    text-transform: uppercase;
}

.file-card {
    background: white;
    border: 1px solid #E2EBF0;
    padding: 15px 18px;
    border-radius: 12px;
    margin-bottom: 10px;
    color: #183B56;
}

.footer-text {
    text-align: center;
    color: #8296A4;
    font-size: 12px;
    padding-top: 20px;
}

[data-testid="stChatMessage"] {
    background: #FFFFFF;
    border: 1px solid #E7EEF2;
    border-radius: 14px;
    padding: 14px;
    margin-bottom: 12px;
}
/* Loading screen */
[data-testid="stSpinner"] {
    display: flex;
    justify-content: center;
    align-items: center;
    width: 100%;
}

[data-testid="stSpinner"] > div {
    margin: 0 auto;
}

.loading-card {
    background: white;
    border: 1px solid #E2EBF0;
    border-radius: 16px;
    padding: 30px;
    text-align: center;
    max-width: 650px;
    margin: 40px auto;
    box-shadow: 0 4px 15px rgba(24,59,86,0.05);
}

.loading-card h3 {
    color: #183B56;
}

.loading-card p {
    color: #668092;
}
/* User question text */
[data-testid="stChatMessage"]:has([data-testid="chatAvatarIcon-user"]) {
    color: #000000 !important;
}

/* AI answer text */
[data-testid="stChatMessage"]:has([data-testid="chatAvatarIcon-assistant"]) {
    color: #000000 !important;
}

/* All text inside chat messages */
[data-testid="stChatMessage"] p,
[data-testid="stChatMessage"] span,
[data-testid="stChatMessage"] li,
[data-testid="stChatMessage"] strong {
    color: #000000 !important;
}

/* Markdown headings inside answers */
[data-testid="stChatMessage"] h1,
[data-testid="stChatMessage"] h2,
[data-testid="stChatMessage"] h3 {
    color: #000000 !important;
}
/* Text while typing in chat input */
[data-testid="stChatInput"] textarea {
    color: #000000 !important;
    -webkit-text-fill-color: #000000 !important;
    caret-color: #000000 !important;
}

/* Placeholder text */
[data-testid="stChatInput"] textarea::placeholder {
    color: #777777 !important;
    -webkit-text-fill-color: #777777 !important;
}

</style>
""", unsafe_allow_html=True)


# =========================================================
# SESSION STATE
# =========================================================

if "navigation" not in st.session_state:
    st.session_state.navigation = "Dashboard"

if "chat_history" not in st.session_state:
    st.session_state.chat_history = []


# =========================================================
# GEMINI CLIENT
# =========================================================

@st.cache_resource
def get_client(api_key):
    return genai.Client(api_key=api_key)


# =========================================================
# GEMINI ANSWER WITH FALLBACK
# =========================================================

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


# =========================================================
# READ POWERPOINT FILES
# =========================================================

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


# =========================================================
# READ PDF FILES
# =========================================================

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


# =========================================================
# LOAD STUDY MATERIAL
# =========================================================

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


# =========================================================
# TEXT CHUNKING
# =========================================================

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


# =========================================================
# GEMINI EMBEDDINGS WITH AUTOMATIC RETRY
# =========================================================

def create_embeddings(client, texts, task_type):

    vectors = []

    batch_size = 80
    max_attempts = 4

    for start in range(0, len(texts), batch_size):

        batch = texts[start:start + batch_size]

        for attempt in range(max_attempts):

            try:

                response = client.models.embed_content(
                    model=EMBEDDING_MODEL,
                    contents=batch,
                    config=types.EmbedContentConfig(
                        task_type=task_type,
                        output_dimensionality=EMBEDDING_DIMENSIONS
                    )
                )

                if not response.embeddings:
                    raise RuntimeError(
                        "Gemini returned empty embeddings."
                    )

                vectors.extend([
                    item.values
                    for item in response.embeddings
                ])

                break

            except Exception as error:

                error_message = str(error).lower()

                is_rate_limit = (
                    "429" in error_message
                    or "resource_exhausted" in error_message
                    or "quota" in error_message
                )

                if is_rate_limit:

                    if attempt == max_attempts - 1:
                        raise

                    wait_time = 60

                    time.sleep(wait_time)

                else:
                    raise

        # Keep requests below the free-tier rate limit.
        time.sleep(1.2)

    return vectors


# =========================================================
# CHECK FILE CHANGES
# =========================================================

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


# =========================================================
# BUILD RAG DATABASE
# =========================================================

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


# =========================================================
# AI QUESTION PROCESSING
# =========================================================

def process_question(question, api_key, collection, chunk_count):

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

        return (
            "I could not find relevant information "
            "in the available PDC lectures.",
            [],
            None
        )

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

    return answer, list(dict.fromkeys(sources)), used_model


# =========================================================
# SIDEBAR
# =========================================================

with st.sidebar:

    st.markdown("""
    <div style="padding: 12px 5px 25px 5px;">
        <div style="font-size: 34px;">📘</div>
        <h2 style="color:white !important; margin-bottom:2px;">
            PDC Assistant
        </h2>
        <p style="color:#B9D5DF; font-size:13px;">
            Your intelligent study companion
        </p>
    </div>
    """, unsafe_allow_html=True)

    st.markdown("---")

    st.markdown(
        "<p style='font-size:11px; letter-spacing:1px; "
        "color:#A8C6D2;'>WORKSPACE</p>",
        unsafe_allow_html=True
    )

    st.radio(
        "Navigation",
        [
            "Dashboard",
            "Ask AI",
            "Study Materials",
            "About"
        ],
        key="navigation",
        label_visibility="collapsed"
    )

    st.markdown("---")

    st.markdown("""
    <div style="
        background:#244D68;
        padding:15px;
        border-radius:12px;
        margin-top:15px;
    ">
        <p style="font-size:13px; color:#FFFFFF; margin:0;">
            ✨ <b>Powered by Gemini AI</b>
        </p>
        <p style="font-size:11px; color:#C7DFE8; margin-top:7px;">
            Retrieval Augmented Generation
        </p>
    </div>
    """, unsafe_allow_html=True)

    st.markdown(
        "<p style='color:#A8C6D2; font-size:11px; "
        "margin-top:30px;'>PDC Study Assistant · 2026</p>",
        unsafe_allow_html=True
    )


# =========================================================
# API KEY
# =========================================================

try:

    api_key = st.secrets["GOOGLE_API_KEY"]

except Exception:

    st.error(
        "Gemini API key missing. Add GOOGLE_API_KEY "
        "in Streamlit Cloud → App settings → Secrets."
    )

    st.stop()


# =========================================================
# PREPARE KNOWLEDGE BASE
# =========================================================

file_signature = get_file_signature()

loading_placeholder = st.empty()

with loading_placeholder.container():

    st.markdown("""
    <div class="loading-card">
        <div style="font-size:40px;">📚</div>
        <h3>Preparing Your Study Assistant</h3>
        <p>
            Loading lecture materials and preparing
            your AI-powered knowledge database.
        </p>
    </div>
    """, unsafe_allow_html=True)

    progress = st.progress(10)

try:

    progress.progress(30)

    collection, chunk_count = build_knowledge_base(
        api_key,
        file_signature
    )

    progress.progress(100)

except Exception as error:

    loading_placeholder.empty()

    st.error(
        f"Could not prepare lecture database: {error}"
    )

    st.stop()

loading_placeholder.empty()

if collection is None:

    st.warning(
        "No lecture files found. Add PPTX or PDF files "
        "inside the knowledge_base folder."
    )

    st.stop()


# =========================================================
# COMMON DATA
# =========================================================

study_files = [
    path for path in sorted(KNOWLEDGE_DIR.iterdir())
    if path.is_file()
    and path.suffix.lower() in (".pptx", ".pdf")
]

ppt_count = sum(
    1 for path in study_files
    if path.suffix.lower() == ".pptx"
)

pdf_count = sum(
    1 for path in study_files
    if path.suffix.lower() == ".pdf"
)


# =========================================================
# DASHBOARD
# =========================================================

if st.session_state.navigation == "Dashboard":

    st.markdown("""
    <div class="hero-card">
        <div style="font-size:13px; font-weight:600;
                    letter-spacing:1px; color:#BCEBE6;">
            YOUR STUDY WORKSPACE
        </div>
        <h1>Welcome to PDC Study Assistant 👋</h1>
        <p>
            Learn Parallel and Distributed Computing with
            your AI-powered lecture assistant.
        </p>
    </div>
    """, unsafe_allow_html=True)

    st.markdown("### Your Learning Overview")

    col1, col2, col3 = st.columns(3)

    with col1:

        st.metric(
            "Study Materials",
            len(study_files),
            help="Total PPTX and PDF files"
        )

    with col2:

        st.metric(
            "Indexed Sections",
            chunk_count,
            help="Text sections stored in the RAG database"
        )

    with col3:

        st.metric(
            "PPT / PDF Files",
            f"{ppt_count} / {pdf_count}"
        )

    st.markdown("---")

    st.markdown("### Explore Your Workspace")

    col1, col2 = st.columns(2)

    with col1:

        st.markdown("""
        <div class="info-card">
            <div style="font-size:28px;">💬</div>
            <h3>AI Study Chat</h3>
            <p>
                Ask questions about your PDC lectures.
                Get clear explanations using Gemini AI
                and your uploaded study materials.
            </p>
        </div>
        """, unsafe_allow_html=True)

        if st.button(
            "Open AI Chat →",
            key="dashboard_chat",
            use_container_width=True
        ):

            st.session_state.navigation = "Ask AI"
            st.rerun()

    with col2:

        st.markdown("""
        <div class="info-card">
            <div style="font-size:28px;">📚</div>
            <h3>Study Library</h3>
            <p>
                Browse your uploaded PowerPoint and PDF
                lecture files in one organized place.
            </p>
        </div>
        """, unsafe_allow_html=True)

        if st.button(
            "View Study Materials →",
            key="dashboard_materials",
            use_container_width=True
        ):

            st.session_state.navigation = "Study Materials"
            st.rerun()

    st.markdown("---")

    st.markdown("### Recently Available Study Materials")

    if study_files:

        for path in study_files[:4]:

            file_icon = (
                "📊" if path.suffix.lower() == ".pptx"
                else "📄"
            )

            st.markdown(
                f"""
                <div class="file-card">
                    {file_icon} &nbsp; <b>{path.name}</b>
                    <span style="float:right; color:#159A91;
                    font-size:12px;">
                        {path.suffix.upper()[1:]}
                    </span>
                </div>
                """,
                unsafe_allow_html=True
            )

    else:

        st.info("No study materials available yet.")


# =========================================================
# ASK AI — CHAT INTERFACE
# =========================================================

elif st.session_state.navigation == "Ask AI":

    st.markdown(
        '<div class="small-label">AI LEARNING SPACE</div>',
        unsafe_allow_html=True
    )

    st.title("💬 Ask Your PDC Assistant")

    st.write(
        "Ask anything about your uploaded PDC lectures. "
        "Your answers are generated using lecture-based information."
    )

    st.markdown("---")

    if not st.session_state.chat_history:

        st.markdown("""
        <div style="
            background:white;
            border:1px solid #E2EBF0;
            border-radius:16px;
            padding:25px;
            text-align:center;
            margin-bottom:20px;
        ">
            <div style="font-size:42px;">🤖</div>
            <h3 style="margin-top:10px;">
                How can I help you study today?
            </h3>
            <p style="color:#668092;">
                Start a conversation by asking a question
                about Parallel and Distributed Computing.
            </p>
        </div>
        """, unsafe_allow_html=True)

        st.markdown("**Try asking:**")

        suggestions = [
            "What is parallel computing?",
            "Explain distributed systems.",
            "What are threads?",
            "Explain hardware architectures."
        ]

        suggestion_cols = st.columns(2)

        for i, suggestion in enumerate(suggestions):

            with suggestion_cols[i % 2]:

                if st.button(
                    suggestion,
                    key=f"suggestion_{i}",
                    use_container_width=True
                ):

                    st.session_state.pending_question = suggestion
                    st.rerun()

    # Display previous chat

    for message in st.session_state.chat_history:

        with st.chat_message(message["role"]):

            st.markdown(message["content"])

            if message["role"] == "assistant":

                if message.get("model"):

                    st.caption(
                        f"Gemini Model: {message['model']}"
                    )

                if message.get("sources"):

                    with st.expander("📌 Sources Used"):

                        for source in message["sources"]:
                            st.write(f"• {source}")

    # Question input

    pending_question = st.session_state.pop(
        "pending_question", None
    )

    question = st.chat_input(
        "Ask a question about your PDC lectures..."
    )

    if pending_question:
        question = pending_question

    if question and question.strip():

        question = question.strip()

        st.session_state.chat_history.append({
            "role": "user",
            "content": question
        })

        with st.chat_message("user"):
            st.markdown(question)

        with st.chat_message("assistant"):

            with st.spinner(
                "Searching your lectures and generating an answer..."
            ):

                try:

                    answer, sources, used_model = process_question(
                        question,
                        api_key,
                        collection,
                        chunk_count
                    )

                    st.markdown(answer)

                    if used_model:

                        st.caption(
                            f"Gemini Model: {used_model}"
                        )

                    if sources:

                        with st.expander("📌 Sources Used"):

                            for source in sources:
                                st.write(f"• {source}")

                    st.session_state.chat_history.append({
                        "role": "assistant",
                        "content": answer,
                        "sources": sources,
                        "model": used_model
                    })

                except Exception as error:

                    error_message = (
                        f"Something went wrong: {error}"
                    )

                    st.error(error_message)

                    st.session_state.chat_history.append({
                        "role": "assistant",
                        "content": error_message,
                        "sources": [],
                        "model": None
                    })

    if st.session_state.chat_history:

        st.markdown("---")

        if st.button(
            "🗑️ Clear Chat History",
            key="clear_chat"
        ):

            st.session_state.chat_history = []
            st.rerun()


# =========================================================
# STUDY MATERIALS
# =========================================================

elif st.session_state.navigation == "Study Materials":

    st.markdown(
        '<div class="small-label">YOUR RESOURCE LIBRARY</div>',
        unsafe_allow_html=True
    )

    st.title("📚 Study Materials")

    st.write(
        "All your uploaded PDC lecture files are listed here."
    )

    st.markdown("---")

    col1, col2, col3 = st.columns(3)

    col1.metric("Total Files", len(study_files))
    col2.metric("PowerPoint Files", ppt_count)
    col3.metric("PDF Files", pdf_count)

    st.markdown("### Available Lectures")

    if study_files:

        for index, path in enumerate(study_files, start=1):

            file_icon = (
                "📊" if path.suffix.lower() == ".pptx"
                else "📄"
            )

            with st.container(border=True):

                file_col, type_col = st.columns([4, 1])

                with file_col:

                    st.markdown(
                        f"**{file_icon} {path.name}**"
                    )

                    st.caption(
                        "Available in your knowledge base"
                    )

                with type_col:

                    st.markdown(
                        f"**{path.suffix.upper()[1:]}**"
                    )

    else:

        st.info(
            "No files found. Upload PPTX or PDF files "
            "to the knowledge_base folder in GitHub."
        )

    st.markdown("---")

    st.info(
        "To add more lectures, upload PPTX or PDF files "
        "directly inside the knowledge_base folder in your GitHub repository."
    )


# =========================================================
# ABOUT
# =========================================================

elif st.session_state.navigation == "About":

    st.markdown(
        '<div class="small-label">ABOUT THE PROJECT</div>',
        unsafe_allow_html=True
    )

    st.title("📘 About PDC Study Assistant")

    st.write(
        "PDC Study Assistant is an AI-powered learning "
        "application designed to help students understand "
        "Parallel and Distributed Computing."
    )

    st.markdown("---")

    st.markdown("### How It Works")

    st.markdown("""
    **1. Upload Study Materials**

    PowerPoint and PDF lecture files are stored in the knowledge base.

    **2. Text Extraction**

    The application extracts lecture text and divides it into smaller chunks.

    **3. Embedding Generation**

    Gemini Embeddings convert lecture chunks into numerical vectors.

    **4. Vector Database**

    ChromaDB stores the lecture vectors for semantic search.

    **5. AI Question Answering**

    When a student asks a question, relevant lecture sections are retrieved
    and Gemini generates an answer using that context.
    """)

    st.markdown("---")

    st.markdown("### Technologies Used")

    tech_col1, tech_col2 = st.columns(2)

    with tech_col1:

        st.markdown("""
        - **Python** — Programming language
        - **Streamlit** — User interface
        - **Google Gemini API** — AI responses
        """)

    with tech_col2:

        st.markdown("""
        - **ChromaDB** — Vector database
        - **Gemini Embeddings** — Text embeddings
        - **RAG** — Retrieval Augmented Generation
        """)


# =========================================================
# FOOTER
# =========================================================

st.markdown("---")

st.markdown("""
<div class="footer-text">
    PDC Study Assistant · Powered by Google Gemini AI + RAG
    <br>
    Designed for smarter learning 📘
</div>
""", unsafe_allow_html=True)
