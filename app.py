from __future__ import annotations

import base64
import hashlib
import io
import ipaddress
import json
import os
import re
import socket
import uuid
from collections import Counter
from typing import Any
from urllib.parse import urljoin, urlparse

import pandas as pd
import plotly.graph_objects as go
import requests
import streamlit as st
from bs4 import BeautifulSoup
from docx import Document
from google import genai
from pptx import Presentation
import fitz  # PyMuPDF


APP_NAME = "StudySpace AI"
DEFAULT_MODEL = "gemini-3.8-flash"
MAX_CONTEXT_CHARS = 105_000
MAX_MEDIA_BYTES = 12 * 1024 * 1024
SUPPORTED_EXTENSIONS = [
    "pdf", "docx", "pptx", "txt", "md", "csv", "xlsx",
    "png", "jpg", "jpeg", "webp", "mp3", "wav", "m4a", "mp4",
]
MEDIA_MIME_TYPES = {
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".webp": "image/webp",
    ".mp3": "audio/mpeg",
    ".wav": "audio/wav",
    ".m4a": "audio/mp4",
    ".mp4": "video/mp4",
}


# -----------------------------------------------------------------------------
# Source extraction helpers
# -----------------------------------------------------------------------------
def _clean_text(value: Any) -> str:
    text = str(value or "")
    text = text.replace("\x00", " ")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def extract_pdf(file_bytes: bytes, filename: str) -> tuple[str, list[dict[str, str]]]:
    pages: list[dict[str, str]] = []
    with fitz.open(stream=file_bytes, filetype="pdf") as pdf:
        for page_number, page in enumerate(pdf, start=1):
            page_text = _clean_text(page.get_text("text"))
            if page_text:
                pages.append({"label": f"Page {page_number}", "text": page_text})
    if not pages:
        message = (
            "This PDF did not contain selectable text. It may be a scanned document. "
            "For this first version, upload page screenshots as images so Gemini can read them."
        )
        return message, [{"label": "Document note", "text": message}]
    full_text = "\n\n".join(f"[{p['label']}]\n{p['text']}" for p in pages)
    return full_text, pages


def extract_docx(file_bytes: bytes) -> tuple[str, list[dict[str, str]]]:
    document = Document(io.BytesIO(file_bytes))
    sections: list[str] = []
    for paragraph in document.paragraphs:
        text = _clean_text(paragraph.text)
        if text:
            sections.append(text)
    for table_index, table in enumerate(document.tables, start=1):
        rows = []
        for row in table.rows:
            rows.append(" | ".join(_clean_text(cell.text) for cell in row.cells))
        if rows:
            sections.append(f"Table {table_index}:\n" + "\n".join(rows))
    content = "\n\n".join(sections) or "No readable text found in this Word document."
    return content, [{"label": "Document", "text": content}]


def extract_pptx(file_bytes: bytes) -> tuple[str, list[dict[str, str]]]:
    presentation = Presentation(io.BytesIO(file_bytes))
    slides: list[dict[str, str]] = []
    for slide_number, slide in enumerate(presentation.slides, start=1):
        items: list[str] = []
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False) and shape.text.strip():
                items.append(_clean_text(shape.text))
            if getattr(shape, "has_table", False):
                for row in shape.table.rows:
                    items.append(" | ".join(_clean_text(cell.text) for cell in row.cells))
        slide_text = "\n".join(items)
        if slide_text:
            slides.append({"label": f"Slide {slide_number}", "text": slide_text})
    if not slides:
        slides = [{"label": "Presentation", "text": "No readable text found in this presentation."}]
    full_text = "\n\n".join(f"[{s['label']}]\n{s['text']}" for s in slides)
    return full_text, slides


def extract_spreadsheet(file_bytes: bytes, filename: str) -> tuple[str, list[dict[str, str]], pd.DataFrame | None]:
    suffix = os.path.splitext(filename)[1].lower()
    frames: dict[str, pd.DataFrame]
    if suffix == ".csv":
        frame = pd.read_csv(io.BytesIO(file_bytes)).fillna("")
        frames = {"CSV data": frame}
    else:
        workbook = pd.read_excel(io.BytesIO(file_bytes), sheet_name=None).copy()
        frames = {str(name): df.fillna("") for name, df in workbook.items()}
    sections: list[dict[str, str]] = []
    display_frame: pd.DataFrame | None = None
    for sheet_name, frame in frames.items():
        if display_frame is None:
            display_frame = frame.head(100).copy()
        sample = frame.head(250).to_csv(index=False)
        stats = frame.describe(include="all").fillna("").to_string() if not frame.empty else "Empty sheet"
        section_text = (
            f"Sheet: {sheet_name}\nRows: {len(frame)}\nColumns: {', '.join(map(str, frame.columns))}\n\n"
            f"Sample rows (up to 250):\n{sample}\n\nSummary statistics:\n{stats}"
        )
        sections.append({"label": f"Sheet: {sheet_name}", "text": section_text})
    content = "\n\n".join(f"[{s['label']}]\n{s['text']}" for s in sections)
    return content, sections, display_frame


def extract_plain_text(file_bytes: bytes) -> tuple[str, list[dict[str, str]]]:
    text = _clean_text(file_bytes.decode("utf-8", errors="replace"))
    return text, [{"label": "Text", "text": text}]


def build_source_from_upload(uploaded_file) -> dict[str, Any]:
    filename = uploaded_file.name
    suffix = os.path.splitext(filename)[1].lower()
    file_bytes = uploaded_file.getvalue()
    file_hash = hashlib.sha256(file_bytes).hexdigest()
    source: dict[str, Any] = {
        "id": str(uuid.uuid4()),
        "name": filename,
        "kind": suffix.lstrip("."),
        "hash": file_hash,
        "content": "",
        "sections": [],
        "media": None,
        "dataframe": None,
        "bytes_size": len(file_bytes),
    }

    if suffix == ".pdf":
        content, sections = extract_pdf(file_bytes, filename)
    elif suffix == ".docx":
        content, sections = extract_docx(file_bytes)
    elif suffix == ".pptx":
        content, sections = extract_pptx(file_bytes)
    elif suffix in {".txt", ".md"}:
        content, sections = extract_plain_text(file_bytes)
    elif suffix in {".csv", ".xlsx"}:
        content, sections, frame = extract_spreadsheet(file_bytes, filename)
        source["dataframe"] = frame
    elif suffix in MEDIA_MIME_TYPES:
        if len(file_bytes) > MAX_MEDIA_BYTES:
            raise ValueError(f"{filename} is larger than the {MAX_MEDIA_BYTES // (1024 * 1024)} MB media limit.")
        content = (
            f"A {suffix.lstrip('.').upper()} media source is attached. Ask Gemini to inspect or summarize it. "
            "The model may extract text, speech, objects, or visual details depending on the media type."
        )
        sections = [{"label": "Media", "text": content}]
        source["media"] = {
            "type": "image" if suffix in {".png", ".jpg", ".jpeg", ".webp"} else "audio" if suffix in {".mp3", ".wav", ".m4a"} else "video",
            "mime_type": MEDIA_MIME_TYPES[suffix],
            "data": file_bytes,
        }
    else:
        raise ValueError(f"Unsupported file type: {suffix}")

    source["content"] = content
    source["sections"] = sections
    if not content.strip():
        raise ValueError(f"No readable content was found in {filename}.")
    return source


def _validate_public_url(url: str) -> None:
    parsed = urlparse(url)
    if parsed.scheme not in {"http", "https"} or not parsed.hostname or parsed.username or parsed.password:
        raise ValueError("Enter a complete public URL beginning with https://")
    hostname = parsed.hostname.lower().rstrip(".")
    if hostname in {"localhost", "localhost.localdomain"} or hostname.endswith(".local"):
        raise ValueError("Local or private network URLs are not allowed.")
    try:
        addresses = [ipaddress.ip_address(hostname)]
    except ValueError:
        try:
            addresses = [ipaddress.ip_address(item[4][0]) for item in socket.getaddrinfo(hostname, None)]
        except OSError as exc:
            raise ValueError("Could not resolve that public webpage host.") from exc
    if not addresses or any(not address.is_global for address in addresses):
        raise ValueError("Only publicly reachable webpage URLs are allowed.")


def extract_webpage(url: str) -> dict[str, Any]:
    url = url.strip()
    _validate_public_url(url)
    parsed = urlparse(url)
    if "youtube.com" in parsed.netloc.lower() or "youtu.be" in parsed.netloc.lower():
        raise ValueError("Automatic YouTube transcript import is not included yet. Paste the transcript into a .txt file and upload it as a source.")
    current_url = url
    response = None
    for _ in range(4):
        _validate_public_url(current_url)
        response = requests.get(
            current_url,
            timeout=15,
            allow_redirects=False,
            headers={"User-Agent": "Mozilla/5.0 (compatible; StudySpaceAI/1.0)"},
        )
        if response.is_redirect or response.is_permanent_redirect:
            location = response.headers.get("Location")
            if not location:
                raise ValueError("The webpage returned an invalid redirect.")
            current_url = urljoin(current_url, location)
            continue
        break
    else:
        raise ValueError("Too many webpage redirects.")
    response.raise_for_status()
    soup = BeautifulSoup(response.text, "html.parser")
    for element in soup(["script", "style", "nav", "footer", "header", "noscript"]):
        element.decompose()
    title = _clean_text(soup.title.get_text(" ", strip=True)) if soup.title else parsed.netloc
    main = soup.find("main") or soup.find("article") or soup.body or soup
    paragraphs = [_clean_text(p.get_text(" ", strip=True)) for p in main.find_all(["p", "h1", "h2", "h3", "li"])]
    text = "\n\n".join(p for p in paragraphs if p)
    if len(text) < 80:
        raise ValueError("I could not extract enough readable text from that page. Try another public article URL or upload its text.")
    return {
        "id": str(uuid.uuid4()),
        "name": title[:100],
        "kind": "webpage",
        "hash": hashlib.sha256((url + text[:200]).encode()).hexdigest(),
        "content": f"URL: {url}\n\n{text[:40_000]}",
        "sections": [{"label": "Webpage", "text": text[:40_000]}],
        "media": None,
        "dataframe": None,
        "bytes_size": len(text),
        "url": url,
    }


def build_context(sources: list[dict[str, Any]], max_chars: int = MAX_CONTEXT_CHARS) -> str:
    blocks: list[str] = []
    used = 0
    for source in sources:
        header = f"\n\n===== SOURCE: {source['name']} =====\n"
        if used + len(header) >= max_chars:
            break
        blocks.append(header)
        used += len(header)
        for section in source.get("sections", []):
            chunk = f"[{section['label']}]\n{section['text']}\n"
            remaining = max_chars - used
            if remaining <= 0:
                break
            if len(chunk) > remaining:
                chunk = chunk[:remaining] + "\n[Context truncated]"
            blocks.append(chunk)
            used += len(chunk)
        if used >= max_chars:
            break
    return "".join(blocks).strip()


def collect_media_parts(sources: list[dict[str, Any]]) -> tuple[list[dict[str, str]], list[str]]:
    parts: list[dict[str, str]] = []
    omitted: list[str] = []
    total_bytes = 0
    # Keep the total inline media payload modest; base64 expands the request size.
    media_budget = 12 * 1024 * 1024
    for source in sources:
        media = source.get("media")
        if not media:
            continue
        raw_data = media["data"]
        if total_bytes + len(raw_data) > media_budget:
            omitted.append(source["name"])
            continue
        parts.append({
            "type": media["type"],
            "mime_type": media["mime_type"],
            "data": base64.b64encode(raw_data).decode("ascii"),
        })
        total_bytes += len(raw_data)
    return parts, omitted


# -----------------------------------------------------------------------------
# Gemini helpers
# -----------------------------------------------------------------------------
def get_secret_api_key() -> str:
    env_key = os.getenv("GEMINI_API_KEY", "").strip()
    if env_key:
        return env_key
    try:
        return str(st.secrets.get("GEMINI_API_KEY", "")).strip()
    except Exception:
        return ""


def make_gemini_client(api_key: str):
    if not api_key:
        raise ValueError("Add your Gemini API key in the left sidebar first.")
    return genai.Client(api_key=api_key)


def run_gemini(
    client,
    model: str,
    prompt: str,
    sources: list[dict[str, Any]] | None = None,
    use_web_search: bool = False,
) -> tuple[str, list[dict[str, str]]]:
    sources = sources or []
    context = build_context(sources)
    system_prompt = (
        "You are StudySpace AI, a careful learning and research assistant. "
        "Use the supplied sources as the primary evidence. Never invent a quote, page, slide, or source. "
        "When the answer relies on a source, cite it exactly as [Source: filename, Page N], "
        "[Source: filename, Slide N], or [Source: filename, Document]. "
        "For website sources, cite [Source: title, Webpage]. If a source does not support a claim, say so. "
        "Explain concepts clearly, define unfamiliar terms, and distinguish source facts from your own general explanation."
    )
    full_prompt = f"{system_prompt}\n\nSOURCE MATERIAL:\n{context or '[No text sources selected.]'}\n\nUSER TASK:\n{prompt}"
    payload: list[dict[str, str]] = [{"type": "text", "text": full_prompt}]
    media_parts, omitted_media = collect_media_parts(sources)
    payload.extend(media_parts)
    if omitted_media:
        payload[0]["text"] += (
            "\n\nNOTE: These media sources were not attached because the request reached its 12 MB media budget: "
            + ", ".join(omitted_media)
            + ". Ask the user to remove some media or upload fewer/smaller media files if they need these analysed."
        )
    tools = [{"type": "google_search"}] if use_web_search else None
    response = client.interactions.create(
        model=model,
        input=payload,
        **({"tools": tools} if tools else {}),
    )
    answer = getattr(response, "output_text", None) or "The model returned no text. Please try again."
    citations: list[dict[str, str]] = []
    for step in getattr(response, "steps", []) or []:
        if getattr(step, "type", "") != "model_output":
            continue
        for block in getattr(step, "content", []) or []:
            for annotation in getattr(block, "annotations", []) or []:
                if getattr(annotation, "type", "") == "url_citation":
                    item = {
                        "title": str(getattr(annotation, "title", "Web source")),
                        "url": str(getattr(annotation, "url", "")),
                    }
                    if item["url"] and item not in citations:
                        citations.append(item)
    return answer, citations


def parse_json_response(text: str) -> Any:
    cleaned = text.strip()
    cleaned = re.sub(r"^```(?:json)?\s*", "", cleaned, flags=re.IGNORECASE)
    cleaned = re.sub(r"\s*```$", "", cleaned)
    try:
        return json.loads(cleaned)
    except json.JSONDecodeError:
        match = re.search(r"(\{.*\}|\[.*\])", cleaned, flags=re.DOTALL)
        if not match:
            raise ValueError("The AI response was not valid JSON. Generate it again.")
        return json.loads(match.group(1))


def make_presentation(slides: list[dict[str, Any]]) -> bytes:
    presentation = Presentation()
    title_layout = presentation.slide_layouts[0]
    first_slide = presentation.slides.add_slide(title_layout)
    first_slide.shapes.title.text = "StudySpace AI — Learning Deck"
    first_slide.placeholders[1].text = "Created from your selected study sources"

    for item in slides[:12]:
        slide = presentation.slides.add_slide(presentation.slide_layouts[1])
        slide.shapes.title.text = str(item.get("title", "Key idea"))[:120]
        body = slide.placeholders[1].text_frame
        body.clear()
        bullets = item.get("bullets", [])
        if isinstance(bullets, str):
            bullets = [bullets]
        for index, bullet in enumerate(bullets[:6]):
            paragraph = body.paragraphs[0] if index == 0 else body.add_paragraph()
            paragraph.text = str(bullet)[:350]
            paragraph.level = 0
    stream = io.BytesIO()
    presentation.save(stream)
    return stream.getvalue()


def make_mindmap_figure(data: dict[str, Any]) -> go.Figure | None:
    nodes = data.get("nodes", [])
    edges = data.get("edges", [])
    if not nodes:
        return None
    labels = {str(node.get("id", i)): str(node.get("label", node.get("id", i))) for i, node in enumerate(nodes)}
    ids = list(labels)
    if not ids:
        return None
    # A simple deterministic circular layout works without an external graph renderer.
    coords: dict[str, tuple[float, float]] = {}
    center_id = ids[0]
    coords[center_id] = (0.0, 0.0)
    remaining = ids[1:]
    for index, node_id in enumerate(remaining):
        angle = (2 * 3.141592653589793 * index / max(len(remaining), 1)) - 1.5707963267948966
        coords[node_id] = (2.1 * __import__("math").cos(angle), 1.5 * __import__("math").sin(angle))
    edge_x, edge_y = [], []
    for edge in edges:
        source = str(edge.get("source", ""))
        target = str(edge.get("target", ""))
        if source in coords and target in coords:
            edge_x += [coords[source][0], coords[target][0], None]
            edge_y += [coords[source][1], coords[target][1], None]
    fig = go.Figure()
    fig.add_trace(go.Scatter(x=edge_x, y=edge_y, mode="lines", hoverinfo="none", line={"width": 1.5}))
    fig.add_trace(go.Scatter(
        x=[coords[node][0] for node in ids],
        y=[coords[node][1] for node in ids],
        text=[labels[node] for node in ids],
        mode="markers+text",
        textposition="bottom center",
        hovertext=[labels[node] for node in ids],
        hoverinfo="text",
        marker={"size": [34 if node == center_id else 26 for node in ids]},
    ))
    fig.update_layout(
        height=520,
        showlegend=False,
        margin={"l": 20, "r": 20, "t": 25, "b": 30},
        xaxis={"visible": False},
        yaxis={"visible": False},
        plot_bgcolor="rgba(0,0,0,0)",
    )
    return fig


# -----------------------------------------------------------------------------
# Streamlit UI
# -----------------------------------------------------------------------------
st.set_page_config(page_title=APP_NAME, page_icon="📚", layout="wide")
st.markdown(
    """
    <style>
      .block-container {padding-top: 1.7rem; padding-bottom: 3rem; max-width: 1450px;}
      .hero {padding: 1.25rem 1.4rem; border-radius: 18px; background: linear-gradient(120deg, #172554, #334155); color: white; margin-bottom: 1.1rem;}
      .hero h1 {margin: 0; font-size: 2rem;}
      .hero p {margin: .35rem 0 0 0; opacity: .88;}
      .small-note {font-size: .85rem; color: #64748b;}
      div[data-testid="stMetric"] {background: rgba(148,163,184,.10); border: 1px solid rgba(148,163,184,.2); padding: 12px; border-radius: 12px;}
    </style>
    """,
    unsafe_allow_html=True,
)

if "sources" not in st.session_state:
    st.session_state.sources = []
if "messages" not in st.session_state:
    st.session_state.messages = []
if "quiz_data" not in st.session_state:
    st.session_state.quiz_data = None
if "flashcards" not in st.session_state:
    st.session_state.flashcards = []
if "flashcard_index" not in st.session_state:
    st.session_state.flashcard_index = 0
if "flashcard_revealed" not in st.session_state:
    st.session_state.flashcard_revealed = False
if "generated_outputs" not in st.session_state:
    st.session_state.generated_outputs = {}


with st.sidebar:
    st.title("📚 StudySpace AI")
    st.caption("A source-grounded learning workspace powered by Gemini")
    api_key = st.text_input(
        "Gemini API key",
        value=get_secret_api_key(),
        type="password",
        help="Or set GEMINI_API_KEY in Streamlit secrets/environment variables.",
    )
    model_name = st.text_input("Gemini Flash model", value=DEFAULT_MODEL)
    st.markdown("---")
    st.subheader("Your notebook")
    st.metric("Sources added", len(st.session_state.sources))
    st.metric("Text available", f"{sum(len(s.get('content', '')) for s in st.session_state.sources):,} chars")
    if st.session_state.sources:
        for source in st.session_state.sources:
            col_a, col_b = st.columns([5, 1])
            with col_a:
                st.caption(f"📄 {source['name'][:28]}")
            with col_b:
                if st.button("✕", key=f"remove_{source['id']}", help=f"Remove {source['name']}"):
                    st.session_state.sources = [s for s in st.session_state.sources if s["id"] != source["id"]]
                    st.rerun()
        if st.button("Clear all sources", use_container_width=True):
            st.session_state.sources = []
            st.session_state.messages = []
            st.rerun()
    st.markdown("---")
    st.caption("Privacy note: uploaded content is held in this browser session and sent to Google Gemini when you ask it to analyse your sources. Do not upload confidential information.")


st.markdown(
    f"""
    <div class="hero">
      <h1>✨ {APP_NAME}</h1>
      <p>Turn your PDFs, notes, slides, spreadsheets, images, audio and web pages into an interactive learning notebook.</p>
    </div>
    """,
    unsafe_allow_html=True,
)

# Source import area
with st.expander("➕ Add study sources", expanded=not bool(st.session_state.sources)):
    uploaded_files = st.file_uploader(
        "Upload documents and media",
        type=SUPPORTED_EXTENSIONS,
        accept_multiple_files=True,
        help="Supported: PDF, DOCX, PPTX, TXT, MD, CSV, XLSX, images, MP3, WAV, M4A and MP4. Media files are limited to 12 MB each.",
    )
    if st.button("Add uploaded files", type="primary", disabled=not uploaded_files):
        added, skipped, errors = 0, 0, []
        existing_hashes = {s["hash"] for s in st.session_state.sources}
        for uploaded in uploaded_files:
            try:
                source = build_source_from_upload(uploaded)
                if source["hash"] in existing_hashes:
                    skipped += 1
                    continue
                st.session_state.sources.append(source)
                existing_hashes.add(source["hash"])
                added += 1
            except Exception as exc:
                errors.append(f"{uploaded.name}: {exc}")
        if added:
            st.success(f"Added {added} source(s).")
        if skipped:
            st.info(f"Skipped {skipped} duplicate file(s).")
        for error in errors:
            st.error(error)
    st.markdown("**Or import a public webpage**")
    with st.form("url_form", clear_on_submit=True):
        url_value = st.text_input("Webpage URL", placeholder="https://example.com/article")
        add_url = st.form_submit_button("Import webpage")
    if add_url:
        try:
            new_source = extract_webpage(url_value)
            if new_source["hash"] not in {s["hash"] for s in st.session_state.sources}:
                st.session_state.sources.append(new_source)
                st.success(f"Added webpage: {new_source['name']}")
            else:
                st.info("That webpage is already in your notebook.")
        except Exception as exc:
            st.error(str(exc))

sources = st.session_state.sources
if not sources:
    st.info("Start by adding a PDF, lecture slides, notes, spreadsheet, image, audio clip, or webpage. Then explore the tabs below.")

# Quick stats and previews
if sources:
    metric_cols = st.columns(4)
    metric_cols[0].metric("Sources", len(sources))
    metric_cols[1].metric("Text characters", f"{sum(len(s.get('content', '')) for s in sources):,}")
    metric_cols[2].metric("Media files", sum(bool(s.get("media")) for s in sources))
    metric_cols[3].metric("Data tables", sum(s.get("dataframe") is not None for s in sources))

    data_sources = [s for s in sources if s.get("dataframe") is not None]
    if data_sources:
        with st.expander("Preview spreadsheet data"):
            chosen_data_source = st.selectbox("Choose a data source", data_sources, format_func=lambda s: s["name"])
            st.dataframe(chosen_data_source["dataframe"], use_container_width=True)


chat_tab, studio_tab, visual_tab, research_tab = st.tabs([
    "💬 Chat with sources",
    "🧠 Study studio",
    "🗺️ Visuals & exports",
    "🌐 Research mode",
])


def require_ready() -> tuple[Any, str] | None:
    if not sources:
        st.warning("Add at least one source first.")
        return None
    if not api_key:
        st.warning("Enter your Gemini API key in the left sidebar.")
        return None
    try:
        return make_gemini_client(api_key), model_name.strip() or DEFAULT_MODEL
    except Exception as exc:
        st.error(f"Could not initialize Gemini: {exc}")
        return None


def show_answer(answer: str, citations: list[dict[str, str]] | None = None):
    st.markdown(answer)
    if citations:
        st.markdown("**Web sources**")
        for item in citations:
            st.markdown(f"- [{item['title']}]({item['url']})")


with chat_tab:
    st.subheader("Ask questions across your notebook")
    st.caption("Answers are guided by your selected source material. Ask for explanations, comparisons, summaries, or examples.")
    if not sources:
        st.info("Add sources to start a conversation.")
    else:
        for message in st.session_state.messages:
            with st.chat_message(message["role"]):
                st.markdown(message["content"])
                for citation in message.get("citations", []):
                    st.markdown(f"[{citation['title']}]({citation['url']})")
        user_question = st.chat_input("Ask something about your uploaded sources…")
        if user_question:
            st.session_state.messages.append({"role": "user", "content": user_question})
            with st.chat_message("user"):
                st.markdown(user_question)
            with st.chat_message("assistant"):
                ready = require_ready()
                if ready:
                    client, model = ready
                    history = st.session_state.messages[-9:-1]
                    history_text = "\n".join(f"{m['role'].upper()}: {m['content']}" for m in history)
                    prompt = (
                        f"Recent conversation:\n{history_text or '[No earlier messages]'}\n\n"
                        f"Current question: {user_question}\n\n"
                        "Answer clearly and helpfully. Use citations to the uploaded sources in the requested format. "
                        "When teaching, use a simple definition, a step-by-step explanation, and one practical example when useful."
                    )
                    try:
                        with st.spinner("Reading your sources…"):
                            answer, citations = run_gemini(client, model, prompt, sources)
                        st.markdown(answer)
                        st.session_state.messages.append({"role": "assistant", "content": answer, "citations": citations})
                    except Exception as exc:
                        error_text = f"Gemini request failed: {exc}"
                        st.error(error_text)
                        st.session_state.messages.append({"role": "assistant", "content": error_text})
        if st.button("Clear chat history"):
            st.session_state.messages = []
            st.rerun()


with studio_tab:
    st.subheader("Turn your sources into study material")
    st.caption("Generate structured learning resources from the material in your notebook.")
    if not sources:
        st.info("Add sources to unlock the study tools.")
    else:
        col1, col2 = st.columns(2)
        with col1:
            if st.button("📝 Create study guide", use_container_width=True):
                ready = require_ready()
                if ready:
                    try:
                        with st.spinner("Creating your study guide…"):
                            answer, _ = run_gemini(ready[0], ready[1], "Create a detailed but beginner-friendly study guide. Include a short overview, key terms, explanations, examples, common misconceptions, and an exam-revision checklist. Cite sources.", sources)
                        st.session_state.generated_outputs["Study guide"] = answer
                    except Exception as exc:
                        st.error(f"Could not create study guide: {exc}")
            if st.button("🧾 Create concise summary", use_container_width=True):
                ready = require_ready()
                if ready:
                    try:
                        with st.spinner("Summarizing your sources…"):
                            answer, _ = run_gemini(ready[0], ready[1], "Summarize the selected sources. Organize the response by topic, identify the five most important ideas, and finish with a quick revision summary. Cite sources.", sources)
                        st.session_state.generated_outputs["Summary"] = answer
                    except Exception as exc:
                        st.error(f"Could not create summary: {exc}")
        with col2:
            quiz_count = st.slider("Quiz questions", 3, 15, 7, key="quiz_count")
            if st.button("✅ Generate interactive quiz", use_container_width=True):
                ready = require_ready()
                if ready:
                    prompt = (
                        f"Create exactly {quiz_count} multiple-choice questions based only on these sources. "
                        "Return valid JSON only in this schema: {\"questions\":[{\"question\":\"...\",\"options\":[\"A...\",\"B...\",\"C...\",\"D...\"],\"correct_index\":0,\"explanation\":\"...\"}]}. "
                        "correct_index must be 0, 1, 2, or 3. Avoid ambiguous questions."
                    )
                    try:
                        with st.spinner("Building your quiz…"):
                            answer, _ = run_gemini(ready[0], ready[1], prompt, sources)
                        parsed = parse_json_response(answer)
                        st.session_state.quiz_data = parsed.get("questions", []) if isinstance(parsed, dict) else parsed
                    except Exception as exc:
                        st.error(f"Could not generate quiz: {exc}")
            flashcard_count = st.slider("Flashcards", 5, 30, 10, key="flashcard_count")
            if st.button("🗂️ Generate flashcards", use_container_width=True):
                ready = require_ready()
                if ready:
                    prompt = (
                        f"Create {flashcard_count} useful study flashcards from the sources. Return valid JSON only: "
                        "{\"cards\":[{\"question\":\"...\",\"answer\":\"...\"}]}. "
                        "Keep each answer concise but informative. Cover a range of important concepts."
                    )
                    try:
                        with st.spinner("Making flashcards…"):
                            answer, _ = run_gemini(ready[0], ready[1], prompt, sources)
                        parsed = parse_json_response(answer)
                        st.session_state.flashcards = parsed.get("cards", []) if isinstance(parsed, dict) else parsed
                        st.session_state.flashcard_index = 0
                        st.session_state.flashcard_revealed = False
                    except Exception as exc:
                        st.error(f"Could not generate flashcards: {exc}")

        output_options = ["Audio overview script", "Video overview storyboard", "Debate / compare perspectives", "Critique my notes"]
        output_choice = st.selectbox("More learning formats", output_options)
        if st.button("Generate selected format"):
            ready = require_ready()
            if ready:
                prompts = {
                    "Audio overview script": "Write a lively two-host podcast script that explains the sources naturally. Include an opening, connected discussion, examples, and a concise recap. This is a text script, not an audio recording.",
                    "Video overview storyboard": "Create a narrated educational video storyboard from the sources. Include 6-8 scenes with scene title, visuals to show, narration, and on-screen keywords. This is a storyboard, not a rendered video.",
                    "Debate / compare perspectives": "Identify a meaningful question or disagreement in the sources. Write a balanced two-speaker debate, then summarize the strongest points from each side. Cite the sources.",
                    "Critique my notes": "Review the selected material as a study editor. Identify unclear explanations, missing definitions, possible contradictions, and topics that need further study. Do not invent missing facts.",
                }
                try:
                    with st.spinner("Generating learning content…"):
                        answer, _ = run_gemini(ready[0], ready[1], prompts[output_choice], sources)
                    st.session_state.generated_outputs[output_choice] = answer
                except Exception as exc:
                    st.error(f"Could not generate content: {exc}")

        if st.session_state.quiz_data:
            st.markdown("---")
            st.markdown("### 🧪 Test your understanding")
            with st.form("quiz_form"):
                quiz_answers = []
                for index, question in enumerate(st.session_state.quiz_data):
                    st.markdown(f"**{index + 1}. {question.get('question', 'Question')}**")
                    options = question.get("options", [])
                    selected = st.radio("Choose an answer", options, key=f"quiz_answer_{index}", label_visibility="collapsed") if options else None
                    quiz_answers.append(selected)
                submit_quiz = st.form_submit_button("Check my answers")
            if submit_quiz:
                score = 0
                for index, question in enumerate(st.session_state.quiz_data):
                    options = question.get("options", [])
                    correct_index = int(question.get("correct_index", -1))
                    correct_answer = options[correct_index] if 0 <= correct_index < len(options) else ""
                    if quiz_answers[index] == correct_answer:
                        score += 1
                st.success(f"You scored {score} out of {len(st.session_state.quiz_data)}.")
                for index, question in enumerate(st.session_state.quiz_data):
                    options = question.get("options", [])
                    correct_index = int(question.get("correct_index", -1))
                    correct_answer = options[correct_index] if 0 <= correct_index < len(options) else "Not available"
                    with st.expander(f"Question {index + 1}: explanation"):
                        st.write(f"Correct answer: **{correct_answer}**")
                        st.write(question.get("explanation", ""))

        if st.session_state.flashcards:
            st.markdown("---")
            st.markdown("### 🃏 Flashcard practice")
            index = st.session_state.flashcard_index % len(st.session_state.flashcards)
            card = st.session_state.flashcards[index]
            st.caption(f"Card {index + 1} of {len(st.session_state.flashcards)}")
            with st.container(border=True):
                st.markdown(f"#### {card.get('question', 'Question')}")
                if st.session_state.flashcard_revealed:
                    st.markdown(card.get("answer", "Answer unavailable"))
                else:
                    st.caption("Think of your answer, then reveal it.")
            nav1, nav2, nav3 = st.columns(3)
            with nav1:
                if st.button("Previous", key="flash_prev"):
                    st.session_state.flashcard_index = (index - 1) % len(st.session_state.flashcards)
                    st.session_state.flashcard_revealed = False
                    st.rerun()
            with nav2:
                if st.button("Reveal / hide answer", key="flash_reveal"):
                    st.session_state.flashcard_revealed = not st.session_state.flashcard_revealed
                    st.rerun()
            with nav3:
                if st.button("Next", key="flash_next"):
                    st.session_state.flashcard_index = (index + 1) % len(st.session_state.flashcards)
                    st.session_state.flashcard_revealed = False
                    st.rerun()

        for title, content in reversed(list(st.session_state.generated_outputs.items())):
            with st.expander(f"📌 {title}", expanded=title == "Study guide"):
                st.markdown(content)
                st.download_button(
                    f"Download {title.lower()}",
                    data=content,
                    file_name=re.sub(r"[^a-zA-Z0-9_-]+", "_", title.lower()) + ".md",
                    mime="text/markdown",
                    key=f"download_{title}",
                )


with visual_tab:
    st.subheader("Visual learning and presentation tools")
    if not sources:
        st.info("Add sources to create a mind map or presentation.")
    else:
        col1, col2 = st.columns(2)
        with col1:
            if st.button("🗺️ Generate mind map", use_container_width=True):
                ready = require_ready()
                if ready:
                    prompt = (
                        "Create a hierarchical mind map of the sources. Return valid JSON only using this schema: "
                        "{\"nodes\":[{\"id\":\"root\",\"label\":\"Main topic\"}],\"edges\":[{\"source\":\"root\",\"target\":\"child_id\"}]}. "
                        "Use 8-16 concise nodes. The first node must be the central topic. Every edge must reference an existing node id."
                    )
                    try:
                        with st.spinner("Mapping the main ideas…"):
                            answer, _ = run_gemini(ready[0], ready[1], prompt, sources)
                        st.session_state.generated_outputs["Mind map data"] = json.dumps(parse_json_response(answer), indent=2)
                    except Exception as exc:
                        st.error(f"Could not create mind map: {exc}")
        with col2:
            if st.button("📊 Create a PowerPoint deck", use_container_width=True):
                ready = require_ready()
                if ready:
                    prompt = (
                        "Create a presentation outline with 5-8 slides. Return valid JSON only: "
                        "{\"slides\":[{\"title\":\"Slide title\",\"bullets\":[\"point 1\",\"point 2\"]}]}. "
                        "Keep bullets short, educational, and grounded in the sources."
                    )
                    try:
                        with st.spinner("Building your presentation…"):
                            answer, _ = run_gemini(ready[0], ready[1], prompt, sources)
                        parsed = parse_json_response(answer)
                        slide_items = parsed.get("slides", []) if isinstance(parsed, dict) else parsed
                        pptx_bytes = make_presentation(slide_items)
                        st.session_state.presentation_bytes = pptx_bytes
                    except Exception as exc:
                        st.error(f"Could not create presentation: {exc}")
        if st.session_state.get("presentation_bytes"):
            st.download_button(
                "⬇️ Download PowerPoint (.pptx)",
                data=st.session_state.presentation_bytes,
                file_name="studyspace_learning_deck.pptx",
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            )
        mindmap_text = st.session_state.generated_outputs.get("Mind map data")
        if mindmap_text:
            try:
                mindmap_data = json.loads(mindmap_text)
                figure = make_mindmap_figure(mindmap_data)
                if figure:
                    st.markdown("### Mind map")
                    st.plotly_chart(figure, use_container_width=True)
                with st.expander("View mind map structure"):
                    st.json(mindmap_data)
            except Exception as exc:
                st.warning(f"Mind map structure is available, but the visual could not be drawn: {exc}")
        table_sources = [s for s in sources if s.get("dataframe") is not None]
        if table_sources:
            st.markdown("---")
            st.markdown("### Quick spreadsheet insights")
            selected = st.selectbox("Choose spreadsheet", table_sources, format_func=lambda s: s["name"], key="chart_source")
            df = selected["dataframe"]
            numeric_cols = list(df.select_dtypes(include="number").columns)
            if numeric_cols:
                metric = st.selectbox("Numeric column to chart", numeric_cols)
                st.bar_chart(df[[metric]].head(50))
            else:
                st.caption("No numeric columns were detected in this data preview.")


with research_tab:
    st.subheader("Research beyond your notebook")
    st.caption("Use Gemini's Google Search grounding for a web-supported answer, alongside your uploaded notes.")
    research_question = st.text_area(
        "What would you like to research?",
        placeholder="Example: Compare current approaches to protecting small businesses from phishing.",
        height=100,
    )
    include_sources = st.checkbox("Also compare the answer with my uploaded sources", value=True)
    if st.button("🔎 Research with Google Search", type="primary", disabled=not bool(research_question.strip())):
        if not api_key:
            st.warning("Enter your Gemini API key in the left sidebar.")
        else:
            try:
                client = make_gemini_client(api_key)
                research_sources = sources if include_sources else []
                with st.spinner("Searching and preparing a grounded answer…"):
                    answer, citations = run_gemini(
                        client,
                        model_name.strip() or DEFAULT_MODEL,
                        "Research this question using Google Search. Prioritize reliable and recent sources. "
                        "Explain the key findings, note dates where relevant, identify disagreements or limitations, "
                        "and include a concise source list. Question: " + research_question,
                        research_sources,
                        use_web_search=True,
                    )
                st.markdown(answer)
                if citations:
                    st.markdown("**Google Search citations**")
                    for item in citations:
                        st.markdown(f"- [{item['title']}]({item['url']})")
            except Exception as exc:
                st.error(f"Research request failed: {exc}")


st.markdown("---")
st.markdown(
    "<div class='small-note'>StudySpace AI is an independent student project inspired by source-grounded notebook tools. "
    "It is not affiliated with Google or NotebookLM. AI answers can be inaccurate; verify important facts against your source documents.</div>",
    unsafe_allow_html=True,
)
