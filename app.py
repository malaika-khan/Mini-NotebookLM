import os
import io
import json
import tempfile
import streamlit as st
import google.generativeai as genai
from langchain.text_splitter import RecursiveCharacterTextSplitter
from langchain_community.vectorstores import FAISS
from langchain_google_genai import GoogleGenerativeAIEmbeddings, ChatGoogleGenerativeAI
from langchain.docstore.document import Document
import PyPDF2
import docx
import requests
from bs4 import BeautifulSoup
from gtts import gTTS

# --- Configuration ---
st.set_page_config(page_title="Mini-NotebookLM", page_icon="📓", layout="wide")

# --- Session State Initialization ---
if "vectorstore" not in st.session_state:
    st.session_state.vectorstore = None
if "chat_history" not in st.session_state:
    st.session_state.chat_history = []
if "sources_loaded" not in st.session_state:
    st.session_state.sources_loaded = False

# --- Helper Functions ---
def extract_text_from_pdf(file):
    reader = PyPDF2.PdfReader(file)
    return "\n".join([page.extract_text() for page in reader.pages if page.extract_text()])

def extract_text_from_docx(file):
    doc = docx.Document(file)
    return "\n".join([para.text for para in doc.paragraphs])

def extract_text_from_url(url):
    try:
        response = requests.get(url, timeout=10)
        soup = BeautifulSoup(response.text, 'html.parser')
        return soup.get_text(separator=' ', strip=True)
    except Exception as e:
        return f"Error fetching URL: {e}"

def process_sources(uploaded_files, urls):
    texts = []
    with st.spinner("Processing and embedding your sources..."):
        # Process uploaded files
        for file in uploaded_files:
            if file.name.endswith(".pdf"):
                texts.append(extract_text_from_pdf(file))
            elif file.name.endswith(".docx"):
                texts.append(extract_text_from_docx(file))
            elif file.name.endswith(".txt"):
                texts.append(file.getvalue().decode("utf-8"))
        
        # Process URLs
        for url in urls:
            if url.strip():
                texts.append(extract_text_from_url(url))
        
        if not texts:
            st.error("No valid sources provided.")
            return None

        # Chunking
        text_splitter = RecursiveCharacterTextSplitter(chunk_size=1000, chunk_overlap=200)
        documents = []
        for text in texts:
            chunks = text_splitter.split_text(text)
            documents.extend([Document(page_content=chunk) for chunk in chunks])
        
        # Embedding and Vector Store
        embeddings = GoogleGenerativeAIEmbeddings(model="models/embedding-001")
        vectorstore = FAISS.from_documents(documents, embeddings)
        return vectorstore

def get_grounding_response(query):
    retriever = st.session_state.vectorstore.as_retriever(search_kwargs={"k": 4})
    docs = retriever.get_relevant_documents(query)
    context = "\n\n".join([doc.page_content for doc in docs])
    
    prompt = f"""You are an expert research assistant. Answer the user's question using ONLY the provided context. 
If the answer is not explicitly stated in the context, you must say "I cannot find the answer in the provided sources."
Do not make up information. Provide inline citations like [Source 1] when referencing specific facts.

Context:
{context}

User Question: {query}
"""
    model = ChatGoogleGenerativeAI(model="gemini-2.0-flash", temperature=0.2)
    response = model.invoke(prompt)
    return response.content

def generate_study_material(format_type):
    retriever = st.session_state.vectorstore.as_retriever(search_kwargs={"k": 6})
    docs = retriever.get_relevant_documents("Main concepts and key details")
    context = "\n\n".join([doc.page_content for doc in docs])
    
    if format_type == "quiz":
        prompt = f"""Based on the following text, generate a 5-question multiple-choice quiz. 
Return ONLY a valid JSON array of objects. Each object must have "question", "options" (an array of 4 strings), and "correct_answer" (the exact string of the correct option).
Text: {context}"""
    else:
        prompt = f"""Based on the following text, generate 5 flashcards. 
Return ONLY a valid JSON array of objects. Each object must have "front" (the question/term) and "back" (the answer/definition).
Text: {context}"""
        
    model = ChatGoogleGenerativeAI(model="gemini-2.0-flash", temperature=0.3)
    response = model.invoke(prompt)
    
    # Clean up response to ensure valid JSON
    clean_json = response.content.replace("```json", "").replace("```", "").strip()
    return json.loads(clean_json)

def generate_audio_overview():
    retriever = st.session_state.vectorstore.as_retriever(search_kwargs={"k": 8})
    docs = retriever.get_relevant_documents("Core summary and main topics")
    context = "\n\n".join([doc.page_content for doc in docs])
    
    prompt = f"""Create an engaging, conversational podcast script between two hosts (Host A and Host B) discussing the following text. 
Make it sound natural, like a real podcast. Include introductory banter, deep dives into the key concepts, and a conclusion.
Text: {context}"""
    
    model = ChatGoogleGenerativeAI(model="gemini-2.0-flash", temperature=0.7)
    response = model.invoke(prompt)
    script = response.content
    
    with st.spinner("Generating audio podcast..."):
        tts = gTTS(text=script, lang='en', tld='com')
        temp_file = tempfile.NamedTemporaryFile(delete=False, suffix=".mp3")
        tts.save(temp_file.name)
        return temp_file.name, script

# --- UI Layout ---
st.title("📓 Mini-NotebookLM")
st.markdown("Your AI-powered, source-grounded research assistant.")

with st.sidebar:
    st.header("📂 Add Sources")
    st.markdown("Upload documents or paste URLs to ground the AI.")
    
    uploaded_files = st.file_uploader("Upload Files (PDF, DOCX, TXT)", type=["pdf", "docx", "txt"], accept_multiple_files=True)
    url_input = st.text_area("Paste URLs (one per line)")
    urls = [url.strip() for url in url_input.split("\n") if url.strip()]
    
    if st.button("🚀 Load Sources into Memory"):
        if not uploaded_files and not urls:
            st.warning("Please upload at least one file or provide a URL.")
        else:
            api_key = os.getenv("GOOGLE_API_KEY")
            if not api_key:
                st.error("GOOGLE_API_KEY environment variable not set!")
            else:
                genai.configure(api_key=api_key)
                st.session_state.vectorstore = process_sources(uploaded_files, urls)
                st.session_state.sources_loaded = True
                st.success("Sources loaded and embedded successfully!")

# Main Tabs
if not st.session_state.sources_loaded:
    st.info("👈 Please add sources in the sidebar to get started.")
else:
    tab1, tab2, tab3 = st.tabs(["💬 Chat with Sources", "🎓 Study Tools", "🎙️ Audio Overview"])
    
    with tab1:
        st.subheader("Grounded Q&A")
        # Display chat history
        for message in st.session_state.chat_history:
            with st.chat_message(message["role"]):
                st.markdown(message["content"])
        
        if prompt := st.chat_input("Ask a question about your sources..."):
            st.session_state.chat_history.append({"role": "user", "content": prompt})
            with st.chat_message("user"):
                st.markdown(prompt)
            
            with st.chat_message("assistant"):
                with st.spinner("Searching sources..."):
                    response = get_grounding_response(prompt)
                    st.markdown(response)
                    st.session_state.chat_history.append({"role": "assistant", "content": response})

    with tab2:
        st.subheader("Generate Study Materials")
        col1, col2 = st.columns(2)
        with col1:
            if st.button("📝 Generate Quiz"):
                with st.spinner("Creating quiz..."):
                    quiz_data = generate_study_material("quiz")
                    st.session_state["quiz_data"] = quiz_data
        with col2:
            if st.button("🗂️ Generate Flashcards"):
                with st.spinner("Creating flashcards..."):
                    flashcard_data = generate_study_material("flashcards")
                    st.session_state["flashcard_data"] = flashcard_data
                    
        if "quiz_data" in st.session_state:
            st.markdown("### 📝 Multiple Choice Quiz")
            for i, q in enumerate(st.session_state["quiz_data"]):
                st.markdown(f"**Q{i+1}: {q['question']}**")
                st.radio("Select an answer:", q['options'], key=f"q_{i}")
                with st.expander("Show Answer"):
                    st.success(f"Correct Answer: {q['correct_answer']}")
                    
        if "flashcard_data" in st.session_state:
            st.markdown("### 🗂️ Flashcards")
            for i, card in enumerate(st.session_state["flashcard_data"]):
                with st.expander(f"Card {i+1}: {card['front']}"):
                    st.info(card['back'])

    with tab3:
        st.subheader("Audio Overview (Podcast Generator)")
        st.markdown("Generate a conversational podcast summarizing your sources.")
        if st.button("🎙️ Generate Podcast Audio"):
            with st.spinner("Writing script and generating audio..."):
                audio_path, script = generate_audio_overview()
                st.session_state["audio_path"] = audio_path
                st.session_state["audio_script"] = script
                
        if "audio_path" in st.session_state:
            st.audio(st.session_state["audio_path"])
            with st.expander("View Podcast Script"):
                st.markdown(st.session_state["audio_script"])
