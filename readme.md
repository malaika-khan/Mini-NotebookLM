# 📓 Mini-NotebookLM

A lightweight, open-source clone of Google NotebookLM built with Streamlit and Google's Gemini 2.0 Flash. It allows you to upload documents, ground AI responses strictly to your sources, and generate study materials and audio podcasts.

## ✨ Key Features
- **Source Grounding (RAG):** Uses FAISS vector search to ensure the AI only answers based on your uploaded PDFs, DOCX, TXT files, or URLs.
- **Citations:** The AI provides inline citations to prove where it found the information.
- **Study Tools:** Auto-generates Multiple Choice Quizzes and Flashcards from your sources.
- **Audio Overview:** Generates a conversational, two-host podcast script and converts it to an MP3 using Text-to-Speech.

## 🛠️ Tech Stack
- **UI:** Streamlit
- **AI Model:** Google Gemini 3.5 Flash
- **Vector Database:** FAISS (via LangChain)
- **Audio:** gTTS (Google Text-to-Speech)

## 🚀 Getting Started

### 1. Prerequisites
- Python 3.9 or higher
- A Google AI Studio API Key ([Get one here](https://aistudio.google.com/app/apikey))

### 2. Installation
Clone the repository and install the dependencies:
```bash
git clone https://github.com/yourusername/mini-notebooklm.git
cd mini-notebooklm
pip install -r requirements.txt
