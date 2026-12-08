# StudySpace AI

StudySpace AI is a Streamlit learning workspace inspired by source-grounded notebook tools. It uses the Google Gemini API (Gemini Flash) to help users study material they upload.

> This is a student-project MVP, not a full NotebookLM replacement and not affiliated with Google or NotebookLM. Generated answers can be wrong, so verify important information against the original source.

## Features

- **Source-grounded chat:** Ask questions across the documents in the current notebook. The app asks Gemini to cite PDF pages, PowerPoint slides, and other source names.
- **Multiple source types:** PDF, DOCX, PPTX, TXT, Markdown, CSV, XLSX, images, MP3, WAV, M4A, and MP4.
- **Webpage import:** Extract readable text from many public article pages.
- **Multimodal study:** Gemini can inspect supported image, audio, and video uploads. Media files are limited to 12 MB each in this version.
- **Study studio:** Generate summaries, study guides, quizzes, flashcards, podcast-style audio scripts, video storyboards, debates, and feedback on notes.
- **Mind maps:** Create a visual concept map from your sources.
- **Presentation export:** Generate and download a PowerPoint deck.
- **Spreadsheet preview and charts:** Preview uploaded CSV/XLSX data and chart a numeric column.
- **Research mode:** Use Gemini's Google Search grounding for web-supported research with returned URL citations.
- **Session-based workspace:** Sources and chat stay in the active Streamlit session. They are not stored in a permanent user database.

## Important scope notes

This MVP intentionally does not claim to reproduce every NotebookLM feature. In particular:

- The audio overview feature generates a **podcast script**, not a playable AI podcast.
- The video overview feature generates a **storyboard**, not a rendered video.
- YouTube links are not imported automatically. Copy the transcript/captions into a TXT file and upload it as a source.
- Scanned PDFs without selectable text are not OCR-processed in this version. Upload screenshots of the relevant pages as image sources instead.
- Infographics are not exported as designed image files in this version.
- Google Search grounding and Gemini API availability depend on the model, API key, region, account limits, and current Google API policies.

## 1. Get a Gemini API key

1. Open [Google AI Studio](https://aistudio.google.com/app/apikey).
2. Create or select a Google AI Studio project.
3. Create an API key and copy it somewhere private.
4. Do not paste the key into `app.py`, `README.md`, or any GitHub file.

The default model in `app.py` is `gemini-3.8-flash`. You can change the model name in the app's left sidebar if your API project uses another supported Gemini Flash model.

## 2. Run locally

Install Python 3.10 or newer. Open a terminal in this folder and run:

```bash
python -m venv .venv
```

Activate the environment:

**Windows PowerShell**

```powershell
.venv\Scripts\Activate.ps1
```

**macOS / Linux**

```bash
source .venv/bin/activate
```

Install libraries:

```bash
pip install -r requirements.txt
```

Start the app:

```bash
streamlit run app.py
```

Enter your Gemini API key in the app's left sidebar.

### Optional: store your key locally with Streamlit secrets

Create this file on your computer:

`.streamlit/secrets.toml`

Put this inside it:

```toml
GEMINI_API_KEY = "paste-your-key-here"
```

Do **not** upload this file to GitHub. Add it to `.gitignore` first.

## 3. Upload to GitHub

Create a new GitHub repository, for example `studyspace-ai`, and upload these files:

```text
studyspace-ai/
├── app.py
├── README.md
└── requirements.txt
```

Recommended `.gitignore` contents (create this as an extra file):

```gitignore
.venv/
__pycache__/
.streamlit/secrets.toml
.env
*.pyc
```

Do not commit API keys, private notes, or personal documents.

## 4. Deploy on Streamlit Community Cloud

1. Open [Streamlit Community Cloud](https://share.streamlit.io/).
2. Sign in with GitHub.
3. Choose **Create app** and select your repository and branch.
4. Set the main file path to `app.py`.
5. Open **Advanced settings / Secrets** and add:

   ```toml
   GEMINI_API_KEY = "paste-your-key-here"
   ```

6. Deploy the app.

If you change the key, update it in the app's secrets settings rather than editing the code.

## 5. How to use it

1. Enter your Gemini API key in the sidebar.
2. Upload one or more learning sources in **Add study sources**.
3. Open **Chat with sources** and ask questions.
4. Use **Study studio** to generate guides, quizzes, flashcards, and scripts.
5. Use **Visuals & exports** to make a mind map or PowerPoint.
6. Use **Research mode** for questions that need current web research.

## Privacy and cost

- Source files are held in the active Streamlit session and are sent to Google's Gemini API when an AI feature processes them.
- Imported webpages are fetched by the app server.
- The app has no login system, permanent file storage, or database in this starter version.
- Gemini usage may be subject to free-tier quotas, rate limits, and paid usage. Check your Google AI Studio usage and billing settings.
- Do not upload confidential, private, or sensitive information to a public demo.

## Troubleshooting

**“Add your Gemini API key”**: Enter a valid key in the sidebar or configure `GEMINI_API_KEY` in Streamlit secrets.

**Model not found / model unavailable**: Confirm that the model name is available to your API key. Change the model field in the sidebar to a Gemini Flash model enabled for your project.

**Quota or rate-limit error**: Check Google AI Studio usage, wait for the quota window to reset, or review the billing/usage tier for your project.

**A webpage will not import**: Some websites block automated requests, require login, or load their content using JavaScript. Try a public article page or upload copied text instead.

**Scanned PDF appears empty**: The PDF may contain page images rather than selectable text. Upload screenshots of the pages as image sources in this version.

**PowerPoint or spreadsheet upload fails**: Make sure the file is a valid `.pptx`, `.xlsx`, or `.csv` file and is not password-protected.

## Technology stack

- Python + Streamlit
- Google Gen AI Python SDK (`google-genai`)
- Gemini Flash model
- PyMuPDF, python-docx, python-pptx, pandas, and openpyxl
- Plotly for the mind-map visual and data charts
- Beautiful Soup + Requests for public webpage text extraction
