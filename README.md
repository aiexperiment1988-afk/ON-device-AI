# ON-device-AI

# Local RAG Assistant

A fully **offline** Python app that reads your own documents (PDF, Word,
Excel, PowerPoint, text) and answers questions about them. Nothing is sent
to the internet; everything runs on your own PC.

Model: `Ollama` | Database: `ChromaDB` | UI: `Tkinter`

---

## 1. Requirements

- **Python 3.10 – 3.13** (CrewAI will not install on 3.14)
- **[Ollama](https://ollama.com)** installed and running
- On Windows, **[Tesseract OCR](https://github.com/UB-Mannheim/tesseract/wiki)**
  (needed to read scanned PDFs)

---

## 2. Setup (one-time)

### 2.1 Create a virtual environment (recommended)
This keeps the project's libraries separate from the rest of your
computer. Inside your project folder, run:
```
python -m venv venv
```
Then activate it (do this every time you open a new Command Prompt
before running the app):
```
venv\Scripts\activate
```
Your prompt should now start with `(venv)`. Keep it active for the rest
of this setup and whenever you run the app.

### 2.2 Download the models
```
ollama pull nomic-embed-text
ollama pull mistral-q2
ollama pull qwen3.5:4b
```
(You can use a different chat model instead of `mistral-q2` or `qwen3.5` —
see "Changing models" below.)

### 2.3 Install the Python libraries
```
pip install ollama chromadb pymupdf pytesseract pillow python-docx openpyxl python-pptx
pip install crewai "mcp<2"
```

### 2.4 Keep all the files in one folder
```
my-rag-app/
├── venv/                 ← created in step 2.1
├── rag_app (4).py      ← the main app, run this one
├── crew_report.py       ← AI report writer (CrewAI)
├── mail_server.py        ← MCP server that sends email
├── mail_client.py         ← connects the app to mail_server
```

### 2.5 To send reports by email (optional)
Turn on **2-Step Verification** on your Google Account, create an
[App Password](https://myaccount.google.com/apppasswords), then run once
in Command Prompt:
```
setx MAIL_USER "you@gmail.com"
setx MAIL_APP_PASSWORD "16-digit-app-password"
```
**Close** Command Prompt and open a **new** one afterwards.

---

## 3. Running the app

```
cd my-rag-app
venv\Scripts\activate
python "rag_app (4).py"
```

As soon as the window opens, it starts indexing the `docs` folder (or
whichever folder you picked before) automatically.

---

## 4. Using the app

| Button / area | What it does |
|---|---|
| **Choose folder** | Pick the folder with your documents (sub-folders are read too) |
| **+** (next to the chat box) | Add one or more files directly, without picking a whole folder |
| **Index now** | Re-check the folder — only new or changed files are indexed |
| Question box + **Ask** | Ask about your documents; the answer comes with its sources |
| **New chat** | Start a new session (the old one stays in the session list) |
| Left-side **Sessions list** | Open or delete a past chat (the last 20 sessions are kept) |
| **Make report** | Build a full report with 3 AI agents (Researcher → Writer → Reviewer); slower but more thorough |
| **Quick report** | Build a report with a single model call; faster |
| **Email report** | Send a saved report to someone over Gmail |
| **Stop** | Stop whatever is running |
| **Indexing log** tab | Full record of what is happening |

**Follow-up questions work:** a question like "what are its benefits"
is understood using the previous question.

**When the context fills up**, a popup appears — start a new session and
it asks your question again automatically.

---

## 5. Folder structure (created automatically)

```
my-rag-app/
├── docs/            ← your documents (or whichever folder you chose)
├── rag_db/          ← ChromaDB — the indexed data
├── sessions/         ← all chat history (XML files)
└── reports/          ← Word reports that were generated
```

Don't delete the `rag_db` or `sessions` folders, or the old data will be
lost.

---

## 6. Changing models

These settings are near the top of `rag_app (4).py`:
```python
CHAT_MODEL = "mistral-q2"       # normal questions and answers
EMBED_MODEL = "nomic-embed-text" # ⚠️ changing this re-indexes everything
```
And in `crew_report.py`:
```python
CREW_MODEL = "qwen3.5:4b"       # Make report / Quick report
```

| What you change | Re-indexing needed? |
|---|---|
| `CHAT_MODEL` or `CREW_MODEL` | No |
| `EMBED_MODEL`, `CHUNK_SIZE`, `CHUNK_OVERLAP` | **Yes** |

---

## 7. Common problems

| Problem | Cause / fix |
|---|---|
| "No extractable text" | It's a scanned PDF; check that Tesseract is installed and its path is correct |
| Indexing is very slow | The model is running on CPU (check with `ollama ps`); large files simply take longer to embed |
| Report takes a very long time | The 3-agent flow is slow on CPU — use **Quick report**, or set `reasoning_effort="none"` in `crew_report.py` |
| Email error: "Set MAIL_USER..." | You need to open a new Command Prompt after running `setx` |
| Email error: login failed | Use a Gmail **App Password**, not your normal password |

---

## 8. Current limits

- Older formats `.doc`, `.xls`, `.ppt` aren't read — save them in the newer format
- Images inside Office files aren't OCR'd
- OCR is set up for English only
- Built for one person on one PC, not for multiple users

---

*This project was built with help from Claude (Anthropic).*
