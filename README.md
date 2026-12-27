# ON-device-AI

# Local RAG Assistant

Apne hi documents (PDF, Word, Excel, PowerPoint, text) ko padh kar
sawaal-jawab karne wala, poori tarah **offline** Python app. Koi data
internet par nahi jaata, sab kuch aapke PC par chalta hai.

Model: `Ollama` | Database: `ChromaDB` | UI: `Tkinter`

---

## 1. Zaroorat (Requirements)

- **Python 3.10 – 3.13** (3.14 par CrewAI nahi chalega)
- **[Ollama](https://ollama.com)** installed aur chal raha ho
- Windows par (scanned PDF padhne ke liye) **[Tesseract OCR](https://github.com/UB-Mannheim/tesseract/wiki)**

---

## 2. Setup (ek baar karna hai)

### 2.1 Models download karein
```
ollama pull nomic-embed-text
ollama pull mistral-q2
ollama pull qwen3.5:4b
```
(`mistral-q2` ya `qwen3.5` ki jagah apni pasand ka model bhi use kar sakte hain —
neeche "Models badalna" section dekhein)

### 2.2 Python libraries install karein
```
pip install ollama chromadb pymupdf pytesseract pillow python-docx openpyxl python-pptx
pip install crewai "mcp<2"
```

### 2.3 Saari files ek hi folder mein rakhein
```
my-rag-app/
├── rag_app (4).py      ← main app, isi ko chalana hai
├── crew_report.py       ← AI report writer (CrewAI)
├── mail_server.py        ← email bhejne wala MCP server
├── mail_client.py         ← app aur mail_server ko jodta hai
```

### 2.4 Email bhejna ho toh (optional)
Google Account mein **2-Step Verification** on karke
[App Password](https://myaccount.google.com/apppasswords) banayein,
phir ek baar Command Prompt mein:
```
setx MAIL_USER "aapka@gmail.com"
setx MAIL_APP_PASSWORD "16-digit-app-password"
```
Isके baad Command Prompt **band karke nayi** kholein.

---

## 3. Chalana (Run)

```
cd my-rag-app
python "rag_app (4).py"
```

Window khulte hi `docs` folder (ya jo folder aapne pehle chuna tha) **apne aap
index hona shuru ho jaata hai**.

---

## 4. App ka istemal

| Button / Jagah | Kaam |
|---|---|
| **Choose folder** | Documents wala poora folder chunein (sub-folders bhi padhe jaate hain) |
| **+** (chat ke paas) | Ek ya kai files seedha add karein, poora folder chune bina |
| **Index now** | Folder ko dobara check karein — sirf nayi/badli files hi index hoti hain |
| Sawaal wala box + **Ask** | Apne documents se sawaal poochhein, jawab source ke saath milega |
| **New chat** | Naya session shuru karein (purana session list mein save rehta hai) |
| Left side **Sessions list** | Purani chat kholein ya delete karein (aakhri 20 sessions save hoti hain) |
| **Make report** | 3 AI agents (Researcher → Writer → Reviewer) se poori report banayein (dheema, par behtar) |
| **Quick report** | Ek hi model-call se tez report banayein |
| **Email report** | Bani hui report ko Gmail se kisi ko bhejein |
| **Stop** | Chal raha kaam rokein |
| **Indexing log** tab | Kya ho raha hai, uska poora record |

**Follow-up sawaal** kaam karte hain: "iske fayde batao" jaisa sawaal
pichhle sawaal ko dekh kar samjha jaata hai.

**Context full ho jaaye** toh popup aata hai — naya session shuru karke
wahi sawaal dobara poochha ja sakta hai.

---

## 5. Folder structure (app khud banata hai)

```
my-rag-app/
├── docs/            ← aapke documents (ya jo folder chuna)
├── rag_db/          ← ChromaDB — indexed data
├── sessions/         ← saari chat history (XML files)
└── reports/          ← banayi gayi Word reports
```

`rag_db` aur `sessions` folder ko delete na karein, warna purana data
chala jaayega.

---

## 6. Models badalna

`rag_app (4).py` ke upar yeh settings hain:
```python
CHAT_MODEL = "mistral-q2"       # normal sawaal-jawab
EMBED_MODEL = "nomic-embed-text" # ⚠️ badlo toh poora dobara index hoga
```
`crew_report.py` mein:
```python
CREW_MODEL = "qwen3.5:4b"       # Make report / Quick report
```

| Kya badla | Dobara indexing zaroori? |
|---|---|
| `CHAT_MODEL` ya `CREW_MODEL` | Nahi |
| `EMBED_MODEL`, `CHUNK_SIZE`, `CHUNK_OVERLAP` | **Haan** |

---

## 7. Common problems

| Dikkat | Wajah / Fix |
|---|---|
| "No extractable text" | Scanned PDF hai; Tesseract install/path check karein |
| Indexing bahut slow | Model CPU par chal raha hai (`ollama ps` se check karein); bada file ho toh embedding mein time lagna normal hai |
| Report bananе mein bahut time | CPU par 3-agent flow slow hota hai — **Quick report** use karein, ya `crew_report.py` mein `reasoning_effort="none"` set karein |
| Email error: "Set MAIL_USER..." | Command Prompt nayi kholni thi setx ke baad |
| Email error: login failed | Normal Gmail password nahi, **App Password** chahiye |

---

## 8. Limits (abhi yeh nahi hota)

- `.doc`, `.xls`, `.ppt` (purane formats) nahi padhta — naye format mein save karein
- Office files ke andar ki images OCR nahi hoti
- OCR sirf English ke liye set hai
- Ek hi system par chalta hai, kai logon ke liye nahi bana

---

*Is project mein Claude (Anthropic) se madad li gayi hai.*
