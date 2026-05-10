# 🤖 Word AI Agent

An AI-powered assistant that runs **inside Microsoft Word** as a Task Pane Add-in. It can read your document, edit content, insert new sections, format text, add tables, and much more — all through a simple chat interface.

---

## ✨ Features

- 💬 **Chat interface** directly inside Word
- ✍️ **Write content** — paragraphs, headings, lists, tables
- ✏️ **Edit existing text** — replace, format, restructure
- 📄 **Document-aware** — the AI reads your current document for context
- 🔌 **Free API support** — works with Groq, OpenRouter, or Google AI Studio
- ⚡ **One-click apply** — review AI changes before applying them
- 🎛️ **Configurable** — choose your AI model and provider

---

## 🏗️ Architecture

```
word-ai-agent/
├── start.py              ← Master startup script (run this!)
├── requirements.txt      ← Python dependencies
│
├── backend/              ← Flask API Server (port 5000)
│   ├── app.py            ← API endpoints
│   ├── agent.py          ← AI agent logic
│   ├── doc_operations.py ← python-docx document manipulation
│   ├── config.py         ← Configuration manager
│   └── requirements.txt  ← Backend-specific deps
│
└── addin/                ← MS Word Add-in (port 3000)
    ├── manifest.xml      ← Office Add-in manifest
    ├── serve.py          ← HTTPS file server
    └── taskpane/
        └── taskpane.html ← Chat UI (HTML + Office.js)
```

---

## 🚀 Quick Start

### Step 1: Install Python Dependencies

```bash
pip install -r requirements.txt
```

### Step 2: Get a Free API Key

Choose one (all have free tiers):

| Provider | Sign Up | Free Limits |
|----------|---------|-------------|
| **Groq** ⭐ (Recommended) | [console.groq.com](https://console.groq.com/keys) | Very generous, fast |
| **OpenRouter** | [openrouter.ai/keys](https://openrouter.ai/keys) | Multiple free models |
| **Google AI Studio** | [aistudio.google.com](https://aistudio.google.com/app/apikey) | Gemini models |

### Step 3: Start the Servers

```bash
python start.py
```

This starts:
- **Backend API** at `http://localhost:5000`
- **Add-in server** at `https://localhost:3000`

### Step 4: Trust the Certificate ⚠️

Office Add-ins **require HTTPS**. You must trust the self-signed cert:

1. Open your browser and go to `https://localhost:3000`
2. You'll see a security warning — click **"Advanced"** → **"Proceed to localhost"**
3. You should see the add-in files load

### Step 5: Install the Add-in in Word

1. Open **Microsoft Word**
2. Go to **Insert** tab → **Add-ins** → **My Add-ins**
3. Click **"Upload My Add-in"** (or "Manage My Add-ins")
4. Browse to and select: `addin/manifest.xml`
5. Click **Upload**

> The **"AI Agent"** button will now appear in the **Home** tab ribbon.

### Step 6: Configure Your API Key

1. Click **"Open AI Agent"** in the Word ribbon
2. Go to the **⚙️ Settings** tab in the panel
3. Select your provider (Groq recommended)
4. Enter your API key
5. Click **Save Settings**

### Step 7: Start Chatting!

Go to the **💬 Chat** tab and start giving instructions:

- *"Write a professional introduction about climate change"*
- *"Add a table comparing 3 project phases with timeline and cost"*
- *"Make this document more concise"*
- *"Add an executive summary at the beginning"*

---

## 🛠️ Installation & Setup

Follow these three steps to install the Word AI Agent add-in using the **Shared Folder Catalog** method — the most reliable way to sideload Office Add-ins.

### Step 1 — Create a Shared Network Folder

1. Create a new folder on your computer (e.g., `C:\OfficeAddins`).
2. Copy `addin/manifest.xml` from this project into that folder.
3. Right-click the folder → **Properties** → **Sharing** tab → **Share…**
4. Add your username (or `Everyone`) with **Read** permission, then click **Share** and **Done**.
5. Back in Properties, note the **Network Path** shown (e.g., `\\Your-PC-Name\OfficeAddins`).

### Step 2 — Configure Word's Trust Center

1. Open **Microsoft Word** → **File → Options → Trust Center**.
2. Click **Trust Center Settings…** → select **Trusted Add-in Catalogs** from the left menu.
3. Paste your Network Path into the **Catalog Url** field → click **Add catalog**.
4. ✅ Check the **"Show in Menu"** checkbox next to the new catalog entry.
5. Click **OK**, then **OK** again — then **completely close and restart Word**.

### Step 3 — Insert the Add-in in Word

1. Make sure both servers are running: `python start.py`
2. In Word, go to **Insert** tab → **My Add-ins**.
3. Click the **SHARED FOLDER** tab at the top of the Add-ins window.
4. You should see **Word AI Agent** listed — click it and select **Add**.

> **Certificate Note:** Because the add-in runs over `https://localhost:3000` with a self-signed certificate, you may see a blank taskpane on the first launch. To fix this, open Chrome or Edge, navigate to `https://localhost:3000/taskpane.html`, and click **Advanced → Proceed to localhost (unsafe)**. Then reopen the add-in in Word.

---

## 💡 Usage Examples

### Writing Content
```
Add a section about machine learning with an introduction paragraph and 5 bullet points
```

### Editing
```
Replace all instances of "utilize" with "use"
```

### Formatting
```
Make all headings bold and add proper section breaks
```

### Tables
```
Create a project timeline table with columns: Task, Owner, Due Date, Status
with 5 sample rows
```

### Document Review
```
Review my document and suggest improvements to the structure
```

---

## 🔧 Troubleshooting

### "Server offline" or connection error
- Make sure you ran `python start.py`
- Check that port 5000 and 3000 are not in use
- Try visiting `http://localhost:5000/api/health` in your browser

### Add-in not loading in Word
- Make sure you trusted the certificate at `https://localhost:3000`
- Restart Word after installing the add-in
- Check that both servers are running

### "API key not configured" error
- Go to **Settings** tab in the panel
- Enter your API key and click Save

### Certificate errors
If you can't generate a cert automatically, run manually:
```bash
cd addin
openssl req -x509 -newkey rsa:2048 -keyout localhost-key.pem -out localhost.pem -days 365 -nodes -subj "/CN=localhost"
```

### Word doesn't show the Add-in button
- Try going to **Insert → Add-ins → My Add-ins → Manage My Add-ins**
- Make sure the add-in status is "Active"

---

## 🌐 Supported Providers & Models

### Groq (Recommended for speed)
- `llama-3.1-8b-instant` — Fast, good quality
- `llama-3.3-70b-versatile` — Best quality
- `mixtral-8x7b-32768` — Great for long documents
- `gemma2-9b-it` — Efficient

### OpenRouter (Free models)
- `mistralai/mistral-7b-instruct:free`
- `meta-llama/llama-3.1-8b-instruct:free`
- `google/gemma-2-9b-it:free`

### Google AI Studio
- `gemini-2.0-flash` — Fast and capable
- `gemini-1.5-flash` — Balanced

---

## 🛠️ Development

### Run backend only
```bash
cd backend
pip install -r requirements.txt
python app.py
```

### Test the API directly
```bash
curl http://localhost:5000/api/health
```

### Backend API Endpoints
| Method | Endpoint | Description |
|--------|----------|-------------|
| GET | `/api/health` | Health check |
| GET/POST | `/api/config` | Get/set configuration |
| POST | `/api/chat` | Send message to AI |
| POST | `/api/apply-operation` | Apply doc operation |
| POST | `/api/analyze` | Analyze document |

---

## 📝 License

MIT License — free to use, modify, and distribute.

---

## 🙏 Built With

- [Office.js](https://learn.microsoft.com/en-us/office/dev/add-ins/) — Microsoft Office Add-in API
- [Flask](https://flask.palletsprojects.com/) — Python web framework
- [python-docx](https://python-docx.readthedocs.io/) — Word document manipulation
- [OpenAI Python SDK](https://github.com/openai/openai-python) — Compatible with Groq, OpenRouter, Google AI
