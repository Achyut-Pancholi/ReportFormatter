# 📄 Document Formatter (Rule-Based)

A production-ready web application that generates properly formatted **`.docx`** (Word) files from structured form inputs.  
**No AI. No NLP. Pure rule-based formatting via `python-docx`.**

---

## 🗂️ Project Structure

```
Reporter/
├── backend/
│   ├── main.py                  # FastAPI app — /generate endpoint
│   ├── document_generator.py    # All python-docx formatting logic
│   └── requirements.txt         # Python dependencies
└── frontend/
    ├── index.html               # Multi-step form UI
    ├── style.css                # Dark glassmorphism theme
    └── app.js                   # Form logic, API call, download
```

---

## ⚙️ Setup & Run

### 1. Backend (FastAPI + python-docx)

```powershell
# Navigate to backend
cd backend

# Create virtual environment
python -m venv venv

# Activate it (Windows PowerShell)
.\venv\Scripts\Activate.ps1

# Install dependencies
pip install -r requirements.txt

# Start the API server
uvicorn main:app --reload --port 8000
```

> Backend runs at **http://localhost:8000**  
> API docs auto-generated at **http://localhost:8000/docs**

---

### 2. Frontend (Plain HTML/CSS/JS)

> **No build step needed.**  
> Simply open `frontend/index.html` in a browser — or serve it with any static server.

**Option A — Open directly:**
```
Double-click  frontend/index.html
```

**Option B — Serve with Python (recommended, avoids CORS on some browsers):**
```powershell
cd frontend
python -m http.server 5500
# Open http://localhost:5500
```

---

## 🔄 API Reference

### `POST /generate`

Request body (JSON):

| Field | Type | Description |
|---|---|---|
| `pageSetup` | object | Margins in inches |
| `formatting` | object | Font, size, spacing |
| `chapterStyle` | object | Chapter number/title formatting |
| `headingStyle` | object | Section / subsection font sizes |
| `tablesFigures` | object | Table & figure numbering settings |
| `headerFooter` | object | Header text, footer type & text |
| `pageNumbering` | object | Roman / Arabic style settings |
| `structure` | object | Boolean flags for each section |
| `content` | object | Title, student name, body text |

**Response:** Binary `.docx` file download.

---

## ✍️ Body Text Markdown Syntax

In the **Content** step, use simple markers to structure chapters:

```
# Introduction
This is the introduction chapter body text.

## Background
Background section text here.

### Motivation
Subsection text goes here.

# Literature Review
Another chapter begins here.
```

| Marker | Produces |
|---|---|
| `# Title` | New chapter (Chapter - 1, centered, all caps) |
| `## Heading` | Section heading (1.1, bold) |
| `### Heading` | Subsection heading (1.1.1, bold) |
| Plain text | Justified body paragraph |

---

## 🎨 Default Formatting Values

| Setting | Default |
|---|---|
| Left margin | 1.25 inch |
| Right margin | 0.75 inch |
| Top margin | 1.0 inch |
| Bottom margin | 1.5 inch |
| Font | Times New Roman |
| Font size | 12 pt |
| Line spacing | 1.5× |
| Paragraph spacing after | 9 pt |
| Chapter title size | 14 pt |
| Section heading size | 13 pt |
| Footer | Page number |

---

## 🚀 Features

- ✅ Multi-step guided form (9 steps)
- ✅ Live reset to defaults button
- ✅ Review summary before generating
- ✅ Loading state & error feedback
- ✅ One-click `.docx` download
- ✅ Chapter / Section / Subsection hierarchy from plain text
- ✅ Header & footer with page numbers
- ✅ All preliminary sections (Declaration, Abstract, TOC, etc.)
- ✅ Fully rule-based — zero AI involvement
