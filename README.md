# DocSwap AI

Injects humanized text into a structured Word document while keeping all
images, equations, tables, captions, and formatting **exactly** intact.

---

## Quick Start

### 1. Install dependencies
```bash
pip install fastapi uvicorn python-docx python-multipart lxml
```

### 2. Start the backend
```bash
python backend.py
# Server starts at http://localhost:8765
```

### 3. Open the frontend
Open `index.html` in any browser (double-click it).

---

## How It Works

| Step | What happens |
|------|-------------|
| Upload | You provide **Template.docx** (has structure/images) and **Humanized.docx** (has rewritten text) |
| Parse  | Backend extracts all non-sensitive paragraphs from the humanized file into a queue |
| Inject | Template paragraphs are iterated; text runs are cleared and replaced with humanized text — the paragraph XML object is **never deleted** |
| Guard  | Paragraphs containing `<w:drawing>`, `<m:oMath>`, `<w:object>` etc. are automatically skipped |
| Download | A new .docx is returned with template structure + humanized content |

---

## Options

| Toggle | Effect |
|--------|--------|
| **Skip Captions** | Skips paragraphs starting with "Figure", "Table", "Eq.", etc. |
| **Skip Short Paras** | Skips paragraphs under 8 words (avoids replacing one-liner labels) |
| **Skip Headings** | Keeps original heading text from the template |

---

## File Structure

```
docswap/
├── backend.py     ← FastAPI server (port 8765)
├── index.html     ← Drag-and-drop UI (open in browser)
└── README.md
```

---

## Deploy

**Frontend:** Any static host (GitHub Pages, Netlify, Vercel).
Update the Backend URL field in the UI to point at your hosted backend.

**Backend:**
```bash
# Render / Railway / any Linux VPS
pip install -r requirements.txt
uvicorn backend:app --host 0.0.0.0 --port 8765
```

---

## Limitations & Phase 2

- Complex nested OMML equations are preserved (not replaced) — correct
- Microsoft Equation 3.0 OLE objects are also preserved
- Text boxes are injected where accessible via `w:txbxContent`
- Phase 2: similarity/fuzzy matching for mismatched paragraph counts
