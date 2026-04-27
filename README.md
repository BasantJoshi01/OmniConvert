# 🔄 OmniConvert — Universal File Converter

A powerful, self-hosted file converter for daily organizational use.  
Converts 40+ file format pairs with a clean, modern web interface.

---

## 🚀 Quick Start

### 1. Install dependencies
```bash
pip install -r requirements.txt
```

> **Note for Linux users:** If you get a pip error, use:
> ```bash
> pip install -r requirements.txt --break-system-packages
> ```

### 2. (Optional) Install LibreOffice for better DOCX→PDF quality
```bash
# Ubuntu/Debian
sudo apt install libreoffice

# macOS
brew install --cask libreoffice
```

### 3. (Optional) Install Poppler for PDF→Image conversion
```bash
# Ubuntu/Debian
sudo apt install poppler-utils

# macOS
brew install poppler
```

### 4. Run the server
```bash
python app.py
```

### 5. Open in browser
```
http://localhost:5050
```

---

## 📋 Supported Conversions

| Category     | Conversions |
|-------------|------------|
| 🖼 Images    | JPG ↔ PNG ↔ WEBP ↔ BMP ↔ TIFF ↔ GIF, Any image → PDF, PDF → Image |
| 📄 Documents | PDF ↔ DOCX, DOCX → TXT, TXT → PDF/DOCX/HTML |
| 📊 Spreadsheets | CSV ↔ XLSX, CSV ↔ JSON, XLSX ↔ JSON, CSV/XLSX → XML |
| 🗂 Data      | XML ↔ JSON, XML → CSV, JSON ↔ CSV |
| ✍️ Markup    | MD → HTML/PDF/TXT, HTML → PDF/TXT/MD |

---

## ⚙️ Configuration

Edit `app.py` to change:
- **Port**: Change `port=5050` in the last line
- **File size limit**: Change `MAX_CONTENT_LENGTH` (default: 100MB)

---

## 🏗 Architecture

```
OmniConvert/
├── app.py          ← Flask backend with all conversion logic
├── index.html      ← Frontend (served directly by Flask)
├── requirements.txt
└── README.md
```

The app runs entirely **locally** — no files are sent to any cloud service.

---

## 🔧 Troubleshooting

| Issue | Fix |
|-------|-----|
| PDF→Image not working | Install `poppler-utils` |
| DOCX→PDF poor quality | Install `libreoffice` |
| `pdf2docx` error | Run `pip install pdf2docx` |
| Permission error | Run with `sudo` or use a virtual environment |
