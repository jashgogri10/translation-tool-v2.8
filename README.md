# 🌍 Translation Target Detection Engine v2.8

A Python-based document automation tool that detects and highlights translation-target content in Microsoft Word (.docx) files. The application streamlines localization workflows by identifying only translatable text while ignoring metadata, hyperlinks, formatting elements, and other non-translatable content.

## ✨ Features

- 📄 Detects translation-target text in DOCX files
- 🎯 Highlights only valid translation content
- 🚫 Ignores metadata, hyperlinks, labels, and formatting
- ⚡ Fast and accurate rule-based processing
- 💻 Simple Streamlit web interface
- 📥 Generates processed DOCX files ready for translation

---

## 🛠️ Tech Stack

- Python
- Streamlit
- python-docx
- OpenPyXL
- Regular Expressions (Regex)
- Document Automation

---

## 📂 Project Structure

```
translation-tool-v2.8/
│
├── app.py
├── requirements.txt
├── README.md
├── assets/
├── output/
└── ...
```

---

## 🚀 Installation

### Clone the repository

```bash
git clone https://github.com/jashgogri10/translation-tool-v2.8.git
```

### Go to project directory

```bash
cd translation-tool-v2.8
```

### Install dependencies

```bash
pip install -r requirements.txt
```

### Run the application

```bash
streamlit run app.py
```

---

## 📌 How It Works

1. Upload a DOCX document.
2. The tool scans the document.
3. Translation-target text is automatically detected.
4. Valid content is highlighted.
5. Download the processed document.

---

## 🎯 Use Cases

- Localization Projects
- Translation Workflows
- Publishing Industry
- Documentation Processing
- Content Review

---

## 📈 Future Improvements

- Support for Excel and PowerPoint files
- Multi-language detection
- AI-assisted translation suggestions
- Custom highlighting rules
- Batch document processing

---

## 👨‍💻 Author

**Jash Gogri**

- GitHub: https://github.com/jashgogri10
- LinkedIn: https://www.linkedin.com/in/jash-gogri-355637265/

---

## ⭐ Support

If you found this project useful, consider giving it a ⭐ on GitHub!
