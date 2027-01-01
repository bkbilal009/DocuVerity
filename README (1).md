<div align="center">

<img src="https://capsule-render.vercel.app/api?type=waving&color=0:6366f1,50:14b8a6,100:ec4899&height=220&section=header&text=DocuVerity&fontSize=70&fontColor=ffffff&animation=fadeIn&desc=Ask%20your%20documents.%20Get%20answers%20with%20proof.&descSize=18&descAlignY=65" width="100%" alt="DocuVerity banner"/>

[![Live Demo](https://img.shields.io/badge/🚀_Live_Demo-Open_App-6366f1?style=for-the-badge)](https://docuverity.streamlit.app)

![Python](https://img.shields.io/badge/Python-3776AB?style=flat-square&logo=python&logoColor=white)
![Streamlit](https://img.shields.io/badge/Streamlit-FF4B4B?style=flat-square&logo=streamlit&logoColor=white)
![FAISS](https://img.shields.io/badge/FAISS-Vector_Search-14b8a6?style=flat-square)
![Groq](https://img.shields.io/badge/Groq-LLM-f55036?style=flat-square)
![RAG](https://img.shields.io/badge/RAG-Grounded_Answers-ec4899?style=flat-square)

**A document assistant that answers only from your files and shows you where each answer came from.**

</div>

---

## ✨ Features

| | Feature | What you get |
|---|---|---|
| 📂 | **Multi-document upload** | PDF, DOCX, TXT and Markdown |
| 🎯 | **Focused search** | All documents, one document, or one section or heading |
| 🔎 | **Proof with every answer** | Exact source text, file, page, year, section and heading |
| 🛡️ | **Guesswork guard** | Quotes and numbers are checked against your documents |
| ⚡ | **Saved FAISS index** | A file already processed is not embedded again while the cache lasts |
| 🔁 | **Model switching** | Pick any available Groq chat model from a dropdown |

## 🧠 How it works

```mermaid
flowchart LR
    A[📄 Upload] --> B[✂️ Chunk + metadata]
    B --> C[🔢 Embeddings]
    C --> D[(🗂️ FAISS)]
    Q[❓ Question] --> D
    D --> E[🤖 Groq LLM]
    E --> F{✅ Quotes verified?}
    F -- Yes --> G[💬 Answer + source]
    F -- No --> H[🚫 Not found message]
```

If the answer is not in your documents, the app replies:

> *I cannot find the intended information from the uploaded documents*

## 🚀 Quick start

```bash
git clone https://github.com/bkbilal009/docuverity.git
cd docuverity
pip install -r requirements.txt
export GROQ_API_KEY="your_key_here"
streamlit run app.py
```

Get your key from the [Groq Console](https://console.groq.com/keys).

### ☁️ Deploy on Streamlit Community Cloud

1. Push this repository to GitHub.
2. Create an app on [share.streamlit.io](https://share.streamlit.io) with `app.py` as the main file.
3. Add your key under **Settings → Secrets**:

```toml
GROQ_API_KEY = "your_key_here"
```

> 🔐 Never commit your API key to GitHub.

## 🧰 Tech stack

| Layer | Tool |
|---|---|
| Interface | Streamlit |
| Embeddings | FastEmbed (`BAAI/bge-small-en-v1.5`) |
| Vector search | FAISS |
| LLM | Groq API |
| Parsing | pdfplumber, python-docx |

## 📁 Project structure

```text
docuverity/
├── app.py
├── requirements.txt
└── README.md
```

## ⚠️ Limitations

- Scanned PDFs and text inside images are not read (no OCR).
- Page numbers are shown for PDFs only.
- Best results are with English documents and questions.
- Each question is answered on its own, without chat memory.
- Streamlit Cloud may erase the saved index on restart.
- Matching passages are sent to Groq, so check your data policy before uploading sensitive files.
- Verified quotes reduce errors but cannot rule out a misreading. Check the source for important decisions.

## 👤 Author

**Muhammad Bilal** · [@bkbilal009](https://github.com/bkbilal009)

<div align="center">

⭐ **If you find DocuVerity useful, give it a star!** ⭐

<img src="https://capsule-render.vercel.app/api?type=waving&color=0:ec4899,50:14b8a6,100:6366f1&height=100&section=footer" width="100%" alt=""/>

</div>
