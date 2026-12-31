# DocuMind AI – Intelligent Document Intelligence Platform

An AI-powered document intelligence platform built using Retrieval-Augmented Generation (RAG). It allows users to upload documents, search their content semantically, and ask questions to receive context-aware answers using Large Language Models.

🚀 Live Demo: https://documind-ai-maib7.streamlit.app/

An AI-powered document intelligence platform built using Retrieval-Augmented Generation (RAG).

## Project Overview

DocuMind AI transforms traditional document reading into an interactive AI-powered experience. Users can upload multiple document formats and build a searchable knowledge base. The system retrieves relevant information from uploaded documents and generates answers using an LLM.

It combines document processing, OCR, vector databases, semantic search, MMR retrieval, Cross-Encoder reranking, and RAGAS evaluation.

## Key Features

### 1. Multi-Format Document Upload
Supports:
- PDF
- DOCX
- TXT
- CSV
- PPTX
- PNG, JPG, JPEG
- TIFF and BMP

### 2. OCR (Optical Character Recognition)
- Extracts text from scanned PDF pages.
- Reads text from uploaded images.
- Uses Tesseract OCR and PyMuPDF.

### 3. Persistent Vector Database
- Stores document embeddings in ChromaDB.
- Preserves the knowledge base across application restarts.
- Supports document-based retrieval.

### 4. Intelligent RAG Question Answering
- Retrieves relevant document chunks.
- Uses Groq-powered LLM for answer generation.
- Provides context-aware responses.

### 5. Advanced Retrieval System
- Maximum Marginal Relevance (MMR) retrieval.
- Cross-Encoder reranking.
- Improves the relevance of retrieved context.

### 6. Semantic Search
Searches documents based on meaning rather than exact keyword matching.

### 7. RAGAS Evaluation
Evaluates RAG performance using:
- Faithfulness
- Answer Relevancy
- Context Precision
- Context Recall
- Answer Correctness

### 8. Additional Features
- Interactive Streamlit interface.
- Dark and Light themes.
- Adjustable chunk size.
- Automatic faithfulness scoring.
- Chat history.

## Technology Stack

| Technology | Purpose |
|---|---|
| Python | Core programming |
| Streamlit | User interface |
| LangChain | RAG pipeline |
| Groq | LLM inference |
| Hugging Face | Text embeddings |
| ChromaDB | Vector database |
| Sentence Transformers | Cross-Encoder reranking |
| RAGAS | RAG evaluation |
| Tesseract OCR | Text extraction from images |
| PyMuPDF | PDF processing |

## System Architecture

1. User uploads documents.
2. Document loaders extract text.
3. OCR processes scanned pages and images.
4. Text is divided into smaller chunks.
5. Hugging Face generates embeddings.
6. ChromaDB stores the embeddings.
7. User submits a question.
8. MMR retrieves relevant chunks.
9. Cross-Encoder reranks retrieved chunks.
10. Groq LLM generates an answer using the retrieved context.
11. RAGAS evaluates answer quality.

## Installation and Setup

### 1. Clone the Repository

```bash
git clone https://github.com/YOUR_USERNAME/DocuMind-AI.git
cd DocuMind-AI
```

### 2. Create Virtual Environment

```bash
python -m venv ragenv
```

Activate it on Windows:

```bash
ragenv\Scripts\activate
```

### 3. Install Dependencies

```bash
pip install -r requirements.txt
```

### 4. Configure Environment Variables

Create a `.env` file in the project root:

```env
GROQ_API_KEY=your_groq_api_key
TESSERACT_EXE=C:\Program Files\Tesseract-OCR\tesseract.exe
```

Get your Groq API key from https://console.groq.com/

Install Tesseract OCR separately if it is not already installed.

**Never upload your actual `.env` file or API key to GitHub.**

### 5. Run the Application

```bash
streamlit run app.py
```

The application will open in your browser.

## Project Structure

```text
DocuMind-AI/
│
├── app.py
├── requirements.txt
├── README.md
├── .env.example
├── .gitignore
│
└── chroma_db/       # Generated locally at runtime
```

## Future Improvements

- Support for additional document formats.
- Improved retrieval and reranking strategies.
- Better evaluation and performance monitoring.
- Cloud deployment.
- Multi-user knowledge bases.

## Author

**Muhammad Azan Ibne Bashir**

BS Software Engineering  
University of Karachi – UBIT

AI & Data Science Learner

## License

This project is available under the MIT License.
