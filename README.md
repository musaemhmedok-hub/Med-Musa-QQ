# MedQ — reusable medical question bank

A deployable starter application: upload a new PDF, DOCX, PPTX, image, TXT or MD whenever you like. Each upload becomes a separate question bank. It stores source question/choice text separately from AI explanations and saves answer progress in SQLite.

## Run locally

1. Install Python 3.11+ and Tesseract OCR (for images/scanned pages).
2. Create an OpenAI API key and copy `.env.example` to `.env`; set `OPENAI_API_KEY`.
3. Install and run:

```bash
python -m venv .venv
source .venv/bin/activate  # Windows: .venv\\Scripts\\activate
pip install -r requirements.txt
uvicorn app:app --reload
```

Open http://localhost:8000.

## Docker

```bash
cp .env.example .env
# edit .env with your API key
docker compose up --build
```

The `./data` directory persists uploaded source files, banks and study progress. Back it up regularly.

## Important accuracy notes

- AI extraction is not guaranteed to perfectly preserve every character, layout, table, or diagram. The application stores extracted stem and choice strings as received from the extraction model, but you must compare them with the source file before relying on them. OCR is especially error-prone.
- The model only imports an answer key when it identifies one explicitly in the source. If no key exists, it leaves the answer blank; use the **Generate explanation** action after submission to request an independent analysis. AI answers can be wrong or ambiguous and must be checked against trusted references.
- PDF text extraction may not preserve complex page layout. Diagrams are not currently embedded into the question display. A production-grade version should add page-image rendering, source-to-question review, and human approval before publishing.
- This is a self-hosted app, not a hosted public URL. To make it permanently available online, deploy the Docker app to a server/platform with persistent disk storage and HTTPS. Never expose your API key in frontend code.
- Authentication and per-user access control are not included. Do not upload identifiable patient information or confidential records to an untrusted deployment.
