# Academic Abstract Document Service

FastAPI service that accepts the abstract JSON from n8n plus the original institutional PDF as a visual/structural reference, then creates an editable DOCX.

## Important limitation
The supplied source is a PDF, not an editable Word template. This service reconstructs the form layout (institution heading, team/class table, four project sections and page-two administrative fields). It does not edit the original PDF in place and cannot promise pixel-perfect reproduction of its logo, fonts or spacing.

## Endpoints
- `GET /health`
- `POST /generate/abstract-docx`

Multipart fields:
- `template`: source PDF (binary file)
- `payload`: JSON string
- `output_format`: `docx` (default) or `pdf`

Example payload:
```json
{
  "abstract": {
    "title": "Project title",
    "sections": [
      {"heading":"2. Relevance and Brief overview of Area of Project","text":"Section text","evidence_ids":["E1"]},
      {"heading":"3. Overview of Literature currently available","text":"Literature review","evidence_ids":["E1"]},
      {"heading":"4. References","text":"References","evidence_ids":["E1"]}
    ],
    "keywords": []
  },
  "template_spec": {"keywords_required": false},
  "team_members": "",
  "roll_numbers": "",
  "class_name": "S7-CSE-C",
  "literature_link": ""
}
```

## Run locally
```bash
python -m venv .venv
# Windows: .venv\Scripts\activate
# macOS/Linux: source .venv/bin/activate
pip install -r requirements.txt
uvicorn app.main:app --reload --host 0.0.0.0 --port 8000
```
Open `http://localhost:8000/docs`.

## Deploy
Deploy this folder as a Docker web service on Render (or another host that supports Docker). After deployment, verify `/health`.

## n8n HTTP Request node
- Method: `POST`
- URL: `https://YOUR-SERVICE-HOST/generate/abstract-docx`
- Body Content Type: `Form-Data`
- `template`: parameter type **n8n Binary File**, input binary field name `template`
- `payload`: parameter type **Form Data / Text**, value:
```javascript
{{ JSON.stringify({
  abstract: $json.abstract,
  template_spec: $json.template_spec,
  team_members: "",
  roll_numbers: "",
  class_name: "S7-CSE-C",
  literature_link: ""
}) }}
```
- `output_format`: text value `docx`
- Response Format: **File**
- Output binary field: `data`

Use the real deployed HTTPS URL; do not leave a placeholder URL. This starter has no API-key authentication; add authentication before using with sensitive documents.

## PDF conversion
DOCX output is supported directly. PDF output requires LibreOffice installed in the deployment image; the included lightweight Dockerfile does not install it. Use DOCX first, then add LibreOffice to the Docker image when ready to enable PDF conversion.
