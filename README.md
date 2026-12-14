# Risala — Transcribing and Exploring Handwritten Arabic Letters

**Risala** (رسالة, Arabic for *letter*) brings together the tools developed to transcribe and explore a corpus of handwritten letters, mostly in Algerian dialectal Arabic, exchanged between Algerian detainees of the Larzac internment camp and their relatives, and intercepted by the French administration in August and September 1961.

👉 **Live demo:** https://obtic-sorbonne.github.io/risala/

This repository accompanies the paper:

> Alrahabi, M., Benabdallah, R. & Debbech, O. (2026). *From Manuscripts to Data: A Multi-LLM Approach to Transcribing and Exploring Confiscated Letters from Larzac (1961)*. Submitted to DH2027.

The letters are sensitive personal data: **no image, transcription or metadata of the real corpus is published here**. All processing reported in the paper runs on local infrastructure, with open-weight models.

---

## Contents

```
risala/
├── input/                       # page images (not published; empty here)
├── scribe.html                  # Risala-Scribe: semi-automatic transcription interface
├── index.html                   # Risala: corpus exploration interface
├── output/
│   └── lettres_ar_demo.json     # fictitious demonstration corpus (140 invented letters)
├── scripts/
│   ├── extract_metadata_from_folder_names.py   # dates and places from folder names
│   └── excel_to_json.py             # validated spreadsheet → JSON for index.html
├── templates/
│   └── model_lettre.xml         # TEI encoding model (correspDesc)
├── start_risala.bat             # Windows launcher (local server + both interfaces)
├── LICENSE
└── README.md
```

---

## Workflow

```
Digitized pages (JPEG), one folder per envelope: ENV / CONT / DOC
        │
        ├── extract_metadata_from_folder_names.py → dates and places from folder names
        ▼
scribe.html — two local multimodal LLMs read each page (versions A and B),
              an LLM judge compares them, annotators evaluate blind and correct
        │
        ▼
validated spreadsheet (lettres.xlsx, not published)
        │
        ├── excel_to_json.py → output/lettres_ar.json
        ▼
index.html — navigation, full-text search, network, map, timeline, word cloud, clusters
```

---

## Risala-Scribe (`scribe.html`)

A single HTML file that runs in the browser; data are stored in the browser (IndexedDB).

- **Corpus**: load page images (envelope, content page or administrative document). Two generator models read each page with the same versioned prompt and return JSON (seven metadata fields and the transcription): versions **A** and **B**.
- **Evaluate**: the annotator compares A and B with the page image, with differing words highlighted (diacritics ignored), and chooses the closer version — blind, without the model names.
- **Adapt**: the chosen version is corrected until it matches the manuscript, then validated (*gold* data).
- **LLM judge**: a third model compares A and B, reading them in both orders to detect position bias.
- **Batches**: the administrator creates batch files for annotators, who import them, evaluate, and send back their results; inter-annotator agreement (Krippendorff's α) is computed in the **Analysis** tab.

### Local models (Ollama)

The models used in the paper run locally with [Ollama](https://ollama.com):

```bash
ollama pull qwen3-vl:8b-instruct     # generator 1
ollama pull gemma3:12b               # generator 2
ollama pull mistral-small3.2         # LLM judge
```

Allow the browser to call Ollama, then restart Ollama:

```powershell
# Windows (PowerShell)
setx OLLAMA_ORIGINS "*"
```

In Scribe, **Settings → Load a configuration** accepts a JSON file of this form (no key is needed for local models):

```json
{
  "kind": "models-config",
  "temperature": 0.1,
  "repeatPenalty": 1.1,
  "models": [
    {"role": "Generator", "provider": "ollama", "modelId": "qwen3-vl:8b-instruct"},
    {"role": "Generator", "provider": "ollama", "modelId": "gemma3:12b"},
    {"role": "Judge",     "provider": "ollama", "modelId": "mistral-small3.2"}
  ]
}
```

Other providers (OpenAI-compatible servers such as vLLM, or online APIs) can be configured in Settings. Configuration files saved from Scribe may contain API keys in clear text: keep them private and never commit them.

---

## Risala (`index.html`)

The exploration interface reads `output/lettres_ar.json`. When that file is absent — as in this repository — it shows the **fictitious demonstration corpus** `output/lettres_ar_demo.json`: invented names, places and texts, for testing only.

Tabs: Letters, Network, Map, Timeline, Word cloud, Clusters, and an optional conversational agent on the selected letters.

---

## Running locally

Both interfaces must be served over HTTP (not opened as `file://`):

```bash
python -m http.server 8888
# then open http://localhost:8888/index.html and http://localhost:8888/scribe.html
```

On Windows, double-click `start_risala.bat`.

### Scripts

```bash
pip install openpyxl
python scripts/extract_metadata_from_folder_names.py   # set ROOT_DIR at the top of the script
python scripts/excel_to_json.py             # reads lettres.xlsx, writes lettres_ar.json
```

---

## Data availability

The scanned letters, their transcriptions and the annotated spreadsheet are not included, for reasons of archival regulation and personal data protection. Researchers interested in the corpus may contact the authors.

## License
MIT © 2026 Motasem Alrahabi
