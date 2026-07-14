# wM AI Documentation Solution — User Guide

## Overview

This solution automates the documentation of webMethods Integration Server packages. It scans `.zip` package files, analyses service flows, generates an Excel integration register, and produces complete Interface Design Documents using the Claude AI API.

The tool runs as three sequential scripts:

| Step | Script | Purpose |
|------|--------|---------|
| 1 | `wm_ai_pipeline.py` | Scan packages → generate Excel register |
| 2 | `interface_bundler.py` | Build per-interface bundles → upload to Anthropic |
| 3 | `interface_doc_generator.py` | Generate design documents (.txt + .docx) |

An optional utility is also included:

| Script | Purpose |
|--------|---------|
| `delete_uploaded_files.py` | Delete uploaded files from Anthropic to free storage |

---

## First-Time Setup

### 1. Install Python

Requires Python 3.10 or later — [python.org](https://python.org)

### 2. Install Dependencies

```
pip install anthropic openpyxl python-docx
```

### 3. Configure `config.ini`

Update all paths and your Anthropic API key before running. See the [Configuration](#configuration) section below.

---

## Execution — Step by Step

### Step 1 — Run the Pipeline

Scans all `.zip` packages and generates the Excel integration register.

```
cd "C:\path\to\solutions"
python src/wm_ai_pipeline.py
```

**Re-run when:** zip packages change or new packages are added.

---

### Step 2 — Build and Upload Interface Bundles

Extracts only the service files relevant to each interface and uploads them to Anthropic.

```
python src/interface_bundler.py
```

**Options:**

| Flag | Description |
|------|-------------|
| `--interface INT_xxxxx` | Process a single interface only |
| `--reupload` | Force re-upload even if a bundle already exists |

**Re-run when:** new interfaces are added, or `--reupload` is needed.

Bundles are skipped automatically if a valid file ID already exists in `bundle_file_ids.txt`.

---

### Step 3 — Generate Interface Design Documents

Calls Claude AI with each interface bundle and writes `.txt` and `.docx` design documents.

```
python src/interface_doc_generator.py
```

**Options:**

| Flag | Description |
|------|-------------|
| `--interface INT_xxxxx` | Generate a single interface only |
| `--regenerate` | Overwrite existing `.docx` files |

**Re-run when:** you want to regenerate documents. Existing `.docx` files are skipped unless `--regenerate` is passed.

---

### Step 4 (Optional) — Delete Uploaded Files

Removes all files uploaded to Anthropic and cleans the tracking file.

```
python src/delete_uploaded_files.py
```

Run this after document generation is complete to avoid Anthropic storage costs. If you delete files manually from the Anthropic console, the tracking file is cleaned automatically the next time this script runs.

---

## Testing a Single Interface

To test end-to-end on one interface before processing everything:

```
python src/interface_bundler.py --interface INT_00001
python src/interface_doc_generator.py --interface INT_00001
```

---

## What Each Script Does

### `wm_ai_pipeline.py`

| Step | Description |
|------|-------------|
| 1 | Scans `zip_dir` for all `.zip` files |
| 2 | Extracts supported file types from every folder inside each `.zip` |
| 3 | Redacts all sensitive and confidential data |
| 4 | Consolidates content into one structured `.txt` file per package |
| 5 | Scans all services and traces end-to-end call chains |
| 6 | Detects integration patterns (Request-Response, Publish-Subscribe, Scheduler, Fire-and-Forget) |
| 7 | Generates a dated Excel register (`wm_register_YYYYMMDD_HHMMSS.xlsx`) — one row per integration path |
| 8 | Assigns stable Interface IDs (`INT_xxxxx`) persisted in `interface_id_registry.json` |
| 9 | Counts tokens per package via the Anthropic token-counting API (free); cached to avoid redundant calls |
| 10 | Uploads newly converted `.txt` files to the Anthropic Files API |
| 11 | Records file IDs and token counts in the upload tracking file |

### `interface_bundler.py`

For each interface in the register:

1. Resolves the full call chain (top-level service → all dependent services)
2. Extracts only the relevant service files (flow.xml, node.ndf) and document type definitions
3. Builds a text bundle prepended with integration metadata from the register
4. If the combined bundle exceeds `max_bundle_chars` (default 3 M chars ≈ 750 K tokens), splits into two files:
   - `INT_xxxxx_flow.txt` — flow and service files
   - `INT_xxxxx_docs.txt` — document type definitions
5. Uploads the bundle(s) to Anthropic and records the file ID(s) in `bundle_file_ids.txt`

### `interface_doc_generator.py`

For each interface:

1. Reads the register row (FQN, pattern, metadata)
2. Looks up the bundle file ID(s) from `bundle_file_ids.txt`
3. Calls Claude AI:
   - **Single bundle** — one API call with the combined bundle
   - **Split bundle** — three API calls: flow analysis → data model analysis → merge into final document
4. Saves the response as `INT_xxxxx_Design.txt`
5. Converts the markdown to a styled Word document `INT_xxxxx_Design.docx`

---

## Output Files

### Excel Register — `wM_register/wm_register_YYYYMMDD_HHMMSS.xlsx`

One row per end-to-end integration path.

| Column | Description |
|--------|-------------|
| **Interface ID** | Stable unique identifier (`INT_xxxxx`) |
| **Source Package** | webMethods package containing the entry-point service |
| **Source Service** | Name of the top-level (entry-point) service |
| **FQN (Top-Level Service)** | Fully-qualified name (`Namespace:ServiceName`) |
| **Protocol(s)** | Communication protocols detected (HTTP/REST, JMS, SOAP, FTP, etc.) |
| **Integration Pattern** | Request-Response, Publish-Subscribe, Fire-and-Forget, or Scheduler |
| **Pattern Description** | Plain-English description of the integration pattern |
| **HTTP Methods** | Applicable HTTP verbs (GET, POST, PUT, DELETE, etc.) |
| **Internal Call Chain** | Full ordered chain of internal service calls from entry to leaf |
| **End-to-End Flow Description** | Narrative description built from flow step names across the full chain |
| **Target / End Service** | Fully-qualified name of the final leaf service |
| **Target System** | Target external system or platform |
| **Dependent Package(s)** | Comma-separated list of packages involved in this integration |
| **Audit Level** | Configured audit level on the service |
| **Retry Max** | Maximum retry count configured on the service |
| **Circuit Breaker** | Circuit breaker configuration, if present |
| **Token Count** | Total token count across all dependent packages |

#### Row Colour Coding

| Pattern | Colour |
|---------|--------|
| Publish-Subscribe | Green (`E2F0D9`) |
| Request-Response | Light blue (`DAEEF3`) |
| Fire-and-Forget | Light orange (`FCE4D6`) |
| Scheduler | Light pink (`EAD1DC`) |

#### Pub/Sub Expansion

When a publisher has multiple subscribers, the register contains **one row per subscriber** — giving an independent view of each end-to-end integration path.

---

### Design Documents — `interfaceDesignDoc/`

| File | Description |
|------|-------------|
| `INT_xxxxx_Design.txt` | Raw AI response in markdown format |
| `INT_xxxxx_Design.docx` | Styled Word document with title page, headings, tables, and code blocks |

Each document contains 12 sections:

1. Overview (service purpose, description, high-level flow)
2. Service Signature (inputs, outputs, configuration)
3. Detailed Flow Logic (step-by-step analysis)
4. Data Models (all document types with field-level detail)
5. Dependent Services (complete reference for every service in the call chain)
6. Built-in System Services Used
7. Pipeline Variable Lifecycle
8. Error Handling Strategy
9. Configuration Requirements for Deployment
10. Platform Migration / Rebuild Guide
11. Sequence Diagram
12. Appendix — Flow Control Structure

---

### Bundle Tracking — `interfaceDesignDoc/bundle_file_ids.txt`

Records Anthropic file IDs for each uploaded bundle. Used by the doc generator to retrieve bundles without re-uploading.

```
INT_00001  single  file_011CYjBWTBpFxQkSxCHEh5KL
INT_00014  flow    file_011CZ4WtNj5Yi1eicDZosyth
INT_00014  docs    file_011CZ4qtN2NQkGAnWZDjSios
```

---

### Upload Tracking — `output_fileID/uploaded_file_ids.txt`

Records all package `.txt` files uploaded to Anthropic and their token counts.

```
================================================================================
Upload Session : 2026-03-04 10:30:00
Total Uploaded : 2 file(s)
================================================================================
TXT File                               File ID                             Size (bytes)
-------------------------------------- ----------------------------------- ------------
KsErpItemMaster.txt                    file_011CYjBWTBpFxQkSxCHEh5KL      22570
KsErpItemMasterMessaging.txt           file_011CYjBWWDsfa1dj41hYcB6V      15432

================================================================================
[ Token Count Cache ]  (updated: 2026-03-11 23:45:00)
================================================================================
TXT File                               Token Count
-------------------------------------- -----------
KsErpItemMaster.txt                    6985
KsErpItemMasterMessaging.txt           36319
```

---

## Configuration

All settings are managed in `config.ini` — no code changes are required.

### `[paths]`

| Setting | Description |
|---------|-------------|
| `zip_dir` | Folder containing input `.zip` files |
| `output_dir` | Folder where consolidated `.txt` files are saved |
| `file_ids_output` | Path to the upload tracking file |
| `excel_output` | Base path for the Excel register (timestamp appended automatically) |
| `interface_id_registry` | Path to the JSON file storing stable Interface ID mappings |

### `[anthropic]`

| Setting | Description |
|---------|-------------|
| `api_key` | Your Anthropic API key |
| `api_url` | Anthropic API base URL (default: `https://api.anthropic.com`) |
| `upload_enabled` | Set to `false` to skip uploading (default: `true`) |

### `[doc_generator]`

| Setting | Description |
|---------|-------------|
| `wm_register_file` | Full path to the specific dated register file to use |
| `interface_design_doc` | Folder where design documents are saved |
| `interface_bundle_dir` | Folder where bundle `.txt` files are staged |
| `interface_bundle_ids` | Path to the bundle file IDs tracking file |
| `model` | Claude model for document generation (default: `claude-sonnet-4-6`) |
| `max_tokens` | Maximum tokens for the AI response (default: `16000`) |
| `max_bundle_chars` | Bundle size threshold before splitting into flow + docs files (default: `3000000`) |
| `interface_ids` | Comma-separated list of Interface IDs to process, or `All` (default: `All`) |

### `[source_systems]`

Optional manual overrides for source system detection per package.

```ini
[source_systems]
PackageName = System Label
```

Leave empty to rely entirely on the automatic detection rules.

### `[detection_priority]`

Controls the order of source and target system detection rules.

| Setting | Description |
|---------|-------------|
| `source_system_rules` | Ordered list of source detection rules |
| `source_system_default` | Fallback when no rule matches (default: `webMethods IS`) |
| `target_system_rules` | Ordered list of target detection rules |
| `target_system_default` | Fallback when no rule matches (default: `Internal / IS Pipeline`) |

Available source rules: `manual_override`, `scheduler`, `comment_parsing`, `http_methods`, `sap_adapter`, `keyword_patterns`

Available target rules: `url_endpoint`, `keyword_patterns`

### `[zip_processor]`

| Setting | Description |
|---------|-------------|
| `included_extensions` | Comma-separated file extensions to extract (default: `.xml, .ndf, .idf, .dsp, .rel`) |

### `[token_counting]`

| Setting | Description |
|---------|-------------|
| `enabled` | Set to `false` to skip token counting (default: `true`) |
| `model` | Model to count tokens against (default: `claude-sonnet-4-6`) |
| `system_message` | System prompt used when counting tokens |
| `user_prompt_prefix` | Text prepended to file content in the user message |
| `max_chars_per_chunk` | Max characters per API request — reduce if you encounter 413 errors (default: `400000`) |

---

## Supported File Types

| Extension | What it contains | Included by default |
|-----------|------------------|---------------------|
| `.xml` | `flow.xml` service flow logic and trigger definitions | Yes |
| `.ndf` | Service node definitions — I/O signatures, audit/retry config | Yes |
| `.idf` | Document and IS type definitions | Yes |
| `.dsp` | Document structure definitions | Yes |
| `.rel` | Package relationship / release info | Yes |
| `.config` | Application config files | Yes |
| `.properties` | Configuration properties | Yes |
| `.java` | Java adapter source code | No |
| `.groovy` | Groovy scripts | No |
| `.json` | JSON schemas / data files | No |
| `.yaml` / `.yml` | OpenAPI / configuration specs | No |
| `.sql` | SQL queries | No |

To add or remove extensions, edit `included_extensions` in `config.ini` under `[zip_processor]`, then delete the affected `.txt` files in `wM_files/` so they are re-converted on the next run.

---

## Data Security and Redaction

All sensitive data is automatically replaced with `[REDACTED]` before content is written or uploaded.

| Category | What is detected |
|----------|-----------------|
| **Credentials** | Passwords, API keys, access tokens, encryption keys, bearer tokens, PEM private keys |
| **PII** | Email addresses, phone numbers, Social Security Numbers, credit card numbers |
| **Infrastructure** | Private IP addresses (`192.168.x.x`, `10.x.x.x`, `172.16-31.x.x`) |

---

## Project Structure

```
solutions/
├── config.ini                      All configuration settings
├── README.md                       This document
│
├── src/
│   ├── wm_ai_pipeline.py           Step 1 — Pipeline orchestrator
│   ├── interface_bundler.py        Step 2 — Per-interface bundle builder and uploader
│   ├── interface_doc_generator.py  Step 3 — AI design document generator
│   ├── delete_uploaded_files.py    Utility — Delete uploaded Anthropic files
│   ├── doc_generator.py            Word document builder (used by Step 3)
│   ├── config.py                   Config loader (shared by all scripts)
│   ├── redactor.py                 Sensitive data redaction
│   ├── zip_processor.py            ZIP extraction and consolidation
│   ├── txt_parser.py               Consolidated .txt file parser
│   ├── service_scanner.py          webMethods service scanner and flow analyser
│   ├── excel_generator.py          Excel register writer
│   └── uploader.py                 Anthropic file upload handler
│
├── zipFiles/                       Place input .zip files here
├── wM_files/                       Consolidated .txt files (one per package)
├── wM_register/                    Excel register and interface_id_registry.json
├── output_fileID/                  Upload tracking file (uploaded_file_ids.txt)
└── interfaceDesignDoc/             Design documents and bundle tracking
    ├── bundles/                    Staged bundle .txt files
    ├── bundle_file_ids.txt         Anthropic file IDs for each interface bundle
    ├── INT_xxxxx_Design.txt        Raw AI response (markdown)
    └── INT_xxxxx_Design.docx       Styled Word design document
```

---

## Requirements

- Windows OS
- Python 3.10 or later
- Internet access (for Anthropic API calls)
- A valid Anthropic API key

---

*For any issues or enhancement requests, please contact your solution administrator.*
