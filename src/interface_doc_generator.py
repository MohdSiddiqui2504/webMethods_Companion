"""
interface_doc_generator.py
--------------------------
Reads per-interface bundle file IDs (produced by interface_bundler.py),
calls the Anthropic Messages API with a comprehensive prompt containing ALL
register metadata, and writes a complete 12-section design document
as both .txt (markdown) and .docx (Word).

Run:
    python src/interface_doc_generator.py                        # all interfaces
    python src/interface_doc_generator.py --interface INT_00003  # single interface
    python src/interface_doc_generator.py --regenerate           # overwrite existing
"""

import os
import re
import sys
import time
import argparse
import importlib.util
from datetime import datetime

import anthropic

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from config import ConfigLoader
from interface_bundler import find_latest_register, read_register, load_bundle_ids


# ── Prompt builder ──────────────────────────────────────────────────────────

_SYSTEM_PROMPT = """\
You are an expert webMethods Integration Server architect and technical writer.
You produce complete, structured Interface Design Documents that are accurate,
detailed, and suitable for both technical review and platform migration.
Always base your analysis strictly on the provided service definitions and metadata.
Never invent details not present in the source files.\
"""

_DOC_STRUCTURE = """\
Generate a COMPLETE DESIGN DOCUMENT with exactly these 12 sections.
Use markdown formatting: # for H1, ## for H2, ### for H3, tables, bullet lists, and fenced code blocks.

TITLE LINE:     COMPLETE DESIGN DOCUMENT
SERVICE LINE:   {fqn}
TYPE LINE:      webMethods Integration Server — {pattern}

## Metadata Table
Two-column table with ALL fields from the INTEGRATION REGISTER METADATA block above.

# 1. Overview
## 1.1 Service Purpose
Full business purpose and end-to-end description of what this integration does.
## 1.2 Service Description from Source
Verbatim developer description text found in the node.ndf comment/description field.
## 1.3 High-Level Flow Summary
Numbered bullet list of every step in the flow at a high level, including service names called and key variables.

# 2. Service Signature
## 2.1 Input Parameters
Table: Parameter | Type | Description. "None" if no inputs defined.
## 2.2 Output Parameters
Table: Parameter | Type | Description. "None" if no outputs defined.
## 2.3 Service Configuration
Table: Property | Value — covering: Service Type, Stateless, Audit Level, Retry Max, Circuit Breaker, HTTP Methods, Caching, Pipeline Cleanup, Input/Output Validation.

# 3. Detailed Flow Logic
Introduction paragraph describing the overall structure (TRY/CATCH, SEQUENCE blocks etc.).
Then for each step (### 3.N Step N — StepName):
  - What service/built-in is called
  - Input parameters mapped
  - Output variables captured
  - Any business logic or conditions
  - A detail table where relevant (Attribute | Value | Notes)

# 4. Data Models
For each document type used (input, output, published, subscribed):
## 4.N DocumentType FQN
Intro sentence. Then table: Field Name | Type | Java Type | Description — every field including nested records.

# 5. Dependent Services — Complete Reference
For each custom service in the call chain (not pub.* built-ins):
## 5.N Package.namespace:ServiceName
Intro: Package, Service Type.
### 5.N.1 Signature
Table: Direction | Parameter | Type | Document Type
### 5.N.2 Implementation Notes / Internal Flow Steps
Bullet list of what the service does internally.

# 6. Built-in System Services Used
Table: Service | Description — for every pub.* or wm.* service invoked anywhere in the integration chain.

# 7. Pipeline Variable Lifecycle
Table: Variable | Type | Lifecycle (Created/Modified/Deleted) | Step — tracking all pipeline variables from creation to cleanup.

# 8. Error Handling Strategy
For each error-handling mechanism found:
## 8.N Error Scenario Name
Table: Attribute | Detail — covering: Trigger, Action, Service Called, Result/Outcome.

# 9. Configuration Requirements for Deployment
For each configurable item (file paths, FTP/HTTP endpoints, credentials, connection aliases):
## 9.N Config Item Name
Table: Parameter | Requirement | Notes.
Include a JSON/XML example of expected input format if relevant.

# 10. Platform Migration / Rebuild Guide
## 10.1 Core Logic to Implement
Numbered list of platform-agnostic implementation steps.
## 10.2 Key Business Rules
Bullet list of all business rules, conditions, and data transformation rules.
## 10.3 Package Dependencies Summary
Table: Component | Package | Type/Notes

# 11. Sequence Diagram
Descriptive paragraph plus an ASCII text sequence diagram showing the full message flow between all participants (caller → services → external systems).

# 12. Appendix — Flow Control Structure
Intro sentence. Then an indented ASCII-art tree showing the complete nested FLOW/SEQUENCE/BRANCH/INVOKE/MAP structure with EXIT conditions.

End with: — End of Design Document —\
"""


_FLOW_PROMPT = """\
Generate a COMPLETE DESIGN DOCUMENT with exactly these 12 sections.
Use markdown formatting: # for H1, ## for H2, ### for H3, tables, bullet lists, and fenced code blocks.

TITLE LINE:     COMPLETE DESIGN DOCUMENT
SERVICE LINE:   {fqn}
TYPE LINE:      webMethods Integration Server — {pattern}

## Metadata Table
Two-column table with ALL fields from the INTEGRATION REGISTER METADATA block above.

# 1. Overview
## 1.1 Service Purpose
Full business purpose and end-to-end description of what this integration does.
## 1.2 Service Description from Source
Verbatim developer description text found in the node.ndf comment/description field.
## 1.3 High-Level Flow Summary
Numbered bullet list of every step in the flow at a high level, including service names called and key variables.

# 2. Service Signature
## 2.1 Input Parameters
Table: Parameter | Type | Description. "None" if no inputs defined.
## 2.2 Output Parameters
Table: Parameter | Type | Description. "None" if no outputs defined.
## 2.3 Service Configuration
Table: Property | Value — covering: Service Type, Stateless, Audit Level, Retry Max, Circuit Breaker, HTTP Methods, Caching, Pipeline Cleanup, Input/Output Validation.

# 3. Detailed Flow Logic
Introduction paragraph describing the overall structure (TRY/CATCH, SEQUENCE blocks etc.).
Then for each step (### 3.N Step N — StepName):
  - What service/built-in is called
  - Input parameters mapped
  - Output variables captured
  - Any business logic or conditions
  - A detail table where relevant (Attribute | Value | Notes)

# 4. Data Models
NOTE: Data model definitions are provided in a separate file and will be merged in the final document.
Write a placeholder: "See merged data model section."

# 5. Dependent Services — Complete Reference
For each custom service in the call chain (not pub.* built-ins):
## 5.N Package.namespace:ServiceName
Intro: Package, Service Type.
### 5.N.1 Signature
Table: Direction | Parameter | Type | Document Type
### 5.N.2 Implementation Notes / Internal Flow Steps
Bullet list of what the service does internally.

# 6. Built-in System Services Used
Table: Service | Description — for every pub.* or wm.* service invoked anywhere in the integration chain.

# 7. Pipeline Variable Lifecycle
Table: Variable | Type | Lifecycle (Created/Modified/Deleted) | Step — tracking all pipeline variables from creation to cleanup.

# 8. Error Handling Strategy
For each error-handling mechanism found:
## 8.N Error Scenario Name
Table: Attribute | Detail — covering: Trigger, Action, Service Called, Result/Outcome.

# 9. Configuration Requirements for Deployment
For each configurable item (file paths, FTP/HTTP endpoints, credentials, connection aliases):
## 9.N Config Item Name
Table: Parameter | Requirement | Notes.
Include a JSON/XML example of expected input format if relevant.

# 10. Platform Migration / Rebuild Guide
## 10.1 Core Logic to Implement
Numbered list of platform-agnostic implementation steps.
## 10.2 Key Business Rules
Bullet list of all business rules, conditions, and data transformation rules.
## 10.3 Package Dependencies Summary
Table: Component | Package | Type/Notes

# 11. Sequence Diagram
Descriptive paragraph plus an ASCII text sequence diagram showing the full message flow between all participants (caller -> services -> external systems).

# 12. Appendix — Flow Control Structure
Intro sentence. Then an indented ASCII-art tree showing the complete nested FLOW/SEQUENCE/BRANCH/INVOKE/MAP structure with EXIT conditions.

End with: — End of Design Document —\
"""

_DOCS_PROMPT = """\
Analyse the document type definition files provided and generate ONLY Section 4 of the Interface Design Document.

SERVICE: {fqn}

# 4. Data Models
For each document type defined in the provided files (input, output, published, subscribed):
## 4.N DocumentType FQN
Intro sentence describing the document type's purpose.
Then a table: Field Name | Type | Java Type | Description — every field including nested records (expand all nested structures).

Be exhaustive — include every field defined in every document type file provided.
End with: — End of Section 4 —\
"""

_MERGE_PROMPT = """\
You are merging two partial analyses of the same webMethods integration into a single, complete Interface Design Document.

PART A below is the main document covering Sections 1-3 and 5-12 (Section 4 is a placeholder).
PART B below contains Section 4 (Data Models) generated from the document type definition files.

Your task:
1. Output the complete document exactly as in PART A.
2. Replace the Section 4 placeholder with the complete Section 4 content from PART B.
3. Do NOT change any other section.
4. Preserve all markdown formatting.
5. End with: — End of Design Document —

=== PART A (Main Document) ===
{flow_response}

=== PART B (Data Models — Section 4) ===
{docs_response}

Now produce the merged, final 12-section document:\
"""


def build_prompt(row: dict) -> str:
    fqn     = row.get("FQN (Top-Level Service)", "")
    pattern = row.get("Integration Pattern", "")
    return _DOC_STRUCTURE.format(fqn=fqn, pattern=pattern)


def _build_flow_prompt(row: dict) -> str:
    fqn     = row.get("FQN (Top-Level Service)", "")
    pattern = row.get("Integration Pattern", "")
    return _FLOW_PROMPT.format(fqn=fqn, pattern=pattern)


def _build_docs_prompt(row: dict) -> str:
    fqn = row.get("FQN (Top-Level Service)", "")
    return _DOCS_PROMPT.format(fqn=fqn)


# ── Anthropic API calls ──────────────────────────────────────────────────────

def _invoke(client: anthropic.Anthropic, cfg: ConfigLoader,
            messages: list, max_retries: int, retry_delay: int) -> str:
    """Inner retry loop — shared by call_api and call_api_split."""
    for attempt in range(1, max_retries + 1):
        try:
            response = client.beta.messages.create(
                model=cfg.doc_generator_model,
                max_tokens=cfg.doc_generator_max_tokens,
                system=_SYSTEM_PROMPT,
                messages=messages,
                betas=["files-api-2025-04-14"],
            )
            return "\n\n".join(
                block.text for block in response.content if hasattr(block, "text")
            )
        except anthropic.RateLimitError:
            if attempt == max_retries:
                raise
            print(f"    [RATE LIMIT] Waiting {retry_delay}s before retry "
                  f"({attempt}/{max_retries}) ...")
            time.sleep(retry_delay)


def call_api(cfg: ConfigLoader, file_id: str, row: dict,
             max_retries: int = 5, retry_delay: int = 60) -> str:
    """Single-bundle path: one API call with the combined bundle file."""
    client = anthropic.Anthropic(api_key=cfg.api_key, base_url=cfg.api_url)
    messages = [{"role": "user", "content": [
        {"type": "document", "source": {"type": "file", "file_id": file_id}},
        {"type": "text",     "text": build_prompt(row)},
    ]}]
    return _invoke(client, cfg, messages, max_retries, retry_delay)


def call_api_split(cfg: ConfigLoader, flow_file_id: str, docs_file_id: str,
                   row: dict, max_retries: int = 5, retry_delay: int = 60) -> str:
    """
    Split-bundle path: 3 API calls.
      Call 1 — flow files  -> sections 1-3, 5-12 (section 4 placeholder)
      Call 2 — doc files   -> section 4 only
      Call 3 — merge both  -> final 12-section document (text only, no file)
    """
    client = anthropic.Anthropic(api_key=cfg.api_key, base_url=cfg.api_url)

    # Call 1 — Flow analysis
    print("    [Split 1/3] Analysing flow files ...")
    flow_response = _invoke(client, cfg, [{"role": "user", "content": [
        {"type": "document", "source": {"type": "file", "file_id": flow_file_id}},
        {"type": "text",     "text": _build_flow_prompt(row)},
    ]}], max_retries, retry_delay)

    # Call 2 — Data models
    print("    [Split 2/3] Analysing data model files ...")
    docs_response = _invoke(client, cfg, [{"role": "user", "content": [
        {"type": "document", "source": {"type": "file", "file_id": docs_file_id}},
        {"type": "text",     "text": _build_docs_prompt(row)},
    ]}], max_retries, retry_delay)

    # Call 3 — Merge (text only, no file attachment needed)
    print("    [Split 3/3] Merging into final document ...")
    merge_prompt = _MERGE_PROMPT.format(
        flow_response=flow_response,
        docs_response=docs_response,
    )
    # Use standard messages.create (no files-api beta needed for text-only call)
    for attempt in range(1, max_retries + 1):
        try:
            response = client.messages.create(
                model=cfg.doc_generator_model,
                max_tokens=cfg.doc_generator_max_tokens,
                system=_SYSTEM_PROMPT,
                messages=[{"role": "user", "content": merge_prompt}],
            )
            return "\n\n".join(
                block.text for block in response.content if hasattr(block, "text")
            )
        except anthropic.RateLimitError:
            if attempt == max_retries:
                raise
            print(f"    [RATE LIMIT] Waiting {retry_delay}s before retry "
                  f"({attempt}/{max_retries}) ...")
            time.sleep(retry_delay)


# ── Markdown → .docx conversion ─────────────────────────────────────────────

def _strip_md(text: str) -> str:
    text = re.sub(r'\*\*(.+?)\*\*', r'\1', text)
    text = re.sub(r'\*(.+?)\*',     r'\1', text)
    text = re.sub(r'`(.+?)`',       r'\1', text)
    text = re.sub(r'\[(.+?)\]\(.+?\)', r'\1', text)
    return text.strip()


def parse_markdown_to_sections(text: str) -> list:
    """Parse markdown into doc_generator section blocks."""
    lines      = text.splitlines()
    sections   = []
    cur_section = {"heading": "Overview", "content": []}
    i = 0

    while i < len(lines):
        raw     = lines[i]
        stripped = raw.rstrip()

        if stripped.startswith("# "):
            if cur_section["content"] or cur_section["heading"] != "Overview":
                sections.append(cur_section)
            cur_section = {"heading": _strip_md(stripped[2:].strip()), "content": []}
            i += 1; continue

        if stripped.startswith("## "):
            cur_section["content"].append(
                {"type": "heading2", "text": _strip_md(stripped[3:].strip())})
            i += 1; continue

        if stripped.startswith("### ") or stripped.startswith("#### "):
            cur_section["content"].append(
                {"type": "heading3", "text": _strip_md(stripped.lstrip("#").strip())})
            i += 1; continue

        if stripped.startswith("```"):
            code_lines = []
            i += 1
            while i < len(lines) and not lines[i].rstrip().startswith("```"):
                code_lines.append(lines[i])
                i += 1
            i += 1
            code_text = "\n".join(code_lines)
            if code_text.strip():
                cur_section["content"].append({"type": "code", "text": code_text})
            continue

        if re.match(r'^[-*_]{3,}\s*$', stripped):
            cur_section["content"].append({"type": "divider"})
            i += 1; continue

        if stripped.startswith("> "):
            cur_section["content"].append(
                {"type": "note", "text": _strip_md(stripped[2:].strip())})
            i += 1; continue

        if stripped.startswith("|"):
            table_lines = [stripped]
            i += 1
            while i < len(lines) and lines[i].rstrip().startswith("|"):
                table_lines.append(lines[i].rstrip())
                i += 1
            if len(table_lines) >= 2:
                headers = [_strip_md(c.strip())
                           for c in table_lines[0].strip("|").split("|") if c.strip()]
                data_rows = []
                for tl in table_lines[2:]:
                    cells = [_strip_md(c.strip()) for c in tl.strip("|").split("|")]
                    while len(cells) < len(headers):
                        cells.append("")
                    data_rows.append(cells[:len(headers)])
                if headers:
                    n         = len(headers)
                    w         = round(8.0 / n, 2)
                    col_widths = [w] * (n - 1) + [round(8.0 - w * (n - 1), 2)]
                    cur_section["content"].append({
                        "type": "table", "headers": headers,
                        "rows": data_rows, "col_widths": col_widths,
                    })
            continue

        bullet_m = re.match(r'^(\s*)[-*+]\s+(.+)', raw)
        if bullet_m:
            cur_section["content"].append({
                "type": "bullet",
                "text": _strip_md(bullet_m.group(2).strip()),
                "level": 1 if len(bullet_m.group(1)) >= 2 else 0,
            })
            i += 1; continue

        num_m = re.match(r'^\s*\d+[.)]\s+(.+)', stripped)
        if num_m:
            cur_section["content"].append(
                {"type": "bullet", "text": _strip_md(num_m.group(1).strip()), "level": 0})
            i += 1; continue

        if not stripped:
            if cur_section["content"] and cur_section["content"][-1].get("type") != "spacer":
                cur_section["content"].append({"type": "spacer"})
            i += 1; continue

        bold   = bool(re.match(r'^\*\*.+\*\*\s*$', stripped))
        italic = bool(re.match(r'^\*[^*].+\*\s*$', stripped))
        cur_section["content"].append({
            "type": "paragraph", "text": _strip_md(stripped),
            "bold": bold, "italic": italic,
        })
        i += 1

    if cur_section["content"] or cur_section["heading"] != "Overview":
        sections.append(cur_section)

    return sections or [{"heading": "Content",
                         "content": [{"type": "paragraph", "text": text.strip()}]}]


def convert_to_docx(txt_path: str, docx_path: str, row: dict, doc_gen_dir: str) -> None:
    """Load doc_generator.py from src/ and call build_document() to write the .docx."""
    dg_path = os.path.join(doc_gen_dir, "doc_generator.py")
    if not os.path.isfile(dg_path):
        raise FileNotFoundError(f"doc_generator.py not found at: {dg_path}")

    spec = importlib.util.spec_from_file_location("doc_generator", dg_path)
    dg   = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(dg)                         # type: ignore[union-attr]

    with open(txt_path, encoding="utf-8") as fh:
        md_text = fh.read()

    iid     = row.get("Interface ID", "")
    fqn     = row.get("FQN (Top-Level Service)", "")
    target  = row.get("Target / End Service", "")
    pattern = row.get("Integration Pattern", "")
    source  = row.get("Source System", "")

    document_data = {
        "title":    "Interface Design Document",
        "service":  fqn,
        "subtitle": f"webMethods Integration — {pattern}",
        "metadata": [
            ("Interface ID",         iid),
            ("Source System",        source),
            ("Top-Level Service",    fqn),
            ("Target / End Service", target),
            ("Integration Pattern",  pattern),
            ("Protocol(s)",          row.get("Protocol(s)", "")),
            ("Dependent Package(s)", row.get("Dependent Package(s)", "")),
            ("Audit Level",          row.get("Audit Level", "")),
            ("Retry Max",            row.get("Retry Max", "")),
            ("Circuit Breaker",      row.get("Circuit Breaker", "")),
            ("Generated",            datetime.now().strftime("%d %B %Y")),
        ],
        "sections": parse_markdown_to_sections(md_text),
    }

    dg.build_document(document_data, docx_path)


# ── Main ────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Generate Interface Design Documents from interface bundles."
    )
    parser.add_argument("--interface",
                        help="Generate only this Interface ID (e.g. INT_00003).")
    parser.add_argument("--regenerate", action="store_true",
                        help="Overwrite existing .docx files.")
    args = parser.parse_args()

    cfg = ConfigLoader()

    # ── Validate ──────────────────────────────────────────────────────────
    if not cfg.api_key or cfg.api_key == "YOUR_API_KEY_HERE":
        print("[ERROR] api_key not set in config.ini.")
        sys.exit(1)

    # ── Find latest register ───────────────────────────────────────────────
    register_path = find_latest_register(cfg.wm_register_file)
    if not register_path:
        print(f"[ERROR] Register not found: {cfg.wm_register_file}")
        sys.exit(1)

    rows = read_register(register_path)

    # CLI --interface flag takes priority; otherwise use config interface_ids
    if args.interface:
        rows = [r for r in rows if r.get("Interface ID") == args.interface]
        if not rows:
            print(f"[ERROR] Interface ID '{args.interface}' not found.")
            sys.exit(1)
    else:
        allowed = cfg.doc_generator_interface_ids   # empty list = All
        if allowed:
            rows = [r for r in rows if r.get("Interface ID") in allowed]
            print(f"Processing {len(rows)} interface(s) from config: {', '.join(allowed)}\n")

    # ── Load bundle file IDs ───────────────────────────────────────────────
    bundle_ids = load_bundle_ids(cfg.interface_bundle_ids)
    if not bundle_ids:
        print("[ERROR] No bundle file IDs found.")
        print("        Run interface_bundler.py first to create and upload bundles.")
        sys.exit(1)

    design_dir  = cfg.interface_design_doc_dir
    doc_gen_dir = os.path.dirname(os.path.abspath(__file__))
    os.makedirs(design_dir, exist_ok=True)

    print(f"Register  : {register_path}")
    print(f"Bundles   : {cfg.interface_bundle_ids}")
    print(f"Output    : {design_dir}")
    print(f"Model     : {cfg.doc_generator_model}  |  Max tokens: {cfg.doc_generator_max_tokens}\n")

    generated, skipped, failed = 0, 0, 0

    for row in rows:
        iid     = row.get("Interface ID", "")
        top_fqn = row.get("FQN (Top-Level Service)", "")
        if not iid:
            continue

        print(f"  [{iid}]  {top_fqn}")

        # ── Check output already exists ───────────────────────────────────
        docx_path = os.path.join(design_dir, f"{iid}_Design.docx")
        if os.path.isfile(docx_path) and not args.regenerate:
            print(f"    [SKIP] Already exists: {docx_path}")
            skipped += 1
            continue

        # ── Resolve bundle file ID(s) ──────────────────────────────────────
        bundle_info = bundle_ids.get(iid)
        if not bundle_info:
            print(f"    [WARN] No bundle file ID for {iid} — run interface_bundler.py first.")
            failed += 1
            continue

        bundle_type = bundle_info.get("type", "single")
        if bundle_type == "split":
            print(f"    Flow ID : {bundle_info['flow_id']}")
            print(f"    Docs ID : {bundle_info['docs_id']}")
        else:
            print(f"    File ID : {bundle_info['file_id']}")

        # ── Call Claude ───────────────────────────────────────────────────
        try:
            if bundle_type == "split":
                response_text = call_api_split(
                    cfg, bundle_info["flow_id"], bundle_info["docs_id"], row)
            else:
                print("    Calling API ...")
                response_text = call_api(cfg, bundle_info["file_id"], row)
        except anthropic.AuthenticationError:
            print("    [ERROR] Invalid API key.")
            sys.exit(1)
        except anthropic.APIStatusError as exc:
            print(f"    [ERROR] API error ({exc.status_code}): {exc.message}")
            failed += 1
            continue
        except Exception as exc:
            print(f"    [ERROR] {exc}")
            failed += 1
            continue

        # ── Save .txt ─────────────────────────────────────────────────────
        txt_path = os.path.join(design_dir, f"{iid}_Design.txt")
        with open(txt_path, "w", encoding="utf-8") as fh:
            fh.write(response_text)
        print(f"    Saved   : {txt_path}")

        # ── Convert to .docx ──────────────────────────────────────────────
        try:
            convert_to_docx(txt_path, docx_path, row, doc_gen_dir)
            print(f"    Saved   : {docx_path}")
            generated += 1
        except FileNotFoundError as exc:
            print(f"    [WARN] .docx skipped: {exc}")
            generated += 1
        except Exception as exc:
            print(f"    [WARN] .docx failed: {exc}")
            generated += 1

    print(f"\n{'=' * 60}")
    print(f"Generated: {generated}  |  Skipped: {skipped}  |  Failed: {failed}")
    print(f"Output directory: {design_dir}")
    print(f"{'=' * 60}\n")


if __name__ == "__main__":
    main()
