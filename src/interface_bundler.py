"""
interface_bundler.py
--------------------
For each interface row in the wm_register Excel, extracts only the relevant
webMethods service files (flow.xml, node.ndf, document type definitions)
from the converted .txt package files, writes focused bundle file(s),
then uploads them to the Anthropic Files API.

If the combined bundle exceeds max_bundle_chars (config), it is split into:
  INT_xxxxx_flow.txt  — metadata + service files (always fits)
  INT_xxxxx_docs.txt  — document type definitions (sent in a separate API call)

Run:
    python src/interface_bundler.py                        # all interfaces
    python src/interface_bundler.py --interface INT_00003  # single interface
    python src/interface_bundler.py --reupload             # force re-upload all
"""

import os
import re
import sys
import glob
import argparse

import anthropic
import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from config import ConfigLoader
from txt_parser import TxtParser


# ── FQN ↔ virtual-path helpers ─────────────────────────────────────────────

def fqn_to_fragment(fqn: str) -> str:
    """
    Convert a webMethods FQN to the virtual-path fragment used for matching.
    FQN "namespace.parts:ServiceName" -> "/ns/namespace/parts/ServiceName/"
    """
    if ":" not in fqn:
        return ""
    ns, svc = fqn.rsplit(":", 1)
    return f"/ns/{ns.replace('.', '/')}/{svc}/"


def get_service_files(fqn: str, virtual_files: dict) -> dict:
    """Return all virtual files whose normalised path contains the FQN fragment."""
    fragment = fqn_to_fragment(fqn)
    if not fragment:
        return {}
    return {
        path: content
        for path, content in virtual_files.items()
        if fragment in path.replace("\\", "/")
    }


# ── Call-chain discovery ────────────────────────────────────────────────────

def discover_fqns(virtual_files: dict) -> set:
    """Discover all service FQNs by scanning node.ndf paths in virtual_files."""
    fqns = set()
    for path in virtual_files:
        norm = path.replace("\\", "/")
        if not norm.endswith("/node.ndf"):
            continue
        parts = norm.split("/")
        if "ns" not in parts:
            continue
        ns_idx   = parts.index("ns")
        ns_parts = parts[ns_idx + 1:-1]
        if len(ns_parts) < 2:
            continue
        fqns.add(f"{'.'.join(ns_parts[:-1])}:{ns_parts[-1]}")
    return fqns


def extract_invoked_fqns(flow_content: str, known_fqns: set) -> list:
    """Extract INVOKE service calls that exist in the known FQN set."""
    invoked = re.findall(r'<INVOKE\s+service="([^"]+)"', flow_content, re.IGNORECASE)
    return [f for f in invoked if f in known_fqns]


def trace_chain(start_fqn: str, virtual_files: dict, known_fqns: set,
                visited: frozenset = frozenset(), depth: int = 0) -> list:
    """DFS call-chain trace from start_fqn. Returns ordered list of FQNs."""
    if start_fqn in visited or depth > 15:
        return [start_fqn]
    visited = visited | {start_fqn}

    flow_content = ""
    for path, content in get_service_files(start_fqn, virtual_files).items():
        if path.replace("\\", "/").endswith("/flow.xml"):
            flow_content = content
            break

    result = [start_fqn]
    for callee in extract_invoked_fqns(flow_content, known_fqns):
        result.extend(trace_chain(callee, virtual_files, known_fqns, visited, depth + 1))
    return result


def find_trigger_files(virtual_files: dict) -> dict:
    """Return virtual files that live under a /trigger/ or /triggers/ directory."""
    return {
        path: content
        for path, content in virtual_files.items()
        if "/trigger/" in path.replace("\\", "/") or "/triggers/" in path.replace("\\", "/")
    }


def find_doc_type_files(virtual_files: dict) -> dict:
    """Return document/record definition files (.rec, .dsp, /doc/, /document/ dirs)."""
    result = {}
    for path, content in virtual_files.items():
        norm = path.replace("\\", "/")
        in_doc_dir  = any(seg in norm for seg in ("/doc/", "/document/", "/documents/"))
        is_rec_file = any(norm.endswith(ext) for ext in (".rec", ".dsp"))
        if in_doc_dir or is_rec_file:
            result[path] = content
    return result


# ── Excel helpers ───────────────────────────────────────────────────────────

def find_latest_register(base_path: str) -> str:
    """Return the most recently written register Excel (timestamped or exact path)."""
    base       = os.path.splitext(base_path)[0]
    candidates = sorted(glob.glob(f"{base}_*.xlsx"), reverse=True)
    if candidates:
        return candidates[0]
    return base_path if os.path.isfile(base_path) else ""


def read_register(excel_path: str) -> list:
    """Read all INT_xxxxx rows from the Integration Register sheet."""
    try:
        wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    except PermissionError:
        raise PermissionError(f"Register is open in Excel — close it first: {excel_path}")

    ws      = wb["Integration Register"]
    headers = {cell.column: str(cell.value).strip()
               for cell in ws[3] if cell.value is not None}

    rows = []
    for row in ws.iter_rows(min_row=4, values_only=False):
        data = {headers[c.column]: (str(c.value).strip() if c.value is not None else "")
                for c in row if c.column in headers}
        if data.get("Interface ID", "").startswith("INT_"):
            rows.append(data)
    wb.close()
    return rows


# ── Bundle file ID tracking ─────────────────────────────────────────────────

def load_bundle_ids(ids_path: str) -> dict:
    """
    Return {interface_id: bundle_info} from the bundle tracking file.

    bundle_info is one of:
        {"type": "single", "file_id": "file_xxx"}
        {"type": "split",  "flow_id": "file_xxx", "docs_id": "file_xxx"}
    """
    raw = {}
    if not os.path.isfile(ids_path):
        return {}

    with open(ids_path, encoding="utf-8") as fh:
        for line in fh:
            parts = line.strip().split()
            if len(parts) == 2 and parts[0].startswith("INT_") and parts[1].startswith("file_"):
                # Legacy format: "INT_xxxxx  file_xxx"
                raw.setdefault(parts[0], {})["single"] = parts[1]
            elif len(parts) == 3 and parts[0].startswith("INT_"):
                # New format: "INT_xxxxx  single|flow|docs  file_xxx"
                raw.setdefault(parts[0], {})[parts[1]] = parts[2]

    result = {}
    for iid, data in raw.items():
        if "single" in data:
            result[iid] = {"type": "single", "file_id": data["single"]}
        elif "flow" in data:
            result[iid] = {"type": "split",
                           "flow_id": data["flow"],
                           "docs_id": data.get("docs")}
    return result


def save_bundle_ids(ids_path: str, new_entries: dict) -> None:
    """
    Append new bundle entries to the tracking file.
    new_entries: {iid: {"type": "single"|"split", ...}}
    """
    os.makedirs(os.path.dirname(os.path.abspath(ids_path)), exist_ok=True)
    with open(ids_path, "a", encoding="utf-8") as fh:
        for iid, info in sorted(new_entries.items()):
            if info["type"] == "single":
                fh.write(f"{iid:<20} single  {info['file_id']}\n")
            else:
                fh.write(f"{iid:<20} flow    {info['flow_id']}\n")
                if info.get("docs_id"):
                    fh.write(f"{iid:<20} docs    {info['docs_id']}\n")


# ── Metadata header ─────────────────────────────────────────────────────────

_META_FIELDS = [
    "Interface ID", "Source Package", "Source Service", "Source System",
    "FQN (Top-Level Service)", "Protocol(s)", "Integration Pattern",
    "Pattern Description", "HTTP Methods", "Internal Call Chain",
    "End-to-End Flow Description", "Target / End Service", "Target System",
    "Target Endpoint", "Dependent Package(s)", "Audit Level",
    "Retry Max", "Circuit Breaker",
]


def build_metadata_header(row: dict) -> str:
    lines = ["=" * 70, "INTEGRATION REGISTER METADATA", "=" * 70]
    for field in _META_FIELDS:
        val_lines = str(row.get(field, "")).splitlines()
        lines.append(f"{field + ':':<35} {val_lines[0] if val_lines else ''}")
        for extra in val_lines[1:]:
            lines.append(f"{'':35} {extra}")
    lines.append("=" * 70)
    return "\n".join(lines)


# ── Core bundler ────────────────────────────────────────────────────────────

def _file_section(path: str, content: str) -> str:
    sep = "=" * 70
    return f"\n{sep}\n=== {path} ===\n{sep}\n{content}"


class InterfaceBundler:

    def __init__(self, cfg: ConfigLoader):
        self._cfg      = cfg
        self._parser   = TxtParser()
        self._client   = anthropic.Anthropic(api_key=cfg.api_key, base_url=cfg.api_url)
        self._max_chars = cfg.doc_generator_max_bundle_chars

    def _load_vfiles_for_packages(self, packages: list) -> dict:
        """Parse .txt files for the given package names -> merged virtual_files dict."""
        all_vfiles = {}
        for pkg in packages:
            txt_path = os.path.join(self._cfg.output_dir, f"{pkg}.txt")
            if not os.path.isfile(txt_path):
                print(f"      [WARN] No .txt for package: {pkg}")
                continue
            vfiles = self._parser.parse(txt_path)
            all_vfiles.update({f"{pkg}/{vp}": c for vp, c in vfiles.items()})
        return all_vfiles

    def build_bundle(self, row: dict, virtual_files: dict) -> tuple:
        """
        Build the interface bundle(s) from register row + virtual files.

        Returns (flow_text, docs_text) where:
          - flow_text : metadata header + service files (always present)
          - docs_text : doc type definitions, or None if combined fits within limit
        """
        top_fqn    = row.get("FQN (Top-Level Service)", "")
        target_fqn = row.get("Target / End Service", "")
        pattern    = row.get("Integration Pattern", "")

        flow_parts = [build_metadata_header(row)]
        docs_parts = []
        seen       = set()

        def _add(parts_list: list, vfiles_subset: dict) -> None:
            for path, content in vfiles_subset.items():
                if path not in seen:
                    parts_list.append(_file_section(path, content))
                    seen.add(path)

        if top_fqn:
            known_fqns = discover_fqns(virtual_files)

            # Trace full call chain (publisher + subscriber for Pub/Sub)
            chain = trace_chain(top_fqn, virtual_files, known_fqns)
            if target_fqn and target_fqn != top_fqn and target_fqn in known_fqns:
                sub_chain = trace_chain(target_fqn, virtual_files, known_fqns)
                seen_fqns = set(chain)
                chain += [f for f in sub_chain if f not in seen_fqns]

            for fqn in chain:
                _add(flow_parts, get_service_files(fqn, virtual_files))

            if "Publish" in pattern:
                _add(flow_parts, find_trigger_files(virtual_files))

        # Doc types always built separately first
        _add(docs_parts, find_doc_type_files(virtual_files))

        flow_text = "\n".join(flow_parts)
        docs_text = "\n".join(docs_parts) if docs_parts else None

        # If combined fits within limit, merge into a single bundle
        docs_len = len(docs_text) if docs_text else 0
        if len(flow_text) + docs_len <= self._max_chars:
            combined = (flow_text + "\n" + docs_text) if docs_text else flow_text
            return combined, None

        # Combined too large — check if flow alone also exceeds limit
        if len(flow_text) > self._max_chars:
            print(f"      [WARN] Flow bundle exceeds limit "
                  f"({len(flow_text):,} chars). Truncating to {self._max_chars:,}.")
            flow_text = flow_text[:self._max_chars]
            return flow_text, None

        # Split: flow stays as-is, docs go into a second upload
        return flow_text, docs_text

    def _upload(self, path: str, filename: str) -> str:
        """Upload a single bundle file and return its file_id."""
        with open(path, "rb") as fh:
            uploaded = self._client.beta.files.upload(
                file=(filename, fh, "text/plain"),
            )
        return uploaded.id

    def run(self, filter_interface: str = None, reupload: bool = False) -> None:
        cfg = self._cfg

        register_path = find_latest_register(cfg.wm_register_file)
        if not register_path:
            print(f"[ERROR] Register not found: {cfg.wm_register_file}")
            sys.exit(1)

        print(f"Register : {register_path}")
        rows = read_register(register_path)
        print(f"Rows     : {len(rows)}\n")

        # Apply interface filter (CLI takes priority over config)
        if filter_interface:
            rows = [r for r in rows if r.get("Interface ID") == filter_interface]
            if not rows:
                print(f"[ERROR] Interface ID '{filter_interface}' not found.")
                sys.exit(1)
        else:
            allowed = cfg.doc_generator_interface_ids
            if allowed:
                rows = [r for r in rows if r.get("Interface ID") in allowed]
                print(f"Processing {len(rows)} interface(s): {', '.join(allowed)}\n")

        bundle_dir      = cfg.interface_bundle_dir
        bundle_ids_path = cfg.interface_bundle_ids
        os.makedirs(bundle_dir, exist_ok=True)

        existing_ids = {} if reupload else load_bundle_ids(bundle_ids_path)
        new_ids      = {}

        for row in rows:
            iid     = row.get("Interface ID", "")
            top_fqn = row.get("FQN (Top-Level Service)", "")
            if not iid:
                continue

            print(f"  [{iid}]  {top_fqn}")

            if iid in existing_ids:
                info = existing_ids[iid]
                if info["type"] == "single":
                    print(f"    [SKIP] Already uploaded: {info['file_id']}")
                else:
                    print(f"    [SKIP] Already uploaded (split): "
                          f"flow={info['flow_id']}  docs={info.get('docs_id')}")
                continue

            dep_pkgs = [p.strip() for p in row.get("Dependent Package(s)", "").split(",")
                        if p.strip()]
            if not dep_pkgs:
                print("    [WARN] No dependent packages — skipping.")
                continue

            vfiles = self._load_vfiles_for_packages(dep_pkgs)
            if not vfiles:
                print("    [WARN] No virtual files loaded — skipping.")
                continue

            flow_text, docs_text = self.build_bundle(row, vfiles)

            try:
                if docs_text is None:
                    # ── Single bundle ─────────────────────────────────────
                    bundle_path = os.path.join(bundle_dir, f"{iid}.txt")
                    with open(bundle_path, "w", encoding="utf-8") as fh:
                        fh.write(flow_text)
                    size_kb = os.path.getsize(bundle_path) / 1024
                    print(f"    Bundle : {bundle_path}  ({size_kb:.1f} KB)")

                    file_id = self._upload(bundle_path, f"{iid}.txt")
                    print(f"    Upload : {file_id}")
                    new_ids[iid] = {"type": "single", "file_id": file_id}

                else:
                    # ── Split bundle ──────────────────────────────────────
                    flow_path = os.path.join(bundle_dir, f"{iid}_flow.txt")
                    docs_path = os.path.join(bundle_dir, f"{iid}_docs.txt")

                    with open(flow_path, "w", encoding="utf-8") as fh:
                        fh.write(flow_text)
                    with open(docs_path, "w", encoding="utf-8") as fh:
                        fh.write(docs_text)

                    print(f"    Bundle (flow) : {flow_path}  "
                          f"({os.path.getsize(flow_path)/1024:.1f} KB)")
                    print(f"    Bundle (docs) : {docs_path}  "
                          f"({os.path.getsize(docs_path)/1024:.1f} KB)")

                    flow_id = self._upload(flow_path, f"{iid}_flow.txt")
                    docs_id = self._upload(docs_path, f"{iid}_docs.txt")
                    print(f"    Upload (flow) : {flow_id}")
                    print(f"    Upload (docs) : {docs_id}")
                    new_ids[iid] = {"type": "split", "flow_id": flow_id, "docs_id": docs_id}

            except anthropic.AuthenticationError:
                print("    [ERROR] Invalid API key.")
                break
            except Exception as exc:
                print(f"    [ERROR] Upload failed: {exc}")

        if new_ids:
            save_bundle_ids(bundle_ids_path, new_ids)
            print(f"\n  {len(new_ids)} bundle(s) uploaded -> {bundle_ids_path}")
        else:
            print("\n  No new bundles uploaded.")


# ── Entry point ─────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Bundle and upload per-interface webMethods context files to Anthropic."
    )
    parser.add_argument("--interface",
                        help="Process only this Interface ID (e.g. INT_00003).")
    parser.add_argument("--reupload", action="store_true",
                        help="Force re-bundle and re-upload even if already uploaded.")
    args = parser.parse_args()

    bundler = InterfaceBundler(ConfigLoader())
    bundler.run(filter_interface=args.interface, reupload=args.reupload)


if __name__ == "__main__":
    main()
