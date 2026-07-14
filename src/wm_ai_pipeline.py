import os
import sys
import glob
import re
import json
from datetime import datetime

import anthropic

# Ensure src/ modules are importable when run from any location
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from config import ConfigLoader
from redactor import DataRedactor
from zip_processor import ZipProcessor
from uploader import FileUploader
from txt_parser import TxtParser
from service_scanner import ServiceScanner
from excel_generator import ExcelGenerator


class Pipeline:
    """Orchestrates the full pipeline: zip extraction → redaction → upload → ID tracking."""

    def __init__(self):
        self._config      = ConfigLoader()
        self._redactor    = DataRedactor()
        self._processor   = ZipProcessor(self._redactor,
                                         self._config.zip_included_extensions)
        self._parser      = TxtParser()
        self._scanner     = ServiceScanner()
        self._excel_gen   = ExcelGenerator()

    # ── Token count cache helpers ─────────────────────────────────────────────

    _CACHE_HEADER = "Token Count Cache"

    def _load_token_cache(self) -> dict:
        """
        Read the most recent 'Token Count Cache' block from uploaded_file_ids.txt.
        Returns a dict mapping txt_filename (e.g. 'KsErpCommon.txt') -> token_count (int).
        Returns an empty dict if the file does not exist or no cache block is found.
        """
        ids_path = self._config.file_ids_output
        if not os.path.isfile(ids_path):
            return {}

        with open(ids_path, encoding="utf-8") as fh:
            content = fh.read()

        # Find the LAST occurrence of the cache block header
        marker = f"[ {self._CACHE_HEADER} ]"
        last_pos = content.rfind(marker)
        if last_pos == -1:
            return {}

        cache: dict = {}
        for line in content[last_pos:].splitlines():
            line = line.strip()
            # Data lines look like: "KsErpCommon.txt    19121"
            if line.endswith(".txt") or ".txt " in line:
                parts = line.split()
                if len(parts) == 2 and parts[0].endswith(".txt"):
                    try:
                        cache[parts[0]] = int(parts[1])
                    except ValueError:
                        pass
        return cache

    def _save_token_cache(self, token_counts: dict) -> None:
        """
        Append an updated 'Token Count Cache' block to uploaded_file_ids.txt.
        token_counts maps package_name (no extension) -> int token count.
        Only entries with an integer count are written.
        """
        ids_path = self._config.file_ids_output
        os.makedirs(os.path.dirname(os.path.abspath(ids_path)), exist_ok=True)

        sep = "=" * 80
        marker = f"[ {self._CACHE_HEADER} ]"
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        lines = [
            f"\n{sep}",
            f"{marker}  (updated: {timestamp})",
            f"{sep}",
            f"{'TXT File':<45} {'Token Count'}",
            f"{'-' * 45} {'-' * 11}",
        ]
        for pkg_name, count in sorted(token_counts.items()):
            if isinstance(count, int):
                lines.append(f"{pkg_name + '.txt':<45} {count}")
        lines.append("")

        with open(ids_path, "a", encoding="utf-8") as fh:
            fh.write("\n".join(lines) + "\n")

        print(f"  Token count cache updated -> {ids_path}")

    # ── Main token counting method ────────────────────────────────────────────

    def _count_tokens_per_package(self, txt_files: list) -> dict:
        """
        Count tokens for each .txt package file using the Anthropic
        /v1/messages/count_tokens endpoint (no generation, no billing).

        Cached counts from uploaded_file_ids.txt are reused — the API is only
        called for packages whose token count is not yet cached.

        Returns a dict mapping package_name -> token_count (int or "" on error).
        """
        if not self._config.token_counting_enabled:
            print("  Token counting disabled in config.ini — skipping.")
            return {}

        api_key = self._config.api_key
        if not api_key or api_key == "YOUR_API_KEY_HERE":
            print("  [WARNING] API key not set — token counting skipped.")
            return {}

        # Load previously cached counts (keyed by "Package.txt")
        cache = self._load_token_cache()

        client        = anthropic.Anthropic(api_key=api_key,
                                            base_url=self._config.api_url)
        model         = self._config.token_counting_model
        system_msg    = self._config.token_counting_system_message
        prompt_prefix = self._config.token_counting_user_prompt_prefix
        max_chars     = self._config.token_counting_max_chars_per_chunk

        token_counts: dict = {}
        newly_counted: dict = {}

        print(f"\n  Counting tokens (model: {model}) ...")
        for txt_path in txt_files:
            txt_name = os.path.basename(txt_path)               # e.g. KsErpCommon.txt
            pkg_name = os.path.splitext(txt_name)[0]            # e.g. KsErpCommon

            # ── Use cached value if available ────────────────────────────────
            if txt_name in cache:
                token_counts[pkg_name] = cache[txt_name]
                print(f"    {pkg_name}: {cache[txt_name]:,} tokens  [cached]")
                continue

            # ── Call API for uncached packages ────────────────────────────────
            try:
                with open(txt_path, "r", encoding="utf-8", errors="replace") as fh:
                    file_text = fh.read()

                chunks = [file_text[i:i + max_chars]
                          for i in range(0, len(file_text), max_chars)]
                total_tokens = 0
                for chunk in chunks:
                    response = client.messages.count_tokens(
                        model=model,
                        system=system_msg,
                        messages=[{
                            "role":    "user",
                            "content": prompt_prefix + "\n\n" + chunk,
                        }],
                    )
                    total_tokens += response.input_tokens

                token_counts[pkg_name]  = total_tokens
                newly_counted[pkg_name] = total_tokens
                chunk_note = f" ({len(chunks)} chunks)" if len(chunks) > 1 else ""
                print(f"    {pkg_name}: {total_tokens:,} tokens{chunk_note}")
            except Exception as e:
                print(f"    [ERROR] {pkg_name}: {e}")
                token_counts[pkg_name] = ""

        # ── Persist any newly counted values to the cache ────────────────────
        if newly_counted:
            # Merge with existing cache so the saved block is always complete
            full_cache = {os.path.splitext(k)[0]: v for k, v in cache.items()}
            full_cache.update(newly_counted)
            self._save_token_cache(full_cache)

        return token_counts

    def _assign_interface_ids(self, rows: list) -> list:
        """
        Assign Interface IDs to every row, always starting fresh from INT_00001.

        IDs are assigned sequentially in the order rows are provided (which is
        already sorted by package/service name before this is called).
        The registry is updated on every run to reflect the current assignment.
        """
        for seq, row in enumerate(rows, start=1):
            row["Interface ID"] = f"INT_{seq:05d}"

        # Persist the current assignment to the registry for reference
        registry_path = self._config.interface_id_registry
        registry = {
            f"{r.get('FQN (Top-Level Service)', '')}::{r.get('Target / End Service', '')}": r["Interface ID"]
            for r in rows
        }
        os.makedirs(os.path.dirname(os.path.abspath(registry_path)), exist_ok=True)
        with open(registry_path, "w", encoding="utf-8") as fh:
            json.dump(registry, fh, indent=2)
        print(f"  Interface ID registry updated -> {registry_path}")

        return rows

    def _already_uploaded(self) -> set:
        """
        Parse the upload tracking file and return a set of .txt basenames
        that have already been uploaded in a previous session.
        """
        ids_path = self._config.file_ids_output
        uploaded = set()
        if not os.path.isfile(ids_path):
            return uploaded
        with open(ids_path, encoding="utf-8") as fh:
            for line in fh:
                # Data lines look like: "filename.txt   file_id   size"
                # Skip headers and separator lines
                stripped = line.strip()
                if stripped.endswith(".txt"):
                    parts = stripped.split()
                    if parts:
                        uploaded.add(parts[0])
        return uploaded

    def run(self):
        os.makedirs(self._config.output_dir, exist_ok=True)

        # ── Step 1: Find all .zip files ──────────────────────────────────────
        zip_files = glob.glob(os.path.join(self._config.zip_dir, "*.zip"))
        if not zip_files:
            print(f"No .zip files found in: {self._config.zip_dir}")
        else:
            print(f"Found {len(zip_files)} .zip file(s) in: {self._config.zip_dir}\n")

        # ── Step 2: Convert only NEW .zip files → .txt ───────────────────────
        # A .zip is "new" if its .txt does not exist yet, or the .zip is
        # newer than the existing .txt (i.e. the package was updated).
        newly_converted = []
        for zip_path in zip_files:
            zip_name = os.path.basename(zip_path)
            txt_name = os.path.splitext(zip_name)[0] + ".txt"
            txt_path = os.path.join(self._config.output_dir, txt_name)

            if (os.path.exists(txt_path) and
                    os.path.getmtime(txt_path) >= os.path.getmtime(zip_path)):
                print(f"  Skipping (already converted): {zip_name}")
                continue

            print(f"  Converting: {zip_name}  →  {txt_name}")
            try:
                self._processor.process(zip_path, txt_path)
                newly_converted.append(txt_path)
                print(f"    [OK]")
            except Exception as e:
                print(f"    [ERROR] {e}")

        if newly_converted:
            print(f"\n  {len(newly_converted)} new file(s) converted.\n")
        elif zip_files:
            print(f"\n  No new .zip files to convert.\n")

        # ── Step 3: Scan ALL .txt files and regenerate Excel ─────────────────
        # Always uses every .txt in output_dir (new + existing) so the Excel
        # register is always complete and up to date.
        all_txt_files = sorted(glob.glob(os.path.join(self._config.output_dir, "*.txt")))

        if not all_txt_files:
            print("No .txt files found — Excel not generated.")
        else:
            print(f"{'=' * 60}")
            print("Scanning services and generating Excel ...")
            print(f"{'=' * 60}\n")

            all_virtual_files: dict = {}
            for txt_path in all_txt_files:
                pkg_name = os.path.splitext(os.path.basename(txt_path))[0]
                print(f"  Parsing: {os.path.basename(txt_path)}")
                virtual_files = self._parser.parse(txt_path)
                # Prefix every virtual path with the package name so that
                # _parse_service_path() can extract the real package directory
                # (e.g.  "KsErpItemMasterMessaging/ns/KS/ERP/.../node.ndf")
                prefixed = {f"{pkg_name}/{vpath}": content
                            for vpath, content in virtual_files.items()}
                all_virtual_files.update(prefixed)
                print(f"    -> {len(virtual_files)} virtual file(s) loaded")

            rows = self._scanner.scan(
                all_virtual_files,
                self._config.source_system_overrides,
                source_rules=self._config.source_system_rules,
                target_rules=self._config.target_system_rules,
                source_default=self._config.source_system_default,
                target_default=self._config.target_system_default,
            )
            print(f"\n  Found {len(rows)} integration row(s).\n")

            if rows:
                rows = self._assign_interface_ids(rows)

                # Sort rows by Interface ID (numeric ascending: INT_00001, INT_00002, ...)
                def _id_sort_key(r):
                    iid = r.get("Interface ID", "")
                    try:
                        return int(iid.split("_")[-1])
                    except (ValueError, IndexError):
                        return 0
                rows.sort(key=_id_sort_key)

                # ── Token counting: sum across all dependent packages per row ──
                token_counts = self._count_tokens_per_package(all_txt_files)
                for row in rows:
                    dep_str = row.get("Dependent Package(s)", "")
                    pkgs = [p.strip() for p in dep_str.split(",") if p.strip()]
                    total = sum(token_counts[p] for p in pkgs
                                if isinstance(token_counts.get(p), int))
                    row["Token Count"] = total if total else ""
                # Build timestamped filename: wm_register_YYYYMMDD_HHMMSS.xlsx
                timestamp  = datetime.now().strftime("%Y%m%d_%H%M%S")
                base       = os.path.splitext(self._config.excel_output)[0]
                excel_path = f"{base}_{timestamp}.xlsx"
                self._excel_gen.write(rows, excel_path)
            else:
                print("  No top-level services found — Excel not generated.")

        # ── Step 4: Upload only NEWLY converted .txt files ───────────────────
        if not newly_converted:
            print("No new .txt files to upload — upload step skipped.")
            return

        if not self._config.upload_enabled:
            print("Upload disabled in config.ini — skipping upload step.")
            return

        if not self._config.api_key or self._config.api_key == "YOUR_API_KEY_HERE":
            print("\n[WARNING] API key not set in config.ini — skipping upload step.")
            print("          Set 'api_key' under [anthropic] to enable uploads.")
            return

        already_uploaded = self._already_uploaded()

        print(f"\n{'=' * 60}")
        print("Uploading new .txt files ...")
        print(f"{'=' * 60}\n")

        uploader       = FileUploader(self._config.api_key, self._config.api_url)
        upload_results = []

        for txt_path in newly_converted:
            txt_name = os.path.basename(txt_path)

            if txt_name in already_uploaded:
                print(f"  Already uploaded: {txt_name} — skipping.")
                continue

            try:
                print(f"  Uploading: {txt_name} ...", end=" ", flush=True)
                result = uploader.upload(txt_path)
                upload_results.append(result)
                print(f"[OK]  File ID: {result['file_id']}")

            except anthropic.AuthenticationError:
                print("[FAILED] Invalid API key. Check config.ini.")
                break
            except anthropic.RateLimitError:
                print("[FAILED] Rate limit hit. Please wait and retry.")
                break
            except Exception as e:
                print(f"[FAILED] {e}")

        # ── Step 5: Save new file IDs ─────────────────────────────────────────
        if upload_results:
            uploader.save_ids(self._config.file_ids_output, upload_results)
            print(f"\n{len(upload_results)} file ID(s) saved to: '{self._config.file_ids_output}'")
        else:
            print("\nNo new files were uploaded.")


if __name__ == "__main__":
    Pipeline().run()
