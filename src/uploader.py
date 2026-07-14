import os
from datetime import datetime

import anthropic

SEPARATOR = "=" * 80


class FileUploader:
    """Uploads text files to the AI platform and records the returned file IDs."""

    def __init__(self, api_key: str, api_url: str = "https://api.anthropic.com"):
        self._client = anthropic.Anthropic(api_key=api_key, base_url=api_url)

    def upload(self, txt_path: str) -> dict:
        """Upload a single .txt file.

        Returns:
            dict with filename, file_id, size_bytes, created_at
        """
        txt_name = os.path.basename(txt_path)
        with open(txt_path, "rb") as f:
            uploaded = self._client.beta.files.upload(
                file=(txt_name, f, "text/plain"),
            )
        return {
            "filename"  : txt_name,
            "file_id"   : uploaded.id,
            "size_bytes": uploaded.size_bytes,
            "created_at": uploaded.created_at,
        }

    def save_ids(self, ids_file: str, upload_results: list):
        """Append all upload results (file IDs) to the tracking file."""
        os.makedirs(os.path.dirname(ids_file) or ".", exist_ok=True)

        with open(ids_file, "a", encoding="utf-8") as f:
            f.write(f"\n{SEPARATOR}\n")
            f.write(f"Upload Session : {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
            f.write(f"Total Uploaded : {len(upload_results)} file(s)\n")
            f.write(f"{SEPARATOR}\n")
            f.write(f"{'TXT File':<45} {'File ID':<35} {'Size (bytes)'}\n")
            f.write(f"{'-' * 45} {'-' * 35} {'-' * 12}\n")
            for r in upload_results:
                f.write(f"{r['filename']:<45} {r['file_id']:<35} {r['size_bytes']}\n")
            f.write("\n")
