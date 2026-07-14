import os
import glob

import anthropic

from config import ConfigLoader
from redactor import DataRedactor
from zip_processor import ZipProcessor
from uploader import FileUploader


class Pipeline:
    """Orchestrates the full pipeline: zip extraction → redaction → upload → ID tracking."""

    def __init__(self):
        self._config    = ConfigLoader()
        self._redactor  = DataRedactor()
        self._processor = ZipProcessor(self._redactor)

    def run(self):
        os.makedirs(self._config.output_dir, exist_ok=True)

        # --- Step 1: Find all .zip files ---
        zip_files = glob.glob(os.path.join(self._config.zip_dir, "*.zip"))
        if not zip_files:
            print(f"No .zip files found in: {self._config.zip_dir}")
            return

        print(f"Found {len(zip_files)} .zip file(s) in: {self._config.zip_dir}\n")

        # --- Step 2: Process each .zip → .txt ---
        txt_files = []
        for zip_path in zip_files:
            zip_name = os.path.basename(zip_path)
            txt_name = os.path.splitext(zip_name)[0] + ".txt"
            txt_path = os.path.join(self._config.output_dir, txt_name)

            print(f"Processing: {zip_name}  →  {txt_name}")
            try:
                self._processor.process(zip_path, txt_path)
                txt_files.append(txt_path)
            except Exception as e:
                print(f"  [ERROR] Could not process '{zip_name}': {e}\n")

        # --- Step 3: Upload .txt files ---
        if not self._config.upload_enabled:
            print("Upload disabled in config.ini. Skipping upload step.")
            return

        if not self._config.api_key or self._config.api_key == "YOUR_API_KEY_HERE":
            print("\n[WARNING] API key not set in config.ini — skipping upload step.")
            print("          Set 'api_key' under [anthropic] to enable uploads.")
            return

        print(f"\n{'=' * 60}")
        print("Uploading .txt files ...")
        print(f"{'=' * 60}\n")

        uploader       = FileUploader(self._config.api_key)
        upload_results = []

        for txt_path in txt_files:
            txt_name = os.path.basename(txt_path)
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

        # --- Step 4: Save all file IDs ---
        if upload_results:
            uploader.save_ids(self._config.file_ids_output, upload_results)
            print(f"\n{len(upload_results)} file ID(s) saved to: '{self._config.file_ids_output}'")
        else:
            print("\nNo files were uploaded successfully.")


if __name__ == "__main__":
    Pipeline().run()
