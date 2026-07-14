import zipfile
import os

from redactor import DataRedactor

SEPARATOR = "=" * 80


class ZipProcessor:
    """Extracts supported files from a .zip archive and writes consolidated, redacted output."""

    SUPPORTED_EXTENSIONS = {
        ".xml", ".java", ".lib", ".ndf", ".config",
        ".properties", ".yaml", ".yml", ".json",
        ".txt", ".sh", ".bat", ".html", ".css",
        ".js", ".ts", ".sql", ".py", ".groovy",
        ".idf", ".rel", ".dsp",
    }

    def __init__(self, redactor: DataRedactor):
        self._redactor = redactor

    def process(self, input_zip: str, output_txt: str) -> int:
        """Extract all supported files from input_zip into a single output_txt.

        Returns:
            Number of files successfully written.
        """
        files_written  = 0
        files_skipped  = 0
        total_redacted = 0

        with zipfile.ZipFile(input_zip, "r") as zf:
            target_files = [
                entry for entry in zf.namelist()
                if not entry.endswith("/")
                and os.path.splitext(entry)[1].lower() in self.SUPPORTED_EXTENSIONS
            ]

            print(f"  Found {len(target_files)} matching file(s).")

            with open(output_txt, "w", encoding="utf-8") as out_file:
                for entry in target_files:
                    try:
                        with zf.open(entry) as f:
                            content = f.read().decode("utf-8", errors="replace")

                        content, redaction_count = self._redactor.redact(content)
                        total_redacted += redaction_count

                        redact_note = f"  [{redaction_count} item(s) redacted]" if redaction_count else ""

                        out_file.write(f"\n{SEPARATOR}\n")
                        out_file.write(f"FILE: {entry}{redact_note}\n")
                        out_file.write(f"{SEPARATOR}\n\n")
                        out_file.write(content)
                        out_file.write("\n")

                        files_written += 1
                        flag = f"  ({redaction_count} redacted)" if redaction_count else ""
                        print(f"    [OK]   {entry}{flag}")

                    except Exception as e:
                        files_skipped += 1
                        print(f"    [SKIP] {entry} — {e}")

        print(
            f"  Done. {files_written} written, {files_skipped} skipped, "
            f"{total_redacted} sensitive item(s) redacted → '{os.path.basename(output_txt)}'\n"
        )
        return files_written
