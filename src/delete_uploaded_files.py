"""
delete_uploaded_files.py
Reads all Anthropic file IDs from the upload tracking file, deletes them via
DELETE https://api.anthropic.com/v1/files/{file_id}, then removes the deleted
entries (file ID rows and token count rows) from the tracking file.
"""

import os
import re

import anthropic

from config import ConfigLoader

_SEP = re.compile(r'^={40,}\s*$')
_DIV = re.compile(r'^-{20,}')
_DATA = re.compile(r'^\S+\.txt\s+')


def read_file_ids(ids_path: str) -> list[tuple[str, str]]:
    """Return list of (file_id, filename) from upload session blocks."""
    if not os.path.isfile(ids_path):
        print(f"Tracking file not found: {ids_path}")
        return []

    entries = []
    with open(ids_path, encoding="utf-8") as fh:
        for line in fh:
            # Upload data lines: "PackageName.txt   file_xxxx   12345"
            m = re.match(r'^(\S+\.txt)\s+(file_[A-Za-z0-9]+)\s+\d+', line.strip())
            if m:
                entries.append((m.group(2), m.group(1)))   # (file_id, filename)
    return entries


def cleanup_tracking_file(ids_path: str, deleted_ids: set, deleted_names: set) -> None:
    """Remove deleted file entries and empty section blocks from the tracking file."""
    with open(ids_path, encoding="utf-8") as fh:
        lines = fh.readlines()

    # Pass 1 — strip individual lines for deleted entries
    filtered = []
    for line in lines:
        s = line.strip()
        # Upload session data line containing a deleted file ID
        if any(fid in s for fid in deleted_ids):
            continue
        # Token count data line for a deleted filename: "Name.txt   12345"
        m = re.match(r'^(\S+\.txt)\s+\d+\s*$', s)
        if m and m.group(1) in deleted_names:
            continue
        filtered.append(line)

    # Pass 2 — drop section blocks that now have no data rows
    result = []
    i, n = 0, len(filtered)

    while i < n:
        line = filtered[i]

        if _SEP.match(line.strip()):
            # Collect opening separator + header lines + closing separator
            block = [line]
            i += 1
            while i < n and not _SEP.match(filtered[i].strip()):
                block.append(filtered[i])
                i += 1
            if i < n:
                block.append(filtered[i])   # closing separator
                i += 1

            # Collect column header + divider line
            while i < n and not _DIV.match(filtered[i].strip()) and not _SEP.match(filtered[i].strip()):
                block.append(filtered[i])
                i += 1
            if i < n and _DIV.match(filtered[i].strip()):
                block.append(filtered[i])   # divider
                i += 1

            # Collect remaining lines until next separator (the data rows)
            data_lines = []
            while i < n and not _SEP.match(filtered[i].strip()):
                data_lines.append(filtered[i])
                i += 1

            # Keep block only if at least one data row remains
            if any(_DATA.match(dl.strip()) for dl in data_lines):
                result.extend(block)
                result.extend(data_lines)
            # else: entire block dropped (session or cache with no remaining entries)
        else:
            result.append(line)
            i += 1

    # Strip excessive blank lines at the end
    content = "".join(result).rstrip("\n") + "\n"
    with open(ids_path, "w", encoding="utf-8") as fh:
        fh.write(content)

    print(f"  Tracking file updated -> {ids_path}")


def main():
    cfg    = ConfigLoader()
    client = anthropic.Anthropic(api_key=cfg.api_key, base_url=cfg.api_url)

    entries = read_file_ids(cfg.file_ids_output)
    if not entries:
        print("No file IDs found — nothing to delete.")
        return

    print(f"Found {len(entries)} file ID(s) to delete.\n")

    deleted_ids   = set()
    deleted_names = set()
    failed        = 0

    for file_id, filename in entries:
        try:
            client.beta.files.delete(file_id)
            print(f"  [DELETED]   {file_id}  ({filename})")
            deleted_ids.add(file_id)
            deleted_names.add(filename)
        except anthropic.NotFoundError:
            print(f"  [NOT FOUND] {file_id}  (already deleted — will still clean up)")
            deleted_ids.add(file_id)
            deleted_names.add(filename)
        except anthropic.AuthenticationError:
            print("  [ERROR] Invalid API key. Check config.ini.")
            break
        except Exception as e:
            print(f"  [ERROR]     {file_id}: {e}")
            failed += 1

    print(f"\nDeleted: {len(deleted_ids)}  |  Failed: {failed}\n")

    if deleted_ids:
        cleanup_tracking_file(cfg.file_ids_output, deleted_ids, deleted_names)


if __name__ == "__main__":
    main()
