import re


class TxtParser:
    """
    Parses a consolidated .txt file (produced by ZipProcessor) back into
    individual virtual files: {virtual_path: file_content}.

    The .txt format written by ZipProcessor is:
        \\n================...================\\n
        FILE: ns/Pkg/svc/node.ndf  [optional redaction note]\\n
        ================...================\\n\\n
        <file content>
        \\n
    """

    _HEADER = re.compile(
        r'\n={80}\nFILE:\s*(.+?)(?:\s+\[\d+[^\]]*\])?\n={80}\n\n?'
    )

    def parse(self, txt_path: str) -> dict[str, str]:
        """
        Read a .txt file and return a dict of {virtual_path: content}.
        virtual_path preserves the original path from inside the zip
        (e.g. 'ns/FoodClassifierPub/services/classifyFoodFromFile/node.ndf').
        """
        with open(txt_path, "r", encoding="utf-8") as f:
            text = f.read()

        # re.split with a capturing group interleaves captured values:
        # [pre_text, path1, content1, path2, content2, ...]
        parts = self._HEADER.split(text)

        virtual_files: dict[str, str] = {}
        i = 1  # skip parts[0] (text before first header)
        while i + 1 < len(parts):
            vpath   = parts[i].strip().replace("\\", "/")
            content = parts[i + 1]
            virtual_files[vpath] = content
            i += 2

        return virtual_files
