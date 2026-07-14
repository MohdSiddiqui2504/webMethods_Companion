import re


class DataRedactor:
    """Detects and redacts sensitive data (passwords, PII, tokens, etc.) from text content."""

    REDACTED = "[REDACTED]"

    # All sensitive patterns — each entry is (compiled_regex, replacement)
    # Replacement can be a string or a callable (lambda) for context-aware substitution
    _PATTERNS = [

        # Passwords / secrets in key=value or key: value format
        # e.g.  password=secret  |  api_key: abc123  |  secret = xyz
        (
            re.compile(
                r'(?i)(password|passwd|pwd|secret|passphrase|pass|api[_-]?key|apikey'
                r'|client[_-]?secret|access[_-]?key|auth[_-]?token|access[_-]?token'
                r'|private[_-]?key|encryption[_-]?key|db[_-]?pass|database[_-]?pass)'
                r'(\s*[=:]\s*)(\S+)'
            ),
            lambda m: m.group(1) + m.group(2) + DataRedactor.REDACTED,
        ),

        # Passwords in XML/HTML attributes
        # e.g.  password="secret"  |  passwd='abc123'
        (
            re.compile(
                r'(?i)(password|passwd|pwd|secret|passphrase|api[_-]?key|token)'
                r'(\s*=\s*)["\']([^"\']*)["\']'
            ),
            lambda m: m.group(1) + m.group(2) + '"' + DataRedactor.REDACTED + '"',
        ),

        # Passwords in XML tag content
        # e.g.  <password>secret123</password>
        (
            re.compile(
                r'(?i)(<(?:password|passwd|pwd|secret|passphrase|apikey|token)>)'
                r'([^<]+)'
                r'(</(?:password|passwd|pwd|secret|passphrase|apikey|token)>)'
            ),
            lambda m: m.group(1) + DataRedactor.REDACTED + m.group(3),
        ),

        # Authorization Bearer tokens
        # e.g.  Authorization: Bearer eyJhbGc...
        (
            re.compile(r'(?i)(Authorization\s*:\s*Bearer\s+)\S+'),
            lambda m: m.group(1) + DataRedactor.REDACTED,
        ),

        # PEM private key blocks
        (
            re.compile(
                r'-----BEGIN [A-Z ]*(?:PRIVATE KEY|CERTIFICATE)[-----]+.*?'
                r'-----END [A-Z ]*(?:PRIVATE KEY|CERTIFICATE)[-----]+',
                re.DOTALL,
            ),
            '[REDACTED PRIVATE KEY BLOCK]',
        ),

        # AWS Access Key IDs
        # e.g.  AKIAIOSFODNN7EXAMPLE
        (
            re.compile(r'\bAKIA[0-9A-Z]{16}\b'),
            REDACTED,
        ),

        # Email addresses
        (
            re.compile(r'\b[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}\b'),
            REDACTED,
        ),

        # Phone numbers (international and local formats)
        (
            re.compile(
                r'(?<!\d)(\+?[\d\s\-().]{7,}(?:\d[\s\-]?\d{3,4}[\s\-]?\d{3,4}))'
                r'(?!\d)'
            ),
            REDACTED,
        ),

        # Social Security Numbers (US SSN)
        (
            re.compile(r'\b\d{3}-\d{2}-\d{4}\b'),
            REDACTED,
        ),

        # Credit card numbers (16-digit)
        (
            re.compile(r'\b(?:\d{4}[-\s]?){3}\d{4}\b'),
            REDACTED,
        ),

        # Private IPv4 address ranges
        (
            re.compile(
                r'\b(?:10\.\d{1,3}\.\d{1,3}\.\d{1,3}'
                r'|172\.(?:1[6-9]|2\d|3[01])\.\d{1,3}\.\d{1,3}'
                r'|192\.168\.\d{1,3}\.\d{1,3})\b'
            ),
            REDACTED,
        ),
    ]

    def redact(self, content: str) -> tuple[str, int]:
        """Apply all sensitive patterns to content.

        Returns:
            (redacted_content, total_redaction_count)
        """
        total = 0
        for pattern, replacement in self._PATTERNS:
            if callable(replacement):
                content, count = pattern.subn(replacement, content)
            else:
                content, count = pattern.subn(replacement, content)
            total += count
        return content, total
