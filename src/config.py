import os
import configparser

# src/ is one level below the project root where config.ini lives
SRC_DIR      = os.path.dirname(os.path.abspath(__file__))
PROJECT_ROOT = os.path.dirname(SRC_DIR)
CONFIG_FILE  = os.path.join(PROJECT_ROOT, "config.ini")


class ConfigLoader:
    """Loads and exposes all settings from config.ini."""

    def __init__(self, config_file: str = CONFIG_FILE):
        self._config_file = config_file
        self._config      = self._load()

    def _load(self) -> configparser.RawConfigParser:
        if not os.path.isfile(self._config_file):
            raise FileNotFoundError(f"config.ini not found at: {self._config_file}")
        # RawConfigParser avoids interpolation issues with Windows backslash paths
        config = configparser.RawConfigParser()
        config.read(self._config_file, encoding="utf-8")
        # Validate required sections exist
        for section in ("paths", "anthropic"):
            if not config.has_section(section):
                raise KeyError(
                    f"Missing section '[{section}]' in config.ini. "
                    f"Please check the file at: {self._config_file}"
                )
        return config

    def _resolve(self, path: str) -> str:
        """Resolve relative paths against the project root."""
        return path if os.path.isabs(path) else os.path.join(PROJECT_ROOT, path)

    @property
    def zip_dir(self) -> str:
        return self._resolve(self._config["paths"]["zip_dir"])

    @property
    def output_dir(self) -> str:
        return self._resolve(self._config["paths"]["output_dir"])

    @property
    def file_ids_output(self) -> str:
        return self._resolve(self._config["paths"]["file_ids_output"])

    @property
    def api_key(self) -> str:
        return self._config["anthropic"]["api_key"].strip()

    @property
    def excel_output(self) -> str:
        return self._resolve(self._config["paths"]["excel_output"])

    @property
    def api_url(self) -> str:
        return self._config["anthropic"].get("api_url", "https://api.anthropic.com").strip()

    @property
    def interface_id_registry(self) -> str:
        return self._resolve(self._config["paths"].get(
            "interface_id_registry",
            os.path.join(os.path.dirname(self.excel_output), "interface_id_registry.json")
        ))

    @property
    def upload_enabled(self) -> bool:
        return self._config["anthropic"].getboolean("upload_enabled", fallback=True)

    # ── Source system overrides ──────────────────────────────────────────────
    @property
    def source_system_overrides(self) -> dict:
        """Return {PackageName: SourceSystemLabel} from the [source_systems] section."""
        if not self._config.has_section("source_systems"):
            return {}
        return {k.strip(): v.strip()
                for k, v in self._config.items("source_systems")}

    # ── Zip processor settings ───────────────────────────────────────────────
    @property
    def zip_included_extensions(self) -> set:
        """Return the set of file extensions to extract from .zip packages."""
        raw = self._config.get(
            "zip_processor", "included_extensions",
            fallback=".xml, .ndf, .idf, .dsp, .rel"
        )
        exts = set()
        for e in raw.split(","):
            e = e.strip().lower()
            if e and not e.startswith("."):
                e = "." + e
            if e:
                exts.add(e)
        return exts

    # ── Detection priority settings ───────────────────────────────────────────
    @property
    def source_system_rules(self) -> list:
        """Ordered list of source-system detection rule names from config.ini."""
        raw = self._config.get(
            "detection_priority", "source_system_rules",
            fallback="manual_override,scheduler,comment_parsing,http_methods,sap_adapter,keyword_patterns"
        )
        return [r.strip() for r in raw.split(",") if r.strip()]

    @property
    def source_system_default(self) -> str:
        return self._config.get(
            "detection_priority", "source_system_default",
            fallback="webMethods IS"
        ).strip()

    @property
    def target_system_rules(self) -> list:
        """Ordered list of target-system detection rule names from config.ini."""
        raw = self._config.get(
            "detection_priority", "target_system_rules",
            fallback="url_endpoint,keyword_patterns"
        )
        return [r.strip() for r in raw.split(",") if r.strip()]

    @property
    def target_system_default(self) -> str:
        return self._config.get(
            "detection_priority", "target_system_default",
            fallback="Internal / IS Pipeline"
        ).strip()

    # ── Doc generator settings ────────────────────────────────────────────────
    @property
    def wm_register_file(self) -> str:
        return self._resolve(self._config.get(
            "doc_generator", "wm_register_file", fallback=self.excel_output))

    @property
    def interface_design_doc_dir(self) -> str:
        return self._resolve(self._config.get(
            "doc_generator", "interface_design_doc",
            fallback="interfaceDesignDoc"))

    @property
    def interface_bundle_dir(self) -> str:
        return self._resolve(self._config.get(
            "doc_generator", "interface_bundle_dir",
            fallback="interfaceDesignDoc/bundles"))

    @property
    def interface_bundle_ids(self) -> str:
        return self._resolve(self._config.get(
            "doc_generator", "interface_bundle_ids",
            fallback="interfaceDesignDoc/bundle_file_ids.txt"))

    @property
    def doc_generator_model(self) -> str:
        return self._config.get(
            "doc_generator", "model", fallback="claude-sonnet-4-6").strip()

    @property
    def doc_generator_max_tokens(self) -> int:
        return self._config.getint("doc_generator", "max_tokens", fallback=16000)

    @property
    def doc_generator_max_bundle_chars(self) -> int:
        return self._config.getint("doc_generator", "max_bundle_chars", fallback=3_000_000)

    @property
    def doc_generator_interface_ids(self) -> list:
        """
        Returns the list of Interface IDs to process, or an empty list meaning 'All'.
        Config value: comma-separated IDs (e.g. INT_00001, INT_00002) or the word All.
        """
        raw = self._config.get("doc_generator", "interface_ids", fallback="All").strip()
        if raw.lower() == "all":
            return []
        return [iid.strip() for iid in raw.split(",") if iid.strip()]

    # ── Token-counting settings ───────────────────────────────────────────────
    @property
    def token_counting_enabled(self) -> bool:
        return self._config.getboolean("token_counting", "enabled", fallback=True)

    @property
    def token_counting_model(self) -> str:
        return self._config.get("token_counting", "model",
                                fallback="claude-sonnet-4-6").strip()

    @property
    def token_counting_system_message(self) -> str:
        return self._config.get("token_counting", "system_message",
                                fallback="You are a helpful integration assistant.").strip()

    @property
    def token_counting_user_prompt_prefix(self) -> str:
        return self._config.get("token_counting", "user_prompt_prefix",
                                fallback="Analyse the following flow XML and summarise what it does:").strip()

    @property
    def token_counting_max_chars_per_chunk(self) -> int:
        return self._config.getint("token_counting", "max_chars_per_chunk", fallback=400_000)
