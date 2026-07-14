import os
import configparser

SCRIPT_DIR  = os.path.dirname(os.path.abspath(__file__))
CONFIG_FILE = os.path.join(SCRIPT_DIR, "config.ini")


class ConfigLoader:
    """Loads and exposes all settings from config.ini."""

    def __init__(self, config_file: str = CONFIG_FILE):
        self._config_file = config_file
        self._config      = self._load()

    def _load(self) -> configparser.ConfigParser:
        if not os.path.isfile(self._config_file):
            raise FileNotFoundError(f"config.ini not found at: {self._config_file}")
        config = configparser.ConfigParser()
        config.read(self._config_file)
        return config

    def _resolve(self, path: str) -> str:
        """Resolve relative paths against the script directory."""
        return path if os.path.isabs(path) else os.path.join(SCRIPT_DIR, path)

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
    def upload_enabled(self) -> bool:
        return self._config["anthropic"].getboolean("upload_enabled", fallback=True)
