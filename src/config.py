"""Configuration loader and validator for Excel processor."""

import json
import os
from typing import Dict, Any, List, Optional


class ConfigurationError(Exception):
    """Custom exception for configuration errors."""
    pass


class Config:
    """Configuration manager for Excel processing."""

    def __init__(self, config_path: str = "config.json"):
        """
        Initialize configuration from JSON file.

        Args:
            config_path: Path to the JSON configuration file

        Raises:
            ConfigurationError: If configuration is invalid or missing
        """
        self.config_path = config_path
        self.config_data = self._load_config()
        self._validate_config()

    def _load_config(self) -> Dict[str, Any]:
        """
        Load configuration from JSON file.

        Returns:
            Dict containing configuration data

        Raises:
            ConfigurationError: If file doesn't exist or JSON is invalid
        """
        if not os.path.isfile(self.config_path):
            raise ConfigurationError(
                f"Configuration file not found: {self.config_path}"
            )

        try:
            with open(self.config_path, 'r', encoding='utf-8') as f:
                return json.load(f)
        except json.JSONDecodeError as e:
            raise ConfigurationError(
                f"Invalid JSON in configuration file: {e}"
            )
        except Exception as e:
            raise ConfigurationError(
                f"Error reading configuration file: {e}"
            )

    def _validate_config(self) -> None:
        """
        Validate required fields in configuration.

        Raises:
            ConfigurationError: If required fields are missing or invalid
        """
        required_fields = ['input_file', 'output_file', 'columns', 'sort_by']

        for field in required_fields:
            if field not in self.config_data:
                raise ConfigurationError(
                    f"Missing required field in config: '{field}'"
                )

        # Validate columns is a non-empty list
        if not isinstance(self.config_data['columns'], list):
            raise ConfigurationError("'columns' must be a list")

        if len(self.config_data['columns']) == 0:
            raise ConfigurationError("'columns' list cannot be empty")

        # Validate sort_by structure
        sort_by = self.config_data['sort_by']
        if not isinstance(sort_by, dict):
            raise ConfigurationError("'sort_by' must be an object")

        if 'column' not in sort_by:
            raise ConfigurationError("'sort_by' must have 'column' field")

        if 'ascending' not in sort_by:
            raise ConfigurationError("'sort_by' must have 'ascending' field")

        if not isinstance(sort_by['ascending'], bool):
            raise ConfigurationError("'sort_by.ascending' must be true or false")

    @property
    def input_file(self) -> str:
        """Get input file path."""
        return self.config_data['input_file']

    @property
    def output_file(self) -> str:
        """Get output file base name."""
        return self.config_data['output_file']

    @property
    def sheet_name(self) -> str:
        """Get sheet name (defaults to first sheet if not specified)."""
        return self.config_data.get('sheet_name', 0)

    @property
    def columns(self) -> List[str]:
        """Get list of columns to keep (may include wildcard patterns)."""
        return [col.lower() for col in self.config_data['columns']]

    def get_expanded_columns(self, available_columns: List[str]) -> List[str]:
        """
        Get expanded list of columns with wildcards resolved.

        Args:
            available_columns: List of available column names from Excel file

        Returns:
            List[str]: Expanded list of column names
        """
        from src.utils import expand_column_wildcards
        return expand_column_wildcards(self.columns, available_columns)

    @property
    def sort_column(self) -> str:
        """Get column name to sort by."""
        return self.config_data['sort_by']['column'].lower()

    @property
    def sort_ascending(self) -> bool:
        """Get sort order (ascending or descending)."""
        return self.config_data['sort_by']['ascending']

    @property
    def remove_duplicates(self) -> bool:
        """Get whether to remove duplicate rows (defaults to False)."""
        return self.config_data.get('remove_duplicates', False)

    def __str__(self) -> str:
        """String representation of configuration."""
        return json.dumps(self.config_data, indent=2)
