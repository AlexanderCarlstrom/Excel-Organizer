"""Utility functions for the Excel processor."""

import os
import fnmatch
from datetime import datetime
from pathlib import Path
from typing import List


def generate_timestamp() -> str:
    """
    Generate a timestamp string in the format YYYY-MM-DD_HH-MM-SS.

    Returns:
        str: Formatted timestamp string
    """
    return datetime.now().strftime("%Y-%m-%d_%H-%M-%S")


def validate_file_exists(file_path: str) -> bool:
    """
    Check if a file exists at the given path.

    Args:
        file_path: Path to the file

    Returns:
        bool: True if file exists, False otherwise
    """
    return os.path.isfile(file_path)


def validate_excel_file(file_path: str) -> bool:
    """
    Validate that the file is an Excel file (.xlsx or .xls).

    Args:
        file_path: Path to the file

    Returns:
        bool: True if file has valid Excel extension, False otherwise
    """
    valid_extensions = ['.xlsx', '.xls']
    file_extension = Path(file_path).suffix.lower()
    return file_extension in valid_extensions


def ensure_directory_exists(directory: str) -> None:
    """
    Create directory if it doesn't exist.

    Args:
        directory: Path to the directory
    """
    os.makedirs(directory, exist_ok=True)


def build_output_filename(base_name: str, output_dir: str = "output") -> str:
    """
    Build output filename with timestamp.

    Args:
        base_name: Base name for the output file (without extension)
        output_dir: Directory where the file will be saved

    Returns:
        str: Full path to output file with timestamp
    """
    # Remove .xlsx extension if present in base_name
    if base_name.endswith('.xlsx') or base_name.endswith('.xls'):
        base_name = Path(base_name).stem

    timestamp = generate_timestamp()
    filename = f"{base_name}_{timestamp}.xlsx"

    ensure_directory_exists(output_dir)
    return os.path.join(output_dir, filename)


def match_wildcard_pattern(pattern: str, text: str) -> bool:
    """
    Check if text matches a wildcard pattern.
    Supports * (matches anything) and ? (matches single character).

    Args:
        pattern: Pattern with wildcards (e.g., "cost price -*")
        text: Text to match against the pattern

    Returns:
        bool: True if text matches pattern, False otherwise

    Examples:
        >>> match_wildcard_pattern("cost price -*", "cost price - item a")
        True
        >>> match_wildcard_pattern("total*", "total amount")
        True
        >>> match_wildcard_pattern("id", "id")
        True
    """
    return fnmatch.fnmatch(text.lower(), pattern.lower())


def expand_column_wildcards(column_patterns: List[str], available_columns: List[str]) -> List[str]:
    """
    Expand wildcard patterns in column list to actual column names.
    Preserves order: exact matches first, then wildcard matches in order of appearance.

    Args:
        column_patterns: List of column names or wildcard patterns
        available_columns: List of available column names from Excel file

    Returns:
        List[str]: Expanded list of column names (with duplicates removed)

    Examples:
        >>> patterns = ["id", "cost price -*", "total"]
        >>> available = ["id", "cost price - a", "cost price - b", "total", "notes"]
        >>> expand_column_wildcards(patterns, available)
        ["id", "cost price - a", "cost price - b", "total"]
    """
    result = []
    seen = set()

    for pattern in column_patterns:
        pattern_lower = pattern.lower()
        matched_any = False

        # Check if pattern contains wildcards
        has_wildcard = '*' in pattern or '?' in pattern

        if has_wildcard:
            # Expand wildcard pattern
            for col in available_columns:
                col_lower = col.lower()
                if match_wildcard_pattern(pattern_lower, col_lower) and col_lower not in seen:
                    result.append(col_lower)
                    seen.add(col_lower)
                    matched_any = True
        else:
            # Exact match (case-insensitive)
            if pattern_lower not in seen:
                result.append(pattern_lower)
                seen.add(pattern_lower)
                matched_any = True

    return result

