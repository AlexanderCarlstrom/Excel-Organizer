"""Excel processor for organizing and sorting Excel files."""

import pandas as pd
from typing import List
from src.config import Config
from src.utils import (
    validate_file_exists,
    validate_excel_file,
    build_output_filename
)


class ExcelProcessorError(Exception):
    """Custom exception for Excel processing errors."""
    pass


class ExcelProcessor:
    """Process Excel files according to configuration."""

    def __init__(self, config: Config):
        """
        Initialize Excel processor with configuration.

        Args:
            config: Configuration object
        """
        self.config = config
        self.df = None
        self.output_path = None

    def process(self) -> str:
        """
        Execute the full processing pipeline.

        Returns:
            str: Path to the output file

        Raises:
            ExcelProcessorError: If any processing step fails
        """
        try:
            self._validate_input()
            self._load_excel()
            self._select_and_reorder_columns()
            self._sort_rows()

            if self.config.remove_duplicates:
                self._remove_duplicates()

            self._save_excel()

            return self.output_path

        except Exception as e:
            raise ExcelProcessorError(f"Processing failed: {e}")

    def _validate_input(self) -> None:
        """
        Validate input file exists and is a valid Excel file.

        Raises:
            ExcelProcessorError: If validation fails
        """
        input_file = self.config.input_file

        if not validate_file_exists(input_file):
            raise ExcelProcessorError(
                f"Input file not found: {input_file}"
            )

        if not validate_excel_file(input_file):
            raise ExcelProcessorError(
                f"Invalid Excel file extension. Must be .xlsx or .xls: {input_file}"
            )

    def _load_excel(self) -> None:
        """
        Load Excel file into pandas DataFrame.

        Raises:
            ExcelProcessorError: If file cannot be read
        """
        try:
            # Load the specified sheet (or first sheet if sheet_name is 0)
            self.df = pd.read_excel(
                self.config.input_file,
                sheet_name=self.config.sheet_name,
                engine='openpyxl'
            )

            if self.df.empty:
                raise ExcelProcessorError("Excel file is empty")

        except Exception as e:
            raise ExcelProcessorError(f"Failed to read Excel file: {e}")

    def _select_and_reorder_columns(self) -> None:
        """
        Select specified columns and reorder them.
        Expands wildcard patterns before selecting.

        Raises:
            ExcelProcessorError: If specified columns don't exist
        """
        self.df.columns = self.df.columns.str.lower()
        available_columns = self.df.columns.tolist()

        # Expand wildcards in column patterns
        desired_columns = self.config.get_expanded_columns(available_columns)

        # Check if all desired columns exist (after wildcard expansion)
        missing_columns = [
            col for col in desired_columns
            if col not in available_columns
        ]

        if missing_columns:
            raise ExcelProcessorError(
                f"Columns not found in Excel file: {missing_columns}. "
                f"Available columns: {available_columns}"
            )

        # If no columns matched (e.g., wildcards didn't match anything)
        if not desired_columns:
            raise ExcelProcessorError(
                f"No columns matched the patterns in configuration. "
                f"Available columns: {available_columns}"
            )

        # Select and reorder columns
        self.df = self.df[desired_columns]

    def _sort_rows(self) -> None:
        """
        Sort rows by the specified column.

        Raises:
            ExcelProcessorError: If sort column doesn't exist
        """
        sort_column = self.config.sort_column

        # Verify sort column is in the selected columns
        if sort_column not in self.df.columns:
            raise ExcelProcessorError(
                f"Sort column '{sort_column}' not found in selected columns. "
                f"Available columns: {self.df.columns.tolist()}"
            )

        try:
            self.df = self.df.sort_values(
                by=sort_column,
                ascending=self.config.sort_ascending,
                na_position='last'  # Put NaN values at the end
            )

            # Reset index after sorting
            self.df = self.df.reset_index(drop=True)

        except Exception as e:
            raise ExcelProcessorError(f"Failed to sort rows: {e}")

    def _remove_duplicates(self) -> None:
        """Remove duplicate rows from the DataFrame."""
        initial_count = len(self.df)
        self.df = self.df.drop_duplicates()
        final_count = len(self.df)

        removed_count = initial_count - final_count
        if removed_count > 0:
            print(f"  → Removed {removed_count} duplicate row(s)")

    def _save_excel(self) -> None:
        """
        Save processed DataFrame to Excel file.

        Raises:
            ExcelProcessorError: If file cannot be saved
        """
        try:
            self.output_path = build_output_filename(
                self.config.output_file,
                output_dir="output"
            )

            self.df.to_excel(
                self.output_path,
                index=False,
                engine='openpyxl'
            )

        except Exception as e:
            raise ExcelProcessorError(f"Failed to save Excel file: {e}")

    def get_summary(self) -> dict:
        """
        Get processing summary information.

        Returns:
            dict: Summary of processing results
        """
        if self.df is None:
            return {}

        return {
            'rows': len(self.df),
            'columns': len(self.df.columns),
            'column_names': self.df.columns.tolist(),
            'output_file': self.output_path
        }
