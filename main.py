#!/usr/bin/env python3
"""
Excel Organizer - Main entry point

This script organizes Excel files by selecting, reordering, and sorting columns
according to a JSON configuration file.
"""

import sys
from src.config import Config, ConfigurationError
from src.excel_processor import ExcelProcessor, ExcelProcessorError


def print_header():
    """Print application header."""
    print("=" * 60)
    print("Excel Organizer - Column & Row Sorter")
    print("=" * 60)
    print()


def print_config_summary(config: Config):
    """Print configuration summary."""
    print("Configuration:")
    print(f"  Input file:        {config.input_file}")
    print(f"  Output file:       {config.output_file}")
    print(f"  Sheet name:        {config.sheet_name}")
    print(f"  Columns to keep:   {len(config.columns)}")
    print(f"  Sort by:           {config.sort_column} ({'ascending' if config.sort_ascending else 'descending'})")
    print(f"  Remove duplicates: {config.remove_duplicates}")
    print()


def print_summary(processor: ExcelProcessor):
    """Print processing summary."""
    summary = processor.get_summary()

    print("\nProcessing complete!")
    print("-" * 60)
    print(f"Rows processed:    {summary['rows']}")
    print(f"Columns selected:  {summary['columns']}")
    print(f"Column names:      {', '.join(summary['column_names'])}")
    print(f"Output saved to:   {summary['output_file']}")
    print("-" * 60)


def main():
    """Main execution function."""
    print_header()

    try:
        # Load configuration
        print("Loading configuration from 'config.json'...")
        config = Config("config.json")
        print("✓ Configuration loaded successfully\n")

        # Print configuration summary
        print_config_summary(config)

        # Process Excel file
        print("Processing Excel file...")
        processor = ExcelProcessor(config)
        output_file = processor.process()

        # Print summary
        print_summary(processor)

        print("\n✓ Excel file organized successfully!")
        return 0

    except ConfigurationError as e:
        print(f"\n✗ Configuration Error: {e}")
        print("\nPlease check your config.json file.")
        return 1

    except ExcelProcessorError as e:
        print(f"\n✗ Processing Error: {e}")
        return 1

    except KeyboardInterrupt:
        print("\n\nOperation cancelled by user.")
        return 130

    except Exception as e:
        print(f"\n✗ Unexpected Error: {e}")
        print("\nPlease check your input file and configuration.")
        return 1


if __name__ == "__main__":
    sys.exit(main())
