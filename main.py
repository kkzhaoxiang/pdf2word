import argparse
import logging
import os
import sys
from configparser import ConfigParser
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

from pdf2docx import Converter

from config_presets import get_preset
from post_processor import post_process_docx


def setup_logging(verbose: bool = False) -> None:
    """Setup logging configuration."""
    level = logging.DEBUG if verbose else logging.INFO
    logging.basicConfig(
        level=level,
        format="%(asctime)s - %(levelname)s - %(message)s",
        datefmt="%H:%M:%S",
    )


def pdf_to_word(
    pdf_file_path: str,
    word_file_path: str,
    settings: dict | None = None,
    post_process: bool = False,
) -> None:
    """Convert a single PDF file to Word.

    Args:
        pdf_file_path: Path to the input PDF file.
        word_file_path: Path to the output Word file.
        settings: Optional conversion settings dictionary.
        post_process: Whether to apply post-processing.
    """
    settings = settings or {}
    cv = Converter(pdf_file_path)
    try:
        cv.convert(word_file_path, **settings)
    finally:
        cv.close()

    if post_process:
        try:
            post_process_docx(Path(word_file_path))
        except Exception as e:
            logging.warning("Post-processing failed (does not affect conversion): %s", e)


def batch_convert(
    pdf_folder: str,
    word_folder: str,
    max_workers: int,
    settings: dict,
    post_process: bool = False,
) -> None:
    """Batch convert PDF files in a folder.

    Args:
        pdf_folder: Folder containing PDF files.
        word_folder: Folder to save Word files.
        max_workers: Maximum number of worker processes.
        settings: Conversion settings dictionary.
        post_process: Whether to apply post-processing.
    """
    os.makedirs(word_folder, exist_ok=True)

    tasks = []
    pdf_files = [
        f for f in os.listdir(pdf_folder)
        if os.path.splitext(f)[1].lower() == ".pdf"
    ]

    if not pdf_files:
        print(f"No PDF files found in: {pdf_folder}")
        return

    print(f"Found {len(pdf_files)} PDF file(s), using {max_workers} worker(s)...")

    with ProcessPoolExecutor(max_workers=max_workers) as executor:
        for file in pdf_files:
            file_name = os.path.splitext(file)[0]
            pdf_file = os.path.join(pdf_folder, file)
            word_file = os.path.join(word_folder, file_name + ".docx")
            print(f"Processing: {file}")
            result = executor.submit(
                pdf_to_word, pdf_file, word_file, settings, post_process
            )
            tasks.append(result)

    # Wait for all tasks to complete
    for task in tasks:
        try:
            task.result()
        except Exception as e:
            logging.error("Conversion failed: %s", e)

    print("Done")


def main() -> None:
    """Main entry point."""
    parser = argparse.ArgumentParser(
        description="PDF to Word converter with optimized settings for different document types."
    )
    parser.add_argument(
        "input",
        nargs="?",
        help="Input PDF file or folder (default: use config.cfg)",
    )
    parser.add_argument(
        "output",
        nargs="?",
        help="Output Word file or folder (default: use config.cfg)",
    )
    parser.add_argument(
        "--mode",
        choices=["balanced", "table", "image", "text"],
        default=None,
        help="Conversion mode: balanced (default), table, image, or text",
    )
    parser.add_argument(
        "--workers",
        type=int,
        default=None,
        help="Number of worker processes for batch conversion",
    )
    parser.add_argument(
        "--post-process",
        action="store_true",
        default=None,
        help="Enable post-processing (header/footer deduplication, pseudo-table cleanup)",
    )
    parser.add_argument(
        "--no-post-process",
        action="store_true",
        help="Disable post-processing",
    )
    parser.add_argument(
        "--config",
        default="config.cfg",
        help="Path to configuration file (default: config.cfg)",
    )
    parser.add_argument(
        "-v", "--verbose",
        action="store_true",
        help="Enable verbose logging",
    )

    args = parser.parse_args()
    setup_logging(args.verbose)

    # Load configuration file
    config_parser = ConfigParser()
    config_parser.read(args.config)
    config = config_parser["default"] if "default" in config_parser else {}

    # Determine conversion mode (CLI args > config file > default)
    mode = args.mode or config.get("mode", "balanced")

    # Determine post-processing (CLI args > config file > default)
    if args.no_post_process:
        post_process = False
    elif args.post_process is not None:
        post_process = args.post_process
    else:
        post_process = config.getboolean("post_process", fallback=True)

    # Get conversion settings
    try:
        settings = get_preset(mode)
        logging.info("Using conversion mode: %s", mode)
    except ValueError as e:
        logging.error("%s", e)
        sys.exit(1)

    # Single file conversion mode
    if args.input and args.output:
        pdf_path = args.input
        word_path = args.output

        if not os.path.exists(pdf_path):
            logging.error("PDF file not found: %s", pdf_path)
            sys.exit(1)

        logging.info("Converting: %s -> %s", pdf_path, word_path)
        pdf_to_word(pdf_path, word_path, settings, post_process)
        logging.info("Conversion complete: %s", word_path)
        return

    # Single file with only input specified (auto-generate output name)
    if args.input and not args.output:
        pdf_path = args.input

        if not os.path.exists(pdf_path):
            logging.error("PDF file not found: %s", pdf_path)
            sys.exit(1)

        # Auto-generate output filename
        word_path = os.path.splitext(pdf_path)[0] + ".docx"

        logging.info("Converting: %s -> %s", pdf_path, word_path)
        pdf_to_word(pdf_path, word_path, settings, post_process)
        logging.info("Conversion complete: %s", word_path)
        return

    # Batch conversion mode (use config.cfg)
    pdf_folder = config.get("pdf_folder", "pdf")
    word_folder = config.get("word_folder", "word")
    max_workers = args.workers or config.getint("max_worker", fallback=10)

    if not os.path.exists(pdf_folder):
        logging.error("PDF folder not found: %s", pdf_folder)
        sys.exit(1)

    batch_convert(pdf_folder, word_folder, max_workers, settings, post_process)


if __name__ == "__main__":
    main()
