"""Word document post-processing optimization.

After pdf2docx conversion, optimize the generated Word document:
1. Header/footer duplicate detection and removal
2. Pseudo-table cleanup (abnormal table structures)

Does not modify pdf2docx source code, independent module, can be toggled on/off.
"""

import logging
from dataclasses import dataclass
from pathlib import Path

logger = logging.getLogger(__name__)


@dataclass
class PostProcessConfig:
    """Post-processing configuration"""

    # Header/footer deduplication
    remove_duplicate_headers: bool = True  # Remove duplicate header/footer tables
    header_similarity_threshold: float = 0.85  # Header similarity threshold

    # Pseudo-table cleanup
    remove_pseudo_tables: bool = True  # Remove pseudo-tables
    max_cols_for_pseudo: int = 20  # Exceeding this column count is considered a pseudo-table
    max_rows_for_narrow: int = 1  # Less than or equal to this row count and too many columns is considered a pseudo-table
    min_meaningful_cells: int = 2  # Minimum number of non-empty cells

    # Scattered text merge
    merge_scattered_text: bool = False  # Merge scattered text blocks (default off, side effects may be significant)
    min_paragraph_length: int = 3  # Short paragraph length threshold


class DocxPostProcessor:
    """Word document post-processor"""

    def __init__(self, config: PostProcessConfig | None = None):
        self.config = config or PostProcessConfig()

    def process(self, docx_path: Path) -> None:
        """Process Word document

        Args:
            docx_path: Word document path (modified in place)
        """
        from docx import Document

        doc = Document(str(docx_path))
        original_tables = len(doc.tables)
        original_paras = len(doc.paragraphs)

        # 1. Header/footer deduplication
        if self.config.remove_duplicate_headers:
            self._remove_duplicate_headers(doc)

        # 2. Pseudo-table cleanup
        if self.config.remove_pseudo_tables:
            self._remove_pseudo_tables(doc)

        # 3. Save
        doc.save(str(docx_path))

        final_tables = len(doc.tables)
        final_paras = len(doc.paragraphs)
        logger.info(
            "Post-processing complete: tables %d→%d, paragraphs %d→%d",
            original_tables, final_tables,
            original_paras, final_paras,
        )

    def _remove_duplicate_headers(self, doc) -> None:
        """Detect and remove duplicate header/footer tables

        Strategy:
        - Scan all tables, extract content fingerprints
        - If the same fingerprint appears multiple times, it's a header/footer
        - Keep the first occurrence, remove subsequent duplicates
        """
        from collections import Counter

        # Extract content fingerprint for each table
        table_fingerprints = []
        for table in doc.tables:
            fp = self._table_fingerprint(table)
            table_fingerprints.append(fp)

        # Count fingerprint occurrences
        fp_counts = Counter(table_fingerprints)

        # Find fingerprints that appear multiple times (header/footer candidates)
        # Also consider partial matches: headers/footers may contain page numbers and other minor differences
        duplicate_fps = set()
        for fp, count in fp_counts.items():
            if count >= 2 and fp != "":
                duplicate_fps.add(fp)

        if not duplicate_fps:
            return

        # Remove duplicate tables (keep the first occurrence)
        seen = set()
        tables_to_remove = []

        for idx, table in enumerate(doc.tables):
            fp = table_fingerprints[idx]

            # Exact match duplicates
            if fp in duplicate_fps:
                if fp in seen:
                    tables_to_remove.append(table)
                    logger.debug("Removing duplicate header/footer table #%d: %s", idx, fp[:50])
                else:
                    seen.add(fp)
                continue

        # Execute deletion
        for table in tables_to_remove:
            self._delete_table(doc, table)

        total_removed = len(tables_to_remove)
        if total_removed > 0:
            logger.info(
                "Removed %d duplicate header/footer tables (%d duplicate patterns)",
                total_removed, len(duplicate_fps),
            )

    def _remove_pseudo_tables(self, doc) -> None:
        """Remove pseudo-tables

        Pseudo-table characteristics:
        1. Too many columns (e.g., X-axis coordinate labels 1 row × 41 columns)
        2. Very few rows but many columns
        3. Too few meaningful cells (many empty cells)
        4. Content is just a sequence of numbers/punctuation
        """
        tables_to_remove = []

        for table in doc.tables:
            rows = len(table.rows)
            cols = len(table.columns)

            # Characteristic 1: Column count exceeds threshold
            if cols > self.config.max_cols_for_pseudo:
                tables_to_remove.append(table)
                logger.debug("Removing ultra-wide pseudo-table: %d rows × %d columns", rows, cols)
                continue

            # Characteristic 2: Very few rows but many columns
            if rows <= self.config.max_rows_for_narrow and cols >= 3:
                # Check if content is just numbers/punctuation
                all_text = " ".join(
                    cell.text.strip()
                    for row in table.rows
                    for cell in row.cells
                )
                if self._is_number_sequence(all_text):
                    tables_to_remove.append(table)
                    logger.debug("Removing number sequence pseudo-table: %s", all_text[:50])
                    continue

            # Characteristic 3: Too few meaningful cells
            non_empty_cells = sum(
                1 for row in table.rows for cell in row.cells
                if cell.text.strip()
            )
            if non_empty_cells < self.config.min_meaningful_cells:
                tables_to_remove.append(table)
                logger.debug("Removing table with too many empty cells: %d/%d valid", non_empty_cells, rows * cols)
                continue

        # Execute deletion
        for table in tables_to_remove:
            self._delete_table(doc, table)

        if tables_to_remove:
            logger.info("Removed %d pseudo-tables", len(tables_to_remove))

    @staticmethod
    def _table_fingerprint(table) -> str:
        """Generate table content fingerprint (for duplicate detection)

        Normalize table content and generate a string fingerprint.
        """
        parts = []
        for row in table.rows:
            row_text = "|".join(
                cell.text.strip().replace("\n", " ")[:30]
                for cell in row.cells
            )
            parts.append(row_text)
        return "\n".join(parts)

    @staticmethod
    def _is_number_sequence(text: str) -> bool:
        """Determine if text is mainly a sequence of numbers/punctuation

        For example: "T-40 T-38 T-36..." or "120 110 100..."
        """
        if not text:
            return True

        # Remove common punctuation
        cleaned = text.replace(" ", "").replace("\t", "")
        cleaned = cleaned.replace("|", "").replace("-", "").replace("+", "")
        cleaned = cleaned.replace(".", "").replace(",", "").replace(":", "")
        cleaned = cleaned.replace("/", "").replace("\\", "")

        # If cleaned content is mainly numbers, it's a number sequence
        if not cleaned:
            return True

        digit_ratio = sum(1 for c in cleaned if c.isdigit()) / len(cleaned)
        return digit_ratio > 0.7

    @staticmethod
    def _delete_table(doc, table) -> None:
        """Safely delete a table

        Remove the table element from the document.
        """
        tbl = table._tbl
        tbl.getparent().remove(tbl)


def post_process_docx(docx_path: Path, config: PostProcessConfig | None = None) -> None:
    """Convenience function: post-process a Word document

    Args:
        docx_path: Word document path
        config: Post-processing configuration, default uses all optimizations
    """
    processor = DocxPostProcessor(config)
    processor.process(docx_path)
