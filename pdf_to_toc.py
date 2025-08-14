#!/usr/bin/env python3
"""
PDF Bookmark to Word Table of Contents Extractor

This script reads a PDF file, extracts its bookmarks/outline,
and creates a Word document with an editable table of contents.
"""

import argparse
import sys
from pathlib import Path
from typing import List, Tuple, Optional, Any, Iterable
import pypdf
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.text import (
    WD_TAB_ALIGNMENT,
    WD_TAB_LEADER,
    WD_PARAGRAPH_ALIGNMENT,
)
"""PDF to Word TOC conversion utilities."""


def extract_bookmarks(
    pdf_path: str, verbose: bool = False
) -> List[Tuple[int, str, int]]:
    """
    Extract bookmarks from a PDF file.
    
    Args:
        pdf_path: Path to the PDF file
        
    Returns:
        List of tuples containing (level, title, page_number)
    """
    bookmarks = []
    
    try:
        with open(pdf_path, 'rb') as file:
            reader = pypdf.PdfReader(file)

            # Handle encrypted PDFs (try empty password auto-decrypt)
            if getattr(reader, 'is_encrypted', False):
                try:
                    reader.decrypt("")  # type: ignore[attr-defined]
                except Exception as dec_e:
                    print(
                        "Warning: Could not decrypt PDF (may still work if "
                        f"outline accessible): {dec_e}"
                    )

            def process_bookmark(outline_list: Any, level: int = 0):
                """Recursively process outline across library versions."""
                try:
                    # force list conversion to surface iteration errors early
                    iterator = list(outline_list)  # type: ignore[arg-type]
                except Exception as iter_e:
                    if verbose:
                        print(
                            "Warning: Skipping unreadable outline segment at "
                            f"level {level}: {iter_e}"
                        )
                    return

                for item in iterator:
                    # Nested list structure (older PyPDF2)
                    if isinstance(item, list):
                        process_bookmark(item, level + 1)
                        continue

                    # Some versions wrap as Destination / Bookmark objects
                    try:
                        title = getattr(item, 'title', None) or str(item)
                    except Exception:
                        title = str(item)

                    # Page number lookup
                    page_num = 0
                    try:
                        # pypdf unified method name
                        if hasattr(reader, 'get_destination_page_number'):
                            # type: ignore[arg-type]
                            pg = reader.get_destination_page_number(item)
                            if isinstance(pg, int):
                                page_num = pg + 1
                        else:
                            legacy_get = getattr(
                                reader, 'getDestinationPageNumber', None
                            )
                            if callable(legacy_get):
                                try:
                                    pg = legacy_get(item)
                                    if isinstance(pg, int):
                                        page_num = pg + 1
                                except Exception:
                                    pass
                    except Exception:
                        page_num = 0  # fallback silently

                    bookmarks.append((level, title, page_num))

                    # Child handling (newer pypdf Bookmark objects)
                    try:
                        children = getattr(item, 'children', None)
                        if children:
                            # If it's a method, call it to get iterable
                            if callable(children):
                                try:
                                    children_val = children()
                                except Exception:
                                    children_val = None
                            else:
                                children_val = children
                            if isinstance(children_val, (list, tuple)):
                                process_bookmark(children_val, level + 1)
                            elif (
                                isinstance(children_val, Iterable)
                                and not isinstance(children_val, (str, bytes))
                            ):
                                process_bookmark(list(children_val), level + 1)
                            # else: silently ignore non-iterable children
                    except Exception as child_e:
                        if verbose:
                            print(
                                "Warning: Could not process children at level "
                                f"{level}: {child_e}"
                            )

            # Retrieve outline robustly across versions
            outline_candidates = []
            # Prefer attributes/properties first
            for attr_name in ("outline", "outlines"):
                if hasattr(reader, attr_name):
                    try:
                        candidate = getattr(reader, attr_name)
                        # If it's callable (method), call it
                        if callable(candidate):
                            candidate = candidate()
                        outline_candidates.append(candidate)
                    except Exception:
                        continue

            # Legacy method name
            if hasattr(reader, 'getOutlines'):
                try:
                    outline_candidates.append(
                        reader.getOutlines()  # type: ignore[attr-defined]
                    )
                except Exception:
                    pass

            outline_used = None
            for oc in outline_candidates:
                if oc:
                    outline_used = oc
                    break

            if outline_used is None and verbose:
                print(
                    "Warning: No bookmarks found (empty or unsupported "
                    "outline)."
                )
            else:
                process_bookmark(outline_used)

    except Exception as e:
        print(f"Error reading PDF file: {e}")
        # Offer a hint specific to the observed error
        if "not iterable" in str(e) and verbose:
            print("Hint: outline may be a method; code supports both.")
        sys.exit(1)
    
    return bookmarks


def create_word_toc(bookmarks: List[Tuple[int, str, int]], output_path: str,
                    title: str = "Table of Contents"):
    """
    Create a Word document with a table of contents from bookmarks.
    
    Args:
        bookmarks: List of tuples containing (level, title, page_number)
        output_path: Path for the output Word document
        title: Title for the table of contents
    """
    # Create a new Word document
    doc = Document()
    
    # Add title
    heading = doc.add_heading(title, level=1)
    heading.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    
    # Add some space after the title (single-column section still)
    doc.add_paragraph()

    # Begin a new continuous section for the TOC content with two columns
    two_col_section = doc.add_section(WD_SECTION.CONTINUOUS)
    sectPr = two_col_section._sectPr  # low-level XML access
    cols = sectPr.xpath('./w:cols')
    if cols:
        cols_el = cols[0]
    else:
        cols_el = OxmlElement('w:cols')
        sectPr.append(cols_el)
    cols_el.set(qn('w:num'), '2')  # two columns
    
    # Configure named styles for TOC levels (using paragraph styles)
    level_specs = {
        0: {'indent': 0, 'font_size': 12, 'bold': True},
        1: {'indent': 0.25, 'font_size': 11, 'bold': False},
        2: {'indent': 0.5, 'font_size': 10, 'bold': False},
        3: {'indent': 0.75, 'font_size': 10, 'bold': False},
        4: {'indent': 1.0, 'font_size': 10, 'bold': False},
    }

    def ensure_style(level: int):
        spec = level_specs.get(level, level_specs[4])
        style_name = f"TOC Level {level}"
        try:
            style = doc.styles[style_name]
        except KeyError:
            style = doc.styles.add_style(
                style_name, WD_STYLE_TYPE.PARAGRAPH
            )
        # Apply paragraph formatting (space after 0pt, left indent, tab stop)
        pf = style.paragraph_format  # type: ignore[attr-defined]
        pf.left_indent = Inches(spec['indent'])
        pf.space_after = Pt(0)  # requested: space-after 0pt
        # Add / reset tab stop (python-docx can't easily clear existing)
        has_right_tab = any(
            getattr(ts, 'alignment', None) == WD_TAB_ALIGNMENT.RIGHT
            for ts in pf.tab_stops
        )
        if not has_right_tab:
            pf.tab_stops.add_tab_stop(
                Inches(3.25), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS
            )
        # Font defaults
        f = style.font  # type: ignore[attr-defined]
        f.size = Pt(spec['font_size'])
        f.bold = spec['bold']
        return style_name

    # Pre-create the styles for levels present
    levels_present = {min(lvl_raw, 4) for lvl_raw, *_ in bookmarks}
    for lvl_present in sorted(levels_present):
        ensure_style(lvl_present)

    for level, title, page_num in bookmarks:
        style_name = ensure_style(min(level, 4))
        p = doc.add_paragraph(style=style_name)
        # Add text (style handles font)
        p.add_run(title)
        if page_num > 0:
            p.add_run('\t')
            p.add_run(str(page_num))

    # Set 1" margins for all sections (title section + TOC section)
    for section in doc.sections:
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(1)
        section.right_margin = Inches(1)

    # Save the document
    try:
        doc.save(output_path)
        print(f"Table of contents successfully saved to: {output_path}")
    except Exception as e:
        print(f"Error saving Word document: {e}")
        sys.exit(1)


def main():
    """Run the CLI: parse args, extract bookmarks, build Word file."""
    parser = argparse.ArgumentParser(
        description="Extract PDF bookmarks and create a Word table of contents"
    )
    parser.add_argument(
        "pdf_file",
        help="Path to the input PDF file"
    )
    parser.add_argument(
        "-o", "--output",
        help="Path to the output Word document (default: input_toc.docx)",
        default=None
    )
    parser.add_argument(
        "-t", "--title",
        help="Title for the table of contents (default: 'Table of Contents')",
        default="Table of Contents"
    )
    parser.add_argument(
        "--show-structure",
        action="store_true",
        help="Display the bookmark structure in the console"
    )
    parser.add_argument(
        "--verbose",
        action="store_true",
        help="Show diagnostic warnings while parsing bookmarks"
    )
    
    args = parser.parse_args()
    
    # Validate input file
    pdf_path = Path(args.pdf_file)
    if not pdf_path.exists():
        print(f"Error: PDF file '{pdf_path}' does not exist.")
        sys.exit(1)
    
    if not pdf_path.suffix.lower() == '.pdf':
        print(f"Warning: File '{pdf_path}' may not be a PDF file.")
    
    # Set output path
    if args.output:
        output_path = args.output
    else:
        output_path = pdf_path.stem + "_toc.docx"
    
    print(f"Reading PDF file: {pdf_path}")
    
    # Extract bookmarks
    bookmarks = extract_bookmarks(str(pdf_path), verbose=args.verbose)
    
    if not bookmarks:
        print("No bookmarks found in the PDF file.")
        sys.exit(1)
    
    print(f"Found {len(bookmarks)} bookmarks")
    
    # Display structure if requested
    if args.show_structure:
        print("\nBookmark Structure:")
        print("-" * 50)
        for level, title, page in bookmarks:
            indent = "  " * level
            dots_len = 40 - len(indent) - len(title)
            dots = '.' * max(dots_len, 2)
            print(f"{indent}{title} {dots} {page}")
        print("-" * 50)
    
    # Create Word document
    create_word_toc(bookmarks, output_path, args.title)
    
    print("\nConversion complete!")
    print(
        "You can now open '" + output_path + "' in Word to edit the "
        "table of contents."
    )


if __name__ == "__main__":
    main()
