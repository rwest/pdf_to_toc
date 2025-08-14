#!/usr/bin/env python3
"""
PDF Bookmark to Word Table of Contents Extractor

This script reads a PDF file, extracts its bookmarks/outline,
and creates a Word document with an editable table of contents.
"""

import argparse
import sys
from pathlib import Path
from typing import List, Tuple, Optional
import pypdf
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


def extract_bookmarks(pdf_path: str) -> List[Tuple[int, str, int]]:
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
            
            def process_bookmark(outline, level=0):
                """Recursively process bookmark outline."""
                for item in outline:
                    if isinstance(item, list):
                        # Nested bookmarks
                        process_bookmark(item, level + 1)
                    else:
                        # Get the title and page number
                        title = item.title
                        
                        # Get the page number (1-indexed for display)
                        try:
                            if hasattr(item, 'page'):
                                # For newer pypdf versions
                                page_num = reader.get_destination_page_number(item) + 1
                            else:
                                # For compatibility
                                page_num = reader.get_destination_page_number(item) + 1
                        except:
                            # If we can't get page number, use 0
                            page_num = 0
                        
                        bookmarks.append((level, title, page_num))
                        
                        # Process children if they exist
                        if hasattr(item, 'children') and item.children:
                            process_bookmark(item.children, level + 1)
            
            # Get the outline (bookmarks)
            outline = reader.outline
            if outline:
                process_bookmark(outline)
            else:
                print("Warning: No bookmarks found in the PDF file.")
                
    except Exception as e:
        print(f"Error reading PDF file: {e}")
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
    heading.alignment = 1  # Center alignment
    
    # Add some space after the title
    doc.add_paragraph()
    
    # Configure styles for different levels
    styles = {
        0: {'indent': 0, 'font_size': 12, 'bold': True},
        1: {'indent': 0.25, 'font_size': 11, 'bold': False},
        2: {'indent': 0.5, 'font_size': 10, 'bold': False},
        3: {'indent': 0.75, 'font_size': 10, 'bold': False},
        4: {'indent': 1.0, 'font_size': 10, 'bold': False},
    }
    
    for level, title, page_num in bookmarks:
        # Create paragraph for TOC entry
        p = doc.add_paragraph()
        
        # Apply indentation based on level
        style = styles.get(level, styles[4])
        p.paragraph_format.left_indent = Inches(style['indent'])
        
        # Add tab stop for page numbers (right-aligned with dots)
        tab_stops = p.paragraph_format.tab_stops
        tab_stop = tab_stops.add_tab_stop(Inches(6.5), WD_TAB_ALIGNMENT.RIGHT, 
                                          WD_TAB_LEADER.DOTS)
        
        # Add the text with formatting
        run = p.add_run(title)
        run.font.size = Pt(style['font_size'])
        run.font.bold = style['bold']
        
        # Add tab and page number
        if page_num > 0:
            p.add_run('\t')
            page_run = p.add_run(str(page_num))
            page_run.font.size = Pt(style['font_size'])
    
    # Add metadata
    doc.add_paragraph()
    doc.add_paragraph()
    footer = doc.add_paragraph()
    footer.add_run("Generated from PDF bookmarks").italic = True
    
    # Save the document
    try:
        doc.save(output_path)
        print(f"Table of contents successfully saved to: {output_path}")
    except Exception as e:
        print(f"Error saving Word document: {e}")
        sys.exit(1)


def main():
    """Main function to handle command-line arguments and run the conversion."""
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
    bookmarks = extract_bookmarks(str(pdf_path))
    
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
            print(f"{indent}{title} {'.' * (40 - len(indent) - len(title))} {page}")
        print("-" * 50)
    
    # Create Word document
    create_word_toc(bookmarks, output_path, args.title)
    
    print(f"\nConversion complete!")
    print(f"You can now open '{output_path}' in Microsoft Word to edit the table of contents.")


if __name__ == "__main__":
    main()