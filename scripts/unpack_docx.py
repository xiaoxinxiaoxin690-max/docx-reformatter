"""
Unpack a .docx file to read its content structure.
Extracts text paragraphs, image references, and OLE objects from document.xml.

Usage: python unpack_docx.py input.docx
       python unpack_docx.py input.docx --extract-dir unpacked/
"""

import sys
import os
import zipfile
import shutil
import json

def unpack(docx_path, extract_dir="unpacked"):
    """Unpack docx and return content structure."""
    if not os.path.exists(docx_path):
        print(f"Error: {docx_path} not found")
        return None

    # Clean and create extract dir
    if os.path.exists(extract_dir):
        shutil.rmtree(extract_dir)
    os.makedirs(extract_dir, exist_ok=True)

    # Extract ZIP
    with zipfile.ZipFile(docx_path, 'r') as z:
        z.extractall(extract_dir)

    # List media files
    media_dir = os.path.join(extract_dir, 'word', 'media')
    media_files = sorted(os.listdir(media_dir)) if os.path.exists(media_dir) else []
    print(f"Media files ({len(media_files)}): {', '.join(media_files)}")

    return {
        "extract_dir": extract_dir,
        "media_files": media_files,
        "media_dir": media_dir,
        "docxml_path": os.path.join(extract_dir, 'word', 'document.xml'),
        "styles_path": os.path.join(extract_dir, 'word', 'styles.xml'),
    }


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python unpack_docx.py <input.docx> [--extract-dir <dir>]")
        sys.exit(1)

    docx_path = sys.argv[1]
    extract_dir = "unpacked"

    if len(sys.argv) >= 4 and sys.argv[2] == "--extract-dir":
        extract_dir = sys.argv[3]

    info = unpack(docx_path, extract_dir)
    if info:
        print(f"\nExtracted to: {info['extract_dir']}")
        print(f"document.xml: {info['docxml_path']}")
        print(f"styles.xml: {info['styles_path']}")
