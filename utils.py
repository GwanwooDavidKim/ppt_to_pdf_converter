"""
File system utilities for PPT to PDF Converter.
Handles recursive file traversal and file matching operations.
"""

import os
from pathlib import Path
from typing import List, Tuple


def find_ppt_files(root_folder: str) -> List[str]:
    """
    Recursively find all PowerPoint files in the given folder and subfolders.
    
    Args:
        root_folder: The root directory to start searching from
        
    Returns:
        A list of absolute paths to all .ppt and .pptx files found
    """
    ppt_files = []
    
    try:
        for root, dirs, files in os.walk(root_folder):
            for file in files:
                if file.lower().endswith(('.ppt', '.pptx')):
                    full_path = os.path.join(root, file)
                    ppt_files.append(full_path)
    except Exception as e:
        print(f"Error scanning directory {root_folder}: {e}")
    
    return sorted(ppt_files)


def get_pdf_path(ppt_path: str) -> str:
    """
    Generate the expected PDF path for a given PPT file.
    
    Args:
        ppt_path: Full path to the PPT file
        
    Returns:
        Expected path for the converted PDF file (same directory, _convert.pdf suffix)
    """
    path = Path(ppt_path)
    pdf_filename = f"{path.stem}_convert.pdf"
    pdf_path = path.parent / pdf_filename
    return str(pdf_path)


def check_pdf_exists(ppt_path: str) -> Tuple[bool, str]:
    """
    Check if a matching PDF file exists for the given PPT file.
    
    Args:
        ppt_path: Full path to the PPT file
        
    Returns:
        A tuple of (exists: bool, pdf_path: str)
    """
    pdf_path = get_pdf_path(ppt_path)
    exists = os.path.exists(pdf_path)
    return exists, pdf_path


def get_ppt_pdf_pairs(ppt_files: List[str]) -> List[Tuple[str, str, bool]]:
    """
    Create pairs of PPT files and their corresponding PDF files.
    
    Args:
        ppt_files: List of PPT file paths
        
    Returns:
        List of tuples (ppt_path, pdf_path, pdf_exists)
    """
    pairs = []
    
    for ppt_path in ppt_files:
        pdf_exists, pdf_path = check_pdf_exists(ppt_path)
        pairs.append((ppt_path, pdf_path, pdf_exists))
    
    return pairs
