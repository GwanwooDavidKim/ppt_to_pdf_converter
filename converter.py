"""
PowerPoint to PDF converter module.
Handles COM automation with Microsoft PowerPoint for PDF conversion.
"""

import os
import win32com.client
from win32com.client import constants
import pythoncom
from typing import Optional


class PowerPointConverter:
    """Handles PowerPoint to PDF conversion using COM automation."""
    
    def __init__(self):
        """Initialize the converter."""
        self.powerpoint = None
    
    def initialize_powerpoint(self) -> bool:
        """
        Initialize PowerPoint COM object.
        
        Returns:
            True if successful, False otherwise
        """
        try:
            pythoncom.CoInitialize()
            self.powerpoint = win32com.client.Dispatch("PowerPoint.Application")
            self.powerpoint.Visible = 1
            return True
        except Exception as e:
            print(f"Failed to initialize PowerPoint: {e}")
            return False
    
    def convert_to_pdf(self, ppt_path: str, pdf_path: str) -> bool:
        """
        Convert a single PowerPoint file to PDF.
        
        Args:
            ppt_path: Full path to the source PPT file
            pdf_path: Full path where the PDF should be saved
            
        Returns:
            True if conversion successful, False otherwise
        """
        presentation = None
        
        try:
            if not os.path.exists(ppt_path):
                raise FileNotFoundError(f"PPT file not found: {ppt_path}")
            
            if self.powerpoint is None:
                if not self.initialize_powerpoint():
                    return False
            
            presentation = self.powerpoint.Presentations.Open(
                ppt_path,
                ReadOnly=True,
                Untitled=True,
                WithWindow=False
            )
            
            presentation.SaveAs(pdf_path, 32)
            
            return True
            
        except Exception as e:
            print(f"Error converting {ppt_path}: {e}")
            return False
            
        finally:
            if presentation:
                try:
                    presentation.Close()
                except:
                    pass
    
    def close(self):
        """Close PowerPoint application and cleanup COM."""
        if self.powerpoint:
            try:
                self.powerpoint.Quit()
            except:
                pass
            finally:
                self.powerpoint = None
                pythoncom.CoUninitialize()
    
    def __enter__(self):
        """Context manager entry."""
        self.initialize_powerpoint()
        return self
    
    def __exit__(self, exc_type, exc_val, exc_tb):
        """Context manager exit."""
        self.close()
