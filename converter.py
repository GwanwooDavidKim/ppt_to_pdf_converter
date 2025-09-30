"""
PowerPoint to PDF converter module.
Handles COM automation with Microsoft PowerPoint for PDF conversion.
"""

import os
import shutil
import tempfile
from pathlib import Path
from typing import Optional, Tuple
import win32com.client
from win32com.client import constants
import pythoncom
import pywintypes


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
            try:
                self.powerpoint.WindowState = 2
            except:
                pass
            return True
        except Exception as e:
            print(f"Failed to initialize PowerPoint: {e}")
            return False
    
    @staticmethod
    def normalize_path(path: str) -> str:
        """
        Normalize path for COM automation (absolute path with backslashes).
        
        Args:
            path: Input path string
            
        Returns:
            Normalized absolute path with backslashes
        """
        p = Path(path).resolve()
        normalized = os.path.normpath(str(p))
        return normalized.replace("/", "\\")
    
    @staticmethod
    def is_file_locked(ppt_path: str) -> Tuple[bool, str]:
        """
        Check if PowerPoint file is locked (open in another application).
        
        Args:
            ppt_path: Path to the PPT file
            
        Returns:
            Tuple of (is_locked, lock_file_path)
        """
        path = Path(ppt_path)
        lock_filename = f"~${path.stem}{path.suffix}"
        lock_path = path.parent / lock_filename
        
        if lock_path.exists():
            return True, str(lock_path)
        return False, ""
    
    @staticmethod
    def get_error_message(com_error) -> str:
        """
        Get detailed error message from COM error.
        
        Args:
            com_error: pywintypes.com_error exception
            
        Returns:
            Human-readable error message
        """
        if not isinstance(com_error, pywintypes.com_error):
            return str(com_error)
        
        hresult = com_error.hresult if hasattr(com_error, 'hresult') else None
        
        error_map = {
            -2147352567: "COM 예외 발생",
            -2147024894: "파일을 찾을 수 없음 (경로 또는 파일명 확인 필요)",
            -2147024893: "경로를 찾을 수 없음 (출력 폴더 확인 필요)",
            -2147024891: "액세스가 거부됨 (파일 권한 확인 필요)",
            -2147467259: "알 수 없는 오류 (파일이 손상되었을 수 있음)",
        }
        
        if hresult in error_map:
            return f"{error_map[hresult]} (Error: 0x{hresult & 0xFFFFFFFF:08X})"
        
        return f"COM 오류 (Error: 0x{hresult & 0xFFFFFFFF:08X}): {str(com_error)}"
    
    def convert_to_pdf(self, ppt_path: str, pdf_path: str) -> Tuple[bool, str]:
        """
        Convert a single PowerPoint file to PDF with improved error handling.
        
        Args:
            ppt_path: Full path to the source PPT file
            pdf_path: Full path where the PDF should be saved
            
        Returns:
            Tuple of (success: bool, error_message: str)
        """
        presentation = None
        
        try:
            normalized_ppt = self.normalize_path(ppt_path)
            normalized_pdf = self.normalize_path(pdf_path)
            
            if not os.path.exists(normalized_ppt):
                return False, f"파일을 찾을 수 없음: {ppt_path}"
            
            is_locked, lock_file = self.is_file_locked(normalized_ppt)
            if is_locked:
                return False, f"파일이 열려 있습니다. 파일을 닫은 후 다시 시도하세요: {os.path.basename(ppt_path)}"
            
            if not os.access(normalized_ppt, os.R_OK):
                return False, f"파일 읽기 권한이 없습니다: {ppt_path}"
            
            pdf_dir = os.path.dirname(normalized_pdf)
            if not os.path.exists(pdf_dir):
                try:
                    os.makedirs(pdf_dir, exist_ok=True)
                except Exception as e:
                    return False, f"출력 폴더 생성 실패: {e}"
            
            if self.powerpoint is None:
                if not self.initialize_powerpoint():
                    return False, "PowerPoint 초기화 실패"
            
            if len(normalized_ppt) > 240 or len(normalized_pdf) > 240:
                return self._convert_with_temp_fallback(normalized_ppt, normalized_pdf)
            
            presentation = self.powerpoint.Presentations.Open(
                normalized_ppt,
                ReadOnly=True,
                Untitled=True,
                WithWindow=False
            )
            
            presentation.SaveAs(normalized_pdf, 32)
            
            return True, ""
            
        except pywintypes.com_error as ce:
            error_msg = self.get_error_message(ce)
            detailed_msg = f"{os.path.basename(ppt_path)}: {error_msg}"
            if len(ppt_path) > 200 or len(pdf_path) > 200:
                detailed_msg += " (경로가 너무 길 수 있음)"
            return False, detailed_msg
            
        except Exception as e:
            return False, f"{os.path.basename(ppt_path)}: {str(e)}"
            
        finally:
            if presentation:
                try:
                    presentation.Close()
                except:
                    pass
    
    def _convert_with_temp_fallback(self, ppt_path: str, pdf_path: str) -> Tuple[bool, str]:
        """
        Convert using temporary directory fallback for long paths.
        
        Args:
            ppt_path: Normalized PPT path
            pdf_path: Normalized PDF path
            
        Returns:
            Tuple of (success: bool, error_message: str)
        """
        temp_dir = None
        presentation = None
        
        try:
            temp_dir = tempfile.mkdtemp(prefix="ppt2pdf_")
            
            temp_ppt = os.path.join(temp_dir, "temp.pptx")
            temp_pdf = os.path.join(temp_dir, "temp.pdf")
            
            shutil.copy2(ppt_path, temp_ppt)
            
            presentation = self.powerpoint.Presentations.Open(
                temp_ppt,
                ReadOnly=True,
                Untitled=True,
                WithWindow=False
            )
            
            presentation.SaveAs(temp_pdf, 32)
            presentation.Close()
            presentation = None
            
            shutil.copy2(temp_pdf, pdf_path)
            
            return True, ""
            
        except Exception as e:
            return False, f"긴 경로 변환 실패: {str(e)}"
            
        finally:
            if presentation:
                try:
                    presentation.Close()
                except:
                    pass
            
            if temp_dir and os.path.exists(temp_dir):
                try:
                    shutil.rmtree(temp_dir)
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
