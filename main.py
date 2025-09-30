"""
PPT to PDF Converter - Main GUI Application
A desktop application for batch converting PowerPoint files to PDF.
"""

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import threading
import queue
from typing import List, Tuple
import os
from concurrent.futures import ThreadPoolExecutor, as_completed
import multiprocessing

from utils import find_ppt_files, get_ppt_pdf_pairs, get_pdf_path
from converter import PowerPointConverter


WINDOW_WIDTH = 1000
WINDOW_HEIGHT = 600
COLOR_CONVERTED = "green"
COLOR_PENDING = "black"


class PPTtoPDFConverter(tk.Tk):
    """Main application class for PPT to PDF Converter."""
    
    def __init__(self):
        """Initialize the application."""
        super().__init__()
        
        self.title("PPT to PDF Converter")
        self.geometry(f"{WINDOW_WIDTH}x{WINDOW_HEIGHT}")
        
        self.selected_folder = None
        self.file_pairs = []
        self.conversion_queue = queue.Queue()
        
        self.setup_ui()
        self.check_queue()
    
    def setup_ui(self):
        """Set up the user interface."""
        button_frame = tk.Frame(self)
        button_frame.pack(fill=tk.X, padx=10, pady=10)
        
        self.select_folder_btn = tk.Button(
            button_frame,
            text="폴더 선택...",
            command=self.select_folder,
            width=20,
            font=("Arial", 10)
        )
        self.select_folder_btn.pack(side=tk.LEFT, padx=5)
        
        self.convert_btn = tk.Button(
            button_frame,
            text="PDF 변환 시작",
            command=self.start_conversion,
            width=20,
            font=("Arial", 10),
            state=tk.DISABLED
        )
        self.convert_btn.pack(side=tk.LEFT, padx=5)
        
        credit_label = tk.Label(
            button_frame,
            text="Made by MCI Team gwanwookim",
            font=("Arial", 9, "italic"),
            fg="gray"
        )
        credit_label.pack(side=tk.RIGHT, padx=10)
        
        list_frame = tk.Frame(self)
        list_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        
        ppt_frame = tk.Frame(list_frame)
        ppt_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        
        ppt_label = tk.Label(ppt_frame, text="PPT 파일 목록", font=("Arial", 10, "bold"))
        ppt_label.pack(anchor=tk.W)
        
        ppt_scroll = tk.Scrollbar(ppt_frame)
        ppt_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.ppt_listbox = tk.Listbox(
            ppt_frame,
            yscrollcommand=lambda *args: self.on_scroll(ppt_scroll, *args),
            font=("Arial", 9),
            selectmode=tk.SINGLE
        )
        self.ppt_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        ppt_scroll.config(command=self.sync_yview)
        
        pdf_frame = tk.Frame(list_frame)
        pdf_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(10, 0))
        
        pdf_label = tk.Label(pdf_frame, text="PDF 파일 경로", font=("Arial", 10, "bold"))
        pdf_label.pack(anchor=tk.W)
        
        pdf_scroll = tk.Scrollbar(pdf_frame)
        pdf_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.pdf_listbox = tk.Listbox(
            pdf_frame,
            yscrollcommand=lambda *args: self.on_scroll(pdf_scroll, *args),
            font=("Arial", 9),
            selectmode=tk.SINGLE
        )
        self.pdf_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        pdf_scroll.config(command=self.sync_yview)
        
        status_frame = tk.Frame(self, relief=tk.SUNKEN, bd=1)
        status_frame.pack(fill=tk.X, side=tk.BOTTOM)
        
        self.status_label = tk.Label(
            status_frame,
            text="상태: 준비",
            anchor=tk.W,
            font=("Arial", 9)
        )
        self.status_label.pack(fill=tk.X, padx=5, pady=2)
    
    def select_folder(self):
        """Open folder selection dialog and scan for PPT files."""
        folder = filedialog.askdirectory(title="변환할 PPT 파일이 있는 폴더를 선택하세요")
        
        if not folder:
            return
        
        self.selected_folder = folder
        self.update_status("파일 탐색 중...")
        
        self.ppt_listbox.delete(0, tk.END)
        self.pdf_listbox.delete(0, tk.END)
        
        threading.Thread(target=self.scan_files, daemon=True).start()
    
    def sync_yview(self, *args):
        """Synchronize scrolling of both listboxes."""
        self.ppt_listbox.yview(*args)
        self.pdf_listbox.yview(*args)
    
    def on_scroll(self, scrollbar, *args):
        """Update scrollbar and sync both listboxes."""
        scrollbar.set(*args)
        self.sync_yview('moveto', args[0])
    
    def scan_files(self):
        """Scan the selected folder for PPT files (runs in thread)."""
        try:
            ppt_files = find_ppt_files(self.selected_folder)
            self.file_pairs = get_ppt_pdf_pairs(ppt_files)
            
            self.conversion_queue.put(("scan_complete", None))
            
        except Exception as e:
            self.conversion_queue.put(("error", f"파일 탐색 중 오류: {str(e)}"))
    
    def display_file_list(self):
        """Display the scanned files in the listboxes."""
        self.ppt_listbox.delete(0, tk.END)
        self.pdf_listbox.delete(0, tk.END)
        
        pending_count = 0
        
        for ppt_path, pdf_path, pdf_exists in self.file_pairs:
            self.ppt_listbox.insert(tk.END, ppt_path)
            
            if pdf_exists:
                self.ppt_listbox.itemconfig(tk.END, fg=COLOR_CONVERTED)
                self.pdf_listbox.insert(tk.END, pdf_path)
            else:
                self.ppt_listbox.itemconfig(tk.END, fg=COLOR_PENDING)
                self.pdf_listbox.insert(tk.END, "")
                pending_count += 1
        
        total_files = len(self.file_pairs)
        converted_files = total_files - pending_count
        
        self.update_status(
            f"상태: {total_files}개 파일 발견 ({converted_files}개 변환 완료, {pending_count}개 변환 필요)"
        )
        
        if pending_count > 0:
            self.convert_btn.config(state=tk.NORMAL)
        else:
            self.convert_btn.config(state=tk.DISABLED)
    
    def start_conversion(self):
        """Start the PDF conversion process."""
        response = messagebox.askyesno(
            "확인",
            "편집 중인 PPT 파일을 모두 종료 후 시작하세요.\n계속하시겠습니까?",
            icon=messagebox.WARNING
        )
        
        if not response:
            return
        
        self.convert_btn.config(state=tk.DISABLED)
        self.select_folder_btn.config(state=tk.DISABLED)
        
        threading.Thread(target=self.convert_files, daemon=True).start()
    
    def convert_single_file(self, ppt_path: str, pdf_path: str, file_number: int, total: int):
        """
        Convert a single PPT file to PDF (runs in worker thread).
        Each thread has its own PowerPoint instance.
        """
        converter = PowerPointConverter()
        
        try:
            if not converter.initialize_powerpoint():
                return False, f"PowerPoint 초기화 실패: {os.path.basename(ppt_path)}"
            
            self.conversion_queue.put(
                ("status", f"변환 중... ({file_number}/{total}): {os.path.basename(ppt_path)}")
            )
            
            success, error_msg = converter.convert_to_pdf(ppt_path, pdf_path)
            
            if success:
                list_index = next(
                    i for i, (p, _, _) in enumerate(self.file_pairs)
                    if p == ppt_path
                )
                self.conversion_queue.put(("converted", (list_index, pdf_path)))
                return True, ""
            else:
                self.conversion_queue.put(("warning", error_msg))
                return False, error_msg
                
        finally:
            converter.close()
    
    def convert_files(self):
        """Convert PPT files to PDF using parallel processing."""
        try:
            pending_files = [
                (ppt, pdf) for ppt, pdf, exists in self.file_pairs if not exists
            ]
            
            if not pending_files:
                return
            
            total = len(pending_files)
            success_count = 0
            failed_files = []
            
            cpu_count = multiprocessing.cpu_count()
            max_workers = min(cpu_count, 4)
            
            self.conversion_queue.put(
                ("status", f"{max_workers}개의 병렬 작업으로 {total}개 파일 변환 시작...")
            )
            
            with ThreadPoolExecutor(max_workers=max_workers) as executor:
                future_to_file = {
                    executor.submit(
                        self.convert_single_file, 
                        ppt_path, 
                        pdf_path, 
                        idx + 1, 
                        total
                    ): (ppt_path, pdf_path)
                    for idx, (ppt_path, pdf_path) in enumerate(pending_files)
                }
                
                for future in as_completed(future_to_file):
                    ppt_path, pdf_path = future_to_file[future]
                    try:
                        success, error_msg = future.result()
                        if success:
                            success_count += 1
                        else:
                            failed_files.append(error_msg)
                    except Exception as e:
                        error_msg = f"{os.path.basename(ppt_path)}: {str(e)}"
                        failed_files.append(error_msg)
                        self.conversion_queue.put(("warning", error_msg))
            
            if failed_files:
                self.conversion_queue.put(
                    ("conversion_complete_with_errors", (success_count, total, failed_files))
                )
            else:
                self.conversion_queue.put(("conversion_complete", success_count))
            
        except Exception as e:
            self.conversion_queue.put(("error", f"변환 중 오류: {str(e)}"))
    
    def update_converted_item(self, list_index: int, pdf_path: str):
        """Update UI when a file is successfully converted."""
        self.ppt_listbox.itemconfig(list_index, fg=COLOR_CONVERTED)
        self.pdf_listbox.delete(list_index)
        self.pdf_listbox.insert(list_index, pdf_path)
        
        self.file_pairs[list_index] = (
            self.file_pairs[list_index][0],
            pdf_path,
            True
        )
    
    def update_status(self, message: str):
        """Update the status bar."""
        self.status_label.config(text=f"상태: {message}")
    
    def check_queue(self):
        """Check the queue for updates from worker threads."""
        try:
            while True:
                msg_type, data = self.conversion_queue.get_nowait()
                
                if msg_type == "scan_complete":
                    self.display_file_list()
                    
                elif msg_type == "status":
                    self.update_status(data)
                    
                elif msg_type == "converted":
                    list_index, pdf_path = data
                    self.update_converted_item(list_index, pdf_path)
                    
                elif msg_type == "warning":
                    print(f"변환 경고: {data}")
                    
                elif msg_type == "conversion_complete":
                    count = data
                    self.update_status(f"{count}개 파일 변환 완료!")
                    self.convert_btn.config(state=tk.DISABLED)
                    self.select_folder_btn.config(state=tk.NORMAL)
                    messagebox.showinfo("완료", f"{count}개 파일의 PDF 변환이 완료되었습니다!")
                    
                elif msg_type == "conversion_complete_with_errors":
                    success_count, total, failed_files = data
                    self.update_status(f"{success_count}/{total}개 파일 변환 완료 ({len(failed_files)}개 실패)")
                    self.convert_btn.config(state=tk.DISABLED)
                    self.select_folder_btn.config(state=tk.NORMAL)
                    
                    error_summary = f"{success_count}/{total}개 파일 변환 완료\n\n실패한 파일:\n"
                    error_summary += "\n".join(f"• {err}" for err in failed_files[:10])
                    if len(failed_files) > 10:
                        error_summary += f"\n... 외 {len(failed_files) - 10}개"
                    
                    messagebox.showwarning("변환 완료 (일부 실패)", error_summary)
                    
                elif msg_type == "error":
                    messagebox.showerror("오류", data)
                    self.select_folder_btn.config(state=tk.NORMAL)
                    pending_count = sum(1 for _, _, exists in self.file_pairs if not exists)
                    if pending_count > 0:
                        self.convert_btn.config(state=tk.NORMAL)
                    
        except queue.Empty:
            pass
        
        self.after(100, self.check_queue)


def main():
    """Main entry point for the application."""
    app = PPTtoPDFConverter()
    app.mainloop()


if __name__ == "__main__":
    main()
