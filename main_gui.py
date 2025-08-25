# main_gui.py (수정된 버전)
import tkinter as tk
from tkinter import filedialog, scrolledtext
import os
import threading
# conversion_backend.py에서 process_file 함수를 임포트
from conversion_backend import process_file

class HwpConverterApp:
    def __init__(self, root):
        self.root = root
        self.root.title("HWP/HWPX to Markdown 변환기")
        self.root.geometry("700x500")

        self.file_paths = []
        # --- 수정: 기본 출력 폴더를 현재 작업 디렉토리로 설정 ---
        self.output_dir = tk.StringVar(value=os.getcwd())
        # ----------------------------------------------------

        # --- UI 위젯 설정 (기존과 거의 동일) ---
        # 파일 선택 프레임
        file_frame = tk.Frame(root, pady=5)
        file_frame.pack(fill=tk.X, padx=10)
        
        tk.Label(file_frame, text="변환할 파일:").pack(side=tk.LEFT)
        self.file_listbox = tk.Listbox(file_frame, selectmode=tk.MULTIPLE, height=5)
        self.file_listbox.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
        
        button_frame = tk.Frame(file_frame)
        button_frame.pack(side=tk.LEFT)
        add_button = tk.Button(button_frame, text="파일 추가", command=self.add_files)
        add_button.pack(fill=tk.X, pady=2)
        clear_button = tk.Button(button_frame, text="목록 지우기", command=self.clear_list)
        clear_button.pack(fill=tk.X, pady=2)

        # --- '저장 위치' UI 추가 ---
        output_frame = tk.Frame(root, pady=5)
        output_frame.pack(fill=tk.X, padx=10)

        tk.Label(output_frame, text="저장 위치:").pack(side=tk.LEFT)
        # 사용자가 경로를 직접 수정할 수 없도록 readonly 상태로 설정
        output_entry = tk.Entry(output_frame, textvariable=self.output_dir, state='readonly')
        output_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
        output_button = tk.Button(output_frame, text="폴더 선택", command=self.select_output_dir)
        output_button.pack(side=tk.LEFT)
        # ----------------------------

        # 실행 버튼
        self.convert_button = tk.Button(root, text="변환 시작", command=self.start_conversion_thread, font=('Helvetica', 10, 'bold'))
        self.convert_button.pack(pady=10, fill=tk.X, padx=10)

        # 로그 출력창
        tk.Label(root, text="진행 상황 로그:").pack(anchor='w', padx=10)
        self.log_text = scrolledtext.ScrolledText(root, wrap=tk.WORD, height=15)
        self.log_text.pack(pady=5, padx=10, fill=tk.BOTH, expand=True)
        self.log_text.configure(state='disabled')

    def add_files(self):
        paths = filedialog.askopenfilenames(
            title="변환할 파일을 선택하세요",
            filetypes=[("한컴 문서", "*.hwp *.hwpx"), ("모든 파일", "*.*")]
        )
        for path in paths:
            if path not in self.file_paths:
                self.file_paths.append(path)
                self.file_listbox.insert(tk.END, os.path.basename(path))

    def clear_list(self):
        self.file_paths.clear()
        self.file_listbox.delete(0, tk.END)

    # --- '저장 위치' 선택 함수 ---
    def select_output_dir(self):
        path = filedialog.askdirectory(title="결과를 저장할 폴더를 선택하세요")
        if path:
            self.output_dir.set(path)
    # ---------------------------
    
    def log(self, message):
        self.log_text.configure(state='normal')
        self.log_text.insert(tk.END, message + "\n")
        self.log_text.see(tk.END)
        self.log_text.configure(state='disabled')

    def conversion_worker(self):
        try:
            # --- 수정: GUI에서 설정된 출력 디렉토리를 가져옴 ---
            output_dir = self.output_dir.get()
            # -----------------------------------------------

            if not os.path.exists(output_dir):
                os.makedirs(output_dir)

            for file_path in self.file_paths:
                # --- 수정: process_file 호출 시 output_dir 전달 ---
                process_file(file_path, output_dir, self.log)
                # ------------------------------------------------
            
            self.log("\n✨ 모든 작업이 완료되었습니다.")
        finally:
            self.convert_button.config(state=tk.NORMAL)

    def start_conversion_thread(self):
        if not self.file_paths:
            self.log("변환할 파일을 먼저 추가해주세요.")
            return
        
        self.convert_button.config(state=tk.DISABLED)
        self.log("--- 변환 작업을 시작합니다 ---")
        
        thread = threading.Thread(target=self.conversion_worker)
        thread.daemon = True
        thread.start()

if __name__ == "__main__":
    try:
        import pythoncom
        pythoncom.CoInitialize()
    except ImportError:
        pass

    root = tk.Tk()
    app = HwpConverterApp(root)
    root.mainloop()

