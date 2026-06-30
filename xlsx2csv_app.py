import os
import csv
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk
import pandas as pd
import pythoncom
import win32com.client
import subprocess
from tkinterdnd2 import DND_FILES, TkinterDnD

class ExcelToCsvConverterApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel to CSV Converter")
        self.root.geometry("650x550")
        self.root.configure(bg="#FFFFFF") # 머티리얼 디자인 기반 화이트 배경
        
        # 스타일 구성 (Themed Tkinter 활용)
        style = ttk.Style()
        style.theme_use('clam')
        style.configure("TProgressbar", thickness=15, troughcolor="#F1F3F4", background="#1A73E8")
        
        # 폰트 설정
        self.font_title = ("맑은 고딕", 16, "bold")
        self.font_body = ("맑은 고딕", 10)
        self.font_btn = ("맑은 고딕", 11, "bold")

        # 헤더 프레임 (Top)
        header_frame = tk.Frame(root, bg="#FFFFFF")
        header_frame.pack(fill=tk.X, padx=24, pady=(24, 12))
        
        title_label = tk.Label(header_frame, text="Excel to CSV Converter", font=self.font_title, bg="#FFFFFF", fg="#202124")
        title_label.pack(side=tk.LEFT)
        
        btn_about = tk.Button(header_frame, text="About", command=self.show_about, font=("맑은 고딕", 9, "bold"), bg="#F8F9FA", fg="#5F6368", relief=tk.FLAT, activebackground="#E8EAED", borderwidth=0, padx=12, pady=6, cursor="hand2")
        btn_about.pack(side=tk.RIGHT)

        # 메인 프레임
        main_frame = tk.Frame(root, bg="#FFFFFF")
        main_frame.pack(fill=tk.BOTH, expand=True, padx=24, pady=(0, 24))

        # 서브 타이틀/안내 문구
        desc_label = tk.Label(main_frame, text="엑셀 파일을 선택하거나 이 창에 드래그 앤 드롭 하세요.", font=self.font_body, bg="#FFFFFF", fg="#5F6368")
        desc_label.pack(anchor=tk.W, pady=(0, 20))

        # 변환 버튼
        self.btn_select = tk.Button(main_frame, text="엑셀 파일 선택", command=self.select_files_dialog, font=self.font_btn, bg="#1A73E8", fg="white", relief=tk.FLAT, activebackground="#1557B0", activeforeground="white", borderwidth=0, pady=12, cursor="hand2")
        self.btn_select.pack(fill=tk.X, pady=(0, 15))
        
        # 진행률 표시 (Progress Bar)
        self.progress = ttk.Progressbar(main_frame, style="TProgressbar", orient=tk.HORIZONTAL, mode='determinate')
        self.progress.pack(fill=tk.X, pady=(0, 15))
        self.progress_var = tk.DoubleVar()
        self.progress.config(variable=self.progress_var)

        # 로그 영역
        log_frame = tk.Frame(main_frame, bg="#DADCE0", padx=1, pady=1)
        log_frame.pack(fill=tk.BOTH, expand=True)
        
        self.log_area = scrolledtext.ScrolledText(log_frame, wrap=tk.WORD, font=self.font_body, bg="#F8F9FA", fg="#202124", relief=tk.FLAT, padx=15, pady=15)
        self.log_area.pack(fill=tk.BOTH, expand=True)
        
        # ⭐️ 드래그 앤 드롭 이벤트 바인딩 (전체 창 대상)
        self.root.drop_target_register(DND_FILES)
        self.root.dnd_bind('<<Drop>>', self.on_drop)
        
        self.log("시스템 준비 완료. 파일을 선택하거나 화면에 끌어다 놓으세요(Drag & Drop).\n")

    def show_about(self):
        """프로그램 소개 팝업"""
        about_text = (
            "Excel to CSV Converter v1.1\n\n"
            "일반 엑셀 파일뿐만 아니라 보안(DRM) 엑셀 파일도 "
            "백그라운드 엑셀 프로세스를 통해 CSV로 안전하게 해독/변환합니다.\n\n"
            "- 드래그 앤 드롭(Drag & Drop) 지원\n"
            "- 디자인 테마: Google Material Design\n"
            "- 지원 포맷: .xlsx, .xls\n"
            "- 특징: 다중 시트 자동 분할 추출 기능 지원"
        )
        messagebox.showinfo("About", about_text)

    def log(self, message):
        self.log_area.insert(tk.END, message + "\n")
        self.log_area.see(tk.END)
        self.root.update_idletasks()

    def on_drop(self, event):
        """파일 드래그 앤 드롭 처리 이벤트"""
        # tkinterdnd2가 반환하는 파일 경로들을 파이썬 리스트로 안전하게 변환
        files = self.root.tk.splitlist(event.data)
        
        # 확장자 필터링
        valid_files = [f for f in files if f.lower().endswith(('.xlsx', '.xls'))]
        
        if not valid_files:
            messagebox.showwarning("형식 오류", "엑셀 파일(.xlsx, .xls)만 변환할 수 있습니다.")
            return
            
        self.process_conversion(valid_files)

    def select_files_dialog(self):
        """파일 탐색기를 통한 파일 선택"""
        file_paths = filedialog.askopenfilenames(
            title="엑셀 파일 선택",
            filetypes=[("Excel Files", "*.xlsx *.xls")]
        )
        if file_paths:
            self.process_conversion(file_paths)

    def process_conversion(self, file_paths):
        """핵심 변환 시작 로직 (버튼/드래그앤드롭 공통)"""
        total_files = len(file_paths)
        
        # 변환 중 UI 락 처리
        self.btn_select.config(state=tk.DISABLED, bg="#8AB4F8", cursor="arrow") 
        self.progress_var.set(0)
        self.progress.config(maximum=total_files)
        
        self.log(f"총 {total_files}개의 파일 변환을 시작합니다...\n" + "-"*40)
        
        last_dir = ""
        
        for idx, file_path in enumerate(file_paths):
            last_dir = os.path.dirname(file_path)
            self.convert_file(file_path)
            
            # 진행률 바 업데이트
            self.progress_var.set(idx + 1)
            self.root.update_idletasks()
            
        self.log("-" * 40 + "\n모든 변환 작업이 완료되었습니다.")
        
        # UI 잠금 해제
        self.btn_select.config(state=tk.NORMAL, bg="#1A73E8", cursor="hand2")
        
        # 완료 팝업 및 폴더 열기 연동
        result = messagebox.askyesno("작업 완료", "모든 파일의 변환이 완료되었습니다.\n저장된 폴더를 여시겠습니까?")
        if result and last_dir:
            self.open_folder(last_dir)

    def open_folder(self, folder_path):
        """완료된 폴더 열기 (Windows OS 전용)"""
        try:
            os.startfile(folder_path)
        except AttributeError:
            if os.uname().sysname == 'Darwin':
                subprocess.Popen(['open', folder_path])
            else:
                subprocess.Popen(['xdg-open', folder_path])
        except Exception as e:
            self.log(f"폴더를 여는 중 오류 발생: {str(e)}")

    def convert_file(self, file_path):
        filename = os.path.basename(file_path)
        self.log(f"▶ 처리 중: {filename}")
        
        # 1차 시도: 일반 파일로 간주
        try:
            df_dict = pd.read_excel(file_path, sheet_name=None, engine='openpyxl')
            for sheet_name, df in df_dict.items():
                out_path = self.get_output_path(file_path, sheet_name)
                df.to_csv(out_path, index=False, encoding='utf-8-sig')
            self.log("   ↳ [성공] 일반 모드로 변환 완료.\n")
            return
            
        except Exception as e:
            self.log("   ↳ [안내] 보안 파일로 추정됨. 엑셀 백그라운드 프로세스로 우회 추출합니다.")
            
        # 2차 시도: 보안 파일로 간주
        self.convert_via_excel_com(file_path)

    def convert_via_excel_com(self, file_path):
        excel_app = None
        wb = None
        
        try:
            pythoncom.CoInitialize()
            try:
                excel_app = win32com.client.DispatchEx("Excel.Application")
            except Exception:
                self.log("   ↳ [에러] 이 PC에 Microsoft Excel이 설치되어 있지 않거나 제어할 수 없습니다.\n")
                return

            excel_app.Visible = False
            excel_app.DisplayAlerts = False
            
            wb = excel_app.Workbooks.Open(file_path, UpdateLinks=0, ReadOnly=True)
            
            for sheet in wb.Sheets:
                sheet_name = sheet.Name
                out_path = self.get_output_path(file_path, sheet_name)
                
                data = sheet.UsedRange.Value
                if data is None:
                    continue
                    
                with open(out_path, 'w', newline='', encoding='utf-8-sig') as f:
                    writer = csv.writer(f)
                    for row in data:
                        cleaned_row = ["" if cell is None else cell for cell in row]
                        writer.writerow(cleaned_row)
                        
            self.log("   ↳ [성공] 보안 모드(Excel COM)로 해독 및 변환 완료.\n")
            
        except Exception as e:
            self.log(f"   ↳ [실패] 보안 파일 변환 중 오류: {str(e)}\n")
        
        finally:
            if wb:
                wb.Close(SaveChanges=False)
            if excel_app:
                excel_app.Quit()
            pythoncom.CoUninitialize()

    def get_output_path(self, original_path, sheet_name):
        dir_name = os.path.dirname(original_path)
        base_name = os.path.splitext(os.path.basename(original_path))[0]
        safe_sheet_name = "".join([c for c in sheet_name if c not in r'\/:*?"<>|'])
        new_name = f"{base_name}_{safe_sheet_name}.csv"
        return os.path.join(dir_name, new_name)

if __name__ == "__main__":
    # 일반 tk.Tk() 대신 Drag&Drop을 지원하는 TkinterDnD.Tk() 사용
    root = TkinterDnD.Tk()
    app = ExcelToCsvConverterApp(root)
    root.mainloop()
