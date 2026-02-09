# -*- coding: utf-8 -*-
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from excel_generator import ExcelGenerator
import os

class ExcelGeneratorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("시험결과 엑셀 생성기")
        self.root.geometry("800x700")
        
        # 분석항목 데이터 (항목명: [관련기준, 분석방법/장비, 단위])
        self.items_data = {
            "pH": ["-", "ES 04306.1c / pH미터", "-"],
            "SS": ["-", "ES 04303.1b / 전자식지시저울", "mg/L"],
            "T-N": ["-", "ES 04363.4c / CFA", "mg/L"],
            "T-P": ["-", "ES 04362.2b / CFA", "mg/L"],
            "TOC": ["-", "ES 04311.1c / TOC-L", "mg/L"],
            "DOC": ["-", "ES 04311.1c / TOC-L", "mg/L"],
            "BOD": ["-", "ES 04305.1c / DO미터", "mg/L"],
            "CODMn": ["-", "ES 04315.1b / 수욕조", "mg/L"],
            "총노말헥산": ["-", "ES 04302.1b / 전자식지시저울", "mg/L"],
            "n-H(광)": ["-", "ES 04302.1b / 전자식지시저울", "mg/L"],
            "n-H(동식물류)": ["-", "ES 04302.1b / 전자식지시저울", "mg/L"],
            "ABS": ["-", "ES 04359.2b / CFA", "mg/L"],
            "총대장균군": ["-", "ES 04363.4c / 인큐베이터", "총대장균군/100mL"],
            "총대장균군(mL)": ["-", "ES 04701.3d / 인큐베이터", "총대장균군/mL"],
            "생태독성": ["-", "ES 04704.1b / 인큐베이터", "TU"],
            "UV254": ["-", "UV / 흡광광도계", "-"],
            "Chl-a": ["-", "ES 04312.1a / UV", "mg/L"],
            "NH3-N": ["-", "ES 04355.1 / UV", "mg/L"],
            "NO2-N": ["-", "ES 04350.1b / UV", "mg/L"],
            "NO3-N": ["-", "ES 04350.1b / UV", "mg/L"],
            "PO4-P": ["-", "ES 04350.1b / UV", "mg/L"],
            "탁도": ["-", "ES 04313.1c / 탁도계", "NTU"],
            "페놀류": ["-", "ES 04365.2b / CFA", "mg/L"],
            "DO": ["-", "ES 04308.2c / DO미터", "mg/L"],
            "Ni": ["-", "ES 04403.3a / ICP/OES", "mg/L"],
            "Mn": ["-", "ES 04404.3a / ICP/OES", "mg/L"],
            "Fe": ["-", "ES 04412.3a / ICP/OES", "mg/L"],
            "Cr": ["-", "ES 04414.3a / ICP/OES", "mg/L"],
            "Zn": ["-", "ES 04404.3a / ICP/OES", "mg/L"],
            "Sn": ["-", "ES 04414.3a / ICP/OES", "mg/L"],
            "Ba": ["-", "ES 04405.2a / ICP/OES", "mg/L"],
            "F": ["-", "ES 04350.1b / Ion Chromatography", "mg/L"],
            "염소화합물": ["-", "ES 04366.1b / Ion Chromatography", "mg/L"],
            "황산이온": ["-", "ES 04366.1b / Ion Chromatography", "mg/L"],
            "퍼클로레이트": ["-", "ES 04364.1c / LC-MS/MS", "mg/L"],
            "PFOA": ["-", "ES 04506.1 / LC-MS/MS", "μg/L"],
            "PFOS": ["-", "ES 04506.1 / LC-MS/MS", "μg/L"],
            "PFHxS": ["-", "ES 04506.1 / LC-MS/MS", "μg/L"],
            "색도": ["-", "ES 04304.1c / UV", "도"],
            "Ca": ["-", "ES 04400.3c / ICP", "mg/L"],
            "온도": ["-", "ES 04307.1b / 수질다항목측정기", "℃"],
            "m,p-자일렌": ["-", "ES 04603.2b / HS-GC/MS", "mg/L"],
            "o-자일렌": ["-", "ES 04603.2b / HS-GC/MS", "mg/L"],
            "톨루엔": ["-", "ES 04603.2b / HS-GC/MS", "mg/L"],
            "Ca(EPA)": ["-", "EPA Method 200.7 / ICP/OES", "mg/L"],
            "총알칼리도": ["-", "KS I ISO9963-1 / -", "mg/L"],
            "전기전도도": ["-", "ES 04310.1d / 전기전도도 측정기", "uS/cm"],
            "SiO2": ["-", "Standard Method 4500-SiO2 / UV", "mg/L"],
            "Cl-": ["-", "ES 04350.1b / Ion Chromatography", "mg/L"],
            "헥사클로로벤젠": ["-", "ES 04606.1 / GC-MS", "mg/L"],
            "Cu": ["-", "ES 04401.3a / ICP/OES", "mg/L"],
            "Pb": ["-", "ES 04402.3a / ICP/OES", "mg/L"],
            "Cd": ["-", "ES 04413.3a / ICP/OES", "mg/L"],
            "Se": ["-", "ES 04404.3a / ICP/OES", "mg/L"],
            "Sb": ["-", "ES 04405.2a / ICP/OES", "mg/L"],
            "As": ["-", "ES 04406.3a / ICP/OES", "mg/L"],
            "Hg": ["-", "ES 04408.1b / 수은분석기", "mg/L"],
            "CN": ["-", "ES 04353.3b / CFA", "mg/L"],
            "유기인": ["-", "ES 04503.1c / GC-NPD", "mg/L"],
            "6가크롬": ["-", "ES 04415.2c / UV", "mg/L"],
            "트리클로로에틸렌": ["-", "ES 04603.2b / GC/MS", "mg/L"],
            "테트라클로로에틸렌": ["-", "ES 04603.2b / GC/MS", "mg/L"],
            "디클로로메탄": ["-", "ES 04603.2b / GC/MS", "mg/L"],
            "벤젠": ["-", "ES 04603.2b / GC/MS", "mg/L"],
            "사염화탄소": ["-", "ES 04603.2b / GC/MS", "mg/L"],
            "1,1-디클로로에틸렌": ["-", "ES 04413.3a / GC/MS", "mg/L"],
            "1,2-디클로로에탄": ["-", "ES 04603.2b / GC/MS", "mg/L"],
            "클로로포름": ["-", "ES 04603.2b / GC/MS", "mg/L"],
            "염화비닐": ["-", "ES 04400.3c / GC/MS", "mg/L"],
            "아크릴로니트릴": ["-", "ES 04603.2b / GC/MS", "mg/L"],
            "브로모폼": ["-", "ES 04602.1b / GC/MS", "mg/L"],
            "스티렌": ["-", "ES 04610.1 / GC/MS", "mg/L"],
            "나프탈렌": ["-", "ES 04603.2b / GC/MS", "mg/L"],
            "PCB": ["-", "ES 04504.1b / GC-ECD", "mg/L"],
            "DEHA": ["-", "ES 04505.1 / GC-MS", "mg/L"],
            "페놀": ["-", "ES 04611.1 / GC-MS", "mg/L"],
            "펜타클로로페놀": ["-", "ES 04612.1 / GC-MS", "mg/L"],
            "DEHP": ["-", "ES 04501.1b / GC-MS", "mg/L"],
            "1,4-다이옥산": ["-", "ES 04601.4b / GC-MS", "mg/L"],
            "아크릴아미드": ["-", "ES 04609.2 / LC-MS/MS", "mg/L"],
            "폼알데하이드": ["-", "ES 04605.3 / HS-GC/MS", "mg/L"],
            "에피클로로하이드린": ["-", "ES 04608.1 / GC-MS", "mg/L"]
        }
        
        self.all_items = list(self.items_data.keys())
        
        self.selected_items = []
        self.checkboxes = {}
        
        self.create_widgets()
        
    def create_widgets(self):
        # 메인 프레임
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # 기관명 입력
        ttk.Label(main_frame, text="기관명:").grid(row=0, column=0, sticky=tk.W, pady=5)
        self.client_name_entry = ttk.Entry(main_frame, width=40)
        self.client_name_entry.grid(row=0, column=1, sticky=tk.W, pady=5)
        
        # 의뢰번호 입력
        ttk.Label(main_frame, text="의뢰번호:").grid(row=1, column=0, sticky=tk.W, pady=5)
        self.client_id_entry = ttk.Entry(main_frame, width=40)
        self.client_id_entry.grid(row=1, column=1, sticky=tk.W, pady=5)
        
        # 시료 개수 입력
        ttk.Label(main_frame, text="시료 개수:").grid(row=2, column=0, sticky=tk.W, pady=5)
        self.sample_count_spinbox = ttk.Spinbox(main_frame, from_=1, to=50, width=10)
        self.sample_count_spinbox.set(5)
        self.sample_count_spinbox.grid(row=2, column=1, sticky=tk.W, pady=5)
        
        # 분석항목 선택 프레임
        items_label = ttk.Label(main_frame, text="분석항목 선택:", font=('', 10, 'bold'))
        items_label.grid(row=3, column=0, columnspan=2, sticky=tk.W, pady=(15, 5))
        
        # 스크롤 가능한 프레임
        canvas_frame = ttk.Frame(main_frame)
        canvas_frame.grid(row=4, column=0, columnspan=2, sticky=(tk.W, tk.E, tk.N, tk.S), pady=5)
        
        canvas = tk.Canvas(canvas_frame, height=300)
        scrollbar = ttk.Scrollbar(canvas_frame, orient="vertical", command=canvas.yview)
        scrollable_frame = ttk.Frame(canvas)
        
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        # 체크박스 생성 (5열로 배치)
        for idx, item in enumerate(self.all_items):
            var = tk.BooleanVar()
            cb = ttk.Checkbutton(scrollable_frame, text=item, variable=var)
            cb.grid(row=idx//5, column=idx%5, sticky=tk.W, padx=5, pady=2)
            self.checkboxes[item] = var
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        # 버튼 프레임
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=5, column=0, columnspan=2, pady=20)
        
        ttk.Button(button_frame, text="전체 선택", command=self.select_all).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="전체 해제", command=self.deselect_all).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="엑셀 생성", command=self.generate_excel).pack(side=tk.LEFT, padx=5)
        
        # 그리드 가중치 설정
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        main_frame.rowconfigure(4, weight=1)
        
    def select_all(self):
        """모든 항목 선택"""
        for var in self.checkboxes.values():
            var.set(True)
    
    def deselect_all(self):
        """모든 항목 해제"""
        for var in self.checkboxes.values():
            var.set(False)
    
    def generate_excel(self):
        """엑셀 파일 생성"""
        # 입력값 검증
        client_name = self.client_name_entry.get().strip()
        client_id = self.client_id_entry.get().strip()
        
        if not client_name:
            messagebox.showerror("오류", "기관명을 입력해주세요.")
            return
        
        if not client_id:
            messagebox.showerror("오류", "의뢰번호를 입력해주세요.")
            return
        
        # 선택된 항목 수집
        selected = [item for item, var in self.checkboxes.items() if var.get()]
        
        if not selected:
            messagebox.showerror("오류", "최소 1개 이상의 분석항목을 선택해주세요.")
            return
        
        try:
            sample_count = int(self.sample_count_spinbox.get())
        except ValueError:
            messagebox.showerror("오류", "시료 개수는 숫자여야 합니다.")
            return
        
        # 저장 경로 선택
        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
            initialfile=f"시험결과_{client_name}.xlsx"
        )
        
        if not file_path:
            return
        
        try:
            # 선택된 항목의 상세 정보 수집
            selected_items_detail = {}
            for item in selected:
                if item in self.items_data:
                    selected_items_detail[item] = self.items_data[item]
            
            # 엑셀 생성
            generator = ExcelGenerator()
            generator.create_excel(client_name, client_id, selected, sample_count, file_path, selected_items_detail)
            
            messagebox.showinfo("완료", f"엑셀 파일이 생성되었습니다.\n{file_path}")
            
        except Exception as e:
            messagebox.showerror("오류", f"엑셀 생성 중 오류가 발생했습니다:\n{str(e)}")

if __name__ == "__main__":
    root = tk.Tk()
    app = ExcelGeneratorApp(root)
    root.mainloop()
