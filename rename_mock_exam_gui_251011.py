# rename_mock_exam_gui.py
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
import re
import uuid
import csv
import datetime
import zipfile
import shutil
import openpyxl


def looks_converted(name_without_ext: str, suffix: str) -> bool:
    """변환된 파일명인지 엄밀하게 검사"""
    # 숫자 증가형 접미사인지 감지: 예) -1, _01 등
    m = re.match(r"^(?P<prefix>.*?)(?P<num>\d+)$", suffix or "")
    if m:
        # '-1' → '-' / '_01' → '_'
        head = suffix[: -len(m.group("num"))]
        # ex) 1600-1, 1600-2 ... 또는 1600_01, 1600_02 ...
        return bool(re.match(rf"^\d+{re.escape(head)}\d+$", name_without_ext))
    else:
        # 숫자 증가형이 아닌 고정 접미사라면: 1600_X, 1600_X, ...
        return name_without_ext.endswith(suffix or "")


def validate_no_collisions(plans, folder):
    """리네임 계획에서 파일명 충돌을 검사"""
    seen = set()
    conflicts = []
    for _, dst in plans:
        if dst in seen or (folder / dst).exists():
            conflicts.append(dst)
        seen.add(dst)
    return conflicts


class ImageRenamerGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("🎨 이미지 파일 일괄 리네임 도구")
        self.root.geometry("900x800")
        self.root.resizable(True, True)
        self.root.configure(bg='#f0f0f0')

        # 엑셀 데이터베이스 초기화
        self.excel_data = []
        self.excel_path = Path(__file__).parent / "index_examcode.xlsx"
        self.load_excel_database()

        # 스타일 설정
        style = ttk.Style()
        style.theme_use('clam')

        # 커스텀 스타일 정의
        style.configure('Title.TLabel', font=('맑은 고딕', 18, 'bold'), foreground='#2c3e50')
        style.configure('Header.TLabel', font=('맑은 고딕', 12, 'bold'), foreground='#34495e')
        style.configure('Info.TLabel', font=('맑은 고딕', 9), foreground='#7f8c8d')
        style.configure('Custom.TButton', font=('맑은 고딕', 10, 'bold'), padding=(10, 5))
        style.configure('Mode.TRadiobutton', font=('맑은 고딕', 11), foreground='#2c3e50')
        style.configure('Custom.TCheckbutton', font=('맑은 고딕', 10))

        self.setup_ui()

    def setup_ui(self):
        # 메인 프레임
        main_frame = ttk.Frame(self.root, padding="20")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

        # 제목
        title_label = ttk.Label(main_frame, text="🎨 Image Batch Rename Tool (이미지 파일 일괄 리네임 도구)", style='Title.TLabel')
        title_label.grid(row=0, column=0, columnspan=3, pady=(0, 30))

        # 부제목
        subtitle_label = ttk.Label(main_frame, text="Supporting Normal Mode and Answer Sheet Mode (문제모드와 해설지 모드를 지원하는 강력한 리네임 도구)", style='Info.TLabel')
        subtitle_label.grid(row=1, column=0, columnspan=3, pady=(0, 20))

        # 검색 버튼 (상단 배치)
        search_button_frame = ttk.Frame(main_frame)
        search_button_frame.grid(row=2, column=0, columnspan=3, pady=(0, 15))
        ttk.Button(search_button_frame, text="🔎 Search Index/Exam (인덱스/시험정보 검색)", command=self.open_search_dialog, style='Custom.TButton').pack()

        # 폴더 선택
        folder_frame = ttk.LabelFrame(main_frame, text="📁 Folder Selection (폴더 선택)", padding="15")
        folder_frame.grid(row=3, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 15))

        ttk.Label(folder_frame, text="Image Folder (이미지 폴더):", style='Header.TLabel').grid(row=0, column=0, sticky=tk.W, pady=(0, 5))
        self.folder_var = tk.StringVar()
        folder_entry = ttk.Entry(folder_frame, textvariable=self.folder_var, width=60, font=('맑은 고딕', 10))
        folder_entry.grid(row=1, column=0, sticky=(tk.W, tk.E), padx=(0, 10), pady=5)
        ttk.Button(folder_frame, text="📂 Browse (찾아보기)", command=self.browse_folder, style='Custom.TButton').grid(row=1, column=1, pady=5)

        folder_frame.columnconfigure(0, weight=1)

        # 모드 선택
        mode_frame = ttk.LabelFrame(main_frame, text="⚙️ Mode Selection (모드 선택)", padding="15")
        mode_frame.grid(row=4, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 15))

        self.mode_var = tk.StringVar(value="normal")
        ttk.Radiobutton(mode_frame, text="📝 Normal Mode (일반 모드)", variable=self.mode_var, value="normal", style='Mode.TRadiobutton').grid(row=0, column=0, sticky=tk.W, padx=(0, 30))
        ttk.Radiobutton(mode_frame, text="📚 Answer Sheet Mode (해설지 모드)", variable=self.mode_var, value="explanation", style='Mode.TRadiobutton').grid(row=0, column=1, sticky=tk.W)
        
        # 도움말 버튼들
        ttk.Button(mode_frame, text="❓ Normal Help", command=self.show_normal_help, style='Custom.TButton').grid(row=0, column=2, sticky=tk.W, padx=(20, 0))
        ttk.Button(mode_frame, text="❓ Answer Help", command=self.show_answer_help, style='Custom.TButton').grid(row=0, column=3, sticky=tk.W, padx=(10, 0))

        # 설정 프레임 (모드에 따라 동적으로 변경)
        self.settings_frame = ttk.LabelFrame(main_frame, text="⚙️ Settings (설정)", padding="15")
        self.settings_frame.grid(row=5, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 15))

        # 1줄로 시작 번호와 접미사 배치
        settings_input_frame = ttk.Frame(self.settings_frame)
        settings_input_frame.grid(row=0, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=5)

        # 시작 번호
        ttk.Label(settings_input_frame, text="Start Number:", style='Header.TLabel').pack(side=tk.LEFT, padx=(0, 5))
        self.start_num_var = tk.StringVar(value="1")
        start_num_entry = ttk.Entry(settings_input_frame, textvariable=self.start_num_var, width=15, font=('맑은 고딕', 10))
        start_num_entry.pack(side=tk.LEFT, padx=(0, 20))

        # 접미사 (일반 모드용)
        self.suffix_label = ttk.Label(settings_input_frame, text="Suffix:", style='Header.TLabel')
        self.suffix_label.pack(side=tk.LEFT, padx=(0, 5))
        self.suffix_var = tk.StringVar(value="-1")
        self.suffix_entry = ttk.Entry(settings_input_frame, textvariable=self.suffix_var, width=15, font=('맑은 고딕', 10))
        self.suffix_entry.pack(side=tk.LEFT, padx=(0, 10))

        # 설명 라벨 (모드에 따라 동적으로 변경)
        self.desc_label = ttk.Label(settings_input_frame, text="", style='Info.TLabel')
        self.desc_label.pack(side=tk.LEFT, padx=(10, 0))

        # 모드 변경 이벤트 바인딩
        self.mode_var.trace('w', self.on_mode_change)
        self.on_mode_change()  # 초기 상태 설정

        # 옵션 (토글 가능)
        self.options_visible = tk.BooleanVar(value=False)
        options_header_frame = ttk.Frame(main_frame)
        options_header_frame.grid(row=6, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 5))

        self.options_toggle_btn = ttk.Button(options_header_frame, text="▶ Advanced Options (고급 옵션)",
                                             command=self.toggle_options, style='Custom.TButton')
        self.options_toggle_btn.pack(side=tk.LEFT)

        # 옵션 컨텐츠 프레임
        self.options_content_frame = ttk.Frame(main_frame)
        # 초기에는 숨김

        self.dry_run_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(self.options_content_frame, text="🔍 Preview Only", variable=self.dry_run_var, style='Custom.TCheckbutton').grid(row=0, column=0, sticky=tk.W, pady=5, padx=20)

        self.confirm_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(self.options_content_frame, text="✅ Confirm Before Change", variable=self.confirm_var, style='Custom.TCheckbutton').grid(row=1, column=0, sticky=tk.W, pady=5, padx=20)

        self.force_convert_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(self.options_content_frame, text="🔄 Force Convert", variable=self.force_convert_var, style='Custom.TCheckbutton').grid(row=2, column=0, sticky=tk.W, pady=5, padx=20)

        self.backup_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(self.options_content_frame, text="💾 Create Backup ZIP", variable=self.backup_var, style='Custom.TCheckbutton').grid(row=3, column=0, sticky=tk.W, pady=5, padx=20)

        # 버튼들
        self.button_frame = ttk.Frame(main_frame)
        self.button_frame.grid(row=8, column=0, columnspan=3, pady=(0, 20))

        ttk.Button(self.button_frame, text="🔍 Preview (미리보기)", command=self.preview_rename, style='Custom.TButton').pack(side=tk.LEFT, padx=(0, 10))
        ttk.Button(self.button_frame, text="🚀 Execute (실제 변경)", command=self.execute_rename, style='Custom.TButton').pack(side=tk.LEFT, padx=(0, 10))
        ttk.Button(self.button_frame, text="🔄 Reset (초기화)", command=self.reset_form, style='Custom.TButton').pack(side=tk.LEFT, padx=(0, 10))

        # 결과 표시 영역
        self.result_frame = ttk.LabelFrame(main_frame, text="📋 Results (결과)", padding="15")
        self.result_frame.grid(row=9, column=0, columnspan=3, sticky=(tk.W, tk.E, tk.N, tk.S), pady=(0, 10))

        # 스크롤바가 있는 텍스트 위젯
        self.result_text = tk.Text(self.result_frame, height=18, width=100, font=('맑은 고딕', 9), bg='#f8f9fa', fg='#2c3e50', relief='flat', bd=0)
        scrollbar = ttk.Scrollbar(self.result_frame, orient=tk.VERTICAL, command=self.result_text.yview)
        self.result_text.configure(yscrollcommand=scrollbar.set)

        self.result_text.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), padx=(0, 5))
        scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))

        # 그리드 가중치 설정
        main_frame.columnconfigure(1, weight=1)
        main_frame.rowconfigure(9, weight=1)
        self.result_frame.columnconfigure(0, weight=1)
        self.result_frame.rowconfigure(0, weight=1)
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)

    def on_mode_change(self, *_args):
        """모드 변경 시 UI 업데이트"""
        mode = self.mode_var.get()
        if mode == "normal":
            # 일반 모드: 시작번호와 접미사 표시
            self.suffix_label.pack(side=tk.LEFT, padx=(0, 5))
            self.suffix_entry.pack(side=tk.LEFT, padx=(0, 10))
            self.desc_label.config(text="(Ex: 1600 → 1600-1, 1600-2, ...)")
        else:  # explanation mode
            # 해설지 모드: 접미사 숨기기
            self.suffix_label.pack_forget()
            self.suffix_entry.pack_forget()
            self.desc_label.config(text="(Ex: 1 → 1_SOL-1.png)")

    def toggle_options(self):
        """옵션 영역 토글"""
        if self.options_visible.get():
            # 숨기기
            self.options_content_frame.grid_forget()
            self.options_toggle_btn.config(text="▶ Advanced Options (고급 옵션)")
            self.options_visible.set(False)
        else:
            # 보이기 (row 7 위치에 배치, 버튼 프레임은 row 8, 결과는 row 9)
            self.options_content_frame.grid(row=7, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 10))
            self.options_toggle_btn.config(text="▼ Advanced Options (고급 옵션)")
            self.options_visible.set(True)

    def browse_folder(self):
        # 파일 하나를 선택하면 그 파일이 있는 폴더를 자동으로 설정
        # 이렇게 하면 파일 목록을 볼 수 있음
        file_path = filedialog.askopenfilename(
            title="Select any file in the folder (폴더 안의 아무 파일이나 선택하세요)",
            filetypes=[
                ("Image files", "*.png *.jpg *.jpeg *.webp"),
                ("All files", "*.*")
            ]
        )

        if file_path:
            # 선택한 파일의 폴더를 가져옴
            folder = str(Path(file_path).parent)
            self.folder_var.set(folder)
            # 폴더 선택 시 파일 미리보기
            self.show_folder_preview(Path(folder))
        else:
            # 파일 선택을 취소한 경우 일반 폴더 선택 다이얼로그 표시
            folder = filedialog.askdirectory(
                title="Or select folder directly (또는 폴더를 직접 선택하세요)"
            )
            if folder:
                self.folder_var.set(folder)
                self.show_folder_preview(Path(folder))

    def show_folder_preview(self, folder):
        """폴더 내 파일 미리보기"""
        self.result_text.delete(1.0, tk.END)
        self.log_message(f"📁 선택된 폴더: {folder}\n")

        try:
            image_exts = {".png", ".jpg", ".jpeg", ".webp"}
            all_files = list(folder.iterdir())
            image_files = [f for f in all_files if f.is_file() and f.suffix.lower() in image_exts]
            other_files = [f for f in all_files if f.is_file() and f.suffix.lower() not in image_exts]
            dirs = [f for f in all_files if f.is_dir()]

            image_files.sort(key=lambda p: self.natural_key(p.name))
            other_files.sort(key=lambda p: self.natural_key(p.name))
            dirs.sort(key=lambda p: self.natural_key(p.name))

            if image_files:
                self.log_message(f"🖼️ 이미지 파일 ({len(image_files)}개):")
                for f in image_files[:20]:  # 최대 20개만 표시
                    self.log_message(f"  • {f.name}")
                if len(image_files) > 20:
                    self.log_message(f"  ... 외 {len(image_files) - 20}개")
            else:
                self.log_message("ℹ️ 이미지 파일이 없습니다.")

            if other_files:
                self.log_message(f"\n📄 기타 파일 ({len(other_files)}개):")
                for f in other_files[:10]:
                    self.log_message(f"  • {f.name}")
                if len(other_files) > 10:
                    self.log_message(f"  ... 외 {len(other_files) - 10}개")

            if dirs:
                self.log_message(f"\n📂 하위 폴더 ({len(dirs)}개):")
                for d in dirs[:10]:
                    self.log_message(f"  • {d.name}/")
                if len(dirs) > 10:
                    self.log_message(f"  ... 외 {len(dirs) - 10}개")

        except Exception as e:
            self.log_message(f"⚠️ 폴더 읽기 오류: {e}")
    
    def show_normal_help(self):
        """일반 모드 도움말 표시"""
        help_text = """
📝 Normal Mode Help (일반 모드 도움말)

🔹 Purpose (목적):
Group-based sequential numbering with custom suffix (그룹별 순차 번호 매기기)

🔹 How it works (작동 방식):
• Groups files by base number (기본 번호로 파일 그룹화)
• Files without hyphen get suffix-1 (하이픈 없는 파일은 접미사-1)
• Files with hyphen get suffix-2, suffix-3... (하이픈 있는 파일들은 접미사-2, 접미사-3...)
• Each group gets sequential number (각 그룹마다 순차 번호 할당)
• Already converted files are skipped (이미 변환된 파일들은 건너뛰기)

🔹 Examples (예시):
Files: 1.png, 1-1.png, 1-2.png, 4-1.png, 5-1.png
Start Number: 1, Suffix: -1
→ 1-1.png, 1-2.png, 1-3.png, 2-1.png, 3-1.png

🔹 Settings (설정):
• Start Number (시작 번호): First number to use (사용할 첫 번째 번호)
• Suffix (접미사): Text to append (추가할 텍스트, 예: -1, -A, _01)
• Force Convert (강제 변환): Convert already converted files (이미 변환된 파일도 다시 변환)
        """
        messagebox.showinfo("Normal Mode Help (일반 모드 도움말)", help_text)
    
    def show_answer_help(self):
        """해설지 모드 도움말 표시"""
        help_text = """
📚 Answer Sheet Mode Help (해설지 모드 도움말)

🔹 Purpose (목적):
Convert problem files to answer sheet format (문제 파일을 해설지 형식으로 변환)

🔹 How it works (작동 방식):
• Groups files by base number (기본 번호로 파일 그룹화)
• Files without hyphen get _SOL-1 (하이픈 없는 파일은 _SOL-1)
• Files with hyphen get _SOL-2, _SOL-3... (하이픈 있는 파일들은 _SOL-2, _SOL-3...)
• Final number = start number (최종 번호 = 시작 번호)
• Already converted files (_SOL-*) are skipped (이미 변환된 파일들은 건너뛰기)

🔹 Examples (예시):
Files: 7.png, 7-1.png, 7-2.png
Start Number: 7770
→ 7770_SOL-1.png, 7770_SOL-2.png, 7770_SOL-3.png

Calculation (계산):
• Start number: 7770
• Final number: 7770
• Order: 7.png → _SOL-1, 7-1.png → _SOL-2, 7-2.png → _SOL-3

🔹 Settings (설정):
• Start Number (시작 번호): Starting number for answer sheets (해설지 시작 번호)
• Force Convert (강제 변환): Convert already converted files (이미 변환된 파일도 다시 변환)
        """
        messagebox.showinfo("Answer Sheet Mode Help (해설지 모드 도움말)", help_text)

    def reset_form(self):
        self.folder_var.set("")
        self.start_num_var.set("1")
        self.suffix_var.set("-1")
        self.mode_var.set("normal")
        self.dry_run_var.set(True)
        self.confirm_var.set(True)
        self.force_convert_var.set(False)
        self.result_text.delete(1.0, tk.END)
        self.on_mode_change()  # UI 상태 업데이트

    def log_message(self, message):
        self.result_text.insert(tk.END, message + "\n")
        self.result_text.see(tk.END)
        self.root.update()

    def natural_key(self, s: str):
        """자연 정렬을 위한 키 함수"""
        return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", s)]

    def collect_images(self, folder: Path):
        """폴더에서 이미지 파일들을 수집하고 정렬"""
        image_exts = {".png", ".jpg", ".jpeg", ".webp"}
        all_files = list(folder.iterdir())
        files = [p for p in all_files if p.is_file() and p.suffix.lower() in image_exts]
        files.sort(key=lambda p: self.natural_key(p.name))
        
        # 디버깅 정보
        self.log_message(f"📁 폴더: {folder}")
        self.log_message(f"📄 전체 파일 수: {len(all_files)}")
        self.log_message(f"🖼️ 이미지 파일 수: {len(files)}")
        if files:
            self.log_message(f"📋 발견된 이미지 파일들:")
            for f in files:
                self.log_message(f"  - {f.name}")
        else:
            self.log_message("⚠️ 이미지 파일을 찾을 수 없습니다!")
            self.log_message("지원 형식: .png, .jpg, .jpeg, .webp")
        
        return files

    def plan_names(self, files, start_num: int, suffix: str = None):
        """리네임 계획을 세움 (통합 함수)"""
        plans = []
        
        mode = self.mode_var.get()
        self.log_message(f"🔧 {mode} 모드 계획 생성 시작")
        self.log_message(f"📊 처리할 파일 수: {len(files)}")
        self.log_message(f"🔢 시작 번호: {start_num}")
        if suffix:
            self.log_message(f"📝 접미사: {suffix}")
        self.log_message(f"🔄 강제 변환: {self.force_convert_var.get()}")
        
        if mode == "normal":
            # 일반 모드: 순차 번호 할당
            return self.plan_names_normal(files, start_num, suffix)
        else:
            # 해설지 모드: 그룹별 순차 처리
            return self.plan_names_explanation(files, start_num)
    
    def plan_names_normal(self, files, start_num: int, suffix: str):
        """일반 모드 리네임 계획을 세움 (그룹별 순차 처리)"""
        plans = []

        # 파일들을 그룹별로 분류 (같은 기본 번호끼리)
        groups = {}
        skipped_count = 0
        for src in files:
            name_without_ext = src.stem

            # 강제 변환 모드가 아닌 경우, 이미 변환된 파일들은 건너뛰기
            if not self.force_convert_var.get() and looks_converted(name_without_ext, suffix):
                self.log_message(f"⏭️ 건너뛰기: {src.name} (이미 변환됨)")
                skipped_count += 1
                continue

            # 기본 번호 추출 보강: _SOL- 패턴 우선 처리, 없으면 하이픈 앞의 숫자 사용
            if '_SOL-' in name_without_ext:
                base_number_str = name_without_ext.split('_SOL-')[0]
            elif '-' in name_without_ext:
                base_number_str = name_without_ext.split('-')[0]
            else:
                base_number_str = name_without_ext

            try:
                base_number = int(base_number_str)
                if base_number not in groups:
                    groups[base_number] = []
                groups[base_number].append(src)
            except ValueError:
                # 숫자가 아닌 경우 건너뛰기
                continue

        # 각 그룹별로 순차적으로 처리
        group_index = 0
        for base_number in sorted(groups.keys()):
            group_files = groups[base_number]
            
            # 그룹 내에서 파일들을 정렬: 하이픈이 없는 파일이 -1, 하이픈이 있는 파일들이 -2, -3...
            def sort_key(p):
                name_without_ext = p.stem
                if '-' in name_without_ext:
                    # 하이픈이 있는 파일: (1, 하이픈 뒤 숫자) - 나중에 정렬
                    suffix_part = name_without_ext.split('-', 1)[1]
                    try:
                        suffix_num = int(suffix_part)
                        return (1, suffix_num)
                    except ValueError:
                        return (1, 999)  # 숫자가 아닌 경우 마지막
                else:
                    # 하이픈이 없는 파일: (0, 0) - 먼저 정렬 (-1)
                    return (0, 0)
            
            group_files.sort(key=sort_key)

            # 최종 파일번호 계산: 시작번호 + 그룹 인덱스
            final_base_number = start_num + group_index

            # 그룹 내에서 순차적으로 -1, -2, -3... 할당 (접미사 숫자 증가 지원)
            # 예: suffix='-1'이면 -1, -2, -3 ... 로 증가
            for idx, src in enumerate(group_files, 1):
                inc_suffix = suffix
                m = re.match(r"^(.*?)(\d+)$", suffix)
                if m:
                    prefix_part, start_num_str = m.groups()
                    try:
                        start_num_int = int(start_num_str)
                        inc_suffix = f"{prefix_part}{start_num_int + idx - 1}"
                    except ValueError:
                        inc_suffix = suffix
                dst_name = f"{final_base_number}{inc_suffix}{src.suffix.lower()}"
                plans.append((src, dst_name))
            
            group_index += 1

        self.log_message(f"📈 건너뛴 파일 수: {skipped_count}")
        self.log_message(f"✅ 생성된 계획 수: {len(plans)}")
        
        if len(plans) == 0:
            self.log_message("⚠️ 처리할 파일이 없습니다!")
            if skipped_count > 0:
                self.log_message("💡 '강제 변환' 옵션을 체크하면 이미 변환된 파일도 다시 처리할 수 있습니다.")
        
        return plans
    
    def plan_names_explanation(self, files, start_num: int):
        """해설지 모드 리네임 계획을 세움 (그룹별 순차 처리)"""
        plans = []

        # 파일들을 그룹별로 분류 (같은 기본 번호끼리)
        groups = {}
        skipped_count = 0
        for src in files:
            name_without_ext = src.stem

            # 강제 변환 모드가 아닌 경우, 이미 해설지 모드로 변환된 파일들은 건너뛰기
            if not self.force_convert_var.get() and '_SOL-' in name_without_ext:
                self.log_message(f"⏭️ 건너뛰기: {src.name} (이미 변환됨)")
                skipped_count += 1
                continue

            # 기본 번호 추출 로직 개선
            base_number = None
            
            # 이미 _SOL- 형태인 파일 처리
            if '_SOL-' in name_without_ext:
                # 7770_SOL-1.png → 7770 추출
                base_part = name_without_ext.split('_SOL-')[0]
                try:
                    base_number = int(base_part)
                except ValueError:
                    self.log_message(f"⏭️ 건너뛰기: {src.name} (기본 번호 추출 실패)")
                    continue
            else:
                # 일반 파일 처리 (7.png, 7-1.png 등)
                if '-' in name_without_ext:
                    base_number_str = name_without_ext.split('-')[0]
                else:
                    base_number_str = name_without_ext

                try:
                    base_number = int(base_number_str)
                except ValueError:
                    self.log_message(f"⏭️ 건너뛰기: {src.name} (기본 번호 추출 실패)")
                    continue

            if base_number is not None:
                if base_number not in groups:
                    groups[base_number] = []
                groups[base_number].append(src)

        # 각 그룹별로 순차적으로 처리
        group_index = 0
        for base_number in sorted(groups.keys()):
            group_files = groups[base_number]
            
            # 그룹 내에서 파일들을 정렬: 하이픈이 없는 파일이 _SOL-1, 하이픈이 있는 파일들이 _SOL-2, _SOL-3...
            def sort_key(p):
                name_without_ext = p.stem
                
                # 이미 _SOL- 형태인 파일 처리
                if '_SOL-' in name_without_ext:
                    sol_part = name_without_ext.split('_SOL-')[1]
                    try:
                        sol_num = int(sol_part)
                        return (1, sol_num)  # _SOL-1, _SOL-2는 나중에 정렬 (1, 1), (1, 2)
                    except ValueError:
                        return (0, 0)  # _SOL.png (하이픈 없는 파일)는 먼저 정렬 (_SOL-1)
                else:
                    # 일반 파일 처리
                    if '-' in name_without_ext:
                        # 하이픈이 있는 파일: (1, 하이픈 뒤 숫자) - 나중에 정렬
                        suffix_part = name_without_ext.split('-', 1)[1]
                        try:
                            suffix_num = int(suffix_part)
                            return (1, suffix_num)
                        except ValueError:
                            return (1, 999)  # 숫자가 아닌 경우 마지막
                    else:
                        # 하이픈이 없는 파일: (0, 0) - 먼저 정렬 (_SOL-1)
                        return (0, 0)
            
            group_files.sort(key=sort_key)

            # 최종 파일번호 계산: 시작번호 + 그룹 인덱스
            final_base_number = start_num + group_index

            # 그룹 내에서 순차적으로 _SOL-1, _SOL-2, _SOL-3... 할당
            for idx, src in enumerate(group_files, 1):
                dst_name = f"{final_base_number}_SOL-{idx}{src.suffix.lower()}"
                plans.append((src, dst_name))
            
            group_index += 1

        self.log_message(f"📈 건너뛴 파일 수: {skipped_count}")
        self.log_message(f"✅ 생성된 계획 수: {len(plans)}")
        
        if len(plans) == 0:
            self.log_message("⚠️ 처리할 파일이 없습니다!")
            if skipped_count > 0:
                self.log_message("💡 '강제 변환' 옵션을 체크하면 이미 변환된 파일도 다시 처리할 수 있습니다.")

        return plans

    def two_phase_rename(self, plans, folder: Path, dry_run=False):
        """2단계 리네임 (안전한 리네임)"""
        # 1) 임시 이름으로 모두 이동 (충돌 방지)
        temp_map = []
        for src, dst_name in plans:
            # 원본 이름과 동일하면 건너뛰기
            if src.name == dst_name:
                continue

            tmp = src.with_name(f"__tmp__{uuid.uuid4().hex}__{src.name}")
            if not dry_run:
                src.replace(tmp)
            temp_map.append((tmp, dst_name))

        # 2) 최종 이름으로 이동 (중복 검사)
        used = set()
        for tmp, dst_name in temp_map:
            if dst_name in used:
                raise RuntimeError(f"중복 대상 파일명 발견: {dst_name}")
            used.add(dst_name)
            final_path = folder / dst_name
            if final_path.exists():
                raise RuntimeError(f"이미 존재하는 파일이 있어 중단함: {final_path}")
            if not dry_run:
                tmp.replace(final_path)

    def preview_rename(self):
        """미리보기 실행"""
        self.result_text.delete(1.0, tk.END)

        try:
            folder_path = self.folder_var.get().strip()
            if not folder_path:
                messagebox.showerror("오류", "폴더를 선택해주세요.")
                return

            folder = Path(folder_path)
            if not folder.exists() or not folder.is_dir():
                messagebox.showerror("오류", f"폴더를 찾을 수 없습니다: {folder}")
                return

            files = self.collect_images(folder)
            if not files:
                self.log_message("ℹ️ 대상 이미지가 없습니다. (png/jpg/jpeg/webp)")
                return

            mode = self.mode_var.get()
            start_num = int(self.start_num_var.get())
            
            if mode == "normal":
                suffix = self.suffix_var.get().strip()
                plans = self.plan_names(files, start_num, suffix)
                self.log_message("==== 일반 모드 리네임 계획 미리보기 ====")
            else:
                plans = self.plan_names(files, start_num)
                self.log_message("==== 해설지 모드 리네임 계획 미리보기 ====")

            for src, dst_name in plans:
                self.log_message(f"  {src.name}  →  {dst_name}")

            self.log_message(f"\n총 {len(plans)}개 파일이 처리됩니다.")

        except ValueError as e:
            if "invalid literal" in str(e):
                messagebox.showerror("오류", "시작 번호는 숫자여야 합니다.")
            else:
                messagebox.showerror("오류", f"숫자 입력 오류: {e}")
        except Exception as e:
            messagebox.showerror("오류", f"오류가 발생했습니다: {e}")

    def execute_rename(self):
        """실제 리네임 실행"""
        try:
            folder_path = self.folder_var.get().strip()
            if not folder_path:
                messagebox.showerror("오류", "폴더를 선택해주세요.")
                return

            folder = Path(folder_path)
            if not folder.exists() or not folder.is_dir():
                messagebox.showerror("오류", f"폴더를 찾을 수 없습니다: {folder}")
                return

            files = self.collect_images(folder)
            if not files:
                messagebox.showwarning("경고", "대상 이미지가 없습니다. (png/jpg/jpeg/webp)")
                return

            mode = self.mode_var.get()
            start_num = int(self.start_num_var.get())
            
            if mode == "normal":
                suffix = self.suffix_var.get().strip()
                plans = self.plan_names(files, start_num, suffix)
                mode_text = "일반 모드"
            else:
                plans = self.plan_names(files, start_num)
                mode_text = "해설지 모드"

            # 미리보기 표시
            self.result_text.delete(1.0, tk.END)
            self.log_message(f"==== {mode_text} 리네임 계획 ====")

            for src, dst_name in plans:
                self.log_message(f"  {src.name}  →  {dst_name}")

            # 확인
            if self.confirm_var.get():
                if not messagebox.askyesno("확인", f"총 {len(plans)}개 파일을 위와 같이 변경하시겠습니까?"):
                    return

            # 실제 실행
            self.two_phase_rename(plans, folder, dry_run=False)

            # CSV 매핑 파일 저장
            ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            map_path = folder / f"rename_map_{ts}.csv"
            with map_path.open('w', newline='', encoding='utf-8') as f:
                w = csv.writer(f)
                w.writerow(['original', 'renamed'])
                for src, dst_name in plans:
                    w.writerow([src.name, dst_name])
            self.log_message(f"🧾 매핑 저장: {map_path.name}")

            self.log_message("\n✅ 완료! 모든 파일명이 성공적으로 변경되었습니다.")
            messagebox.showinfo("완료", "파일명 변경이 완료되었습니다!")

        except ValueError as e:
            if "invalid literal" in str(e):
                messagebox.showerror("오류", "시작 번호는 숫자여야 합니다.")
            else:
                messagebox.showerror("오류", f"숫자 입력 오류: {e}")
        except Exception as e:
            self.log_message(f"\n⚠️ 오류 발생: {e}")
            messagebox.showerror("오류", f"오류가 발생했습니다: {e}")

    def load_excel_database(self):
        """엑셀 데이터베이스 로드"""
        try:
            if not self.excel_path.exists():
                # 엑셀 파일이 없어도 프로그램은 계속 실행
                return

            wb = openpyxl.load_workbook(self.excel_path)
            ws = wb.active

            # 헤더 행 건너뛰고 데이터 읽기
            for row in ws.iter_rows(min_row=2, values_only=True):
                if row[0] is not None:  # Index가 있는 행만
                    self.excel_data.append({
                        'index': row[0],
                        '문제종류': row[1],
                        '시험지코드': row[2],
                        '과목': row[3],
                        '소분류1': row[4],
                        '시행년도': row[5],
                        '문항번호': row[6]
                    })
        except Exception as e:
            # 오류가 있어도 프로그램은 계속 실행
            pass

    def search_by_index(self, index_num):
        """인덱스 번호로 시험 정보 검색"""
        try:
            index_num = int(index_num)
            results = [item for item in self.excel_data if item['index'] == index_num]
            return results
        except ValueError:
            return []

    def search_by_exam_info(self, keyword):
        """시험 정보로 인덱스 검색 (문제종류, 시험지코드, 과목 등)"""
        keyword = keyword.lower()
        results = []
        for item in self.excel_data:
            # 모든 필드에서 검색
            if (keyword in str(item['문제종류']).lower() or
                keyword in str(item['시험지코드']).lower() or
                keyword in str(item['과목']).lower() or
                keyword in str(item['소분류1']).lower()):
                results.append(item)
        return results

    def open_search_dialog(self):
        """검색 다이얼로그 열기"""
        dialog = tk.Toplevel(self.root)
        dialog.title("🔍 인덱스/시험정보 검색")
        dialog.geometry("800x600")
        dialog.resizable(True, True)

        # 메인 프레임
        main_frame = ttk.Frame(dialog, padding="20")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

        # 검색 프레임
        search_frame = ttk.LabelFrame(main_frame, text="🔍 검색", padding="15")
        search_frame.grid(row=0, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 15))

        ttk.Label(search_frame, text="검색어:", style='Header.TLabel').grid(row=0, column=0, sticky=tk.W, padx=(0, 10))
        search_var = tk.StringVar()
        search_entry = ttk.Entry(search_frame, textvariable=search_var, width=50, font=('맑은 고딕', 10))
        search_entry.grid(row=0, column=1, sticky=(tk.W, tk.E), padx=(0, 10))

        # 검색 타입 선택
        search_type_var = tk.StringVar(value="index")
        ttk.Radiobutton(search_frame, text="인덱스로 검색", variable=search_type_var, value="index").grid(row=1, column=0, sticky=tk.W, pady=(10, 0))
        ttk.Radiobutton(search_frame, text="시험정보로 검색", variable=search_type_var, value="exam").grid(row=1, column=1, sticky=tk.W, pady=(10, 0))

        search_frame.columnconfigure(1, weight=1)

        # 결과 표시 영역
        result_frame = ttk.LabelFrame(main_frame, text="📋 검색 결과", padding="15")
        result_frame.grid(row=1, column=0, columnspan=2, sticky=(tk.W, tk.E, tk.N, tk.S), pady=(0, 15))

        # 트리뷰 생성 (테이블 형태)
        columns = ('Index', '문제종류', '시험지코드', '과목', '소분류1', '시행년도', '문항번호')
        tree = ttk.Treeview(result_frame, columns=columns, show='headings', height=15)

        # 컬럼 헤더 설정
        tree.heading('Index', text='Index')
        tree.heading('문제종류', text='문제종류')
        tree.heading('시험지코드', text='시험지코드')
        tree.heading('과목', text='과목')
        tree.heading('소분류1', text='소분류1')
        tree.heading('시행년도', text='시행년도')
        tree.heading('문항번호', text='문항번호')

        # 컬럼 너비 설정
        tree.column('Index', width=60, anchor='center')
        tree.column('문제종류', width=200)
        tree.column('시험지코드', width=180)
        tree.column('과목', width=80, anchor='center')
        tree.column('소분류1', width=100, anchor='center')
        tree.column('시행년도', width=80, anchor='center')
        tree.column('문항번호', width=80, anchor='center')

        # 스크롤바
        scrollbar = ttk.Scrollbar(result_frame, orient=tk.VERTICAL, command=tree.yview)
        tree.configure(yscrollcommand=scrollbar.set)

        tree.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))

        result_frame.columnconfigure(0, weight=1)
        result_frame.rowconfigure(0, weight=1)

        # 결과 상태 라벨
        status_label = ttk.Label(main_frame, text="검색어를 입력하고 검색 버튼을 클릭하세요.", style='Info.TLabel')
        status_label.grid(row=2, column=0, columnspan=2, sticky=tk.W, pady=(0, 10))

        # 검색 함수
        def perform_search():
            # 기존 결과 삭제
            for item in tree.get_children():
                tree.delete(item)

            keyword = search_var.get().strip()
            if not keyword:
                status_label.config(text="⚠️ 검색어를 입력해주세요.", foreground='red')
                return

            search_type = search_type_var.get()

            if search_type == "index":
                results = self.search_by_index(keyword)
            else:
                results = self.search_by_exam_info(keyword)

            # 결과 표시
            if results:
                for item in results:
                    tree.insert('', tk.END, values=(
                        item['index'],
                        item['문제종류'],
                        item['시험지코드'],
                        item['과목'],
                        item['소분류1'],
                        item['시행년도'],
                        item['문항번호']
                    ))
                status_label.config(text=f"✅ {len(results)}개의 결과를 찾았습니다.", foreground='green')
            else:
                status_label.config(text="ℹ️ 검색 결과가 없습니다.", foreground='orange')

        # 검색 버튼
        ttk.Button(search_frame, text="🔍 검색", command=perform_search, style='Custom.TButton').grid(row=0, column=2, pady=5)

        # 엔터 키로 검색
        search_entry.bind('<Return>', lambda e: perform_search())

        # 그리드 가중치 설정
        main_frame.columnconfigure(0, weight=1)
        main_frame.rowconfigure(1, weight=1)
        dialog.columnconfigure(0, weight=1)
        dialog.rowconfigure(0, weight=1)


def main():
    root = tk.Tk()
    ImageRenamerGUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()