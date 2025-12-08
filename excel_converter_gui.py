
import sys
from PySide6.QtWidgets import (QApplication, QMainWindow, QVBoxLayout, QHBoxLayout,
                                 QWidget, QPushButton, QLabel, QLineEdit, QGroupBox, QFileDialog, QMessageBox)
from PySide6.QtGui import QFont, QColor, QDragEnterEvent, QDropEvent
from PySide6.QtCore import Qt, QThread, Signal
import pandas as pd
import datetime
import os
import logging
from pandas.errors import EmptyDataError
# xlrd는 pandas가 .xls 파일을 읽을 때 필요하지만, .xlsx 파일을 위해선 openpyxl이 더 일반적으로 사용됩니다.
# 만약 .xls 파일도 지원해야 한다면 'uv pip install xlrd'를 실행해야 합니다.
# import xlrd.biffh 

# 로깅 설정 (GUI에 영향을 주지 않도록 파일로 출력하거나, 레벨을 조정)
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s', filename='excel_converter.log', filemode='w')

# --- 테마 관련 (gui_디자인스켈레톤2.py 참고) ---
class ThemeColors:
    PRIMARY = "#4CAF50" # 녹색
    ACCENT = "#8BC34A"  # 연두색
    BACKGROUND = "#ECEFF1" # 밝은 회색
    FOREGROUND = "#FFFFFF" # 흰색
    TEXT_DARK = "#212121"  # 어두운 글씨
    TEXT_LIGHT = "#FFFFFF" # 밝은 글씨
    DARK = "#37474F" # 더 어두운 색
    DANGER = "#F44336" # 빨간색
    SUCCESS = "#4CAF50" # 녹색
    WARNING = "#FFC107" # 주황색
    INFO = "#2196F3" # 파란색

def get_button_style(btn_type):
    if btn_type == "success":
        return f"QPushButton {{ background-color: {ThemeColors.SUCCESS}; color: {ThemeColors.TEXT_LIGHT}; border: none; padding: 10px 20px; border-radius: 5px; }}\nQPushButton:hover {{ background-color: #66BB6A; }};"
    elif btn_type == "danger":
        return f"QPushButton {{ background-color: {ThemeColors.DANGER}; color: {ThemeColors.TEXT_LIGHT}; border: none; padding: 10px 20px; border-radius: 5px; }}\nQPushButton:hover {{ background-color: #EF5350; }};"
    elif btn_type == "warning":
        return f"QPushButton {{ background-color: {ThemeColors.WARNING}; color: {ThemeColors.TEXT_DARK}; border: none; padding: 10px 20px; border-radius: 5px; }}\nQPushButton:hover {{ background-color: #FFD54F; }};"
    elif btn_type == "info":
        return f"QPushButton {{ background-color: {ThemeColors.INFO}; color: {ThemeColors.TEXT_LIGHT}; border: none; padding: 10px 20px; border-radius: 5px; }}\nQPushButton:hover {{ background-color: #42A5F5; }};"
    else:
        return f"QPushButton {{ background-color: {ThemeColors.DARK}; color: {ThemeColors.TEXT_LIGHT}; border: none; padding: 10px 20px; border-radius: 5px; }}\nQPushButton:hover {{ background-color: #546E7A; }};"

def get_status_style(status_type):
    if status_type == "success":
        return f"QLabel {{ color: {ThemeColors.SUCCESS}; font-weight: bold; }}"
    elif status_type == "danger":
        return f"QLabel {{ color: {ThemeColors.DANGER}; font-weight: bold; }}"
    elif status_type == "warning":
        return f"QLabel {{ color: {ThemeColors.WARNING}; font-weight: bold; }}"
    elif status_type == "info":
        return f"QLabel {{ color: {ThemeColors.INFO}; font-weight: bold; }}"
    else:
        return f"QLabel {{ color: {ThemeColors.TEXT_DARK}; }}"

# --- 변환 로직을 별도의 스레드에서 실행하기 위한 Worker 클래스 ---
class ExcelConverterWorker(QThread):
    finished = Signal(str, str) # status, message

    def __init__(self, excel_file, output_dir, sheet_name=None, parent=None):
        super().__init__(parent)
        self.excel_file = excel_file
        self.output_dir = output_dir
        self.sheet_name = sheet_name

    def run(self):
        try:
            if not os.path.exists(self.excel_file):
                self.finished.emit("danger", f"오류: 파일을 찾을 수 없습니다: {self.excel_file}")
                return

            if self.sheet_name:
                logging.info(f"'{self.excel_file}'의 시트 '{self.sheet_name}'을(를) CSV로 변환 중...")
                df = pd.read_excel(self.excel_file, sheet_name=self.sheet_name)
                base_filename = os.path.splitext(os.path.basename(self.excel_file))[0]
                timestamp = datetime.datetime.now().strftime("%y%m%d-%H%M%S")
                csv_filename = f"{base_filename}-{self.sheet_name}-{timestamp}.csv"
                
                if self.output_dir:
                    os.makedirs(self.output_dir, exist_ok=True)
                    csv_file_path = os.path.join(self.output_dir, csv_filename)
                else:
                    csv_file_path = csv_filename
                    
                df.to_csv(csv_file_path, index=False, encoding='utf-8')
                logging.info(f"'{self.excel_file}'의 시트 '{self.sheet_name}'이(가) 성공적으로 '{csv_file_path}'(으)로 변환되었습니다.")
                self.finished.emit("success", f"✓ 변환 완료: {os.path.basename(csv_file_path)}")
            else: # 모든 시트 변환
                logging.info(f"'{self.excel_file}'의 모든 시트를 CSV로 변환 중...")
                xls = pd.ExcelFile(self.excel_file)
                converted_files = []
                for sheet_name in xls.sheet_names:
                    logging.info(f"  시트 '{sheet_name}' 변환 중...")
                    df = pd.read_excel(self.excel_file, sheet_name=sheet_name)
                    base_filename = os.path.splitext(os.path.basename(self.excel_file))[0]
                    timestamp = datetime.datetime.now().strftime("%y%m%d-%H%M%S")
                    csv_filename = f"{base_filename}-{sheet_name}-{timestamp}.csv"
                    
                    if self.output_dir:
                        os.makedirs(self.output_dir, exist_ok=True)
                        csv_file_path = os.path.join(self.output_dir, csv_filename)
                    else:
                        csv_file_path = csv_filename
                        
                    df.to_csv(csv_file_path, index=False, encoding='utf-8')
                    logging.info(f"  시트 '{sheet_name}'이(가) 성공적으로 '{csv_file_path}'(으)로 변환되었습니다.")
                    converted_files.append(os.path.basename(csv_file_path))
                self.finished.emit("success", f"✓ 모든 시트 변환 완료: {', '.join(converted_files)}")

        except EmptyDataError:
            logging.error(f"오류: Excel 파일 '{self.excel_file}'이(가) 비어 있습니다.")
            self.finished.emit("danger", f"✗ 오류: Excel 파일이 비어 있습니다.")
        # xlrd 오류 처리를 위해 xlrd 설치 필요
        # except xlrd.biffh.XLRDError:
        #     logging.error(f"오류: Excel 파일 '{self.excel_file}'이(가) 유효한 Excel 파일 형식이 아니거나 손상되었습니다.")
        #     self.finished.emit("danger", f"✗ 오류: 유효하지 않은 Excel 파일 형식 또는 손상됨.")
        except ValueError as e:
            logging.error(f"오류: {e}. 유효한 시트 이름인지 확인해주세요.")
            self.finished.emit("danger", f"✗ 오류: {e}. 유효한 시트 이름인지 확인해주세요.")
        except FileNotFoundError:
            logging.error(f"오류: 지정된 파일 또는 경로를 찾을 수 없습니다: {self.excel_file}")
            self.finished.emit("danger", f"✗ 오류: 파일을 찾을 수 없습니다.")
        except IOError as e:
            logging.error(f"오류: 파일 입출력 중 문제가 발생했습니다: {e}")
            self.finished.emit("danger", f"✗ 오류: 파일 입출력 오류: {e}")
        except Exception as e:
            logging.error(f"예기치 않은 오류 발생: {e}")
            self.finished.emit("danger", f"✗ 예기치 않은 오류: {e}")


class DragDropWidget(QWidget):
    """
    엑셀 파일 드래그앤드롭 기능을 제공하는 위젯.
    """
    file_dropped = Signal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)  # 드롭 이벤트를 받아들입니다.
        self.layout = QVBoxLayout()
        self.label = QLabel("여기에 Excel 파일을 드래그앤드롭 하세요.")
        self.label.setAlignment(Qt.AlignCenter)
        self.label.setStyleSheet("QLabel { border: 2px dashed #B0BEC5; padding: 20px; border-radius: 5px; color: #546E7A; background-color: #F5F5F5; }")
        self.layout.addWidget(self.label)
        self.setLayout(self.layout)

    def dragEnterEvent(self, event: QDragEnterEvent):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event: QDropEvent):
        for url in event.mimeData().urls():
            file_path = url.toLocalFile()
            if file_path.lower().endswith(tuple(['.xlsx', '.xls'])):
                self.file_dropped.emit(file_path)
                self.label.setText(f"선택된 파일: {os.path.basename(file_path)}")
                event.acceptProposedAction()
                return
            
        self.label.setText("엑셀 파일 (.xlsx, .xls)만 드롭할 수 있습니다.")
        event.ignore()


class ExcelConverterApp(QMainWindow):
    def __init__(self):
        super().__init__()
        # self.setAcceptDrops(True) # 드래그 앤 드롭은 DragDropWidget에서 처리
        self.init_ui()
        self.worker = None # Worker 스레드 객체
        self.excel_file_path = "" # 선택된 Excel 파일 경로 저장

    def init_ui(self):
        self.setWindowTitle("Excel to CSV 변환기")
        self.setGeometry(200, 200, 700, 500)
        self.setStyleSheet(f"QMainWindow {{ background-color: {ThemeColors.BACKGROUND}; }}")

        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QVBoxLayout(central_widget)
        main_layout.setContentsMargins(20, 20, 20, 20)
        main_layout.setSpacing(15)

        # 제목
        title = QLabel("Excel 파일을 CSV로 변환")
        title_font = QFont("Segoe UI", 20)
        title_font.setBold(True)
        title.setFont(title_font)
        title.setAlignment(Qt.AlignCenter)
        title.setStyleSheet(f"color: {ThemeColors.DARK}; margin-bottom: 10px;")
        main_layout.addWidget(title)

        # 입력 파일 그룹
        input_group = QGroupBox("입력 Excel 파일")
        input_group.setStyleSheet(f"QGroupBox {{ font-weight: bold; color: {ThemeColors.DARK}; margin-top: 10px; }}\nQGroupBox::title {{ subcontrol-origin: margin; subcontrol-position: top left; padding: 0 3px; }};")
        input_layout = QVBoxLayout(input_group)
        
        # 기존 파일 선택 레이아웃 대신 DragDropWidget 사용
        self.drag_drop_widget = DragDropWidget()
        self.drag_drop_widget.file_dropped.connect(self.set_excel_file_path)
        input_layout.addWidget(self.drag_drop_widget)

        # 기존 파일 선택 버튼과 라인 에디트 제거
        # file_select_layout = QHBoxLayout()
        # self.excel_file_input = QLineEdit()
        # self.excel_file_input.setPlaceholderText("변환할 Excel 파일 (.xlsx) 경로를 선택하세요")
        # self.excel_file_input.setStyleSheet("QLineEdit { padding: 8px; border: 1px solid #B0BEC5; border-radius: 4px; }")
        # file_select_layout.addWidget(self.excel_file_input)
        
        # browse_btn = QPushButton("파일 선택")
        # browse_btn.setStyleSheet(get_button_style("default"))
        # browse_btn.clicked.connect(self.browse_excel_file)
        # file_select_layout.addWidget(browse_btn)
        # input_layout.addLayout(file_select_layout)
        main_layout.addWidget(input_group)

        # 출력 설정 그룹
        output_group = QGroupBox("출력 설정")
        output_group.setStyleSheet(f"QGroupBox {{ font-weight: bold; color: {ThemeColors.DARK}; margin-top: 10px; }}\nQGroupBox::title {{ subcontrol-origin: margin; subcontrol-position: top left; padding: 0 3px; }};")
        output_layout = QVBoxLayout(output_group)
        
        output_dir_layout = QHBoxLayout()
        self.output_dir_input = QLineEdit()
        self.output_dir_input.setPlaceholderText("CSV 파일이 저장될 디렉토리를 선택하세요 (기본: 현재 디렉토리)")
        self.output_dir_input.setStyleSheet("QLineEdit { padding: 8px; border: 1px solid #B0BEC5; border-radius: 4px; color: red;}") # 텍스트 색상 추가
        output_dir_layout.addWidget(self.output_dir_input)
        
        browse_dir_btn = QPushButton("디렉토리 선택")
        browse_dir_btn.setStyleSheet(get_button_style("default"))
        browse_dir_btn.clicked.connect(self.browse_output_dir)
        output_dir_layout.addWidget(browse_dir_btn)
        output_layout.addLayout(output_dir_layout)
        
        sheet_name_layout = QHBoxLayout()
        sheet_name_layout.addWidget(QLabel("시트 이름 (선택 사항): "))
        self.sheet_name_input = QLineEdit()
        self.sheet_name_input.setPlaceholderText("특정 시트 이름 (비워두면 모든 시트 변환)")
        self.sheet_name_input.setStyleSheet("QLineEdit { padding: 8px; border: 1px solid #B0BEC5; border-radius: 4px; color: red;}") # 텍스트 색상 추가
        sheet_name_layout.addWidget(self.sheet_name_input)
        output_layout.addLayout(sheet_name_layout)
        
        main_layout.addWidget(output_group)

        # 변환 버튼
        convert_btn = QPushButton("CSV로 변환")
        convert_btn.setStyleSheet(get_button_style("primary")) # primary 버튼 스타일 추가
        convert_btn.setFont(QFont("Segoe UI", 12, QFont.Bold))
        convert_btn.clicked.connect(self.start_conversion)
        main_layout.addWidget(convert_btn)

        # 상태 표시 영역
        status_group = QGroupBox("변환 상태")
        status_group.setStyleSheet(f"QGroupBox {{ font-weight: bold; color: {ThemeColors.DARK}; margin-top: 10px; }}\nQGroupBox::title {{ subcontrol-origin: margin; subcontrol-position: top left; padding: 0 3px; }};")
        status_layout = QVBoxLayout(status_group)
        
        self.status_label = QLabel("대기 중...")
        self.status_label.setStyleSheet(get_status_style("default"))
        status_layout.addWidget(self.status_label)
        
        main_layout.addWidget(status_group)

        # 하단 여백 추가
        main_layout.addStretch(1)

    def browse_excel_file(self):
        file_path, _ = QFileDialog.getOpenFileName(self, "Excel 파일 선택", "", "Excel Files (*.xlsx *.xls)")
        if file_path:
            self.excel_file_input.setText(file_path)

    def browse_output_dir(self):
        dir_path = QFileDialog.getExistingDirectory(self, "CSV 저장 디렉토리 선택", "")
        if dir_path:
            self.output_dir_input.setText(dir_path)
            
    def set_excel_file_path(self, path):
        self.excel_file_path = path
        logging.info(f"Excel 파일 선택됨: {path}")
            
    def handle_conversion_finished(self, status, message):
        self.status_label.setText(message)
        self.status_label.setStyleSheet(get_status_style(status))
        self.worker = None # 작업 완료 후 worker 참조 해제

    def start_conversion(self):
        # excel_file = self.excel_file_input.text() # 더 이상 사용 안함
        excel_file = self.excel_file_path # DragDropWidget에서 받은 경로 사용
        output_dir = self.output_dir_input.text()
        sheet_name = self.sheet_name_input.text()

        if not excel_file:
            QMessageBox.warning(self, "입력 오류", "Excel 파일을 드래그앤드롭하거나 선택해주세요.")
            return
        
        self.status_label.setText("변환 중...")
        self.status_label.setStyleSheet(get_status_style("info"))

        # Worker 스레드 생성 및 시작
        self.worker = ExcelConverterWorker(excel_file, output_dir if output_dir else None, sheet_name if sheet_name else None)
        self.worker.finished.connect(self.handle_conversion_finished)
        self.worker.start()

def main():
    app = QApplication(sys.argv)
    app.setStyle('Fusion') # 현대적인 스타일 적용

    # 글로벌 스타일 (gui_디자인스켈레톤2.py의 apply_modern_theme 간소화)
    app.setStyleSheet(f"""
        QWidget {{ font-family: 'Segoe UI', sans-serif; font-size: 10pt; color: {ThemeColors.TEXT_DARK}; }}
        QPushButton {{ border: none; padding: 10px 15px; border-radius: 5px; background-color: {ThemeColors.PRIMARY}; color: {ThemeColors.TEXT_LIGHT}; }}
        QPushButton:hover {{ background-color: {ThemeColors.ACCENT}; }}
        QLineEdit {{ border: 1px solid #ccc; border-radius: 4px; padding: 5px; color: red; }}
        QGroupBox {{ border: 1px solid #ddd; border-radius: 5px; margin-top: 20px; padding-top: 15px; background-color: {ThemeColors.FOREGROUND}; }}
        QGroupBox::title {{ subcontrol-origin: margin; subcontrol-position: top left; padding: 0 3px; font-weight: bold; color: {ThemeColors.DARK}; }}
    """)

    window = ExcelConverterApp()
    window.show()
    sys.exit(app.exec())

if __name__ == "__main__":
    main()
