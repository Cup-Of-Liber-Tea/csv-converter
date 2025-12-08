
import os
import subprocess
import sys

# 프로젝트의 메인 GUI 파일 이름
MAIN_SCRIPT = "excel_converter_gui.py"
# 생성될 실행 파일의 이름
APP_NAME = "ExcelToCSVConverter"
# 아이콘 파일 경로 (프로젝트 루트에 'icon.ico'가 있다고 가정)
ICON_FILE = "icon.ico"
# 콘솔 창을 포함할지 여부 (True: 콘솔 보임, False: 콘솔 숨김)
# GUI 앱에서는 보통 False로 설정하여 콘솔 창을 숨깁니다.
INCLUDE_CONSOLE = False

def run_command(command, description):
    """터미널 명령어를 실행하고 결과를 출력합니다."""
    print(f"\n--- {description} ---")
    print(f"Executing: {' '.join(command)}")
    try:
        # 실시간 출력을 위해 capture_output=False로 변경하고 stdout, stderr를 파이프하지 않습니다.
        process = subprocess.run(command, check=True, text=True)
        # capture_output=True가 아니므로 process.stdout은 None입니다.
        print(f"--- {description} 완료 ---")
        return True
    except subprocess.CalledProcessError as e:
        print(f"--- {description} 실패 ---")
        print(f"오류: {e}")
        print("STDOUT:")
        print(e.stdout)
        print("STDERR:")
        print(e.stderr)
        return False
    except FileNotFoundError:
        print(f"오류: '{command[0]}' 명령어를 찾을 수 없습니다. PyInstaller가 설치되어 있는지 확인해주세요.")
        return False

def check_pyinstaller_installed():
    """PyInstaller가 설치되어 있는지 확인합니다."""
    try:
        subprocess.run([sys.executable, "-m", "PyInstaller", "--version"], check=True, capture_output=True)
        return True
    except (subprocess.CalledProcessError, FileNotFoundError):
        return False

def main():
    if not check_pyinstaller_installed():
        print("PyInstaller가 설치되어 있지 않습니다. 'uv pip install pyinstaller' 명령으로 설치해주세요.")
        return

    # 1. 빌드 전 정리 (선택 사항)
    print("이전 빌드 파일 정리 중...")
    if os.path.exists('build'):
        subprocess.run(['rmdir', '/s', '/q', 'build'] if os.name == 'nt' else ['rm', '-rf', 'build'], shell=True, capture_output=True)
    if os.path.exists('dist'):
        subprocess.run(['rmdir', '/s', '/q', 'dist'] if os.name == 'nt' else ['rm', '-rf', 'dist'], shell=True, capture_output=True)
    if os.path.exists(f'{APP_NAME}.spec'):
        os.remove(f'{APP_NAME}.spec')
    # 이전 빌드된 .exe 파일 삭제 (아이콘 문제 해결을 위해 추가)
    if os.path.exists(os.path.join('dist', APP_NAME + '.exe')):
        subprocess.run(['del', os.path.join('dist', APP_NAME + '.exe')] if os.name == 'nt' else ['rm', os.path.join('dist', APP_NAME + '.exe')], shell=True, capture_output=True)
    print("정리 완료.")

    # 2. PyInstaller 명령 구성
    command = [
        sys.executable, "-m", "PyInstaller",
        MAIN_SCRIPT,
        "--name", APP_NAME,
        "--onefile", # 단일 실행 파일 생성
        # PySide6는 자동으로 감지될 가능성이 높지만, 명시적으로 추가할 수 있습니다.
        "--hidden-import", "PySide6.QtSvg", # SVG 아이콘 등을 위해 필요할 수 있음
        "--hidden-import", "pandas", # pandas가 제대로 감지되지 않을 경우
        "--hidden-import", "openpyxl", # .xlsx 파일 읽기
        "--hidden-import", "xlrd", # .xls 파일 읽기
        "--exclude-module", "PyQt5", # 충돌 방지: PyQt5 제외
        "--log-level", "INFO" # 빌드 로그 상세도를 INFO로 설정
    ]

    if ICON_FILE and os.path.exists(ICON_FILE):
        command.extend(["--icon", ICON_FILE])
        print(f"아이콘 파일 '{ICON_FILE}'이 지정되었습니다.")
    else:
        print(f"경고: 아이콘 파일 '{ICON_FILE}'을 찾을 수 없습니다. 아이콘 없이 빌드됩니다.")

    if not INCLUDE_CONSOLE:
        command.append("--noconsole") # 콘솔 창 숨기기

    # 3. PyInstaller 실행
    if not run_command(command, f"'{APP_NAME}.exe' 빌드"):
        print("\n!!! 빌드 실패 !!!")
        return

    print(f"\n--- 빌드 성공! 실행 파일은 'dist/{APP_NAME}.exe'에 있습니다. ---")
    print(f"경로: {os.path.abspath(os.path.join('dist', APP_NAME + '.exe'))}")

if __name__ == "__main__":
    main()
