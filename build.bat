@echo off
REM 一键打包 MSG/MAI/EML 邮件查看器为单文件 exe（Windows 10/11）
REM 依赖：Python 3.8+，会自动 pip 安装 pyinstaller 和 extract-msg
REM 排除运行时用不到的重依赖（numpy/cryptography/PIL/win32/pydoc 等），exe 更小
REM 图标：favicon.ico（程序图标）+ favicon.png（窗口图标），需与本 bat 同目录
chcp 65001 >nul
REM 优先使用 py 启动器的 Python 3（避免 PATH 里指向无依赖环境的 python 版本）
set "PY=python"
py -3 -c "import sys" >nul 2>nul
if not errorlevel 1 set "PY=py -3"
echo [1/3] 使用 %PY% 安装打包依赖 pyinstaller / extract-msg ...
%PY% -m pip install --quiet pyinstaller extract-msg
echo [2/3] 打包中（单文件、无控制台黑窗、已瘦身、带图标）...
%PY% -m PyInstaller --onefile --windowed --name MSGViewer msg_viewer_gui.py --noconfirm --clean --icon favicon.ico --add-data "favicon.png;." ^
  --exclude-module numpy --exclude-module cryptography --exclude-module cffi ^
  --exclude-module msoffcrypto --exclude-module pycparser ^
  --exclude-module PIL --exclude-module win32 --exclude-module pydoc ^
  --exclude-module win32con --exclude-module winerror --exclude-module win32evtlogutil ^
  --exclude-module win32api --exclude-module win32file --exclude-module win32process ^
  --exclude-module doctest --exclude-module html5lib ^
  --exclude-module ElementInclude --exclude-module ElementSoup --exclude-module soupparser ^
  --exclude-module html5parser --exclude-module _html5lib
echo [3/3] 完成。
echo 产物： dist\MSGViewer.exe（约 18.5MB，单文件免安装，带信封图标）
echo 双击 MSGViewer.exe 即可，或命令行 MSGViewer.exe ^<file.msg^> ^<file.mai^> ^<file.eml^>
pause
