# -*- coding: utf-8 -*-
"""打包：python build_exe.py → 請款項次統整.exe"""
import tempfile
from pathlib import Path

import PyInstaller.__main__

HERE = Path(__file__).resolve().parent
WORK = Path(tempfile.gettempdir()) / 'billing_build'
args = ['--noconfirm', '--onefile', '--windowed', '--name', '請款項次統整', '--icon', str(HERE / 'icon.ico'),
        '--workpath', str(WORK), '--specpath', str(WORK), '--distpath', str(HERE), '--log-level', 'WARN',
        '--add-data', f'{HERE / "icon.ico"};.', '--add-data', f'{HERE / "對照表.xlsx"};.',
        '--add-data', f'{HERE / "valves.png"};.',
        '--collect-all', 'rapidocr', '--collect-all', 'tkinterdnd2']
for m in ('rapidocr_onnxruntime', 'torch', 'matplotlib', 'pandas', 'scipy', 'pytest', 'IPython'):
    args += ['--exclude-module', m]
PyInstaller.__main__.run(args + [str(HERE / 'app.py')])
