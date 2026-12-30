# -*- coding: utf-8 -*-
"""打包：python build_exe.py → dist/請款項次統整.exe（不直接蓋正在用的那份）"""
import tempfile
from pathlib import Path

import PyInstaller.__main__

HERE = Path(__file__).resolve().parent
WORK = Path(tempfile.gettempdir()) / f'billing_build_{HERE.name}'
args = ['--noconfirm', '--onefile', '--windowed', '--name', '請款項次統整', '--icon', str(HERE / 'icon.ico'),
        '--workpath', str(WORK), '--specpath', str(WORK), '--distpath', str(HERE / 'dist'), '--log-level', 'WARN',
        '--add-data', f'{HERE / "icon.ico"};.', '--hidden-import', 'truststore',      # 對照表是內部資料，不包進去
        '--add-data', f'{HERE / "valves.png"};.',
        '--collect-all', 'rapidocr', '--collect-all', 'tkinterdnd2']
for m in ('rapidocr_onnxruntime', 'torch', 'matplotlib', 'pandas', 'scipy', 'pytest', 'IPython'):
    args += ['--exclude-module', m]
PyInstaller.__main__.run(args + [str(HERE / 'app.py')])
