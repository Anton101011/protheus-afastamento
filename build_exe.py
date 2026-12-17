r"""打包成单个 exe · Build · Gerar executável：python build_exe.py → dist\ProtheusAfastamento.exe"""
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
subprocess.run([sys.executable, '-m', 'PyInstaller', '--noconfirm', '--onefile', '--windowed', '--name', 'ProtheusAfastamento',
                '--icon', str(HERE / 'icon.ico'), '--add-data', f'{HERE / "afast_template.js"};.', '--add-data', f'{HERE / "icon.ico"};.', '--add-data', f'{HERE / "icon.png"};.', '--collect-all', 'ttkbootstrap', str(HERE / 'app.pyw')], cwd=HERE, check=True)
print(HERE / 'dist' / 'ProtheusAfastamento.exe')
