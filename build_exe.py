r"""打包成单个 exe · Build · Gerar executável：python build_exe.py → dist\ProtheusAfastamento.exe"""
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
subprocess.run([sys.executable, '-m', 'PyInstaller', '--noconfirm', '--onefile', '--windowed', '--name', 'ProtheusAfastamento',
                '--icon', str(HERE / 'icon.ico'), '--splash', str(HERE / 'splash.png'), '--add-data', f'{HERE / "afast_template.js"};.', '--add-data', f'{HERE / "icon.ico"};.', '--add-data', f'{HERE / "icon.png"};.', '--add-data', f'{HERE / "kb"};kb', '--add-data', f'{HERE / "manual" / "out"};manual', *(['--add-data', f'{HERE / "default_url.txt"};.'] if (HERE / 'default_url.txt').exists() else []), '--collect-all', 'ttkbootstrap', '--collect-submodules', 'anthropic', str(HERE / 'app.pyw')], cwd=HERE, check=True)
print(HERE / 'dist' / 'ProtheusAfastamento.exe')
