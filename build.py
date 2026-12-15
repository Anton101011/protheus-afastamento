"""命令行生成脚本 · CLI：python build.py <xlsx> <输出txt> [zh|en|pt]"""
import sys
from pathlib import Path

import afast_core as core

if __name__ == '__main__':
    d = core.read_xlsx(sys.argv[1])
    js = core.build_script(d, sys.argv[3] if len(sys.argv) > 3 else 'zh')
    Path(sys.argv[2]).write_text(js, encoding='utf-8')
    print(f'{len(d)} PRONTO -> {sys.argv[2]} ({len(js) // 1024} KB)')
