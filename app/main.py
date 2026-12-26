# -*- coding: utf-8 -*-
"""打包入口 / 启动入口

开发用：python app/main.py
打包后：PyInstaller 的入口脚本，等同于双击 exe
"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

import server


if __name__ == '__main__':
    if sys.argv[1:2] == ['--choose-folder']:
        import json
        print(json.dumps(server.choose_folder(sys.argv[2])))
    else:
        import desktop
        try:
            desktop.run()
        except Exception as exc:
            server._log_exc('startup')
            import ctypes
            ctypes.windll.user32.MessageBoxW(None, str(exc), 'GC9790Plus', 16)
