# TRPG 跑团个人档案展示器入口

import sys
import os

# 确保能找到同目录下的模块
if getattr(sys, 'frozen', False):
    base = os.path.dirname(sys.executable)
else:
    base = os.path.dirname(os.path.abspath(__file__))
if base not in sys.path:
    sys.path.insert(0, base)


def main():
    from gui import MainWindow
    app = MainWindow()
    app.run()


if __name__ == '__main__':
    main()
