from __future__ import annotations

import sys


def main() -> int:
    try:
        from gui_app import main as gui_main
    except ImportError as exc:
        print("未找到 PyQt5，当前无法启动图形界面。")
        print("请先安装依赖，例如：pip install -r requirements.txt")
        print(f"详细错误: {exc}")
        return 1

    return gui_main()


if __name__ == "__main__":
    sys.exit(main())
