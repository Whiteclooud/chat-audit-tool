@echo off
setlocal

if exist "拉人.xlsx" (
  pyinstaller ^
    --noconfirm ^
    --clean ^
    --windowed ^
    --onedir ^
    --name 聊天异常筛查工具 ^
    --add-data "拉人.xlsx;." ^
    run_gui.py
) else (
  echo 未找到程序目录内的 拉人.xlsx，将仅使用内置默认规则进行打包。
  pyinstaller ^
    --noconfirm ^
    --clean ^
    --windowed ^
    --onedir ^
    --name 聊天异常筛查工具 ^
    run_gui.py
)
