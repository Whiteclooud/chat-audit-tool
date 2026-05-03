# 聊天异常筛查工具 GUI（V1）

这个目录是聊天异常筛查工具的 GUI 与本地检测核心目录，用于 Windows 打包与测试。

## 规则说明

- 当前程序已经内置一份默认规则。
- 这份默认规则来自你当时的 `拉人.xlsx` 内容，但运行时不依赖这个文件本身。
- 如果后续你新增了规则，可以在 GUI 里勾选“使用外部规则 Excel”并选择新的规则文件。
- 如果你重新打包前，希望把“新的默认规则”也固化到程序里，需要同步更新 `default_rule_data.py`。

结论：

- 打包时可以不带 `拉人.xlsx`
- 运行时也可以不带 `拉人.xlsx`
- 但如果你希望用户能自己替换规则而不用重新打包，仍然建议把 `拉人.xlsx` 一起放到程序目录

## 目录说明

- `run_gui.py`
  - GUI 启动入口
- `gui_app.py`
  - PyQt5 图形界面
- `detector_bridge.py`
  - GUI 与本地检测核心之间的桥接层
- `detector_core.py`
  - 程序目录内的本地检测核心，包含可调用函数与 CLI 入口
- `default_rule_data.py`
  - 当前程序内置默认规则
- `requirements.txt`
  - GUI 与打包依赖
- `build_windows.bat`
  - Windows 本地打包脚本
- `chat_audit_tool.spec`
  - PyInstaller spec 文件
- `.gitignore`
  - 忽略本地打包产物

## 当前行为

- 默认直接使用程序内置规则
- 只有勾选“使用外部规则 Excel”后，规则文件路径选择才会显示
- 输出目录默认是程序 / exe 所在目录
- 自动识别聊天记录是：
  - 原始总表 `A/B/R/S/X`
  - 提取副本 `A/B/C/D/E`
- 导出 4 份结果：
  - `xxx_异常对话.csv`
  - `xxx_异常玩家.csv`
  - `xxx_高置信异常对话.csv`
  - `xxx_高置信异常玩家.csv`

## 本地运行

先安装依赖：

```bash
pip install -r requirements.txt
```

启动 GUI：

```bash
python run_gui.py
```

## 命令行运行

默认使用程序目录规则或内置规则：

```bash
python detector_core.py 聊天记录.xlsx
```

显式指定外部规则：

```bash
python detector_core.py 聊天记录.xlsx --rulebook 你的规则.xlsx
```

## Windows 本地打包

推荐使用 `PyInstaller --onedir`。

做法一：直接执行批处理

```bat
build_windows.bat
```

做法二：手动执行 spec 文件

```bat
pyinstaller --noconfirm --clean chat_audit_tool.spec
```

## GitHub Actions 自动打包

仓库根目录下的 `.github/workflows/build-windows.yml` 已经用于 Windows 自动打包。

它会在以下情况触发：

- 你手动点击 `Run workflow`
- 你向 `main` 分支推送了：
  - `.github/workflows/build-windows.yml`
  - `程序文件夹/**`

工作流会做这些事：

1. 在 GitHub 的 `windows-latest` 运行器上拉取仓库
2. 安装 Python 3.11
3. 安装 `程序文件夹/requirements.txt`
4. 在 `程序文件夹` 中运行 `pyinstaller --noconfirm --clean chat_audit_tool.spec`
5. 检查 `dist/聊天异常筛查工具/聊天异常筛查工具.exe` 是否生成
6. 上传 artifact：`chat-audit-tool-windows`

## 推荐落地顺序

1. 把当前项目初始化为 Git 仓库并推送到 GitHub。
2. 把 `程序文件夹` 和 `.github/workflows/build-windows.yml` 一起提交。
3. 先在 GitHub Actions 页面手动触发一次 `Build Windows EXE`。
4. 下载 artifact `chat-audit-tool-windows`。
5. 在 Windows 上解压并测试：
   - 程序能否启动
   - 默认内置规则能否正常出结果
   - 勾选外部规则后能否读取新的规则文件
   - 输出目录是否默认到 exe 所在目录
6. 如果测试通过，再决定是否把 `拉人.xlsx` 作为可替换外部规则文件一起发布。
