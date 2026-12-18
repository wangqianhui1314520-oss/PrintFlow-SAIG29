# 从源码构建 PrintFlow

仅在修改源码或自行编译时使用本页。试用正式版无需安装 Python、配置 API 密钥或运行以下命令。

## 环境

- Windows 10/11 x64、本地短路径、可写的全新源码目录。
- CPython 3.12 x64 完整安装（含 `Lib`、`DLLs`、`venv`，非嵌入式或商店精简版）。
- Microsoft .NET Framework 4.8、系统 WPF、64 位 Framework 目录中的 `csc.exe`；运行时使用 Windows 的微软雅黑字体。

在仓库根目录打开 PowerShell。在安装依赖时需要访问 Python 包索引；若已准备匹配版本的离线 wheel，可使用 pip 的 `--no-index --find-links` 选项。

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install --only-binary=:all: -r requirements.txt
.\.venv\Scripts\python.exe -I -B -X utf8 build.py
Get-FileHash -Algorithm SHA256 .\dist\PrintFlow.exe
.\dist\PrintFlow.exe
```

构建脚本拒绝覆盖已有的 `dist`。若要重新编译，请先将已有产物另存或使用另一份干净源码。不要把虚拟环境、构建临时目录或私人项目提交到仓库。

## 产物与验证

- `dist/PrintFlow.exe`：空白启动的单文件应用。放在本地任意可读目录使用，不绑定构建机的 Python。将公开示例文件夹拖入窗口即可预检。
- `dist/THIRD_PARTY_NOTICES.txt`：按实际打包的解释器与依赖整理的上游许可文本，分发时请与程序一同提供。
- 构建时只打包指定的五个 Python 处理脚本、解释器和清单内的依赖文件；不打包案例、设计稿、API 设置、安装位置记录、虚拟环境或测试目录。可在源码中核对 `WORKER`、`PACKAGES` 和 `APP`。
- 构建器在临时目录运行独立解释器的模块导入与 JPEG 编码检查，再利用 `portable/prepare.py` 生成清单及资源包，并编译 WPF 外壳。正式版首次启动处理任务时将独立运行组件释放到 `%LOCALAPPDATA%\PrintFlow\Runtime`，校验文件后使用。
- 从新编译的程序预检公开案例，核对材料编号和完整文件名，再导出并逐一打开物料清单、质检报告和图录。依赖版本、编译器和编译时间可能影响不同机器上生成的 EXE 文件哈希。

## 随附组件

`requirements.txt` 固定 Python 依赖版本。构建器保留 CPython 的 `LICENSE.txt`，及 Pillow、ReportLab、pypdf、pypdfium2（含 PDFium 及其依赖许可）、openpyxl、et-xmlfile 和 charset-normalizer 的 wheel 许可。未将 Windows、.NET Framework 或系统字体文件作为安装包分发。具体许可条件以相应上游文件为准。
