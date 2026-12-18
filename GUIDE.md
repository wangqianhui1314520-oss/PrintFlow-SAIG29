# 5 分钟现场演示

[返回仓库首页](README.md) · [下载含案例的免安装包](https://github.com/wangqianhui1314520-oss/PrintFlow-SAIG29/releases/download/v1.4.0/PrintFlow-1.4.0-Windows-x64.zip)

## 00:00–00:45　从真实输入开始

完整解压后，先看 `case` 文件夹：10 份稿件、1 张尺寸表，没有预先放好的成品。双击 `01-START.cmd`，确认路径，点击「开始预检」。也可以直接打开 `PrintFlow.exe`，把 `case` 拖入空白工作台。

![十件物料预检完成](docs/guide/1-workbench.png)

## 00:45–01:30　核对命名

点「文件命名」。依次选「仅物料编号」和「专业印刷」，对比同一物料的文件名。切到「自定义」可增减字段、拖动改顺序。最后恢复默认并应用。

![文件命名及批量实时预览](docs/guide/2-naming.png)

## 01:30–02:40　看出血与清晰度

主海报成品 210 × 297 mm，单边出血 3 mm。点「显示框线」核对含出血区域，再用「裁后效果」检查文字。选择 SP-005 纪念明信片，在本机助手中点击或询问“需要多少像素？”，对比实测 PPI 和表格要求。

![本机印前助手与位图清晰度检查](docs/guide/3-advice.png)

## 02:40–03:40　整批复核

点「查看整批预检」。特别核对桌牌的原有出血、道旗的 10 mm 单边出血、两份位图的有效 PPI 与各件材质。需要修正时可以点行返回，单件调整后重新预检。

![整批实测结果](docs/guide/4-review.png)

## 03:40–05:00　交付验证

导出整批，在「批次目录」打开 Excel 清单，点击 PDF 文件名核对印刷稿。清单的「质检实测」页记录原稿与成品的 SHA-256。保持清单和 `01_印刷成品` 的相对位置，链接即可随整包移动。最后点「清空当前任务」，确认回到空白工作台，已导出批次保留。

![导出完成与成品入口](docs/guide/5-delivery.png)

### 复现验收（供技术评委选用）

如已经按 [BUILD.md](BUILD.md) 安装了构建依赖，可在仓库根目录用以下命令重新生成独立案例，再通过正式版导出。输出目录必须尚不存在。也可使用发布页提供的输入与结果两个 ZIP，分别解压到本机。

```powershell
.\.venv\Scripts\python.exe examples\generate_case.py case
.\dist\PrintFlow.exe "$PWD\case"
```

使用 Python 3.12 或更新版本及 PyMuPDF 运行只读复核脚本。把下方路径换成导出批次文件夹和本次使用的素材目录。脚本会比对哈希，须选用**生成该批成品时的同一份原稿**，不要混用不同次数重新生成的素材。

```powershell
.\.venv\Scripts\python.exe -m pip install pymupdf
.\.venv\Scripts\python.exe tests\verify_case.py "实际的光谱设计节_印刷交付_日期_时间目录" ".\case" pro
```

脚本按「光谱设计节」的 10 个预定编号、表头与单张设计稿布局核对。模式 `pro` 为专业命名，也可改为 `id` 或 `simple` 检查对应的导出结果。复核脚本不随 Windows 程序运行。
