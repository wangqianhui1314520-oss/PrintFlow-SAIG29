# PrintFlow 印前助手

把一张尺寸表和一组设计稿，变成按物料编号命名的印刷 PDF。可在本机逐件核对出血、裁切线、材质和分辨率。**Windows 免安装版无需登录、无需配置密钥。**

## 评委快速体验 · 光谱设计节

**[① 打开网页，查看 10 件样张](https://wangqianhui1314520-oss.github.io/PrintFlow-SAIG29/)**　 · 　**[② 下载 Windows 免安装评委包（含案例，23.3 MB）](https://github.com/wangqianhui1314520-oss/PrintFlow-SAIG29/releases/download/v1.4.0/PrintFlow-1.4.0-Windows-x64.zip)**

网页可以切换物料、放大印刷细节、选文件名并下载已生成的 PDF。要**重新生成**这批文件或使用自己的稿件，请下载上面的评委包，不用下载源码。

1. **完整解压 ZIP**，双击 **`01-START.cmd`**，自动填好案例尺寸表与素材目录。若电脑不允许运行脚本，双击 `PrintFlow.exe`，把同级 `case` 文件夹拖进去即可。
2. 点 **「开始预检」**。看到 **10 / 10 可导出** 后，选中主海报，点「显示框线」；再点「文件命名」，核对整批文件名。
3. 点 **「导出 10 份 PDF」→「批次目录」**，打开成品、Excel 清单、质检报告和缩略图总览。默认输出位置为当前 Windows 用户目录下的 `PrintFlow输出`，每次新建批次。

[![光谱设计节主海报在 PrintFlow 正式版中的预检界面](docs/guide/1-workbench.png)](https://wangqianhui1314520-oss.github.io/PrintFlow-SAIG29/)

### 不安装也能核对

[查看主海报 PDF](docs/proofs/SP-001.pdf)　·　[看 10 件缩略图](docs/proofs/gallery.pdf)　·　[看质检报告](docs/proofs/report.pdf)　·　[只下载案例原稿＋尺寸表](https://github.com/wangqianhui1314520-oss/PrintFlow-SAIG29/releases/download/v1.4.0/PrintFlow-Spectrum-Inputs.zip)　·　[下载整批成品＋Excel 清单](https://github.com/wangqianhui1314520-oss/PrintFlow-SAIG29/releases/download/v1.4.0/PrintFlow-Spectrum-Results.zip)

本案例为独立制作的虚构活动，包含 8 份矢量 PDF、1 份 PNG、1 份 JPG 和 1 张 Excel。这里展示的是用正式版从案例原稿实际导出的样件，不是客户端上传的稿件。

| 看哪一件 | 核对内容 | 本次实测 |
| --- | --- | --- |
| [SP-001 主海报](docs/proofs/SP-001.pdf) | 成品尺寸与出血 | 210 × 297 mm，单边 3 mm，含出血 216 × 303 mm，200g 哑粉纸 |
| [SP-005 纪念明信片](docs/proofs/SP-005.pdf) | PNG 实际印刷分辨率 | 383.64 PPI，达到本表的 300 PPI 要求 |
| [SP-006 咖啡兑换券](docs/proofs/SP-006.pdf) | JPG 实际印刷分辨率 | 378.81 PPI，达到本表的 300 PPI 要求 |
| [SP-007 论坛桌牌](docs/proofs/SP-007.pdf) | 原稿已有出血 | 保留原有出血，不重复放大 |
| [SP-010 竖版道旗](docs/proofs/SP-010.pdf) | 大幅面与独立出血 | 600 × 1800 mm，单边 10 mm |

整批复核：10 份成品、40 条出血边、80 条裁切线、10 项材质标注、21 处嵌入字体和清单内 20 个相对链接均通过检查。**不要把 PDF 整页大小当成成品宽高**：裁切线和材质标注需要额外的页边空间。

## 用自己的设计稿

双击 **`PrintFlow.exe`** 进入空白工作台，点击「另存空白尺寸表」。每行一件物料，编号唯一，源文件列填写含扩展名的文件名。支持 XLSX、CSV、单页 PDF、PNG 和 JPG/JPEG。可以把一张表与原稿放在同一个文件夹，整夹拖入；也可在导入时分别选目录。

| 物料编号 | 物料名称 | 源文件 | 成品宽(mm) | 成品高(mm) | 单边出血(mm) | 材质 | 最低 PPI |
| --- | --- | --- | ---: | ---: | ---: | --- | ---: |
| SP-001 | 主海报 | 01_主海报.pdf | 210 | 297 | 3 | 200g哑粉纸 | 300 |

- **专业印刷**（默认）：`SP-001_主海报_210x297mm_200g哑粉纸_出血3mm.pdf`。
- **仅物料编号**：`SP-001.pdf`。验收要求文件名严格等于编号时选此项。
- **简洁命名**：`SP-001_主海报_210x297mm.pdf`。
- **自定义**：可选字段、拖动排序、修改分隔符，或优先采用表内「输出文件名」。遇到重名请按提示修正。

## 运行环境与数据

- Windows 10/11 x64、.NET Framework 4.8、微软雅黑。免安装包已含印前处理所需运行时。首次运行会在本机用户目录展开并校验组件。
- 设计稿、尺寸表、预检、报告和导出均在本机处理。用自己的稿件时无需访问本仓库或网页。网页只展示公开案例，没有上传入口。
- 本地印前助手不需要联网。自行配置并启用 DeepSeek 后，辅助检索只发送预定义主题标签，不发送设计稿、文件路径、表格或提问原文。密钥不随发布包分发。
- 预检不替代打样或印厂对色。请人工核对裁后文字、二维码、专色、材质和工艺。当前不做 PDF/X 认证或多页自动拼版。

[五分钟演示与 5 张关键截图](GUIDE.md)　·　[源码构建](BUILD.md)　·　[案例生成脚本](examples/generate_case.py)　·　[发布包校验码](SHA256SUMS.txt)　·　[版本下载](https://github.com/wangqianhui1314520-oss/PrintFlow-SAIG29/releases/tag/v1.4.0)
