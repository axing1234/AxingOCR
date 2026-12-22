# 阿幸 OCR

**在 Windows 上把截图、扫描件和 PDF 变成可以编辑、翻译和汇总的文字。** 安装好对应模型后，文字识别和中英互译都可以在本机离线完成，无需申请 API Key。

[**下载最新版在线安装包**](https://github.com/axing1234/AxingOCR/releases/latest) · [查看 Python 源码](doc_validator_local.py) · [从源码运行](#从源码运行) · [反馈问题](https://github.com/axing1234/AxingOCR/issues) · [作者网站](https://a-xing.top/)

Windows 10 / 11 x64 · 安装器约 1.18 MB · 默认组件需联网下载约 473 MB

## 效果演示

### 从采购单图片到可编辑表格

![阿幸 OCR 实机演示，依次显示导入图片、文字校对、表格提取和深色模式](docs/workflow.gif)

[下载示例原图](docs/sample.png) · [查看识别结果大图](docs/ocr.png)

1. 导入采购明细表，选择 **本地 OCR**，点击 **开始处理**。对照绿色识别框，核对右侧文字中的数量和金额。
2. 切换到 **表格识别**，点击 **提取表格**。这张样例识别出了 4 行、3 列，标题横跨 3 列。
3. 双击单元格即可修改内容。核对打印机数量为 12、金额为 3000 后，点击 **导出 Excel**。

动图由下方 Python 源码的实际运行画面组成，省略了模型加载和处理等待时间。

### 离线翻译英文通知

选择 **本地中英互译**，粘贴英文或选中识别文字，点击 **开始翻译**。下图使用本机英译中模型，未调用云端服务。

![英文会议通知和本地模型生成的中文译文并排显示](docs/translation.png)

## 可以用它做什么？

| 使用场景 | 操作与结果 |
| --- | --- |
| 复制屏幕上的文字 | 按 `Ctrl + Alt + A` 框选区域，识别后可自动复制文字。长页面可以使用滚动截图。 |
| 看外文资料 | 按 `Ctrl + Alt + T` 截图翻译，也可以选中文字翻译。中英离线互译需安装相应方向的模型。 |
| 整理扫描件 | 在三栏工作台中对照页面校对文字，查找替换后导出 Word，或生成可搜索的 PDF。 |
| 提取表格 | 识别表格后，双击单元格修正内容，再导出 Excel。建议优先使用边框清晰的原图。 |
| 汇总多份合同 | 勾选合同编号、甲方名称、金额等字段，也可添加自定义字段。批量提取到 Excel 后，按原文复核标黄项。 |
| 处理扫描仪新文件 | 选择监控目录和输出目录，应用运行期间自动处理新文件。 |

## 安装与首次使用

1. 打开 [最新发布页](https://github.com/axing1234/AxingOCR/releases/latest)，在 **Assets** 中下载 **阿幸OCR-在线安装.exe**。GitHub 自动生成的 Source code 对应发布标签。当时还没有提交 Python 源码，请从 [main 分支](https://github.com/axing1234/AxingOCR/tree/main) 获取当前代码。
2. 运行安装器，点 **浏览** 选择位置，或直接填写一个新的空目录。建议预留 2 GB 空间，无需预装 Python。
3. 选择需要的模型，点击 **开始安装**。安装器会联网下载并校验文件。网络中断后可重试，已完整下载且校验通过的文件会复用。
4. 启动后先用一张截图试试。需要更换或补充模型时，打开 **设置 → 模型管理**。

| 安装选项 | 预计下载量 |
| --- | ---: |
| 独立运行库和中文 OCR | 约 315 MB |
| 默认选择，含中文 OCR 和中英双向翻译 | 约 473 MB |
| 英语、日语、韩语 OCR | 分别增加约 10、10、23 MB |

默认安装后约占 919 MB。只需要识别中文时，可在安装页取消两项翻译。卸载前请退出应用，运行安装目录中的 **卸载阿幸OCR.exe**。

## 截图快捷键

| 默认组合键 | 功能 |
| --- | --- |
| `Ctrl + Alt + A` | 截图识别 |
| `Ctrl + Alt + T` | 截图翻译 |
| `Ctrl + Alt + P` | 截图钉在桌面 |
| `Ctrl + Alt + L` | 滚动长截图 |

在 **设置 → 截图与快捷键** 中可以开启全局快捷键、修改冲突的组合键、设置截图后自动复制，或打开桌面悬浮球。

## 可选 AI 功能与隐私

在 **设置 → AI 设置** 中可配置 Ollama、DeepSeek、通义千问、Kimi 或自定义接口。文档问答可以用来总结全文或提取要点。直接识图和对照原图纠错需要支持图片输入的模型。

- **处理敏感资料时**，选择本地 OCR 和离线翻译，并按需关闭历史记录。开启历史记录时，识别文字可能以明文保存在本机。
- **使用云端 AI 时**，相应文字或图片会发送到你选择的服务。请先确认资料允许上传，并留意服务商的费用和数据政策。
- 金额、日期、合同条款和复杂表格建议对照原件复核。反馈问题时请附上系统版本、操作步骤和脱敏样例，切勿上传密钥或私人文件。

## 从源码运行

[doc_validator_local.py](doc_validator_local.py) 是单文件桌面应用。它和 v1.0.0 安装版在模型目录、下载逻辑等方面有差异。仓库不包含模型权重和安装器构建代码。

在 Windows x64 上准备 Python 3.10，下载脚本后在所在文件夹打开 PowerShell。下面以 CPU 识别为例，使用独立虚拟环境。

```powershell
py -3.10 -m venv .venv
.\.venv\Scripts\python.exe -m pip install --upgrade pip
.\.venv\Scripts\python.exe -m pip install PySide6-Essentials Pillow requests python-docx openpyxl xlrd pywin32 "numpy==1.26.4" "paddlepaddle==2.6.2" "paddleocr==2.7.0.0" PyMuPDF
.\.venv\Scripts\python.exe doc_validator_local.py
```

- **中文识别**　打开 **设置 → 模型管理** 下载中文模型，或选择已有的 `models` 目录。下载后可用上方采购单测试。
- **离线翻译**　如已通过安装版下载模型，可将安装目录的 `translation` 文件夹复制到脚本旁边。按需保留 `en_zh` 和 `zh_en` 子目录，每个方向需包含 `sentencepiece.model` 和 `model` 文件夹。虚拟环境还需执行下方命令安装翻译依赖。

```powershell
.\.venv\Scripts\python.exe -m pip install "ctranslate2==4.6.0" "sentencepiece==0.2.1"
```

## 关于项目

作者 [阿幸](https://a-xing.top/) · [提交使用反馈](https://github.com/axing1234/AxingOCR/issues)
