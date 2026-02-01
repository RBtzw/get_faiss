# 核心功能：本地文件夹多格式文件向量数据库，支持选定文件夹、构建/更新向量库、字段查询

## 1. 功能
### （1）基础能力
- 支持的文件格式：Word(.docx)、Excel(.xlsx)、PDF(.pdf)、PPT/PPTX(.ppt/.pptx)、JPG(.jpg)、PNG(.png)；
- 向量数据库：使用FAISS构建，模型用all-MiniLM-L6-v2（轻量级、本地运行快），向量库文件单独保存，不影响原文件夹；
- 文本处理：按500字符分块（优先按句号分割），记录每个文本块的上下文（如“XX文档-第3段”“XXPDF-第5页”“XX图片-OCR文本块1”）。

### （2）交互逻辑（可视化+易用）
- 启动脚本后，先弹出「文件夹选择对话框」（tkinter实现），让用户可视化选定目标文件夹，无需手动改代码配置；
- 提供交互式菜单：① 一键构建/更新向量库 ② 字段查询 ③ 退出；
- 「构建/更新」逻辑：
  - 首次构建：全量扫描文件夹，解析所有支持格式文件，生成FAISS索引+元数据（文件路径/名称/上下文）；
  - 更新：对比文件修改时间，仅更新新增/修改的文件向量，删除已移除文件的向量数据；
- 「字段查询」逻辑：用户输入文字后，返回前5个最相似结果，包含：文件名、文件路径、匹配上下文、匹配文本、相似度（0-1）。

### （3）文件解析细节
- Word/Excel/PPT/PPTX：提取结构化文本，记录精准上下文（如Excel需标注“工作表+行号”，PPT标注“页码”）；
- PDF：支持普通PDF文本提取，记录“页码+段落”上下文；
- JPG/PNG：用pytesseract做OCR识别（支持中英双语），记录“图片名+OCR文本块序号”上下文。

- 2、命令行安装
-   2.1自行安装python3.8以上版本
-  安装后 window系统运行
-  # 核心依赖
pip install sentence-transformers faiss-cpu langchain-community python-docx openpyxl python-pptx pytesseract pillow numpy

# Tesseract OCR引擎（必须单独安装）
# 下载地址：https://github.com/UB-Mannheim/tesseract/wiki
# 安装后需将Tesseract添加到系统PATH，或在代码中指定路径

Linux系统
# 核心依赖
pip install sentence-transformers faiss-cpu langchain-community python-docx openpyxl python-pptx pytesseract pillow numpy

# Tesseract OCR引擎
sudo apt-get update
sudo apt-get install tesseract-ocr
sudo apt-get install tesseract-ocr-chi-sim  # 中文语言包

Mac系统
# 核心依赖
pip install sentence-transformers faiss-cpu langchain-community python-docx openpyxl python-pptx pytesseract pillow numpy

# Tesseract OCR引擎
brew install tesseract
brew install tesseract-lang  # 支持多语言（中文等）
