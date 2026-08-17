# 汽车出口业务专用翻译工具

一款面向汽车出口业务的中文翻译与术语强制校对工具。核心价值：**确保同一个中文术语在英语、俄语、阿拉伯语中始终使用标准译法**。

## 功能特性

- 文本翻译：手动输入/粘贴中文文本，调用百度翻译 API
- 文件翻译：支持 `.docx` / `.xlsx` / `.pdf` / `.png` / `.jpg` / `.txt`，单文件 ≤16MB
- 多语言支持：English (en) / Русский (ru) / العربية (ar)，可扩展
- 术语库管理：网页端增删改查，自动持久化到 `terms.json`
- 术语强制校对：
  - 原文异常术语标红/标橙
  - 译文尾部追加黄色/橙色警告
  - 底部汇总异常列表
- PDF 解析：pdfplumber 提取文字，每页 <50 字符自动触发 OCR（可选功能）
- 图片 OCR：EasyOCR 识别中英文（可选功能）
- 导出报告：浏览器打印导出 PDF，或下载 Word（.docx）报告
- 配置管理：网页端填写百度翻译 App ID / Secret Key，自动保存

## 快速开始

### 环境要求

- Python 3.8+
- Windows / macOS / Linux

### 安装与运行

```bash
# 1. 进入项目目录
cd translation_tool

# 2. 创建虚拟环境
python -m venv venv

# 3. 激活虚拟环境
# Windows:
venv\Scripts\activate
# macOS / Linux:
source venv/bin/activate

# 4. 安装依赖（基础版，不含 OCR）
pip install flask requests python-docx openpyxl pdfplumber Pillow pypdfium2

# 5. 启动
python app.py
```

浏览器访问：<http://127.0.0.1:5000>

> 如果需要图片 OCR / 扫描 PDF OCR 功能，再额外安装：
> ```bash
> pip install easyocr numpy
> ```
> 首次使用 EasyOCR 会自动下载模型（约 100MB）。

### 配置百度翻译

1. 到 [百度翻译开放平台](https://fanyi-api.baidu.com/) 注册并申请通用翻译 API，获取 App ID 和 Secret Key
2. 打开网页后，在“百度翻译配置”区域填写并保存
3. 也可以手动复制 `config.example.json` 为 `config.json` 并填写

> 注意：`config.json` 包含密钥，已在 `.gitignore` 中排除，请勿提交到仓库。

## 术语库

默认术语库文件为 `terms.json`，结构如下：

```json
{
  "原版原漆": {
    "en": "Original Paint",
    "ru": "Оригинальная краска",
    "ar": "طلاء أصلي"
  },
  "无事故": {
    "en": "Accident-Free",
    "ru": "Без аварий"
  }
}
```

也可以在网页“术语库管理”中直接添加、编辑、删除术语。

## 打包为 Windows exe（可选）

项目内提供了打包脚本：

1. 先重建/初始化虚拟环境：双击 `setup_venv.bat`
2. 再打包：双击 `build_exe_en.bat`
3. 生成 `TranslationTool_lite.zip`，解压后双击 `TranslationTool.exe` 即可使用

## 项目结构

```text
translation_tool/
├── app.py               # 主程序（Flask + 前端页面）
├── requirements.txt     # 完整依赖清单
├── config.example.json  # 配置模板
├── terms.json           # 术语库（可自由修改）
├── test_samples.py      # 测试样例生成脚本
├── setup_venv.bat       # Windows 虚拟环境重建脚本
├── build_exe_en.bat     # Windows exe 打包脚本
├── README.md
├── CONTRIBUTING.md
├── CODE_OF_CONDUCT.md
└── LICENSE
```

## 使用许可

[MIT License](LICENSE)
