# DOCX Content Extractor

<div align="center">

![Version](https://img.shields.io/badge/version-1.0.0-blue.svg)
![Python](https://img.shields.io/badge/python-3.13+-green.svg)
![Platform](https://img.shields.io/badge/platform-windows-lightgrey.svg)
![License](https://img.shields.io/badge/license-MIT-orange.svg)

**一个强大的 Word 文档内容提取工具**

支持提取页眉、页脚、正文、公式、脚注、尾注等内容

[下载 exe](https://github.com/Explorer-cc/word-content-parser/releases/latest) | [查看源码](https://github.com/Explorer-cc/word-content-parser) | [报告问题](https://github.com/Explorer-cc/word-content-parser/issues)

</div>

---

## ✨ 功能特性

- 🖥️ **图形界面** - 直观的 GUI，支持拖拽文件，一键提取
- ⌨️ **命令行工具** - 适合批量处理和自动化脚本
- 📄 **多格式支持** - 提取页眉、页脚、正文、公式、脚注、尾注
- 🎨 **智能过滤** - 自动过滤无意义文本，保留有效内容
- 📊 **批量处理** - 同时处理多个 Word 文档
- 💾 **文本导出** - 将提取内容保存为 TXT 文件
- 🚀 **无需依赖** - exe 版本直接运行，无需安装 Python

---

## 📥 下载与安装

### 方式一：直接下载 exe（推荐）

1. 访问 [Releases 页面](https://github.com/Explorer-cc/word-content-parser/releases/latest)
2. 下载 `DocxExtractor.exe`
3. 双击运行即可使用

### 方式二：从源码运行

```bash
# 克隆仓库
git clone https://github.com/Explorer-cc/word-content-parser.git
cd word-content-parser

# 使用 uv 安装依赖（推荐）
pip install uv
uv sync

# 或使用 pip
pip install -r requirements.txt
```

---

## 🎯 使用指南

### GUI 图形界面

![GUI界面](docs/gui_preview.png)

1. **添加文件**
   - 点击 "Add Files" 选择文件
   - 或直接将 .docx 文件拖拽到列表中

2. **选择提取内容**
   - 点击绿色按钮选择要提取的部分：
     - **Header** - 页眉
     - **Body Text** - 正文
     - **Equations** - 公式
     - **Footer** - 页脚
     - **Footnotes** - 脚注
     - **Endnotes** - 尾注

3. **选择输出位置**
   - 默认输出到 `output_result.txt`
   - 点击 "Browse" 可更改输出文件位置

4. **开始提取**
   - 点击 "EXTRACT" 按钮开始处理
   - 等待进度条完成
   - 完成后会显示成功提示

5. **管理文件列表**
   - **Remove** - 删除选中的文件
   - **Clear All** - 清空所有文件

### CLI 命令行工具

```bash
# 基本用法
python main.py

# 查看帮助
python main.py --help
```

#### 常用参数

| 参数 | 说明 | 示例 |
|------|------|------|
| `-d, --directory` | 指定文件夹 | `python main.py -d ./docs` |
| `-f, --file` | 指定单个文件 | `python main.py -f file.docx` |
| `-p, --parts` | 选择提取部分 | `python main.py -p header text` |
| `-o, --output` | 输出文件名 | `python main.py -o result.txt` |
| `-r, --recursive` | 递归扫描子目录 | `python main.py -d ./docs -r` |

#### 可提取的内容部分

- `header` - 页眉
- `footer` - 页脚
- `text` - 正文
- `equations` - 公式
- `footnotes` - 脚注
- `endnotes` - 尾注

---

## 📚 使用示例

### GUI 示例

```
场景：提取多个文档的正文和公式

1. 启动 DocxExtractor.exe
2. 将所有 .docx 文件拖入列表
3. 点击 "Body Text" 和 "Equations" 按钮
4. 点击 EXTRACT
5. 查看输出文件
```

### CLI 示例

```bash
# 提取当前目录所有文档的正文
python main.py

# 提取指定目录的页眉和页脚
python main.py -d ./documents -p header footer

# 提取单个文档的所有公式
python main.py -f report.docx -p equations

# 递归扫描目录，提取所有内容
python main.py -d ./documents -r -p header text equations footer footnotes endnotes

# 自定义输出文件名
python main.py -d ./reports -o extracted_content.txt -p text

# 处理单个文件并输出到指定位置
python main.py -f document.docx -p header footer text -o result.txt
```

---

## 📁 项目结构

```
word-content-parser/
├── docx_extractor.py    # 核心提取模块
├── gui.py               # GUI 图形界面
├── main.py              # CLI 命令行工具
├── build_exe.spec       # PyInstaller 打包配置
├── pyproject.toml       # 项目配置
├── README.md            # 项目说明
└── dist/
    └── DocxExtractor.exe # 可执行文件
```

---

## 🛠️ 开发

### 环境要求

- Python 3.13+
- Windows 操作系统

### 依赖库

- `python-docx` - Word 文档解析
- `lxml` - XML 处理
- `tkinterdnd2` - GUI 拖拽支持

### 构建 exe

```bash
# 安装 PyInstaller
uv pip install pyinstaller

# 构建
uv run pyinstaller build_exe.spec --clean

# 输出在 dist/DocxExtractor.exe
```

---

## 🐛 常见问题

<details>
<summary>为什么提取的公式显示为 [Equation]？</summary>

某些复杂的 MathML 公式可能无法完全转换为文本格式。这是正常现象，程序会保留公式占位符。
</details>

<details>
<summary>如何处理包含图片的文档？</summary>

本工具专注于文本内容提取。图片不会被提取，但会保留图片周围的文字说明。
</details>

<details>
<summary>exe 被杀毒软件拦截怎么办？</summary>

这是 PyInstaller 打包程序的常见问题。可以添加到信任列表，或从源码运行。
</details>

<details>
<summary>支持哪些 Word 格式？</summary>

仅支持 .docx 格式（Office 2007 及以后）。不支持旧版的 .doc 格式。
</details>

---

## 📄 许可证

本项目采用 MIT 许可证 - 详见 [LICENSE](LICENSE) 文件

---

## 🤝 贡献

欢迎提交 Issue 和 Pull Request！

1. Fork 本仓库
2. 创建特性分支 (`git checkout -b feature/AmazingFeature`)
3. 提交更改 (`git commit -m 'Add some AmazingFeature'`)
4. 推送到分支 (`git push origin feature/AmazingFeature`)
5. 开启 Pull Request

---

## 📮 联系方式

- 作者：Explorer-cc
- 项目链接：[https://github.com/Explorer-cc/word-content-parser](https://github.com/Explorer-cc/word-content-parser)

---

<div align="center">

**如果这个项目对你有帮助，请给个 ⭐️ Star！**

Made with ❤️ by Explorer-cc

</div>
