# html2ppt

将 HTML 文件转换为 PowerPoint (PPTX) 格式的 Python 工具。

## 功能特性

- 🎨 **样式保留** - 支持 HTML 内联 CSS 样式转换到 PPTX
- 📐 **灵活布局** - 支持流式、网格、弹性等多种布局模式
- 🖼️ **多种元素** - 支持文本、容器、表格、列表、图片等元素
- 📏 **自定义尺寸** - 支持预设尺寸（4:3, 16:9, 16:10, A4）或自定义尺寸
- 🔧 **高级模式** - 支持更复杂的布局解析
- 🚀 **简单易用** - 命令行界面，一行命令完成转换

## 环境要求

- Python >= 3.12
- uv（包管理工具）

## 安装

### 1. 安装 uv

**macOS / Linux:**
```bash
curl -LsSf https://astral.sh/uv/install.sh | sh
```

**Windows:**
```powershell
powershell -c "irm https://astral.sh/uv/install.ps1 | iex"
```

其他安装方式请参考 [uv 官方文档](https://docs.astral.sh/uv/getting-started/installation/)。

### 2. 安装项目依赖

```bash
# 克隆项目
git clone <repository-url>
cd html2ppt

# 创建虚拟环境并安装依赖
uv sync
```

> `uv sync` 会自动创建虚拟环境（`.venv`）并安装 `pyproject.toml` 中定义的所有依赖。

## 使用方法

### 命令行使用

```bash
# 基本用法
uv run python -m html2pptx input.html output.pptx

# 指定幻灯片尺寸（英寸）
uv run python -m html2pptx input.html output.pptx --width 16 --height 9

# 使用预设尺寸
uv run python -m html2pptx input.html output.pptx --slide-size 16:9

# 启用高级模式（支持复杂布局）
uv run python -m html2pptx input.html output.pptx --advanced

# 显示详细输出
uv run python -m html2pptx input.html output.pptx -v
```

### 预设尺寸选项

| 尺寸 | 宽 x 高（英寸） | 说明 |
|------|----------------|------|
| `4:3` | 10 x 7.5 | 传统投影仪比例 |
| `16:9` | 14 x 7.875 | 宽屏显示器（默认） |
| `16:10` | 14 x 8.75 | 常见显示器比例 |
| `A4` | 11.69 x 8.27 | A4 纸张大小 |
| `letter` | 10 x 7.5 | 信纸大小 |

### Python API 使用

```python
from html2pptx import convert_html_to_pptx, parse_html, PPTXBuilder

# 方式一：使用便捷函数
convert_html_to_pptx(
    html_file='input.html',
    output_file='output.pptx',
    slide_width=14,
    slide_height=9,
    advanced=False
)

# 方式二：分步操作
from html2pptx import HTMLParser, LayoutAnalyzer, PPTXBuilderAdvanced

# 解析 HTML
parser = HTMLParser()
elements = parser.parse(html_content)

# 分析布局
analyzer = LayoutAnalyzer()
elements = analyzer.analyze(elements)

# 构建 PPTX
builder = PPTXBuilderAdvanced()
presentation = builder.build(elements, slide_width=14, slide_height=9)
presentation.save('output.pptx')
```

## 项目结构

```
html2ppt/
├── html2pptx/
│   ├── __init__.py       # 包入口，导出主要 API
│   ├── __main__.py       # 命令行模块入口
│   ├── cli.py            # 命令行接口
│   ├── core.py           # 核心解析和转换逻辑
│   └── builder.py        # PPTX 构建器
├── sample/
│   └── 2026_rd_plan.html # 示例 HTML 文件
├── pyproject.toml        # 项目配置
└── README.md             # 项目文档
```

## 架构设计

项目采用模块化架构，主要包含以下组件：

1. **HTMLParser** - 解析 HTML 内容和内联样式
2. **StyleExtractor** - 提取和规范化 CSS 样式
3. **LayoutAnalyzer** - 分析页面布局结构
4. **StyleMapper** - 将 CSS 样式映射到 PPTX 样式
5. **PPTXBuilder** - 基础构建器，支持常见布局
6. **PPTXBuilderAdvanced** - 高级构建器，支持复杂布局

## 支持的 HTML 元素

| 元素类型 | 支持情况 |
|----------|----------|
| 标题 (h1-h6) | ✅ |
| 段落 (p) | ✅ |
| 文本 (span) | ✅ |
| 容器 (div) | ✅ |
| 表格 (table) | ✅ |
| 列表 (ul, ol, li) | ✅ |
| 图片 (img) | 🚧 基础支持 |

## 支持的 CSS 样式

- **文本样式**：字体、字号、颜色、粗细、对齐、行高
- **盒模型**：内边距、外边距、边框、背景色
- **布局**：display、position（部分支持）

## 示例

项目包含一个示例文件，可以测试转换效果：

```bash
uv run python -m html2pptx sample/2026_rd_plan.html output.pptx --slide-size 16:9
```

## 依赖项

- `beautifulsoup4>=4.14.3` - HTML 解析
- `lxml>=6.0.2` - XML/HTML 解析器
- `python-pptx>=1.0.2` - PPTX 文件操作

## 许可证

MIT License

## 贡献

欢迎提交 Issue 和 Pull Request！

---

# html2ppt

A Python tool for converting HTML files to PowerPoint (PPTX) format.

## Features

- 🎨 **Style Preservation** - Converts HTML inline CSS styles to PPTX
- 📐 **Flexible Layouts** - Supports flow, grid, flex, and other layout modes
- 🖼️ **Multiple Elements** - Supports text, containers, tables, lists, images, etc.
- 📏 **Custom Sizes** - Preset sizes (4:3, 16:9, 16:10, A4) or custom dimensions
- 🔧 **Advanced Mode** - Supports complex layout parsing
- 🚀 **Easy to Use** - Simple command-line interface

## Requirements

- Python >= 3.12
- uv (package manager)

## Installation

### 1. Install uv

**macOS / Linux:**
```bash
curl -LsSf https://astral.sh/uv/install.sh | sh
```

**Windows:**
```powershell
powershell -c "irm https://astral.sh/uv/install.ps1 | iex"
```

For other installation methods, see [uv official documentation](https://docs.astral.sh/uv/getting-started/installation/).

### 2. Install Project Dependencies

```bash
# Clone the repository
git clone <repository-url>
cd html2ppt

# Create virtual environment and install dependencies
uv sync
```

> `uv sync` automatically creates a virtual environment (`.venv`) and installs all dependencies defined in `pyproject.toml`.

## Usage

### Command Line

```bash
# Basic usage
uv run python -m html2pptx input.html output.pptx

# Specify slide size (in inches)
uv run python -m html2pptx input.html output.pptx --width 16 --height 9

# Use preset size
uv run python -m html2pptx input.html output.pptx --slide-size 16:9

# Enable advanced mode (for complex layouts)
uv run python -m html2pptx input.html output.pptx --advanced

# Verbose output
uv run python -m html2pptx input.html output.pptx -v
```

### Preset Size Options

| Size | Width x Height (inches) | Description |
|------|------------------------|-------------|
| `4:3` | 10 x 7.5 | Traditional projector ratio |
| `16:9` | 14 x 7.875 | Widescreen (default) |
| `16:10` | 14 x 8.75 | Common monitor ratio |
| `A4` | 11.69 x 8.27 | A4 paper size |
| `letter` | 10 x 7.5 | Letter paper size |

### Python API

```python
from html2pptx import convert_html_to_pptx, parse_html, PPTXBuilder

# Method 1: Using convenience function
convert_html_to_pptx(
    html_file='input.html',
    output_file='output.pptx',
    slide_width=14,
    slide_height=9,
    advanced=False
)

# Method 2: Step-by-step
from html2pptx import HTMLParser, LayoutAnalyzer, PPTXBuilderAdvanced

# Parse HTML
parser = HTMLParser()
elements = parser.parse(html_content)

# Analyze layout
analyzer = LayoutAnalyzer()
elements = analyzer.analyze(elements)

# Build PPTX
builder = PPTXBuilderAdvanced()
presentation = builder.build(elements, slide_width=14, slide_height=9)
presentation.save('output.pptx')
```

## Project Structure

```
html2ppt/
├── html2pptx/
│   ├── __init__.py       # Package entry, exports main API
│   ├── __main__.py       # Command-line module entry
│   ├── cli.py            # Command-line interface
│   ├── core.py           # Core parsing and conversion logic
│   └── builder.py        # PPTX builder
├── sample/
│   └── 2026_rd_plan.html # Example HTML file
├── pyproject.toml        # Project configuration
└── README.md             # Documentation
```

## Architecture

The project uses a modular architecture with the following components:

1. **HTMLParser** - Parses HTML content and inline styles
2. **StyleExtractor** - Extracts and normalizes CSS styles
3. **LayoutAnalyzer** - Analyzes page layout structure
4. **StyleMapper** - Maps CSS styles to PPTX styles
5. **PPTXBuilder** - Basic builder for common layouts
6. **PPTXBuilderAdvanced** - Advanced builder for complex layouts

## Supported HTML Elements

| Element Type | Support |
|--------------|---------|
| Headings (h1-h6) | ✅ |
| Paragraphs (p) | ✅ |
| Text (span) | ✅ |
| Containers (div) | ✅ |
| Tables (table) | ✅ |
| Lists (ul, ol, li) | ✅ |
| Images (img) | 🚧 Basic support |

## Supported CSS Styles

- **Text styles**: font-family, font-size, color, font-weight, text-align, line-height
- **Box model**: padding, margin, border, background-color
- **Layout**: display, position (partial support)

## Example

Test the converter with the included sample file:

```bash
uv run python -m html2pptx sample/2026_rd_plan.html output.pptx --slide-size 16:9
```

## Dependencies

- `beautifulsoup4>=4.14.3` - HTML parsing
- `lxml>=6.0.2` - XML/HTML parser
- `python-pptx>=1.0.2` - PPTX file operations

## License

MIT License

## Contributing

Issues and Pull Requests are welcome!
