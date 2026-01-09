"""
HTML to PPTX Converter - 通用 HTML 转 PPTX 工具

支持将任意 HTML 文件转换为 PowerPoint (PPTX) 格式。

提供两种转换模式：
1. DOM解析模式（默认）：简单快速的DOM解析
2. 混合渲染模式：智能检测复杂度，复杂内容使用Playwright渲染
"""

from .core import (
    HTMLParser,
    StyleExtractor,
    StyleMapper,
    LayoutAnalyzer,
    PPTXElement,
    ElementStyle,
    TextStyle,
    BoxStyle,
    Color,
    LayoutType,
    parse_html,
)

from .builder import PPTXBuilder

# 混合渲染相关导出
from .hybrid import (
    ComplexityDetector,
    RenderStrategy,
    DetectorConfig,
    HybridConfig,
    PlaywrightRenderer,
    RenderConfig,
    RenderError,
)
from .hybrid.hybrid_converter import (
    HybridConverter,
    convert_html_to_pptx_hybrid,
    convert_html_file_to_pptx_hybrid,
)
from .hybrid.element_based_converter import (
    ElementBasedConverter,
    convert_html_to_pptx_element_based,
    convert_html_file_to_pptx_element_based,
)
from .models.hybrid import ConversionError

__version__ = "0.2.0"
__all__ = [
    # 核心模块
    'HTMLParser',
    'StyleExtractor',
    'StyleMapper',
    'LayoutAnalyzer',
    'PPTXBuilder',
    'PPTXElement',
    'ElementStyle',
    'TextStyle',
    'BoxStyle',
    'Color',
    'LayoutType',
    'parse_html',

    # 转换函数
    'convert_html_to_pptx',

    # 混合渲染
    'ComplexityDetector',
    'RenderStrategy',
    'DetectorConfig',
    'HybridConfig',
    'PlaywrightRenderer',
    'RenderConfig',
    'RenderError',
    'ConversionError',
    'HybridConverter',
    'convert_html_to_pptx_hybrid',
    'convert_html_file_to_pptx_hybrid',

    # 基于元素的转换
    'ElementBasedConverter',
    'convert_html_to_pptx_element_based',
    'convert_html_file_to_pptx_element_based',
]


def convert_html_to_pptx(
    html_file: str,
    output_file: str,
    slide_width: float = 14,
    slide_height: float = 9
) -> None:
    """
    将 HTML 文件转换为 PPTX 文件（DOM解析模式）

    Args:
        html_file: HTML 文件路径
        output_file: 输出 PPTX 文件路径
        slide_width: 幻灯片宽度（英寸）
        slide_height: 幻灯片高度（英寸）
    """
    # 读取 HTML 文件
    with open(html_file, 'r', encoding='utf-8') as f:
        html_content = f.read()

    # 解析 HTML
    parser = HTMLParser()
    elements = parser.parse(html_content)

    # 分析布局
    analyzer = LayoutAnalyzer()
    elements = analyzer.analyze(elements)

    # 构建 PPTX
    builder = PPTXBuilder()
    presentation = builder.build(
        elements,
        slide_width=slide_width,
        slide_height=slide_height
    )

    # 保存文件
    presentation.save(output_file)
    print(f"✓ 已生成 PPTX 文件: {output_file}")
