"""
混合转换器 - Hybrid Converter

协调DOM解析和Playwright渲染，实现智能混合转换方案。
"""

import os
import uuid
import tempfile
import asyncio
import logging
from typing import List, Optional, Tuple
from io import BytesIO

from bs4 import BeautifulSoup, Tag
from pptx import Presentation
from PIL import Image

from html2pptx.core import (
    CSSParser, HTMLParser, LayoutAnalyzer,
    PPTXElement, ElementStyle
)
from html2pptx.builder import PPTXBuilder
from html2pptx.models.hybrid import RenderStrategy, ConversionError
from .complexity_detector import ComplexityDetector
from .playwright_renderer import PlaywrightRenderer
from .config import HybridConfig, DetectorConfig, RenderConfig


logger = logging.getLogger(__name__)


class HybridConverter:
    """
    混合转换器

    根据元素复杂度自动选择渲染策略：
    - 简单元素：DOM解析 -> 可编辑PPT元素
    - 复杂元素：Playwright渲染 -> 完美视觉图片
    """

    def __init__(
        self,
        css_parser: Optional[CSSParser] = None,
        config: Optional[HybridConfig] = None
    ):
        """
        初始化混合转换器

        参数:
            css_parser: CSS解析器
            config: 混合转换配置
        """
        self.css_parser = css_parser or CSSParser()
        self.config = config or HybridConfig()

        # 创建检测器配置
        detector_config = DetectorConfig(
            enable_fallback=self.config.enable_dom_cache
        )

        # 初始化组件
        self.detector = ComplexityDetector(
            css_parser=self.css_parser,
            config=detector_config
        )

        # 复用现有的DOM解析器和构建器
        self.dom_parser = HTMLParser()
        self.dom_parser.css_parser = self.css_parser

        self.layout_analyzer = LayoutAnalyzer()
        self.pptx_builder = PPTXBuilder()

        # Playwright渲染器（延迟初始化）
        self.playwright_renderer: Optional[PlaywrightRenderer] = None

        # 统计信息
        self.stats = {
            'simple_count': 0,
            'complex_count': 0,
            'render_errors': 0
        }

    async def convert(
        self,
        html_content: str,
        output_path: str,
        slide_width: float = 14,
        slide_height: float = 9
    ) -> Presentation:
        """
        混合转换HTML到PPTX（使用全页面渲染模式）

        参数:
            html_content: HTML内容
            output_path: 输出PPTX路径
            slide_width: 幻灯片宽度（英寸）
            slide_height: 幻灯片高度（英寸）

        返回:
            Presentation: python-pptx演示文稿对象
        """
        # 重置统计
        self.stats = {
            'simple_count': 0,
            'complex_count': 0,
            'render_errors': 0
        }

        # 1. 解析HTML（只用于复杂度检测，不修改原始HTML）
        soup = BeautifulSoup(html_content, 'lxml')

        # 2. 提取CSS（用于复杂度检测）
        style_tags = soup.find_all('style')
        for style_tag in style_tags:
            style_content = style_tag.string or ''
            if style_content.strip():
                self.css_parser.parse_style_tag(style_content)

        body = soup.find('body')
        if not body:
            raise ConversionError("HTML中未找到body标签")

        # 3. 检查是否需要Playwright渲染
        needs_render = self._check_if_needs_render(body)
        renderer = None

        if needs_render:
            renderer = PlaywrightRenderer(RenderConfig())
            await renderer.initialize()
            self.playwright_renderer = renderer

            if self.config.verbose:
                logger.info("Playwright渲染器已初始化")

        try:
            # 4. 递归处理元素
            elements = await self._process_elements(body)

            if self.config.verbose:
                logger.info(
                    f"元素处理完成: 简单{self.stats['simple_count']}个, "
                    f"复杂{self.stats['complex_count']}个"
                )

            # 5. 分析布局
            elements = self.layout_analyzer.analyze(elements)

            # 6. 构建PPTX
            presentation = self.pptx_builder.build(
                elements,
                slide_width,
                slide_height
            )

            # 7. 保存
            presentation.save(output_path)

            if self.config.verbose:
                logger.info(f"PPTX已保存到: {output_path}")

            return presentation

        finally:
            # 8. 清理Playwright资源
            if renderer:
                await renderer.cleanup()
                self.playwright_renderer = None

    async def _process_elements(
        self,
        element: Tag,
        parent_style: Optional[ElementStyle] = None
    ) -> List[PPTXElement]:
        """
        递归处理元素

        参数:
            element: BeautifulSoup Tag对象
            parent_style: 父元素样式

        返回:
            List[PPTXElement]: 处理后的元素列表
        """
        result = []

        for child in element.children:
            if isinstance(child, Tag):
                # 检测渲染策略
                strategy = self.detector.detect(child, parent_style)

                try:
                    if strategy == RenderStrategy.COMPLEX:
                        # 复杂元素：使用Playwright渲染
                        pptx_element = await self._render_complex_element(child)
                        self.stats['complex_count'] += 1
                    else:
                        # 简单元素：使用DOM解析
                        pptx_element = self._parse_simple_element(
                            child, parent_style
                        )
                        self.stats['simple_count'] += 1

                    if pptx_element:
                        result.append(pptx_element)

                except Exception as e:
                    raise ConversionError(f"元素渲染失败: {e}") from e

        return result

    async def _render_complex_element(self, element: Tag) -> Optional[PPTXElement]:
        """
        渲染复杂元素为图片

        参数:
            element: BeautifulSoup Tag对象

        返回:
            PPTXElement: 图片类型的PPTX元素
        """
        if not self.playwright_renderer:
            raise ConversionError("Playwright渲染器未初始化")

        # 1. 获取样式
        styles = self.css_parser.get_styles_for_element(element)

        # 2. 生成HTML字符串
        element_html = str(element)

        # 3. 使用Playwright渲染
        screenshot_bytes = await self.playwright_renderer.render_element(
            element_html,
            styles
        )

        # 4. 保存为临时文件
        temp_image_path = self._save_temp_image(screenshot_bytes)

        # 5. 获取图片尺寸
        width, height = self._get_image_dimensions(screenshot_bytes)

        # 6. 创建图片元素
        from html2pptx.core import StyleExtractor
        style_extractor = StyleExtractor(css_parser=self.css_parser)
        element_style = style_extractor.extract_style(element)

        return PPTXElement(
            type='image',
            content=temp_image_path,
            style=element_style,
            children=[],
            classes=element.get('class', []),
            tag_name=element.name,
            bounds=(0, 0, width, height)
        )

    def _parse_simple_element(
        self,
        element: Tag,
        parent_style: Optional[ElementStyle] = None
    ) -> Optional[PPTXElement]:
        """
        解析简单元素（使用现有DOM解析逻辑）

        参数:
            element: BeautifulSoup Tag对象
            parent_style: 父元素样式

        返回:
            PPTXElement: 解析后的PPTX元素
        """
        # 使用现有的HTMLParser逻辑
        return self.dom_parser._parse_element(element, parent_style)

    def _check_if_needs_render(self, body: Tag) -> bool:
        """
        检查是否需要Playwright渲染

        参数:
            body: body标签的Tag对象

        返回:
            bool: 是否需要渲染
        """
        for element in body.find_all(True):
            strategy = self.detector.detect(element)
            if strategy == RenderStrategy.COMPLEX:
                return True
        return False

    def _save_temp_image(self, image_bytes: bytes) -> str:
        """
        保存临时图片

        参数:
            image_bytes: 图片字节数据

        返回:
            str: 临时文件路径
        """
        if self.config.temp_dir:
            temp_dir = self.config.temp_dir
            os.makedirs(temp_dir, exist_ok=True)
        else:
            temp_dir = tempfile.gettempdir()

        filename = f"html2ppt_render_{uuid.uuid4().hex}.png"
        temp_path = os.path.join(temp_dir, filename)

        with open(temp_path, 'wb') as f:
            f.write(image_bytes)

        # 注册到渲染器以便后续清理
        if self.playwright_renderer:
            self.playwright_renderer.register_temp_file(temp_path)

        return temp_path

    def _get_image_dimensions(self, image_bytes: bytes) -> Tuple[float, float]:
        """
        获取图片尺寸（转换为英寸）

        参数:
            image_bytes: 图片字节数据

        返回:
            Tuple[float, float]: (宽度英寸, 高度英寸)
        """
        img = Image.open(BytesIO(image_bytes))
        width_px, height_px = img.size

        # 转换为英寸（假设DPI为96）
        dpi = 96
        if self.playwright_renderer:
            dpi = self.playwright_renderer.config.device_scale_factor * 96

        width_in = width_px / dpi
        height_in = height_px / dpi

        return (width_in, height_in)

    def get_stats(self) -> dict:
        """获取转换统计信息"""
        return self.stats.copy()


async def convert_html_to_pptx_hybrid(
    html_content: str,
    output_path: str,
    slide_width: float = 14,
    slide_height: float = 9,
    config: Optional[HybridConfig] = None
) -> Presentation:
    """
    使用混合模式转换HTML到PPTX（便捷函数）

    参数:
        html_content: HTML内容字符串
        output_path: 输出PPTX文件路径
        slide_width: 幻灯片宽度（英寸）
        slide_height: 幻灯片高度（英寸）
        config: 混合转换配置

    返回:
        Presentation: python-pptx演示文稿对象
    """
    converter = HybridConverter(config=config)
    return await converter.convert(
        html_content,
        output_path,
        slide_width,
        slide_height
    )


def convert_html_file_to_pptx_hybrid(
    html_file: str,
    output_file: str,
    slide_width: float = 14,
    slide_height: float = 9,
    config: Optional[HybridConfig] = None
) -> Presentation:
    """
    使用混合模式转换HTML文件到PPTX（便捷函数）

    参数:
        html_file: 输入HTML文件路径
        output_file: 输出PPTX文件路径
        slide_width: 幻灯片宽度（英寸）
        slide_height: 幻灯片高度（英寸）
        config: 混合转换配置

    返回:
        Presentation: python-pptx演示文稿对象
    """
    with open(html_file, 'r', encoding='utf-8') as f:
        html_content = f.read()

    return asyncio.run(convert_html_to_pptx_hybrid(
        html_content,
        output_file,
        slide_width,
        slide_height,
        config
    ))
