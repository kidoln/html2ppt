"""
基于元素的转换器 - Element-Based Converter

使用 Playwright 提取 HTML 元素的视觉信息，然后映射到可编辑的 PPT 元素。

工作流程：
1. Playwright 渲染 HTML
2. 提取每个元素的位置、尺寸、样式、文本
3. 映射到 PPT 的形状和文本框
4. 生成可编辑的 PPTX 文件
"""

import logging
from typing import Optional
from pptx import Presentation

from html2pptx.core import CSSParser
from html2pptx.builder import PPTXBuilder
from html2pptx.models.hybrid import ConversionError
from .config import HybridConfig
from .element_extractor import PlaywrightElementExtractor, ElementInfo
from .ppt_mapper import PPTMapper


logger = logging.getLogger(__name__)


class ElementBasedConverter:
    """
    基于元素的转换器

    使用 Playwright 提取元素信息，生成可编辑的 PPT
    """

    def __init__(
        self,
        css_parser: Optional[CSSParser] = None,
        config: Optional[HybridConfig] = None
    ):
        """
        初始化转换器

        参数:
            css_parser: CSS 解析器（可选）
            config: 转换配置
        """
        self.css_parser = css_parser or CSSParser()
        self.config = config or HybridConfig()

        # 初始化组件
        self.element_extractor = PlaywrightElementExtractor()
        self.ppt_mapper = PPTMapper(dpi=192)  # Playwright 使用 96 DPI * 2 (device_scale_factor)
        self.pptx_builder = PPTXBuilder()

    async def convert(
        self,
        html_content: str,
        output_path: str,
        slide_width: float = 14,
        slide_height: float = 9
    ) -> Presentation:
        """
        转换 HTML 到 PPTX

        参数:
            html_content: HTML 内容
            output_path: 输出 PPTX 路径
            slide_width: 幻灯片宽度（英寸）
            slide_height: 幻灯片高度（英寸）

        返回:
            Presentation: python-pptx 演示文稿对象
        """
        try:
            # 1. 提取元素树
            if self.config.verbose:
                logger.info("开始提取 HTML 元素信息...")

            element_tree = await self.element_extractor.extract_elements(
                html_content,
                selector='body'
            )

            if self.config.verbose:
                logger.info(f"元素提取完成，根元素: {element_tree.tag_name}")

            # 2. 映射到 PPTX 元素
            pptx_elements = self.ppt_mapper.map_tree(
                element_tree,
                slide_width,
                slide_height
            )

            if self.config.verbose:
                logger.info(f"映射完成，共 {len(pptx_elements)} 个 PPTX 元素")

            # 3. 构建 PPTX
            presentation = self.pptx_builder.build_with_extracted_info(
                pptx_elements,
                slide_width,
                slide_height
            )

            # 4. 保存
            presentation.save(output_path)

            if self.config.verbose:
                logger.info(f"PPTX 已保存到: {output_path}")

            return presentation

        except Exception as e:
            logger.error(f"转换失败: {e}")
            raise ConversionError(f"转换失败: {e}") from e

        finally:
            # 清理 Playwright 资源
            await self.element_extractor.cleanup()

    def get_stats(self) -> dict:
        """获取转换统计信息"""
        return {}


async def convert_html_to_pptx_element_based(
    html_content: str,
    output_path: str,
    slide_width: float = 14,
    slide_height: float = 9,
    config: Optional[HybridConfig] = None
) -> Presentation:
    """
    使用基于元素的方法转换 HTML 到 PPTX（便捷函数）

    参数:
        html_content: HTML 内容字符串
        output_path: 输出 PPTX 文件路径
        slide_width: 幻灯片宽度（英寸）
        slide_height: 幻灯片高度（英寸）
        config: 转换配置

    返回:
        Presentation: python-pptx 演示文稿对象
    """
    converter = ElementBasedConverter(config=config)
    return await converter.convert(
        html_content,
        output_path,
        slide_width,
        slide_height
    )


def convert_html_file_to_pptx_element_based(
    html_file: str,
    output_file: str,
    slide_width: float = 14,
    slide_height: float = 9,
    config: Optional[HybridConfig] = None
) -> Presentation:
    """
    使用基于元素的方法转换 HTML 文件到 PPTX（便捷函数）

    参数:
        html_file: 输入 HTML 文件路径
        output_file: 输出 PPTX 文件路径
        slide_width: 幻灯片宽度（英寸）
        slide_height: 幻灯片高度（英寸）
        config: 转换配置

    返回:
        Presentation: python-pptx 演示文稿对象
    """
    import asyncio

    with open(html_file, 'r', encoding='utf-8') as f:
        html_content = f.read()

    return asyncio.run(convert_html_to_pptx_element_based(
        html_content,
        output_file,
        slide_width,
        slide_height,
        config
    ))
