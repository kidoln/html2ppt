"""
基于元素的转换器 V2 - 优化版

只提取需要渲染的元素，避免重叠
"""

import logging
from typing import Optional, List
from pptx import Presentation

from html2pptx.core import CSSParser
from html2pptx.builder import PPTXBuilder
from html2pptx.models.hybrid import ConversionError
from .config import HybridConfig
from .element_extractor_v2 import PlaywrightElementExtractor
from .ppt_mapper import PPTMapper
from ..core import PPTXElement


logger = logging.getLogger(__name__)


class ElementBasedConverter:
    """
    基于元素的转换器 V2

    优化策略：只提取需要渲染的元素
    """

    def __init__(
        self,
        css_parser: Optional[CSSParser] = None,
        config: Optional[HybridConfig] = None
    ):
        self.css_parser = css_parser or CSSParser()
        self.config = config or HybridConfig()

        # 初始化组件
        self.element_extractor = PlaywrightElementExtractor()
        self.ppt_mapper = PPTMapper(dpi=192)
        self.pptx_builder = PPTXBuilder()

    async def convert(
        self,
        html_content: str,
        output_path: str,
        slide_width: float = 14,
        slide_height: float = 9
    ) -> Presentation:
        """转换 HTML 到 PPTX"""
        try:
            # 1. 提取可渲染元素（扁平化列表）
            if self.config.verbose:
                logger.info("开始提取 HTML 可渲染元素...")

            elements_data = await self.element_extractor.extract_renderable_elements(
                html_content,
                selector='body'
            )

            if self.config.verbose:
                logger.info(f"提取了 {len(elements_data)} 个可渲染元素")

            # 获取容器信息（从第一个元素中获取，所有元素共享相同的容器）
            container_info = None
            if elements_data and '_container' in elements_data[0]:
                container_info = elements_data[0]['_container']
                logger.info(f"根容器尺寸: {container_info['width']:.1f}x{container_info['height']:.1f}")

            # 2. 映射为 PPTXElement 列表
            pptx_elements = []
            for element_data in elements_data:
                pptx_element = self._map_single_element(
                    element_data,
                    slide_width,
                    slide_height,
                    container_info
                )
                pptx_elements.append(pptx_element)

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
            await self.element_extractor.cleanup()

    def _map_single_element(
        self,
        element_data: dict,
        slide_width: float,
        slide_height: float,
        container_info: dict = None
    ) -> PPTXElement:
        """将单个元素数据映射为 PPTXElement"""
        # 计算坐标和尺寸（考虑容器缩放）
        if container_info:
            # 计算缩放比例
            container_width = container_info['width']
            container_height = container_info['height']
            scale_x = slide_width / container_width
            scale_y = slide_height / container_height

            # 使用相对坐标并按比例缩放
            x = element_data['x'] * scale_x
            y = element_data['y'] * scale_y
            width = element_data['width'] * scale_x
            height = element_data['height'] * scale_y
        else:
            # 没有容器信息，直接转换
            x = self.ppt_mapper.px_to_inches(element_data['x'])
            y = self.ppt_mapper.px_to_inches(element_data['y'])
            width = self.ppt_mapper.px_to_inches(element_data['width'])
            height = self.ppt_mapper.px_to_inches(element_data['height'])

        # 确定元素类型
        # 优先使用 _isBackground 标记
        if element_data.get('_isBackground'):
            element_type = 'container'
        else:
            # 检查是否有文本内容
            has_text = element_data.get('text', '').strip()

            if has_text:
                # 有文本内容，优先创建文本框
                # 如果背景色不是透明的，还需要创建背景容器
                bg_color = element_data['styles'].get('backgroundColor', '')
                is_transparent = (
                    bg_color == 'rgba(0, 0, 0, 0)' or
                    bg_color == 'transparent' or
                    not bg_color
                )

                if not is_transparent:
                    # 有文本且有背景 - 这里简化处理，只创建文本框
                    # TODO: 未来可以同时创建背景和文本
                    element_type = 'text'
                else:
                    element_type = 'text'
            else:
                # 没有文本内容，检查是否有背景色
                bg_color = element_data['styles'].get('backgroundColor', '')
                is_transparent = (
                    bg_color == 'rgba(0, 0, 0, 0)' or
                    bg_color == 'transparent' or
                    not bg_color
                )

                if not is_transparent:
                    element_type = 'container'
                else:
                    element_type = 'text'

        # 创建 PPTXElement
        pptx_element = PPTXElement(
            type=element_type,
            content=element_data['text'],
            style=None,
            children=[],
            classes=element_data.get('className', '').split() if isinstance(element_data.get('className'), str) else [],
            tag_name=element_data['tagName'],
            bounds=(x, y, width, height)
        )

        # 存储提取的信息
        pptx_element._extracted_position = (x, y, width, height)
        pptx_element._extracted_styles = element_data['styles']

        return pptx_element


async def convert_html_to_pptx_element_based(
    html_content: str,
    output_path: str,
    slide_width: float = 14,
    slide_height: float = 9,
    config: Optional[HybridConfig] = None
) -> Presentation:
    """便捷函数"""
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
    """便捷函数（文件版本）"""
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
