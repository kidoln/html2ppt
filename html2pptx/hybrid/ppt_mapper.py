"""
PPT 映射器 - 将提取的元素信息映射到 PPT

将 Playwright 提取的元素信息（位置、尺寸、样式、文本）
映射到 python-pptx 的形状和文本框。
"""

import logging
from typing import List
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor

from .element_extractor import ElementInfo
from ..core import PPTXElement

logger = logging.getLogger(__name__)


class PPTMapper:
    """
    将提取的 HTML 元素信息映射到 PPT 元素

    映射规则：
    - 有背景色的元素 → 矩形形状
    - 有文本的元素 → 文本框
    - 保留位置和尺寸
    - 映射样式（颜色、字体、边框等）
    """

    def __init__(self, dpi: float = 96.0):
        """
        初始化映射器

        参数:
            dpi: DPI，用于将像素转换为英寸（Playwright 使用 96 DPI * device_scale_factor）
        """
        self.dpi = dpi

    def px_to_inches(self, px: float) -> float:
        """将像素转换为英寸"""
        return px / self.dpi

    def map_element(self, element_info: ElementInfo, slide_width: float, slide_height: float) -> PPTXElement:
        """
        将元素信息映射为 PPTX 元素

        参数:
            element_info: 提取的元素信息
            slide_width: 幻灯片宽度（英寸）
            slide_height: 幻灯片高度（英寸）

        返回:
            PPTXElement: 映射后的 PPTX 元素
        """
        # 转换位置和尺寸为英寸
        x = self.px_to_inches(element_info.x)
        y = self.px_to_inches(element_info.y)
        width = self.px_to_inches(element_info.width)
        height = self.px_to_inches(element_info.height)

        # 确定元素类型
        element_type = self._determine_element_type(element_info)

        # 创建 PPTXElement
        pptx_element = PPTXElement(
            type=element_type,
            content=element_info.text,
            style=None,  # 样式将由 _apply_styles 处理
            children=[],
            classes=[],
            tag_name=element_info.tag_name,
            bounds=(x, y, width, height)
        )

        # 存储原始样式信息，供构建器使用
        pptx_element._extracted_styles = element_info.styles
        pptx_element._extracted_position = (x, y, width, height)

        return pptx_element

    def _determine_element_type(self, element_info: ElementInfo) -> str:
        """
        确定元素类型

        规则：
        - 有文本内容 → 'text'
        - 有背景色且不是透明 → 'container'
        - 否则 → 'container'
        """
        # 检查是否有背景色
        bg_color = element_info.styles.get('backgroundColor', '')

        # 检查是否是透明背景
        is_transparent = (
            bg_color == 'rgba(0, 0, 0, 0)' or
            bg_color == 'transparent' or
            not bg_color
        )

        if element_info.text and not element_info.children:
            # 叶子节点且有文本
            return 'text'
        elif not is_transparent:
            # 有背景色
            return 'container'
        else:
            # 默认为容器
            return 'container'

    def map_tree(self, root_element: ElementInfo, slide_width: float, slide_height: float) -> List[PPTXElement]:
        """
        将元素树映射为 PPTX 元素列表

        参数:
            root_element: 根元素信息
            slide_width: 幻灯片宽度（英寸）
            slide_height: 幻灯片高度（英寸）

        返回:
            List[PPTXElement]: 映射后的 PPTX 元素列表
        """
        result = []

        # 递归映射所有元素
        def map_recursive(element_info: ElementInfo):
            # 映射当前元素
            pptx_element = self.map_element(element_info, slide_width, slide_height)

            # 递归映射子元素
            for child_info in element_info.children:
                child_pptx = map_recursive(child_info)
                pptx_element.children.append(child_pptx)

            result.append(pptx_element)
            return pptx_element

        map_recursive(root_element)

        return result

    @staticmethod
    def parse_color(color_str: str) -> RGBColor:
        """
        解析颜色字符串为 RGBColor

        支持格式：
        - rgb(r, g, b)
        - rgba(r, g, b, a)
        - #hex
        """
        color_str = color_str.strip().lower()

        if color_str.startswith('rgb'):
            # rgb(r, g, b) 或 rgba(r, g, b, a)
            import re
            match = re.match(r'rgba?\((\d+),\s*(\d+),\s*(\d+)', color_str)
            if match:
                r, g, b = int(match.group(1)), int(match.group(2)), int(match.group(3))
                return RGBColor(r, g, b)
        elif color_str.startswith('#'):
            # #hex 或 #hexhex
            hex_str = color_str[1:]
            if len(hex_str) == 3:
                # #RGB → #RRGGBB
                hex_str = ''.join([c*2 for c in hex_str])
            if len(hex_str) == 6:
                r = int(hex_str[0:2], 16)
                g = int(hex_str[2:4], 16)
                b = int(hex_str[4:6], 16)
                return RGBColor(r, g, b)

        # 默认返回黑色
        return RGBColor(0, 0, 0)

    @staticmethod
    def parse_font_size(size_str: str) -> Pt:
        """解析字体大小字符串为 Pt"""
        size_str = size_str.strip()

        if size_str.endswith('px'):
            px = float(size_str[:-2])
            # 转换 px 到 pt (1pt = 4/3 px)
            return Pt(px * 3 / 4)
        elif size_str.endswith('pt'):
            return Pt(float(size_str[:-2]))

        # 默认 11pt
        return Pt(11)

    @staticmethod
    def parse_length(length_str: str) -> float:
        """解析长度字符串（返回英寸）"""
        length_str = length_str.strip()

        if length_str.endswith('px'):
            px = float(length_str[:-2])
            return px / 96  # 假设 96 DPI
        elif length_str.endswith('pt'):
            pt = float(length_str[:-2])
            return pt / 72  # 72 pt = 1 inch
        elif length_str.endswith('%'):
            # 百分比，这里简化处理，返回 0
            # 在实际使用中，需要相对于父元素计算
            return 0.0

        try:
            return float(length_str)
        except ValueError:
            return 0.0
