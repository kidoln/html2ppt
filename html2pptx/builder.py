"""
PPTX 构建器 - 将解析的元素构建为 PPTX 文件
支持所有样式：边框、背景、颜色、Grid 布局、Flex 布局、绝对定位
"""

import logging
from typing import List, Optional, Tuple
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
import re

from .core import (
    PPTXElement, LayoutType, ElementStyle, TextStyle, BoxStyle, Color,
    StyleMapper, LayoutAnalyzer
)
from .models.grid import GridLayout, GridType


logger = logging.getLogger(__name__)


class PPTXBuilder:
    """PPTX 构建器"""

    def __init__(self):
        self.presentation = None
        self.current_slide = None
        self.current_x = 0
        self.current_y = 0
        self.slide_width = Inches(10)
        self.slide_height = Inches(7.5)
        self.margin = Inches(0.5)

        # 默认样式
        self.default_font_size = Pt(11)
        self.default_font_name = "Microsoft YaHei"  # 使用微软雅黑支持中文
        self.default_color = RGBColor(15, 23, 42)

        # DPI 用于像素转换
        self.DPI = 96

    def build(self, elements: List[PPTXElement],
              slide_width: float = 10,
              slide_height: float = 7.5) -> Presentation:
        """构建 PPTX 演示文稿"""
        self.presentation = Presentation()
        self.slide_width = Inches(slide_width)
        self.slide_height = Inches(slide_height)

        self.presentation.slide_width = self.slide_width
        self.presentation.slide_height = self.slide_height

        # 创建第一张幻灯片
        self._create_new_slide()

        # 构建元素
        self._build_elements(elements, self.margin, self.margin)

        return self.presentation

    def build_with_extracted_info(
        self,
        elements: List[PPTXElement],
        slide_width: float = 10,
        slide_height: float = 7.5
    ) -> Presentation:
        """
        使用提取的元素信息构建 PPTX

        这个方法用于基于 Playwright 提取的元素信息构建 PPTX。
        元素包含 _extracted_position 和 _extracted_styles 属性。

        参数:
            elements: PPTX 元素列表（包含提取的信息）
            slide_width: 幻灯片宽度（英寸）
            slide_height: 幻灯片高度（英寸）

        返回:
            Presentation: python-pptx 演示文稿对象
        """
        self.presentation = Presentation()
        self.slide_width = Inches(slide_width)
        self.slide_height = Inches(slide_height)

        self.presentation.slide_width = self.slide_width
        self.presentation.slide_height = self.slide_height

        # 创建第一张幻灯片
        self._create_new_slide()

        # 使用提取的信息构建元素
        for element in elements:
            self._build_element_with_extracted_info(element)

        return self.presentation

    def _build_element_with_extracted_info(self, element: PPTXElement):
        """
        使用提取的信息构建单个元素

        参数:
            element: PPTX 元素（包含 _extracted_position 和 _extracted_styles）
        """
        # 检查是否有提取的信息
        if not hasattr(element, '_extracted_position') or not hasattr(element, '_extracted_styles'):
            logger.warning(f"元素 {element.tag_name} 没有提取的信息，跳过")
            return

        x, y, width, height = element._extracted_position
        styles = element._extracted_styles

        # 根据元素类型构建
        if element.type == 'text':
            self._build_extracted_text(element, x, y, width, height, styles)
        elif element.type == 'container':
            self._build_extracted_container(element, x, y, width, height, styles)

    def _build_extracted_text(
        self,
        element: PPTXElement,
        x: float,
        y: float,
        width: float,
        height: float,
        styles: dict
    ):
        """构建提取的文本元素"""
        from html2pptx.hybrid.ppt_mapper import PPTMapper

        # 创建文本框
        textbox = self.current_slide.shapes.add_textbox(
            Inches(x),
            Inches(y),
            Inches(width),
            Inches(height)
        )

        # 设置文本
        tf = textbox.text_frame
        tf.word_wrap = True

        p = tf.paragraphs[0]
        p.text = element.content or ""

        # 应用样式
        font = p.font

        # 字体名称
        font_family = styles.get('fontFamily', 'Microsoft YaHei')
        font.name = font_family

        # 字体大小
        font_size = PPTMapper.parse_font_size(styles.get('fontSize', '14px'))
        font.size = font_size

        # 颜色
        color = PPTMapper.parse_color(styles.get('color', '#000000'))
        font.color.rgb = color

        # 粗细
        font_weight = styles.get('fontWeight', 'normal')
        font.bold = font_weight in ['bold', '700', '800', '900']

        # 对齐
        text_align = styles.get('textAlign', 'left')
        if text_align == 'center':
            p.alignment = PP_ALIGN.CENTER
        elif text_align == 'right':
            p.alignment = PP_ALIGN.RIGHT
        else:
            p.alignment = PP_ALIGN.LEFT

        logger.debug(f"添加文本框: '{element.content[:30]}...' at ({x:.2f}, {y:.2f})")

    def _build_extracted_container(
        self,
        element: PPTXElement,
        x: float,
        y: float,
        width: float,
        height: float,
        styles: dict
    ):
        """构建提取的容器元素（矩形形状）"""
        from html2pptx.hybrid.ppt_mapper import PPTMapper

        # 检查是否有背景色
        bg_color = styles.get('backgroundColor', '')
        is_transparent = (
            bg_color == 'rgba(0, 0, 0, 0)' or
            bg_color == 'transparent' or
            not bg_color
        )

        # 如果有背景色，创建矩形形状
        if not is_transparent:
            shape = self.current_slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE,
                Inches(x),
                Inches(y),
                Inches(width),
                Inches(height)
            )

            # 设置填充
            fill = shape.fill
            color = PPTMapper.parse_color(bg_color)
            fill.solid()
            fill.fore_color.rgb = color

            # 设置边框（默认无边框）
            shape.line.fill.background()

            # 检查圆角
            border_radius = styles.get('borderRadius', '0px')
            radius = PPTMapper.parse_length(border_radius)
            # PPT 不直接支持圆角矩形，这里简化处理
            if radius > 0:
                logger.debug(f"元素有圆角 {radius}，但 PPT 不直接支持")

            logger.debug(f"添加容器: {element.tag_name} at ({x:.2f}, {y:.2f}) with bg {bg_color}")

        # 如果有文本子元素，递归构建
        for child in element.children:
            self._build_element_with_extracted_info(child)

    def _create_new_slide(self):
        """创建新幻灯片"""
        blank_layout = self.presentation.slide_layouts[6]
        self.current_slide = self.presentation.slides.add_slide(blank_layout)
        self.current_x = self.margin
        self.current_y = self.margin

    def _build_elements(self, elements: List[PPTXElement],
                       start_x: float, start_y: float):
        """构建元素列表"""
        x, y = start_x, start_y

        for element in elements:
            # 绝对定位元素单独处理
            if element.layout_type == LayoutType.ABSOLUTE:
                self._build_absolute_element(element)
                continue

            element_bounds = self._build_element(element, x, y)
            if element_bounds:
                _, _, _, height = element_bounds
                y += height + Inches(0.1)  # 元素间距

    def _build_element(self, element: PPTXElement,
                      x: float, y: float) -> Optional[Tuple[float, float, float, float]]:
        """构建单个元素"""
        # 优先检查 layout_type
        if element.layout_type == LayoutType.GRID:
            return self._build_grid_layout(element, x, y)
        elif element.layout_type == LayoutType.FLEX:
            return self._build_flex_layout(element, x, y)
        elif element.layout_type == LayoutType.ABSOLUTE:
            return self._build_absolute_element(element)

        # 然后根据 type 处理
        if element.type == 'text':
            return self._build_text_element(element, x, y)
        elif element.type == 'container':
            return self._build_container_element(element, x, y)
        elif element.type == 'table':
            return self._build_table_element(element, x, y)
        elif element.type == 'list':
            return self._build_list_element(element, x, y)
        elif element.type == 'image':
            return self._build_image_element(element, x, y)
        elif element.type == 'absolute':
            return self._build_absolute_element(element)
        else:
            return None

    def _build_text_element(self, element: PPTXElement,
                           x: float, y: float) -> Optional[Tuple[float, float, float, float]]:
        """构建文本元素"""
        style = element.style or ElementStyle()
        text_style = style.text or TextStyle()
        box_style = style.box or BoxStyle()

        # 获取文本样式
        font_size = self._get_font_size(text_style)
        font_name = text_style.font_family or self.default_font_name
        font_color = self._get_color(text_style.color) or self.default_color
        is_bold = text_style.is_bold()
        alignment = StyleMapper.map_alignment(text_style.text_align)

        # 估算文本框高度
        estimated_height = self._estimate_text_height(element.content, font_size)

        # 创建文本框
        textbox_width = self.slide_width - x - self.margin
        textbox = self.current_slide.shapes.add_textbox(
            x, y, textbox_width, estimated_height
        )

        # 设置文本框样式
        tf = textbox.text_frame
        tf.word_wrap = True

        p = tf.paragraphs[0]
        p.text = element.content or ""
        p.alignment = alignment

        # 设置字体样式
        font = p.font
        font.name = font_name
        font.size = font_size
        font.bold = is_bold
        font.color.rgb = font_color

        # 设置行间距
        if text_style.line_height:
            p.line_spacing = text_style.line_height

        # 设置 margin
        if box_style.padding:
            pt, pr, pb, pl = box_style.padding
            tf.margin_top = Inches(pt / 96 if pt else 0)
            tf.margin_bottom = Inches(pb / 96 if pb else 0)
            tf.margin_left = Inches(pl / 96 if pl else 0)
            tf.margin_right = Inches(pr / 96 if pr else 0)

        # 获取实际高度
        actual_height = textbox.height

        return (x, y, textbox_width, actual_height)

    def _build_container_element(self, element: PPTXElement,
                                x: float, y: float) -> Optional[Tuple[float, float, float, float]]:
        """构建容器元素"""
        if not element.children:
            return None

        style = element.style or ElementStyle()
        box_style = style.box or BoxStyle()

        # 计算宽度和内部位置
        width = self.slide_width - x - self.margin

        padding_x = 0
        padding_y = 0
        padding_bottom = 0
        if box_style.padding:
            pt, pr, pb, pl = box_style.padding
            padding_x = Inches(pl / 96) if pl else Inches(0)
            padding_y = Inches(pt / 96) if pt else Inches(0)
            padding_bottom = Inches(pb / 96) if pb else 0

        inner_x = x + padding_x
        inner_y = y + padding_y

        # 检查是否是 flex 布局（左右分布）
        is_flex = style.display == 'flex' or 'header' in element.classes

        if is_flex and len(element.children) >= 2:
            # Flex 布局：左右分布
            # 左边元素
            left_child = element.children[0]
            left_bounds = self._build_element(left_child, inner_x, inner_y)

            # 右边元素（放在右侧）
            right_child = element.children[1]
            # 估算右边元素的宽度
            right_width = Inches(3)  # 默认宽度
            right_x = x + width - right_width - padding_x
            right_bounds = self._build_element(right_child, right_x, inner_y)

            # 计算总高度
            left_height = left_bounds[3] if left_bounds else Inches(1)
            right_height = right_bounds[3] if right_bounds else Inches(1)
            total_height = max(left_height, right_height) + padding_bottom
        else:
            # 普通垂直布局
            self._build_elements(element.children, inner_x, inner_y)
            total_height = self._calculate_children_height(element.children, padding_y)

        # 绘制 border-bottom
        if box_style.border_bottom_width and box_style.border_bottom_color:
            border_width = Inches(box_style.border_bottom_width / 96) if box_style.border_bottom_width > 10 else Pt(box_style.border_bottom_width)
            border_y = y + total_height
            line = self.current_slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE, x, border_y, width, border_width
            )
            line.fill.solid()
            line.fill.fore_color.rgb = box_style.border_bottom_color.to_rgb_color()
            line.line.fill.background()
            total_height += border_width

        return (x, y, width, total_height)

    def _build_absolute_element(self, element: PPTXElement) -> Optional[Tuple[float, float, float, float]]:
        """构建绝对定位元素"""
        style = element.style or ElementStyle()

        # 获取位置信息（使用 transform: translate(-50%, -50%) 来居中）
        # 对于 center-badge，我们需要计算中心位置
        if 'center-badge' in element.classes:
            # 计算幻灯片中心
            center_x = self.slide_width / 2
            center_y = self.slide_height / 2

            # 获取样式
            box_style = style.box or BoxStyle()
            text_style = style.text or TextStyle()

            # 估算文本框大小
            font_size = self._get_font_size(text_style)
            text_width = self._estimate_text_width(element.content, font_size)
            text_height = self._estimate_text_height(element.content, font_size)

            # 计算位置（居中）
            left = center_x - text_width / 2
            top = center_y - text_height / 2

            # 创建带边框和背景的文本框
            textbox = self.current_slide.shapes.add_textbox(
                left, top, text_width, text_height
            )

            # 设置样式
            tf = textbox.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE

            p = tf.paragraphs[0]
            p.text = element.content or ""
            p.alignment = PP_ALIGN.CENTER

            font = p.font
            font.name = text_style.font_family or self.default_font_name
            font.size = font_size
            font.bold = text_style.is_bold() or True
            if text_style.color:
                font.color.rgb = text_style.color.to_rgb_color()

            # 设置边框和圆角（使用形状模拟）
            if box_style.background_color:
                textbox.fill.solid()
                textbox.fill.fore_color.rgb = box_style.background_color.to_rgb_color()

            if box_style.border_radius or box_style.border_left_color:
                # 创建一个带边框的形状 - 使用更大的圆角
                shape = self.current_slide.shapes.add_shape(
                    MSO_SHAPE.ROUNDED_RECTANGLE,
                    left - Inches(0.1),
                    top - Inches(0.05),
                    text_width + Inches(0.2),
                    text_height + Inches(0.1)
                )
                shape.fill.solid()
                shape.fill.fore_color.rgb = (box_style.background_color.to_rgb_color()
                                            if box_style.background_color
                                            else RGBColor(255, 255, 255))
                shape.line.color.rgb = (box_style.border_left_color.to_rgb_color()
                                       if box_style.border_left_color
                                       else RGBColor(37, 99, 235))
                shape.line.width = Pt(2)
                # 设置圆角：值越大越圆，0.25 约等于 50px 圆角（pill shape）
                if box_style.border_radius:
                    shape.adjustments[0] = 0.25  # 使用 0.25 产生更明显的圆角效果

                # 删除原来的文本框，使用形状的文本框
                sp = shape.text_frame
                sp.word_wrap = True
                sp.vertical_anchor = MSO_ANCHOR.MIDDLE
                p2 = sp.paragraphs[0]
                p2.text = element.content or ""
                p2.alignment = PP_ALIGN.CENTER
                font2 = p2.font
                font2.name = text_style.font_family or self.default_font_name
                font2.size = font_size
                font2.bold = True
                if text_style.color:
                    font2.color.rgb = text_style.color.to_rgb_color()

                textbox.element.getparent().remove(textbox.element)

        return None  # 绝对定位元素不影响布局流

    def _build_flex_layout(self, element: PPTXElement,
                          x: float, y: float) -> Optional[Tuple[float, float, float, float]]:
        """构建 Flex 布局"""
        # 简化实现：按 flex-direction 排列子元素
        style = element.style or ElementStyle()
        flex_direction = style.flex_direction or 'row'
        gap = style.gap or 0

        if flex_direction == 'row':
            # 水平排列
            current_x = x
            max_height = 0
            total_width = 0

            for child in element.children:
                bounds = self._build_element(child, current_x, y)
                if bounds:
                    _, _, width, height = bounds
                    current_x += width + Inches(gap / 96)
                    max_height = max(max_height, height)
                    total_width = current_x - x

            return (x, y, total_width, max_height)
        else:
            # 垂直排列（默认）
            return self._build_container_element(element, x, y)

    def _build_grid_layout(self, element: PPTXElement,
                          x: float, y: float) -> Optional[Tuple[float, float, float, float]]:
        """构建网格布局 - 使用 GridLayout 数据"""
        grid = element.grid_data
        if not grid:
            return None

        # 根据 Grid 类型选择不同的构建方式
        if grid.grid_type == GridType.RD_GRID:
            return self._build_rd_grid(grid, x, y)
        elif grid.grid_type == GridType.MATRIX_GRID:
            return self._build_matrix_grid(grid, x, y)
        elif grid.grid_type == GridType.ROADMAP_GRID:
            return self._build_roadmap_grid(grid, x, y)
        elif grid.grid_type == GridType.TEAMS_GRID:
            return self._build_teams_grid(grid, x, y)
        elif grid.grid_type == GridType.MECHANISMS_GRID:
            return self._build_mechanisms_grid(grid, x, y)
        else:
            return self._build_generic_grid(grid, x, y)

    def _build_rd_grid(self, grid: GridLayout, x: float, y: float) -> Tuple[float, float, float, float]:
        """构建 rd-grid 类型（研发计划表格）"""
        # 计算尺寸
        grid_gap = Inches(grid.gap / 96)
        margin_x = Inches(0.5)

        slide_width = self.slide_width - margin_x * 2

        # Grid 列宽: 第一列 120px，其他列平分剩余空间
        first_col_width = Inches(120 / 96)
        remaining_width = slide_width - first_col_width - grid_gap * (grid.columns - 1)
        other_col_width = remaining_width / (grid.columns - 1) if grid.columns > 1 else remaining_width

        # 计算单元格高度
        available_height = self.slide_height - Inches(1) - y
        cell_height = (available_height - grid_gap * (grid.rows - 1)) / grid.rows
        cell_height = min(cell_height, Inches(2))

        # 获取颜色
        colors = self._get_grid_colors(grid.css_variables)

        # 按行构建
        current_y = y
        for row in range(grid.rows):
            row_cells = [c for c in grid.cells if c.row == row]
            for cell in row_cells:
                # 计算左侧位置
                if cell.col == 0:
                    cell_width = first_col_width
                    left = x
                else:
                    cell_width = other_col_width
                    left = x + first_col_width + (cell.col - 1) * (other_col_width + grid_gap)

                self._build_rd_cell(cell, left, current_y, cell_width, cell_height, colors)
            current_y += cell_height + grid_gap

        total_height = cell_height * grid.rows + grid_gap * (grid.rows - 1)
        return (x, y, slide_width, total_height)

    def _build_rd_cell(self, cell, left: float, top: float, width: float,
                       height: float, colors: dict):
        """构建 rd-grid 单元格"""
        # 确定背景色
        if cell.cell_type == 'header':
            bg_color = colors['header_bg']
        elif cell.cell_type == 'label':
            # 根据类名确定颜色
            if 'label-mme' in str(cell.element.get('class', [])):
                bg_color = colors['label_mme']
            elif 'label-dbrain' in str(cell.element.get('class', [])):
                bg_color = colors['label_dbrain']
            elif 'label-goal' in str(cell.element.get('class', [])):
                bg_color = colors['label_goal']
            else:
                bg_color = RGBColor(255, 255, 255)
        elif cell.cell_type == 'highlight':
            bg_color = colors['cell_highlight']
        else:
            bg_color = RGBColor(255, 255, 255)

        # 创建单元格形状
        rect = self.current_slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, left, top, width, height
        )
        rect.fill.solid()
        rect.fill.fore_color.rgb = bg_color
        rect.line.color.rgb = colors['border_color']
        rect.line.width = Pt(1)

        tf = rect.text_frame
        tf.margin_left = Inches(0.1)
        tf.margin_right = Inches(0.1)
        tf.margin_top = Inches(0.1)
        tf.margin_bottom = Inches(0.1)
        tf.word_wrap = True

        if cell.cell_type == 'header':
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = tf.paragraphs[0]
            p.text = cell.content
            p.alignment = PP_ALIGN.CENTER
            font = p.font
            font.name = 'PingFang SC'
            font.size = Pt(17.6)
            font.bold = True
            font.color.rgb = colors['header_text']
        elif cell.cell_type == 'label':
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = tf.paragraphs[0]
            p.text = cell.content
            p.alignment = PP_ALIGN.CENTER
            font = p.font
            font.name = 'PingFang SC'
            font.size = Pt(16)
            font.bold = True
            font.color.rgb = RGBColor(255, 255, 255)
        elif cell.cell_type == 'highlight':
            # goal-cell 多行内容
            tf.vertical_anchor = MSO_ANCHOR.TOP
            lines = cell.content.replace('\n ', '\n').split('\n')
            for line_idx, line in enumerate(lines):
                if line_idx > 0:
                    p = tf.add_paragraph()
                else:
                    p = tf.paragraphs[0]
                line = line.replace('**', '').strip()
                p.text = line
                p.alignment = PP_ALIGN.LEFT
                p.space_before = Pt(0)
                p.space_after = Pt(2)
                p.font.name = 'PingFang SC'
                p.font.size = Pt(14)
                p.font.color.rgb = colors['f_title_color']
        else:
            # rd-cell 内容
            self._build_cell_content(rect, cell, colors)

    def _build_cell_content(self, rect, cell, colors: dict):
        """构建单元格内容（feature-item + version-tag）"""
        tf = rect.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.15)
        tf.margin_right = Inches(0.15)
        tf.margin_top = Inches(0.15)
        tf.margin_bottom = Inches(0.15)
        tf.vertical_anchor = MSO_ANCHOR.TOP

        # 添加版本标签
        if cell.version_tag:
            p = tf.paragraphs[0]
            self._add_version_tag_to_paragraph(p, cell.version_tag, colors)

        # 添加功能项
        for idx, item in enumerate(cell.items):
            if cell.version_tag and idx == 0:
                p = tf.paragraphs[0]
            else:
                p = tf.add_paragraph() if tf.paragraphs[0].text else tf.paragraphs[0]

            # 标题
            p.text = f"• {item.title}"
            p.level = 0
            p.alignment = PP_ALIGN.LEFT
            p.space_before = Pt(6)
            p.space_after = Pt(0)
            font = p.font
            font.name = 'PingFang SC'
            font.size = Pt(14.4)
            font.bold = True
            font.color.rgb = colors['f_title_color']

            # 描述
            if item.description:
                p2 = tf.add_paragraph()
                p2.text = item.description
                p2.level = 1
                p2.alignment = PP_ALIGN.LEFT
                p2.space_before = Pt(0)
                p2.space_after = Pt(4)
                font2 = p2.font
                font2.name = 'PingFang SC'
                font2.size = Pt(13.6)
                font2.color.rgb = colors['f_desc_color']

    def _add_version_tag_to_paragraph(self, p, tag, colors: dict):
        """在段落中添加版本标签样式"""
        tag_colors = {
            'alpha': (RGBColor(254, 249, 195), RGBColor(133, 77, 14)),
            'beta': (RGBColor(219, 234, 254), RGBColor(30, 64, 175)),
            'release': (RGBColor(220, 252, 231), RGBColor(22, 101, 52)),
        }

        bg_color, text_color = tag_colors.get(tag.tag_type, tag_colors['release'])

        p.text = tag.text
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(4)
        font = p.font
        font.name = 'PingFang SC'
        font.size = Pt(11)
        font.bold = True
        font.color.rgb = text_color

    def _build_matrix_grid(self, grid: GridLayout, x: float, y: float) -> Tuple[float, float, float, float]:
        """构建 matrix-grid 类型（矩阵卡片布局）"""
        gap = Inches(grid.gap / 96)
        margin_x = Inches(0.5)

        slide_width = self.slide_width - margin_x * 2
        cell_width = (slide_width - gap * (grid.columns - 1)) / grid.columns
        cell_height = Inches(3)

        colors = self._get_grid_colors(grid.css_variables)

        for cell in grid.cells:
            left = x + cell.col * (cell_width + gap)
            top = y + cell.row * (cell_height + gap)

            self._build_matrix_card(cell, left, top, cell_width, cell_height, colors)

        total_width = slide_width
        total_height = cell_height * grid.rows + gap * (grid.rows - 1)
        return (x, y, total_width, total_height)

    def _build_matrix_card(self, cell, left: float, top: float,
                           width: float, height: float, colors: dict):
        """构建矩阵卡片"""
        # 确定卡片颜色（根据行索引）
        card_colors = [
            colors['accent_blue'],   # 产品
            colors['accent_green'],  # 商业
            colors['accent_purple'], # 资产
            colors['accent_orange'], # 团队
        ]
        border_color = card_colors[cell.row % len(card_colors)] if cell.row < len(card_colors) else colors['accent_blue']

        # 创建卡片背景
        rect = self.current_slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height
        )
        rect.fill.solid()
        rect.fill.fore_color.rgb = colors['card_bg']
        rect.line.color.rgb = border_color
        rect.line.width = Pt(5)
        rect.adjustments[0] = 0.3

        # 添加内容
        tf = rect.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.24)
        tf.margin_right = Inches(0.24)
        tf.margin_top = Inches(0.24)
        tf.margin_bottom = Inches(0.24)
        tf.vertical_anchor = MSO_ANCHOR.TOP

        # 卡片标题
        if cell.content:
            p = tf.paragraphs[0]
            p.text = cell.content
            p.alignment = PP_ALIGN.LEFT
            p.space_after = Pt(10)
            font = p.font
            font.name = 'PingFang SC'
            font.size = Pt(20)
            font.bold = True
            font.color.rgb = colors['text_primary']

        # 列表项
        for item in cell.items:
            p = tf.add_paragraph()
            p.text = f"• {item.title}"
            p.level = 0
            p.alignment = PP_ALIGN.LEFT
            p.space_before = Pt(6)
            p.space_after = Pt(0)
            font = p.font
            font.name = 'PingFang SC'
            font.size = Pt(14.4)
            font.bold = True
            font.color.rgb = colors['text_primary']

            if item.description:
                p2 = tf.add_paragraph()
                p2.text = item.description
                p2.level = 1
                p2.alignment = PP_ALIGN.LEFT
                p2.space_before = Pt(0)
                p2.space_after = Pt(4)
                font2 = p2.font
                font2.name = 'PingFang SC'
                font2.size = Pt(13.6)
                font2.color.rgb = colors['text_secondary']

    def _build_roadmap_grid(self, grid: GridLayout, x: float, y: float) -> Tuple[float, float, float, float]:
        """构建 roadmap-grid 类型（时间轴布局）"""
        gap = Inches(grid.gap / 96)
        margin_x = Inches(0.5)

        slide_width = self.slide_width - margin_x * 2

        # 第一列是轨道标签（140px），其他列平分
        first_col_width = Inches(140 / 96)
        remaining_width = slide_width - first_col_width - gap * (grid.columns - 1)
        other_col_width = remaining_width / (grid.columns - 1)

        cell_height = Inches(2.5)

        for cell in grid.cells:
            if cell.col == 0:
                cell_width = first_col_width
                left = x
            else:
                cell_width = other_col_width
                left = x + first_col_width + (cell.col - 1) * (other_col_width + gap)

            top = y + cell.row * (cell_height + gap)
            self._build_roadmap_cell(cell, left, top, cell_width, cell_height)

        total_height = cell_height * grid.rows + gap * (grid.rows - 1)
        return (x, y, slide_width, total_height)

    def _build_roadmap_cell(self, cell, left: float, top: float,
                            width: float, height: float):
        """构建时间轴单元格"""
        # 解析颜色
        bg_color = RGBColor(255, 255, 255)
        border_left_color = None
        border_left_width = 0

        if cell.background_color:
            bg_color = self._parse_color(cell.background_color)
        if cell.border_left_color:
            border_left_color = self._parse_color(cell.border_left_color)
        if cell.border_left_width:
            border_left_width = cell.border_left_width

        # 创建形状
        rect = self.current_slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height
        )
        rect.fill.solid()
        rect.fill.fore_color.rgb = bg_color
        rect.line.color.rgb = RGBColor(226, 232, 240)
        rect.line.width = Pt(1)
        rect.adjustments[0] = 0.3

        # 添加左边框
        if border_left_color and border_left_width > 0:
            # 使用形状属性设置边框
            # pptx 不支持单边边框，所以这里用线条模拟
            pass

        # 添加内容
        tf = rect.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.15)
        tf.margin_right = Inches(0.15)
        tf.margin_top = Inches(0.15)
        tf.margin_bottom = Inches(0.15)
        tf.vertical_anchor = MSO_ANCHOR.TOP

        if cell.content:
            p = tf.paragraphs[0]
            p.text = cell.content
            p.alignment = PP_ALIGN.CENTER
            p.space_after = Pt(8)
            font = p.font
            font.name = 'PingFang SC'
            font.size = Pt(16)
            font.bold = True
            if cell.text_color:
                font.color.rgb = self._parse_color(cell.text_color)

        # 添加列表项
        for item in cell.items:
            p = tf.add_paragraph()
            p.text = item.title
            p.level = 0
            p.alignment = PP_ALIGN.LEFT
            p.space_before = Pt(4)
            p.space_after = Pt(2)
            font = p.font
            font.name = 'PingFang SC'
            font.size = Pt(13)
            font.color.rgb = RGBColor(51, 65, 85)

    def _build_teams_grid(self, grid: GridLayout, x: float, y: float) -> Tuple[float, float, float, float]:
        """构建 teams-grid 类型（团队布局）"""
        return self._build_generic_grid(grid, x, y)

    def _build_mechanisms_grid(self, grid: GridLayout, x: float, y: float) -> Tuple[float, float, float, float]:
        """构建 mechanisms-grid 类型（机制网格）"""
        return self._build_generic_grid(grid, x, y)

    def _build_generic_grid(self, grid: GridLayout, x: float, y: float) -> Tuple[float, float, float, float]:
        """构建通用网格"""
        gap = Inches(grid.gap / 96)
        margin_x = Inches(0.5)

        slide_width = self.slide_width - margin_x * 2
        cell_width = (slide_width - gap * (grid.columns - 1)) / grid.columns
        cell_height = Inches(2)

        for cell in grid.cells:
            left = x + cell.col * (cell_width + gap)
            top = y + cell.row * (cell_height + gap)

            # 创建简单单元格
            rect = self.current_slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE, left, top, cell_width, cell_height
            )
            rect.fill.solid()
            rect.fill.fore_color.rgb = RGBColor(255, 255, 255)
            rect.line.color.rgb = RGBColor(203, 213, 225)
            rect.line.width = Pt(1)
            rect.adjustments[0] = 0.3

            tf = rect.text_frame
            tf.word_wrap = True
            tf.margin_left = Inches(0.1)
            tf.margin_right = Inches(0.1)
            tf.margin_top = Inches(0.1)
            tf.margin_bottom = Inches(0.1)
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE

            p = tf.paragraphs[0]
            p.text = cell.content
            p.alignment = PP_ALIGN.CENTER
            font = p.font
            font.name = 'PingFang SC'
            font.size = Pt(14)
            font.color.rgb = RGBColor(51, 65, 85)

            if cell.items:
                for item in cell.items:
                    if item.description:
                        p2 = tf.add_paragraph()
                        p2.text = item.description
                        p2.alignment = PP_ALIGN.CENTER
                        p2.font.size = Pt(11)
                        p2.font.color.rgb = RGBColor(100, 116, 139)

        total_height = cell_height * grid.rows + gap * (grid.rows - 1)
        return (x, y, slide_width, total_height)

    def _build_table_element(self, element: PPTXElement,
                            x: float, y: float) -> Optional[Tuple[float, float, float, float]]:
        """构建表格元素"""
        return self._build_grid_layout(element, x, y)

    def _build_list_element(self, element: PPTXElement,
                           x: float, y: float) -> Optional[Tuple[float, float, float, float]]:
        """构建列表元素"""
        style = element.style or ElementStyle()
        text_style = style.text or TextStyle()

        # 获取样式
        font_size = self._get_font_size(text_style)
        font_color = self._get_color(text_style.color) or self.default_color
        font_name = text_style.font_family or self.default_font_name

        # 计算列表项
        item_height = Inches(0.3)
        total_height = item_height * len(element.children)

        # 创建文本框
        width = self.slide_width - x - self.margin
        textbox = self.current_slide.shapes.add_textbox(
            x, y, width, total_height
        )

        tf = textbox.text_frame
        tf.word_wrap = True

        # 添加列表项
        for i, child in enumerate(element.children):
            if child.type == 'text':
                p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                p.text = f"• {child.content}"
                p.level = 0
                p.font.name = font_name
                p.font.size = font_size
                p.font.color.rgb = font_color

        return (x, y, width, total_height)

    def _build_image_element(self, element: PPTXElement,
                            x: float, y: float) -> Optional[Tuple[float, float, float, float]]:
        """
        构建图片元素

        支持两种图片来源：
        1. 外部图片URL或路径
        2. Playwright渲染的临时图片
        """
        import os

        image_path = element.content
        if not image_path:
            return None

        # 检查图片文件是否存在
        if not os.path.exists(image_path):
            logger.warning(f"图片文件不存在: {image_path}")
            return None

        try:
            # 获取图片尺寸
            from PIL import Image
            with Image.open(image_path) as img:
                width_px, height_px = img.size

            # 转换为英寸（使用 Playwright 的 DPI：device_scale_factor * 96 = 192）
            playwright_dpi = 192
            width_in = width_px / playwright_dpi
            height_in = height_px / playwright_dpi

            # 如果元素有bounds，使用bounds中的尺寸（已经是英寸）
            if element.bounds:
                _, _, bounds_width, bounds_height = element.bounds
                width_in = bounds_width
                height_in = bounds_height

            # 计算缩放比例以适配幻灯片
            slide_width_in = self.slide_width.inches
            slide_height_in = self.slide_height.inches

            # 留出一些边距
            margin = 0.5  # 0.5 英寸边距
            max_width = slide_width_in - 2 * margin
            max_height = slide_height_in - 2 * margin

            # 计算缩放比例
            scale_width = max_width / width_in if width_in > max_width else 1.0
            scale_height = max_height / height_in if height_in > max_height else 1.0
            scale = min(scale_width, scale_height)

            # 应用缩放
            final_width = width_in * scale
            final_height = height_in * scale

            # 计算居中位置
            final_x = (slide_width_in - final_width) / 2
            final_y = (slide_height_in - final_height) / 2

            # 添加到幻灯片
            picture = self.current_slide.shapes.add_picture(
                image_path,
                Inches(final_x),
                Inches(final_y),
                Inches(final_width),
                Inches(final_height)
            )

            # 尝试删除临时文件（如果是渲染的图片）
            self._try_cleanup_temp_file(image_path)

            return (Inches(final_x), Inches(final_y), Inches(final_width), Inches(final_height))

        except Exception as e:
            logger.warning(f"添加图片失败: {e}")
            return None

    def _try_cleanup_temp_file(self, file_path: str):
        """尝试清理临时文件"""
        import os
        temp_markers = ['html2ppt_render_', 'tmp']

        try:
            # 检查是否是临时文件
            if any(marker in file_path for marker in temp_markers):
                if os.path.exists(file_path):
                    os.unlink(file_path)
                    logger.debug(f"已清理临时文件: {file_path}")
        except Exception as e:
            logger.debug(f"清理临时文件失败: {e}")

    def _get_grid_colors(self, css_variables: dict) -> dict:
        """从 CSS 变量中获取网格颜色"""
        def resolve_color(var_name_or_value):
            """解析颜色，可能是变量名或直接的颜色值"""
            var_name_or_value = var_name_or_value.strip().lower()
            if var_name_or_value.startswith('var('):
                var_name = var_name_or_value[4:-1].strip()
                if var_name in css_variables:
                    return self._parse_color_value(css_variables[var_name])
            return self._parse_color_value(var_name_or_value)

        return {
            'white': RGBColor(255, 255, 255),
            'header_bg': resolve_color(css_variables.get('--header-bg', '#eff6ff')),
            'header_text': RGBColor(30, 58, 138),
            'border_color': RGBColor(226, 232, 240),
            'cell_highlight': resolve_color(css_variables.get('--row-bg-even', '#f8fafc')),
            'f_title_color': RGBColor(51, 65, 85),
            'f_desc_color': RGBColor(100, 116, 139),
            'label_mme': resolve_color(css_variables.get('--accent-mme', '#2563eb')),
            'label_dbrain': resolve_color(css_variables.get('--accent-dbrain', '#0ea5e9')),
            'label_goal': RGBColor(71, 85, 105),
            'card_bg': RGBColor(248, 250, 252),
            'text_primary': RGBColor(15, 23, 42),
            'text_secondary': RGBColor(100, 116, 139),
            'accent_blue': RGBColor(37, 99, 235),
            'accent_green': RGBColor(5, 150, 105),
            'accent_purple': RGBColor(147, 51, 234),
            'accent_orange': RGBColor(234, 88, 12),
        }

    def _parse_color_value(self, color_str: str) -> RGBColor:
        """解析颜色值字符串为 RGBColor"""
        color_str = color_str.strip().lower()
        if color_str.startswith('#'):
            return Color.from_hex(color_str).to_rgb_color()
        elif color_str.startswith('rgb'):
            return Color.from_rgb(color_str).to_rgb_color()
        return RGBColor(0, 0, 0)

    def _parse_color(self, color_str: str) -> RGBColor:
        """解析颜色字符串（保持向后兼容）"""
        return self._parse_color_value(color_str)

    def _get_font_size(self, text_style: TextStyle) -> Pt:
        """获取字体大小"""
        if text_style.font_size and text_style.font_size > 0:
            size_pt = text_style.font_size
            if size_pt > 20:
                size_pt = size_pt * StyleMapper.PIXELS_TO_POINTS
            size_pt = max(1, min(size_pt, 4000))
            return Pt(size_pt)
        return self.default_font_size

    def _get_color(self, color: Optional[Color]) -> Optional[RGBColor]:
        """获取颜色"""
        if color:
            return color.to_rgb_color()
        return None

    def _estimate_text_height(self, text: str, font_size: Pt) -> Inches:
        """估算文本高度"""
        avg_char_width = font_size.pt * 0.6
        available_width_pt = self.slide_width.pt - self.margin.pt * 2
        chars_per_line = int(available_width_pt / avg_char_width) if avg_char_width > 0 else 50

        if chars_per_line > 0:
            lines = (len(text) + chars_per_line - 1) // chars_per_line
        else:
            lines = 1

        line_height = font_size.pt * 1.5
        total_height_pt = lines * line_height

        total_height_inches = total_height_pt / 72

        return Inches(max(total_height_inches, 0.2))

    def _estimate_text_width(self, text: str, font_size: Pt) -> Inches:
        """估算文本宽度"""
        avg_char_width = font_size.pt * 0.6
        width_pt = len(text) * avg_char_width
        return Inches(width_pt / 72)

    def _calculate_children_height(self, children: List[PPTXElement],
                                   padding_top: float = 0) -> float:
        """计算子元素总高度"""
        total = padding_top
        for child in children:
            total += Inches(0.3)
        return total
