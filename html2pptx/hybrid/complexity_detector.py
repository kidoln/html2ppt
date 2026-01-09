"""
复杂度检测器 - Complexity Detector

检测HTML元素的渲染复杂度，决定使用DOM解析还是Playwright渲染。
"""

import re
from bs4 import Tag
from typing import Optional, Tuple, Dict

from html2pptx.core import CSSParser, ElementStyle
from html2pptx.models.hybrid import RenderStrategy
from .config import DetectorConfig


class ComplexityDetector:
    """检测HTML元素的渲染复杂度"""

    def __init__(
        self,
        css_parser: Optional[CSSParser] = None,
        config: Optional[DetectorConfig] = None
    ):
        """
        初始化复杂度检测器

        参数:
            css_parser: CSS解析器，用于提取元素样式
            config: 检测器配置
        """
        self.css_parser = css_parser
        self.config = config or DetectorConfig()
        self._cache: Dict[str, RenderStrategy] = {}

    def detect(
        self,
        element: Tag,
        parent_style: Optional[ElementStyle] = None
    ) -> RenderStrategy:
        """
        检测元素应该使用的渲染策略

        参数:
            element: BeautifulSoup Tag对象
            parent_style: 父元素样式（用于继承）

        返回:
            RenderStrategy.SIMPLE 或 RenderStrategy.COMPLEX
        """
        # 1. 检查强制标记
        if self._has_force_render_attr(element):
            return RenderStrategy.COMPLEX

        # 2. 检查黑名单class/id
        if self._is_blacklisted(element):
            return RenderStrategy.COMPLEX

        # 3. 检查缓存
        cache_key = self._generate_cache_key(element)
        if self.config.enable_css_cache and cache_key in self._cache:
            return self._cache[cache_key]

        # 4. 计算复杂度分数
        score = self._calculate_complexity_score(element)

        # 5. 根据阈值判断
        result = RenderStrategy.COMPLEX if score >= self.config.complexity_threshold else RenderStrategy.SIMPLE

        # 6. 缓存结果
        if self.config.enable_css_cache:
            self._cache[cache_key] = result

        return result

    def _calculate_complexity_score(self, element: Tag) -> float:
        """
        计算复杂度分数（0-100）

        分数组成：
        - CSS属性复杂度 (40%)
        - 布局复杂度 (30%)
        - 视觉效果复杂度 (20%)
        - 内容复杂度 (10%)
        """
        score = 0.0

        # CSS属性复杂度 (权重: 40%)
        css_score = self._check_css_complexity(element)
        score += css_score * 0.4

        # 布局复杂度 (权重: 30%)
        layout_score = self._check_layout_complexity(element)
        score += layout_score * 0.3

        # 视觉效果复杂度 (权重: 20%)
        visual_score = self._check_visual_complexity(element)
        score += visual_score * 0.2

        # 内容复杂度 (权重: 10%)
        content_score = self._check_content_complexity(element)
        score += content_score * 0.1

        return min(score, 100.0)

    def _check_css_complexity(self, element: Tag) -> float:
        """检查CSS属性复杂度"""
        score = 0.0

        # 获取样式（合并内联样式和CSS规则）
        styles = {}

        # 1. 首先提取内联样式
        style_str = element.get('style', '')
        for part in style_str.split(';'):
            if ':' in part:
                key, value = part.split(':', 1)
                styles[key.strip()] = value.strip()

        # 2. 如果有CSS parser，获取CSS规则（内联样式优先级更高）
        if self.css_parser:
            css_styles = self.css_parser.get_styles_for_element(element)
            # 合并样式，内联样式已在上一步处理，这里只需要添加CSS规则中没有的
            for key, value in css_styles.items():
                if key not in styles:  # 内联样式优先
                    styles[key] = value

        # 检查复杂的position/transform
        position = styles.get('position', '')
        if position in ['absolute', 'fixed']:
            score += 15

        transform = styles.get('transform', '')
        if transform and transform != 'none':
            score += 20

        if 'z-index' in styles:
            score += 10

        # 检查复杂的背景
        if 'background-image' in styles:
            score += 25

        background = styles.get('background', '')
        if 'gradient' in background.lower():
            score += 20

        if 'radial-gradient' in background.lower():
            score += 25

        # 检查复杂的边框
        border_radius = styles.get('border-radius', '')
        if border_radius:
            radius = self._parse_length(border_radius)
            if radius > 10:  # 大圆角
                score += 15

        if 'box-shadow' in styles:
            score += 15

        # 检查动画/过渡（直接标记为高复杂度）
        if 'animation' in styles or 'transition' in styles:
            score += 30

        return score

    def _check_layout_complexity(self, element: Tag) -> float:
        """检查布局复杂度"""
        score = 0.0

        # 获取样式
        if self.css_parser:
            styles = self.css_parser.get_styles_for_element(element)
        else:
            style_str = element.get('style', '')
            styles = {}
            for part in style_str.split(';'):
                if ':' in part:
                    key, value = part.split(':', 1)
                    styles[key.strip()] = value.strip()

        # 检查复杂的flex布局
        if styles.get('display') == 'flex':
            flex_direction = styles.get('flex-direction', 'row')
            if flex_direction not in ['row', 'column']:
                score += 20

            if styles.get('flex-wrap') == 'wrap':
                score += 15

            align_items = styles.get('align-items', '')
            if align_items in ['baseline', 'stretch']:
                score += 10

        # 检查grid布局（使用DOM解析而不是Playwright）
        if styles.get('display') == 'grid':
            score += 5  # Grid 布局有专门的解析器，不需要 Playwright

        # 检查浮动布局
        if styles.get('float', 'none') != 'none':
            score += 20

        return score

    def _check_visual_complexity(self, element: Tag) -> float:
        """检查视觉效果复杂度"""
        score = 0.0

        # 获取样式
        if self.css_parser:
            styles = self.css_parser.get_styles_for_element(element)
        else:
            style_str = element.get('style', '')
            styles = {}
            for part in style_str.split(';'):
                if ':' in part:
                    key, value = part.split(':', 1)
                    styles[key.strip()] = value.strip()

        # 检查装饰性元素（通过class）
        classes = element.get('class', [])
        if any(c in ['deco', 'decoration', 'ornament', 'bg-deco', 'visual']
               for c in classes):
            score += 30

        # 检查复杂的透明度
        if 'opacity' in styles:
            try:
                opacity = float(styles['opacity'])
                if opacity < 0.5 or opacity > 0.95:
                    score += 10
            except ValueError:
                pass

        # 检查混合模式
        if 'mix-blend-mode' in styles:
            score += 25

        # 检查伪元素（通过class名称模式）
        if any('::before' in str(c) or '::after' in str(c) for c in classes):
            score += 25

        return score

    def _check_content_complexity(self, element: Tag) -> float:
        """检查内容复杂度"""
        score = 0.0

        # 检查嵌套深度
        depth = self._calculate_nesting_depth(element)
        if depth > self.config.max_nesting_depth:
            score += 15

        # 检查子元素数量
        children = [c for c in element.children if isinstance(c, Tag)]
        if len(children) > self.config.max_children_count:
            score += 10

        # 检查特殊标签
        if element.name in ['svg', 'canvas', 'video', 'object', 'embed']:
            score += 40

        return score

    def _has_force_render_attr(self, element: Tag) -> bool:
        """检查是否有强制渲染标记"""
        return element.get('data-force-render') == 'true'

    def _is_blacklisted(self, element: Tag) -> bool:
        """检查是否在黑名单中"""
        classes = element.get('class', [])
        element_id = element.get('id', '')

        class_str = ' '.join(classes).lower()

        for pattern in self.config.blacklist_patterns:
            if pattern.lower() in class_str or pattern.lower() in element_id.lower():
                return True

        return False

    def _calculate_nesting_depth(self, element: Tag, depth: int = 0) -> int:
        """计算嵌套深度"""
        if not element.children:
            return depth

        max_child_depth = depth
        for child in element.children:
            if isinstance(child, Tag):
                child_depth = self._calculate_nesting_depth(child, depth + 1)
                max_child_depth = max(max_child_depth, child_depth)

        return max_child_depth

    def _parse_length(self, value: str) -> float:
        """解析长度值"""
        value = value.strip()
        try:
            if value.endswith('px'):
                return float(value[:-2])
            if value.endswith('pt'):
                return float(value[:-2])
            if value.endswith('rem'):
                return float(value[:-3]) * 16
            if value.endswith('em'):
                return float(value[:-2]) * 16
            if value.endswith('%'):
                return float(value[:-1])
            return float(value)
        except (ValueError, IndexError):
            return 0.0

    def _generate_cache_key(self, element: Tag) -> str:
        """生成缓存键"""
        # 使用标签名、class、id和内联样式生成唯一键
        tag = element.name
        classes = ','.join(element.get('class', []))
        elem_id = element.get('id', '')
        style = element.get('style', '')

        return f"{tag}|{classes}|{elem_id}|{hash(style)}"

    def clear_cache(self):
        """清除缓存"""
        self._cache.clear()
