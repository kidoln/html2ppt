"""
HTML to PPTX Converter - 通用转换器核心模块

架构设计：
1. HTML Parser - 解析 HTML 和 CSS
2. Style Extractor - 提取和规范化样式
3. Layout Analyzer - 分析布局结构
4. Style Mapper - 映射 CSS 样式到 PPTX 样式
5. Layout Builder - 构建 PPTX 布局
"""

from dataclasses import dataclass
from typing import List, Dict, Optional, Any, Tuple
from enum import Enum
import re
from bs4 import BeautifulSoup, Tag
from pptx.util import Pt, Inches
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor


class LayoutType(Enum):
    """布局类型枚举"""
    FLOW = "flow"           # 流式布局（普通文档）
    GRID = "grid"           # 网格布局（表格）
    FLEX = "flex"           # 弹性布局
    ABSOLUTE = "absolute"   # 绝对定位
    HERO = "hero"           # 主视觉区域


@dataclass
class Color:
    """颜色数据类"""
    r: int
    g: int
    b: int
    a: float = 1.0

    @classmethod
    def from_hex(cls, hex_str: str) -> 'Color':
        """从十六进制颜色创建"""
        hex_str = hex_str.strip().lstrip('#')
        if len(hex_str) == 3:
            hex_str = ''.join([c*2 for c in hex_str])
        elif len(hex_str) == 4:
            hex_str = ''.join([c*2 for c in hex_str])

        if len(hex_str) == 6:
            r = int(hex_str[0:2], 16)
            g = int(hex_str[2:4], 16)
            b = int(hex_str[4:6], 16)
            return cls(r, g, b, 1.0)
        elif len(hex_str) == 8:
            r = int(hex_str[0:2], 16)
            g = int(hex_str[2:4], 16)
            b = int(hex_str[4:6], 16)
            a = int(hex_str[6:8], 16) / 255.0
            return cls(r, g, b, a)
        raise ValueError(f"Invalid hex color: {hex_str}")

    @classmethod
    def from_rgb(cls, rgb_str: str) -> 'Color':
        """从 rgb/rgba 字符串创建"""
        match = re.match(r'rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([\d.]+))?\)', rgb_str)
        if match:
            r, g, b = map(int, match.groups()[:3])
            a = float(match.group(4)) if match.group(4) else 1.0
            return cls(r, g, b, a)
        raise ValueError(f"Invalid rgb color: {rgb_str}")

    @classmethod
    def from_hsl(cls, hsl_str: str) -> 'Color':
        """从 hsl/hsla 字符串创建"""
        match = re.match(r'hsla?\((\d+),\s*(\d+)%,\s*(\d+)%(?:,\s*([\d.]+))?\)', hsl_str)
        if match:
            h = int(match.group(1)) / 360.0
            s = int(match.group(2)) / 100.0
            l = int(match.group(3)) / 100.0
            a = float(match.group(4)) if match.group(4) else 1.0

            # HSL 转 RGB
            def hue_to_rgb(p, q, t):
                if t < 0:
                    t += 1
                if t > 1:
                    t -= 1
                if t < 1/6:
                    return p + (q - p) * 6 * t
                if t < 1/2:
                    return q
                if t < 2/3:
                    return p + (q - p) * (2/3 - t) * 6
                return p

            if s == 0:
                r = g = b = l
            else:
                q = l * (1 + s) if l < 0.5 else l + s - l * s
                p = 2 * l - q
                r = hue_to_rgb(p, q, h + 1/3)
                g = hue_to_rgb(p, q, h)
                b = hue_to_rgb(p, q, h - 1/3)

            return cls(int(r * 255), int(g * 255), int(b * 255), a)
        raise ValueError(f"Invalid hsl color: {hsl_str}")

    def to_rgb_color(self) -> RGBColor:
        """转换为 pptx RGBColor"""
        return RGBColor(self.r, self.g, self.b)


@dataclass
class TextStyle:
    """文本样式数据类"""
    font_family: Optional[str] = None
    font_size: Optional[float] = None  # in points
    font_weight: Optional[str] = None  # normal, bold, 100-900
    color: Optional[Color] = None
    background_color: Optional[Color] = None
    text_align: Optional[str] = None  # left, center, right, justify
    line_height: Optional[float] = None
    letter_spacing: Optional[float] = None
    text_decoration: Optional[str] = None  # none, underline, line-through

    def is_bold(self) -> bool:
        """判断是否粗体"""
        if self.font_weight:
            return self.font_weight in ('bold', 'bolder', '700', '800', '900')
        return False


@dataclass
class BoxStyle:
    """盒模型样式数据类"""
    margin: Optional[Tuple[float, float, float, float]] = None  # top, right, bottom, left
    padding: Optional[Tuple[float, float, float, float]] = None
    border_width: Optional[float] = None
    border_color: Optional[Color] = None
    border_radius: Optional[float] = None
    background_color: Optional[Color] = None
    width: Optional[float] = None
    height: Optional[float] = None
    border_bottom_width: Optional[float] = None  # 底部边框宽度
    border_bottom_color: Optional[Color] = None  # 底部边框颜色
    border_left_width: Optional[float] = None  # 左边框宽度
    border_left_color: Optional[Color] = None  # 左边框颜色
    border_left_style: Optional[str] = None  # 左边框样式 (solid, dashed)
    border_top_width: Optional[float] = None  # 顶部边框宽度
    border_top_color: Optional[Color] = None  # 顶部边框颜色
    border_top_style: Optional[str] = None  # 顶部边框样式
    border_right_width: Optional[float] = None  # 右边框宽度
    border_right_color: Optional[Color] = None  # 右边框颜色
    border_right_style: Optional[str] = None  # 右边框样式
    border_style: Optional[str] = None  # 统一边框样式
    box_shadow: Optional[str] = None  # 阴影效果（作为字符串存储）
    background_gradient: Optional[str] = None  # 背景渐变（radial-gradient）


@dataclass
class ElementStyle:
    """元素样式数据类"""
    text: Optional[TextStyle] = None
    box: Optional[BoxStyle] = None
    display: Optional[str] = None  # block, inline, flex, grid, none
    position: Optional[str] = None  # static, relative, absolute, fixed
    top: Optional[float] = None  # 绝对定位顶部位置
    left: Optional[float] = None  # 绝对定位左侧位置
    right: Optional[float] = None  # 绝对定位右侧位置
    bottom: Optional[float] = None  # 绝对定位底部位置
    transform: Optional[str] = None  # transform 属性
    z_index: Optional[int] = None  # z-index 属性
    flex_direction: Optional[str] = None  # flex-direction
    justify_content: Optional[str] = None  # justify-content
    align_items: Optional[str] = None  # align-items
    gap: Optional[float] = None  # gap 间距
    white_space: Optional[str] = None  # white-space 属性


@dataclass
class PPTXElement:
    """PPTX 元素数据类"""
    type: str  # text, shape, image, table, group, grid
    content: Optional[str] = None
    style: Optional[ElementStyle] = None
    children: List['PPTXElement'] = None
    layout_type: Optional[LayoutType] = None
    bounds: Optional[Tuple[float, float, float, float]] = None  # x, y, width, height
    classes: List[str] = None  # 存储 CSS 类名
    tag_name: Optional[str] = None  # 存储原始标签名
    grid_data: Optional['GridLayout'] = None  # GridLayout 对象，用于网格布局

    def __post_init__(self):
        if self.children is None:
            self.children = []
        if self.classes is None:
            self.classes = []


class CSSParser:
    """CSS 规则解析器"""

    def __init__(self):
        self.rules = {}  # {'.class-name': {property: value}}
        self.variables = {}  # {'--var-name': 'value'}

    def parse_style_tag(self, style_content: str) -> Dict[str, Dict[str, str]]:
        """解析 <style> 标签内容"""
        # 首先解析 CSS 变量 (:root)
        self._parse_variables(style_content)

        # 解析 CSS 规则
        rules = {}
        # 使用正则提取选择器 { ... } 规则
        # 支持后代选择器（如 header h1）和 class 选择器（如 .subtitle）
        import re
        # 移除 CSS 注释
        style_content = re.sub(r'/\*.*?\*/', '', style_content, flags=re.DOTALL)
        # 更宽松的正则：匹配任何有效的 CSS 选择器
        pattern = r'([^{]+)\s*\{([^}]+)\}'
        matches = re.findall(pattern, style_content)

        for selector, properties_str in matches:
            selector = selector.strip()
            # 跳过空选择器和特殊规则
            if not selector or selector.startswith(':root'):
                continue

            properties = {}
            for prop in properties_str.split(';'):
                prop = prop.strip()
                if ':' in prop:
                    key, value = prop.split(':', 1)
                    properties[key.strip()] = value.strip()

            if properties:
                rules[selector] = properties

        self.rules = rules
        return rules

    def _parse_variables(self, style_content: str):
        """解析 :root 中的 CSS 变量"""
        import re
        # 提取 :root { ... } 块
        root_pattern = r':root\s*\{([^}]+)\}'
        matches = re.findall(root_pattern, style_content)

        for content in matches:
            # 先移除注释
            content = re.sub(r'/\*.*?\*/', '', content, flags=re.DOTALL)

            for prop in content.split(';'):
                prop = prop.strip()
                if ':' in prop and '--' in prop:
                    key, value = prop.split(':', 1)
                    var_name = key.strip()
                    self.variables[var_name] = value.strip()

    def resolve_css_variable(self, value: str, variables: Dict[str, str] = None) -> str:
        """解析 CSS 变量 var(--name)"""
        import re
        vars_dict = variables or self.variables

        def replace_var(match):
            var_name = match.group(1)
            return vars_dict.get(var_name, match.group(0))

        # 替换 var(--name) 格式
        return re.sub(r'var\((--[\w-]+)\)', replace_var, value)

    def get_styles_for_element(self, element: Tag) -> Dict[str, str]:
        """获取元素的所有匹配样式"""
        styles = {}

        # 匹配标签样式 (如 body, h1, div)
        tag_name = element.name.lower()
        if tag_name in self.rules:
            styles.update(self.rules[tag_name])

        # 匹配 class 样式
        classes = element.get('class', [])
        for class_name in classes:
            selector = f'.{class_name}'
            if selector in self.rules:
                styles.update(self.rules[selector])

        # 匹配 id 样式
        element_id = element.get('id', '')
        if element_id:
            selector = f'#{element_id}'
            if selector in self.rules:
                styles.update(self.rules[selector])

        # 匹配后代选择器（如 header h1）
        # 构建元素路径（从根到当前元素）
        path = []
        parent = element.parent
        while parent and parent.name:
            path.insert(0, parent.name.lower())
            parent = parent.parent
        path.append(tag_name)

        # 检查所有可能的 descendant 组合
        # 后代选择器不需要直接父子关系，只需要祖先-后代关系
        for selector in list(self.rules.keys()):  # 使用 list() 避免迭代时修改
            # 跳过简单的 class/id/tag 选择器（已处理过）
            if not selector or ' ' not in selector:
                continue

            # 分解选择器
            selector_parts = selector.split()
            # 检查路径是否包含选择器的所有部分（按顺序）
            path_idx = 0
            matched = True
            for part in selector_parts:
                # 处理带 class 的选择器（如 header .subtitle）
                if part.startswith('.'):
                    # 简化处理：检查当前元素是否有这个 class
                    # 对于后代选择器中的 class，我们只检查当前元素的 class
                    if part not in [f'.{c}' for c in classes]:
                        matched = False
                        break
                    # class 匹配，继续检查下一部分
                else:
                    # 普通标签选择器
                    try:
                        path_idx = path.index(part, path_idx)
                        path_idx += 1
                    except ValueError:
                        matched = False
                        break

            if matched:
                styles.update(self.rules[selector])

        # 检查祖先元素的可继承样式（CSS 继承机制）
        # 只对某些可继承的属性进行检查
        inheritable_props = ('font-family', 'font-size', 'color', 'line-height')
        for prop in inheritable_props:
            if prop not in styles:
                # 从祖先元素查找这个属性
                ancestor = element.parent
                while ancestor and ancestor.name:
                    # 检查祖先元素的 class
                    ancestor_classes = ancestor.get('class', [])
                    for class_name in ancestor_classes:
                        selector = f'.{class_name}'
                        if selector in self.rules and prop in self.rules[selector]:
                            styles[prop] = self.rules[selector][prop]
                            break
                    if prop in styles:
                        break
                    # 检查祖先元素的标签
                    ancestor_tag = ancestor.name.lower()
                    if ancestor_tag in self.rules and prop in self.rules[ancestor_tag]:
                        styles[prop] = self.rules[ancestor_tag][prop]
                        break
                    ancestor = ancestor.parent

        # 最后，只在没有找到特定样式时才使用 body 样式作为默认值
        if 'body' in self.rules:
            for prop in inheritable_props:
                if prop not in styles and prop in self.rules['body']:  # 只在没有找到时才继承
                    styles[prop] = self.rules['body'][prop]

        # 解析 CSS 变量
        resolved_styles = {}
        for key, value in styles.items():
            resolved_styles[key] = self.resolve_css_variable(value)

        return resolved_styles


class StyleExtractor:
    """CSS 样式提取器"""

    def __init__(self, css_parser: CSSParser = None):
        self.css_cache = {}
        self.css_parser = css_parser
        # 获取 CSS 变量（从 css_parser 中）
        self.variables = css_parser.variables if css_parser else {}

    def extract_style(self, element: Tag, parent_style: Optional[ElementStyle] = None) -> ElementStyle:
        """从元素中提取样式"""
        style_str = element.get('style', '')

        # 构建样式字典
        all_styles = {}

        # 1. 首先从 class 获取样式
        if self.css_parser:
            class_styles = self.css_parser.get_styles_for_element(element)
            all_styles.update(class_styles)

        # 2. 内联样式优先级最高（覆盖 class 样式）
        inline_styles = self._parse_inline_style(style_str)
        all_styles.update(inline_styles)

        return self._build_element_style(all_styles, parent_style)

    def _parse_inline_style(self, style_str: str) -> Dict[str, str]:
        """解析内联样式"""
        styles = {}
        for part in style_str.split(';'):
            part = part.strip()
            if ':' in part:
                key, value = part.split(':', 1)
                styles[key.strip()] = value.strip()
        return styles

    def _build_element_style(self, styles: Dict[str, str], parent_style: Optional[ElementStyle] = None) -> ElementStyle:
        """构建元素样式对象"""
        text_style = TextStyle()
        box_style = BoxStyle()

        for key, value in styles.items():
            if key.startswith('font'):
                self._parse_font_style(key, value, text_style)
            elif key.startswith('color'):
                text_style.color = self._parse_color(value)
            elif key == 'background':
                # 简写形式 background: color
                box_style.background_color = self._parse_color(value)
            elif key.startswith('background'):
                self._parse_background_style(key, value, box_style)
            elif key == 'text-align':
                text_style.text_align = value
            elif key == 'line-height':
                text_style.line_height = self._parse_number(value)
            elif key in ('margin', 'padding'):
                setattr(box_style, key.replace('-', '_'), self._parse_box(value))
            elif key.startswith('border'):
                self._parse_border_style(key, value, box_style)
            elif key in ('width', 'height'):
                setattr(box_style, key, self._parse_length(value))
            elif key == 'box-shadow':
                box_style.box_shadow = value
            elif key == 'border-radius':
                box_style.border_radius = self._parse_length(value)
            # 其他样式将在 ElementStyle 中处理

        # 从父元素继承没有设置的文本样式
        if parent_style and parent_style.text:
            if not text_style.font_family and parent_style.text.font_family:
                text_style.font_family = parent_style.text.font_family
            if not text_style.font_size and parent_style.text.font_size:
                text_style.font_size = parent_style.text.font_size
            if not text_style.color and parent_style.text.color:
                text_style.color = parent_style.text.color
            if not text_style.font_weight and parent_style.text.font_weight:
                text_style.font_weight = parent_style.text.font_weight

        element_style = ElementStyle()
        if any([text_style.font_family, text_style.font_size, text_style.color]):
            element_style.text = text_style
        if any([box_style.margin, box_style.padding, box_style.background_color,
                box_style.border_bottom_width, box_style.border_bottom_color,
                box_style.border_left_width, box_style.border_left_color,
                box_style.border_top_width, box_style.border_top_color,
                box_style.border_right_width, box_style.border_right_color,
                box_style.border_radius, box_style.box_shadow]):
            element_style.box = box_style

        # 处理其他样式属性
        if 'display' in styles:
            element_style.display = styles['display']
        if 'position' in styles:
            element_style.position = styles['position']
        if 'top' in styles:
            element_style.top = self._parse_length(styles['top'])
        if 'left' in styles:
            element_style.left = self._parse_length(styles['left'])
        if 'right' in styles:
            element_style.right = self._parse_length(styles['right'])
        if 'bottom' in styles:
            element_style.bottom = self._parse_length(styles['bottom'])
        if 'transform' in styles:
            element_style.transform = styles['transform']
        if 'z-index' in styles:
            try:
                element_style.z_index = int(styles['z-index'])
            except ValueError:
                pass
        if 'flex-direction' in styles:
            element_style.flex_direction = styles['flex-direction']
        if 'justify-content' in styles:
            element_style.justify_content = styles['justify-content']
        if 'align-items' in styles:
            element_style.align_items = styles['align-items']
        if 'gap' in styles:
            element_style.gap = self._parse_length(styles['gap'])
        if 'white-space' in styles:
            element_style.white_space = styles['white-space']

        return element_style

    def _parse_font_style(self, key: str, value: str, text_style: TextStyle):
        """解析字体样式"""
        if key == 'font-family':
            # 移除引号，取第一个字体
            value = value.strip().strip('"').strip("'")
            # 字体列表可能是 "font1, font2, font3" 的形式
            if ',' in value:
                value = value.split(',')[0].strip().strip('"').strip("'")
            text_style.font_family = value
        elif key == 'font-size':
            text_style.font_size = self._parse_length(value)
        elif key == 'font-weight':
            text_style.font_weight = value

    def _parse_background_style(self, key: str, value: str, box_style: BoxStyle):
        """解析背景样式"""
        if key == 'background-color':
            box_style.background_color = self._parse_color(value)

    def _parse_border_style(self, key: str, value: str, box_style: BoxStyle):
        """解析边框样式"""
        if key == 'border-color':
            box_style.border_color = self._parse_color(value)
        elif key == 'border-width':
            box_style.border_width = self._parse_length(value)
        elif key == 'border-style':
            box_style.border_style = value
        elif key == 'border-bottom':
            # 解析 border-bottom: 2px solid #color
            parts = value.split()
            if len(parts) >= 3:
                box_style.border_bottom_width = self._parse_length(parts[0])
                box_style.border_bottom_style = parts[1] if len(parts) > 1 else None
                box_style.border_bottom_color = self._parse_color(parts[2]) if len(parts) > 2 else None
        elif key == 'border-bottom-width':
            box_style.border_bottom_width = self._parse_length(value)
        elif key == 'border-bottom-color':
            box_style.border_bottom_color = self._parse_color(value)
        elif key == 'border-bottom-style':
            box_style.border_bottom_style = value
        elif key == 'border-left':
            # 解析 border-left: 4px solid #color
            parts = value.split()
            if len(parts) >= 1:
                box_style.border_left_width = self._parse_length(parts[0])
            if len(parts) >= 2:
                box_style.border_left_style = parts[1]
            if len(parts) >= 3:
                box_style.border_left_color = self._parse_color(parts[2])
        elif key == 'border-left-width':
            box_style.border_left_width = self._parse_length(value)
        elif key == 'border-left-color':
            box_style.border_left_color = self._parse_color(value)
        elif key == 'border-left-style':
            box_style.border_left_style = value
        elif key == 'border-top':
            # 解析 border-top: 5px solid #color
            parts = value.split()
            if len(parts) >= 1:
                box_style.border_top_width = self._parse_length(parts[0])
            if len(parts) >= 2:
                box_style.border_top_style = parts[1]
            if len(parts) >= 3:
                box_style.border_top_color = self._parse_color(parts[2])
        elif key == 'border-top-width':
            box_style.border_top_width = self._parse_length(value)
        elif key == 'border-top-color':
            box_style.border_top_color = self._parse_color(value)
        elif key == 'border-top-style':
            box_style.border_top_style = value
        elif key == 'border-right':
            parts = value.split()
            if len(parts) >= 1:
                box_style.border_right_width = self._parse_length(parts[0])
            if len(parts) >= 2:
                box_style.border_right_style = parts[1]
            if len(parts) >= 3:
                box_style.border_right_color = self._parse_color(parts[2])
        elif key == 'border-right-width':
            box_style.border_right_width = self._parse_length(value)
        elif key == 'border-right-color':
            box_style.border_right_color = self._parse_color(value)
        elif key == 'border-right-style':
            box_style.border_right_style = value
        elif key == 'border-radius':
            box_style.border_radius = self._parse_length(value)
        elif key == 'box-shadow':
            box_style.box_shadow = value

    def _parse_color(self, value: str) -> Optional[Color]:
        """解析颜色值，支持 CSS 变量"""
        value = value.strip().lower()

        # 处理 CSS 变量 var(--variable-name)
        if value.startswith('var('):
            # 提取变量名
            var_name = value[4:-1].strip()
            # 从已解析的 CSS 变量中查找值
            if var_name in self.variables:
                var_value = self.variables[var_name].strip().lower()
                # 递归解析变量的值
                return self._parse_color(var_value)
            return None

        try:
            if value.startswith('#'):
                # 十六进制颜色 #RRGGBB 或 #RGB
                return Color.from_hex(value)
            elif value.startswith('rgb'):
                # rgb(r, g, b) 或 rgba(r, g, b, a)
                return Color.from_rgb(value)
            elif value.startswith('hsl'):
                # hsl(h, s%, l%) 或 hsla(h, s%, l%, a)
                return Color.from_hsl(value)
            else:
                # 颜色名称映射
                return self._parse_color_name(value)
        except:
            pass
        return None

    def _parse_color_name(self, name: str) -> Optional[Color]:
        """解析颜色名称"""
        # 常见颜色名称映射
        color_map = {
            'transparent': Color(0, 0, 0, 0),  # 透明
            'white': Color(255, 255, 255),
            'black': Color(0, 0, 0),
            'red': Color(255, 0, 0),
            'green': Color(0, 128, 0),
            'blue': Color(0, 0, 255),
            'yellow': Color(255, 255, 0),
            'cyan': Color(0, 255, 255),
            'magenta': Color(255, 0, 255),
            'gray': Color(128, 128, 128),
            'grey': Color(128, 128, 128),
            'silver': Color(192, 192, 192),
            'maroon': Color(128, 0, 0),
            'olive': Color(128, 128, 0),
            'lime': Color(0, 255, 0),
            'aqua': Color(0, 255, 255),
            'teal': Color(0, 128, 128),
            'navy': Color(0, 0, 128),
            'fuchsia': Color(255, 0, 255),
            'purple': Color(128, 0, 128),
            'orange': Color(255, 165, 0),
            'pink': Color(255, 192, 203),
        }
        return color_map.get(name)

    def _parse_number(self, value: str) -> Optional[float]:
        """解析数值"""
        value = value.strip()
        try:
            # 移除单位并转换
            if value.endswith('px'):
                # px 需要在 builder 中转换为 pt
                return float(value[:-2])
            if value.endswith('pt'):
                # pt 直接使用
                return float(value[:-2])
            if value.endswith('rem'):
                # rem 是相对单位，在 PPTX 中使用 16pt 作为基准
                return float(value[:-3]) * 16
            if value.endswith('em'):
                # em 是相对单位，在 PPTX 中使用 16pt 作为基准
                return float(value[:-2]) * 16
            return float(value)
        except:
            return None

    def _parse_length(self, value: str) -> Optional[float]:
        """解析长度值"""
        return self._parse_number(value)

    def _parse_box(self, value: str) -> Optional[Tuple[float, float, float, float]]:
        """解析盒模型值（margin, padding）"""
        parts = value.split()
        if len(parts) == 1:
            val = self._parse_number(parts[0])
            return (val, val, val, val) if val else None
        elif len(parts) == 2:
            top_bottom = self._parse_number(parts[0])
            left_right = self._parse_number(parts[1])
            return (top_bottom, left_right, top_bottom, left_right) if top_bottom and left_right else None
        elif len(parts) == 4:
            vals = [self._parse_number(p) for p in parts]
            return tuple(vals) if all(v is not None for v in vals) else None
        return None


class StyleMapper:
    """样式映射器 - 将 CSS 样式映射到 PPTX 样式"""

    # 单位转换常量
    PIXELS_TO_POINTS = 0.75  # 1px = 0.75pt
    PIXELS_TO_INCHES = 1 / 96

    @classmethod
    def map_alignment(cls, text_align: Optional[str]) -> int:
        """映射对齐方式"""
        alignment_map = {
            'left': PP_ALIGN.LEFT,
            'center': PP_ALIGN.CENTER,
            'right': PP_ALIGN.RIGHT,
            'justify': PP_ALIGN.JUSTIFY,
        }
        return alignment_map.get(text_align.lower() if text_align else '', PP_ALIGN.LEFT)

    @classmethod
    def map_font_size(cls, font_size: Optional[float], unit: str = 'px') -> Pt:
        """映射字体大小"""
        if font_size is None:
            return Pt(11)  # 默认

        if unit == 'px':
            return Pt(font_size * cls.PIXELS_TO_POINTS)
        elif unit == 'pt':
            return Pt(font_size)
        return Pt(font_size)

    @classmethod
    def map_length_to_inches(cls, length: Optional[float], unit: str = 'px') -> Inches:
        """映射长度到英寸"""
        if length is None:
            return Inches(0)

        if unit == 'px':
            return Inches(length * cls.PIXELS_TO_INCHES)
        return Inches(length)


class HTMLParser:
    """HTML 解析器"""

    def __init__(self):
        self.css_parser = CSSParser()
        self.style_extractor = StyleExtractor(css_parser=self.css_parser)

    def parse(self, html_content: str) -> List[PPTXElement]:
        """解析 HTML 内容"""
        soup = BeautifulSoup(html_content, 'lxml')

        # 提取 style 标签内容并解析 CSS
        style_tags = soup.find_all('style')
        for style_tag in style_tags:
            style_content = style_tag.string or ''
            if style_content.strip():
                self.css_parser.parse_style_tag(style_content)

        # 移除 script 和 style 标签
        for tag in soup(['script', 'style']):
            tag.decompose()

        body = soup.find('body')
        if not body:
            return []

        # 检测任何 CSS Grid 布局（rd-grid, matrix-grid, roadmap-grid, teams-grid, mechanisms-grid 等）
        # 注意：timeline-section 和 cycle-container 是 flexbox 布局，不是 grid，需要单独处理
        grid_keywords = ['rd-grid', 'matrix-grid', 'roadmap-grid', 'teams-grid', 'mechanisms-grid']
        grid_element = None
        for keyword in grid_keywords:
            grid_element = soup.find(class_=keyword)
            if grid_element:
                break

        # 检测绝对定位元素（如 center-badge, bg-deco）
        absolute_elements = []
        for abs_class in ['center-badge', 'bg-deco']:
            abs_el = soup.find(class_=abs_class)
            if abs_el:
                absolute_elements.append(abs_el)

        if grid_element:
            # 找到 grid 元素的父容器
            grid_parent = grid_element.parent
            if grid_parent:
                # 解析 grid 之前的所有兄弟元素
                result = []
                for child in grid_parent.children:
                    if isinstance(child, Tag):
                        if child == grid_element:
                            # 找到 grid 元素，解析它并结束
                            result.append(self._parse_grid_layout(grid_element))
                            break
                        else:
                            # 解析 grid 之前的元素
                            pptx_element = self._parse_element(child, parent_style=None)
                            if pptx_element:
                                result.append(pptx_element)
                # 添加绝对定位元素
                for abs_el in absolute_elements:
                    result.append(self._parse_absolute_element(abs_el))
                return result
            else:
                # grid 没有父容器（不太可能），直接解析 grid
                return [self._parse_grid_layout(grid_element)]

        return self._parse_children(body)

    def _parse_grid_layout(self, element: Tag) -> PPTXElement:
        """解析 Grid 布局"""
        # 动态导入以避免循环依赖
        from html2pptx.parser.grid_parser import UniversalGridParser

        grid_parser = UniversalGridParser(self.css_parser)
        grid_layout = grid_parser.parse_grid(element)

        return PPTXElement(
            type='grid',
            layout_type=LayoutType.GRID,
            grid_data=grid_layout,
            classes=element.get('class', []).copy(),
            tag_name=element.name,
            style=self.style_extractor.extract_style(element)
        )

    def _parse_children(self, element: Tag, parent_style: Optional[ElementStyle] = None) -> List[PPTXElement]:
        """解析子元素"""
        result = []

        for child in element.children:
            if isinstance(child, Tag):
                pptx_element = self._parse_element(child, parent_style=parent_style)
                if pptx_element:
                    result.append(pptx_element)
            elif child.strip():
                # 文本节点 - 继承父元素的样式
                text_style = TextStyle()
                # 从父元素继承文本样式
                if parent_style and parent_style.text:
                    if parent_style.text.font_family:
                        text_style.font_family = parent_style.text.font_family
                    if parent_style.text.font_size:
                        text_style.font_size = parent_style.text.font_size
                    if parent_style.text.color:
                        text_style.color = parent_style.text.color
                    if parent_style.text.font_weight:
                        text_style.font_weight = parent_style.text.font_weight

                element_style = ElementStyle(text=text_style)
                result.append(PPTXElement(type='text', content=child.strip(), style=element_style))

        return result

    def _parse_element(self, element: Tag, parent_style: Optional[ElementStyle] = None) -> Optional[PPTXElement]:
        """解析单个元素"""
        tag_name = element.name.lower()

        # 提取样式（传入父元素样式以便继承）
        style = self.style_extractor.extract_style(element, parent_style)

        # 获取 class 列表和标签名
        classes = element.get('class', []).copy()

        # 根据标签类型创建 PPTX 元素
        if tag_name in ('h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'p', 'span', 'div'):
            return self._parse_text_element(element, style, classes, tag_name)
        elif tag_name == 'img':
            el = self._parse_image_element(element, style)
            if el:
                el.classes = classes
                el.tag_name = tag_name
            return el
        elif tag_name in ('table', 'tbody', 'thead', 'tr', 'td', 'th'):
            el = self._parse_table_element(element, style)
            if el:
                el.classes = classes
                el.tag_name = tag_name
            return el
        elif tag_name in ('ul', 'ol', 'li'):
            el = self._parse_list_element(element, style)
            if el:
                el.classes = classes
                el.tag_name = tag_name
            return el
        else:
            # 通用容器元素
            return self._parse_container_element(element, style, classes, tag_name)

    def _parse_text_element(self, element: Tag, style: ElementStyle,
                            classes: List[str] = None, tag_name: str = None) -> PPTXElement:
        """解析文本元素"""
        # 检查是否有直接的文本内容（非后代）
        direct_text = None
        for child in element.children:
            if not isinstance(child, Tag) and child.strip():
                direct_text = child.strip()
                break

        # 检查是否有子元素
        has_tag_children = any(isinstance(c, Tag) for c in element.children)

        if has_tag_children:
            # 这是一个容器元素
            return self._parse_container_element(element, style, classes, tag_name)

        # 为标题元素添加默认样式
        if tag_name in ('h1', 'h2', 'h3', 'h4', 'h5', 'h6'):
            if not style.text:
                style.text = TextStyle()
            # 标题默认粗体
            if not style.text.font_weight:
                style.text.font_weight = 'bold'
            # 根据标题级别设置默认字体大小（如果没有设置）
            if not style.text.font_size:
                default_sizes = {'h1': 32, 'h2': 28, 'h3': 24, 'h4': 20, 'h5': 18, 'h6': 16}
                style.text.font_size = default_sizes.get(tag_name, 18)

        # 纯文本元素
        content = element.get_text(strip=True)
        return PPTXElement(
            type='text',
            content=content,
            style=style,
            children=[],
            classes=classes or [],
            tag_name=tag_name
        )

    def _parse_image_element(self, element: Tag, style: ElementStyle) -> PPTXElement:
        """解析图片元素"""
        src = element.get('src', '')
        alt = element.get('alt', '')
        return PPTXElement(
            type='image',
            content=src,
            style=style
        )

    def _parse_table_element(self, element: Tag, style: ElementStyle) -> PPTXElement:
        """解析表格元素"""
        return PPTXElement(
            type='table',
            style=style,
            layout_type=LayoutType.GRID,
            children=self._parse_children(element, parent_style=style)
        )

    def _parse_list_element(self, element: Tag, style: ElementStyle) -> PPTXElement:
        """解析列表元素"""
        return PPTXElement(
            type='list',
            style=style,
            children=self._parse_children(element, parent_style=style)
        )

    def _parse_container_element(self, element: Tag, style: ElementStyle,
                                 classes: List[str] = None, tag_name: str = None) -> PPTXElement:
        """解析容器元素"""
        children = self._parse_children(element, parent_style=style)

        # 如果容器本身没有文本样式，但有父元素传下来的样式，需要传递给子元素
        # 这里我们让容器元素继承父元素的文本样式，然后子元素从容器继承
        if not style.text:
            # 容器本身没有文本样式，但子元素可能需要从祖先继承
            pass  # 已经在 _parse_children 中处理了

        return PPTXElement(
            type='container',
            style=style,
            children=children,
            classes=classes or [],
            tag_name=tag_name
        )

    def _parse_absolute_element(self, element: Tag) -> PPTXElement:
        """解析绝对定位元素"""
        style = self.style_extractor.extract_style(element)
        classes = element.get('class', []).copy()
        content = element.get_text(strip=True)

        return PPTXElement(
            type='absolute',
            content=content,
            style=style,
            children=[],
            classes=classes,
            tag_name=element.name,
            layout_type=LayoutType.ABSOLUTE
        )


class LayoutAnalyzer:
    """布局分析器 - 识别 HTML 的布局模式"""

    def analyze(self, elements: List[PPTXElement]) -> List[PPTXElement]:
        """分析元素列表的布局"""
        result = []
        for element in elements:
            self._analyze_element(element)
            result.append(element)
        return result

    def _analyze_element(self, element: PPTXElement):
        """递归分析单个元素及其子元素"""
        # 检测当前元素的布局类型
        element.layout_type = self._detect_layout_type(element)

        # 递归分析子元素
        for child in element.children:
            self._analyze_element(child)

    def _detect_layout_type(self, element: PPTXElement) -> LayoutType:
        """检测单个元素的布局类型"""
        if element.type == 'table':
            return LayoutType.GRID

        # 检查是否是网格布局（通过 class 或 id）
        if self._has_grid_indicators(element):
            return LayoutType.GRID

        # 检查是否是 flex 布局
        if self._has_flex_indicators(element):
            return LayoutType.FLEX

        # 检查是否是主视觉区域
        if self._is_hero_section(element):
            return LayoutType.HERO

        # 默认为流式布局
        return LayoutType.FLOW

    def _has_grid_indicators(self, element: PPTXElement) -> bool:
        """检查是否有网格布局的指示器"""
        # 检查 class 名称
        if element.classes:
            for class_name in element.classes:
                class_lower = class_name.lower()
                if any(kw in class_lower for kw in ['grid', 'rd-grid', 'rd-cell', 'cell']):
                    return True

        # 检查样式中的 display 属性
        if element.style and element.style.box and element.style.box.background_color:
            # 有背景色的容器可能是网格单元格
            if element.children and len(element.children) >= 4:
                return True

        return False

    def _has_flex_indicators(self, element: PPTXElement) -> bool:
        """检查是否有 flex 布局的指示器"""
        return False

    def _is_hero_section(self, element: PPTXElement) -> bool:
        """检查是否是主视觉区域"""
        return False


# 便捷函数
def parse_html(html_content: str) -> List[PPTXElement]:
    """解析 HTML 内容为 PPTX 元素列表"""
    parser = HTMLParser()
    elements = parser.parse(html_content)

    analyzer = LayoutAnalyzer()
    return analyzer.analyze(elements)
