"""
混合渲染配置模块

定义各种配置类，用于控制复杂度检测和渲染行为。
"""

from dataclasses import dataclass, field
from typing import List, Optional


@dataclass
class DetectorConfig:
    """复杂度检测器配置"""

    # 复杂度阈值（0-100），超过此值将被视为复杂内容
    # 设置为接近0以确保大多数元素使用Playwright渲染
    complexity_threshold: float = 0.1

    # 是否启用CSS缓存
    enable_css_cache: bool = True

    # 最大嵌套深度（超过此值会增加复杂度分数）
    max_nesting_depth: int = 5

    # 最大子元素数量（超过此值会增加复杂度分数）
    max_children_count: int = 10

    # 黑名单模式（匹配这些模式的class或id将直接被标记为复杂）
    blacklist_patterns: List[str] = field(default_factory=lambda: [
        'bg-deco', 'decoration', 'ornament', 'visual-effect',
        'animation', 'complex-layout', 'gradient'
    ])

    # 是否启用降级策略（当Playwright渲染失败时降级到DOM解析）
    enable_fallback: bool = True


@dataclass
class RenderConfig:
    """Playwright渲染器配置"""

    # 视口尺寸（像素）
    viewport_width: int = 1400
    viewport_height: int = 900

    # 设备缩放因子（用于高DPI截图）
    device_scale_factor: float = 2.0

    # 字体加载等待时间（毫秒）
    font_load_delay: int = 500

    # 截图超时时间（毫秒）
    screenshot_timeout: int = 30000

    # 默认渲染宽度（像素）
    default_width: int = 1400

    # 默认渲染高度（像素）
    default_height: int = 900

    # 背景色
    background_color: str = "#ffffff"

    @property
    def viewport(self) -> dict:
        """返回视口配置字典"""
        return {
            'width': self.viewport_width,
            'height': self.viewport_height
        }


@dataclass
class HybridConfig:
    """混合转换器配置"""

    # 是否启用DOM解析缓存
    enable_dom_cache: bool = True

    # 是否启用渲染缓存
    enable_render_cache: bool = False

    # 最大并发渲染数量
    max_concurrent_renders: int = 3

    # 渲染超时时间（秒）
    render_timeout: int = 30

    # 临时文件目录（None表示使用系统默认）
    temp_dir: Optional[str] = None

    # 是否保留临时文件（用于调试）
    keep_temp_files: bool = False

    # 是否输出详细日志
    verbose: bool = False
