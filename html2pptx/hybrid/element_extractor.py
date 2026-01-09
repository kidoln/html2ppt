"""
Playwright 元素提取器 - Playwright Element Extractor

使用 Playwright 渲染 HTML，然后提取元素的视觉信息（位置、尺寸、样式、文本），
映射到 PPT 元素。
"""

import logging
from typing import List, Dict, Any, Optional
from playwright.async_api import async_playwright, Page, Browser
from .config import RenderConfig

logger = logging.getLogger(__name__)


class ElementInfo:
    """元素信息类"""

    def __init__(
        self,
        tag_name: str,
        text: str,
        x: float,
        y: float,
        width: float,
        height: float,
        styles: Dict[str, Any],
        children: Optional[List['ElementInfo']] = None
    ):
        self.tag_name = tag_name
        self.text = text
        self.x = x
        self.y = y
        self.width = width
        self.height = height
        self.styles = styles
        self.children = children or []

    def __repr__(self):
        return f"ElementInfo({self.tag_name}, text='{self.text[:20]}', x={self.x}, y={self.y})"


class PlaywrightElementExtractor:
    """
    使用 Playwright 提取 HTML 元素的视觉信息

    工作流程：
    1. 使用 Playwright 加载并渲染 HTML
    2. 遍历 DOM 树，提取每个元素的：
       - 标签名
       - 文本内容
       - 位置
       - 尺寸
       - 计算后的样式
    3. 返回元素树结构
    """

    def __init__(self, config: Optional[RenderConfig] = None):
        self.config = config or RenderConfig()
        self.playwright = None
        self.browser: Optional[Browser] = None
        self.page: Optional[Page] = None
        self._initialized = False

    async def initialize(self):
        """初始化浏览器"""
        if self._initialized:
            return

        try:
            self.playwright = await async_playwright().start()
            self.browser = await self.playwright.chromium.launch(
                headless=True,
                args=['--no-sandbox', '--disable-dev-shm-usage']
            )

            self.page = await self.browser.new_page(
                viewport=self.config.viewport,
                device_scale_factor=self.config.device_scale_factor
            )

            self._initialized = True
            logger.info("Playwright元素提取器已初始化")

        except Exception as e:
            await self.cleanup()
            raise Exception(f"初始化Playwright浏览器失败: {e}") from e

    async def extract_elements(
        self,
        html_content: str,
        selector: str = 'body'
    ) -> ElementInfo:
        """
        提取 HTML 元素的视觉信息

        参数:
            html_content: HTML 内容
            selector: CSS 选择器，默认为 'body'

        返回:
            ElementInfo: 根元素信息（包含子元素树）
        """
        if not self._initialized:
            await self.initialize()

        try:
            # 加载 HTML
            await self.page.set_content(
                html_content,
                wait_until='networkidle',
                timeout=self.config.screenshot_timeout
            )

            # 等待字体加载
            import asyncio
            await asyncio.sleep(self.config.font_load_delay / 1000)

            # 提取元素树
            element_tree = await self._extract_element_tree(selector)

            return element_tree

        except Exception as e:
            logger.error(f"提取元素失败: {e}")
            raise

    async def _extract_element_tree(self, selector: str) -> ElementInfo:
        """递归提取元素树"""

        # JavaScript 代码来提取元素信息
        js_code = f'''(selector) => {{
            const root = document.querySelector(selector);
            if (!root) return null;

            function extractElement(el) {{
                // 获取位置和尺寸
                const rect = el.getBoundingClientRect();

                // 获取计算后的样式
                const styles = window.getComputedStyle(el);

                // 提取关键样式属性
                const styleInfo = {{
                    backgroundColor: styles.backgroundColor,
                    color: styles.color,
                    fontSize: styles.fontSize,
                    fontWeight: styles.fontWeight,
                    fontFamily: styles.fontFamily,
                    border: styles.border,
                    borderRadius: styles.borderRadius,
                    padding: styles.padding,
                    margin: styles.margin,
                    display: styles.display,
                    flexDirection: styles.flexDirection,
                    alignItems: styles.alignItems,
                    justifyContent: styles.justifyContent,
                    gridTemplateColumns: styles.gridTemplateColumns,
                    gridTemplateRows: styles.gridTemplateRows,
                    gap: styles.gap,
                    textAlign: styles.textAlign,
                    lineHeight: styles.lineHeight,
                }};

                // 获取子元素
                const children = [];
                for (const child of el.children) {{
                    // 跳过 script 和 style 标签
                    if (child.tagName === 'SCRIPT' || child.tagName === 'STYLE') {{
                        continue;
                    }}
                    const childInfo = extractElement(child);
                    if (childInfo) {{
                        children.push(childInfo);
                    }}
                }}

                return {{
                    tagName: el.tagName.toLowerCase(),
                    text: el.textContent.trim(),
                    x: rect.left,
                    y: rect.top,
                    width: rect.width,
                    height: rect.height,
                    styles: styleInfo,
                    children: children,
                    className: el.className,
                    id: el.id
                }};
            }}

            return extractElement(root);
        }}'''

        element_data = await self.page.evaluate(js_code, selector)

        if not element_data:
            raise ValueError(f"找不到选择器对应的元素: {selector}")

        # 将字典转换为 ElementInfo 对象
        return self._dict_to_element_info(element_data)

    def _dict_to_element_info(self, data: Dict[str, Any]) -> ElementInfo:
        """将字典转换为 ElementInfo 对象"""
        children = [self._dict_to_element_info(child) for child in data.get('children', [])]

        return ElementInfo(
            tag_name=data['tagName'],
            text=data['text'],
            x=data['x'],
            y=data['y'],
            width=data['width'],
            height=data['height'],
            styles=data['styles'],
            children=children
        )

    async def cleanup(self):
        """清理资源"""
        if self.page:
            try:
                await self.page.close()
            except Exception:
                pass
            self.page = None

        if self.browser:
            try:
                await self.browser.close()
            except Exception:
                pass
            self.browser = None

        if self.playwright:
            try:
                await self.playwright.stop()
            except Exception:
                pass
            self.playwright = None

        self._initialized = False

    async def __aenter__(self):
        await self.initialize()
        return self

    async def __aexit__(self, exc_type, exc_val, exc_tb):
        await self.cleanup()
