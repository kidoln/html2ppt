"""
优化后的元素提取策略

只提取需要渲染的元素，跳过纯容器：
1. 有背景色的元素（需要创建矩形形状）
2. 有文本的叶子节点（需要创建文本框）
3. 跳过没有背景、纯布局的容器
"""

import logging
from typing import List, Dict, Any, Optional
from playwright.async_api import async_playwright, Page, Browser
from .config import RenderConfig

logger = logging.getLogger(__name__)


class PlaywrightElementExtractor:
    """
    使用 Playwright 提取 HTML 元素的视觉信息

    优化策略：只提取需要渲染的元素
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

    async def extract_renderable_elements(
        self,
        html_content: str,
        selector: str = 'body'
    ) -> List[Dict[str, Any]]:
        """
        只提取需要渲染的元素

        参数:
            html_content: HTML 内容
            selector: CSS 选择器

        返回:
            List[Dict]: 可渲染元素列表（扁平化）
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

            # 提取可渲染元素
            elements = await self._extract_renderable_elements(selector)

            return elements

        except Exception as e:
            logger.error(f"提取元素失败: {e}")
            raise

    async def _extract_renderable_elements(self, selector: str) -> List[Dict[str, Any]]:
        """提取需要渲染的元素（扁平化列表）"""

        # JavaScript 代码
        js_code = f'''(selector) => {{
            const root = document.querySelector(selector);
            if (!root) return [];

            // 查找根容器（通常是固定尺寸的容器）
            let containerRoot = root;
            const containers = root.querySelectorAll('.container, [class*="container"], [class*="slide"]');

            for (const container of containers) {{
                const rect = container.getBoundingClientRect();
                const styles = window.getComputedStyle(container);

                // 查找有明确尺寸的容器（宽度和高度都大于800px）
                if (rect.width > 800 && rect.height > 600) {{
                    containerRoot = container;
                    break;
                }}
            }}

            const containerRect = containerRoot.getBoundingClientRect();

            const backgroundElements = [];  // 背景元素
            const textElements = [];         // 文本元素

            // 第一遍：提取所有背景元素
            function extractBackgrounds(el) {{
                if (el.tagName === 'SCRIPT' || el.tagName === 'STYLE') {{
                    return;
                }}

                const rect = el.getBoundingClientRect();
                if (rect.width === 0 || rect.height === 0) {{
                    return;
                }}

                const styles = window.getComputedStyle(el);
                const bgColor = styles.backgroundColor;
                const hasBackground = bgColor && bgColor !== 'rgba(0, 0, 0, 0)' && bgColor !== 'transparent';
                const hasNonWhiteBackground = hasBackground && bgColor !== '#fff' && bgColor !== '#ffffff' && bgColor !== 'rgb(255, 255, 255)';

                // row-label 元素不作为背景提取，因为它们包含需要显示的文本
                const isRowLabel = el.classList.contains('row-label');

                if (hasNonWhiteBackground && !isRowLabel) {{
                    backgroundElements.push({{
                        element: el,
                        rect: rect,
                        styles: styles
                    }});
                }}

                for (const child of el.children) {{
                    extractBackgrounds(child);
                }}
            }}

            // 跳过这些布局容器的类名（但不跳过 row-label，因为它包含需要显示的文本）
            const skipClasses = ['feature-item', 'rd-cell', 'rd-grid'];

            // 第二遍：提取所有文本元素（跳过被背景元素覆盖的）
            function extractTexts(el, parentExtracted) {{
                if (el.tagName === 'SCRIPT' || el.tagName === 'STYLE' || el.tagName === 'BODY' || el.tagName === 'HTML') {{
                    return;
                }}

                const rect = el.getBoundingClientRect();
                if (rect.width === 0 || rect.height === 0) {{
                    return;
                }}

                // 跳过布局容器
                if (skipClasses.some(cls => el.classList.contains(cls))) {{
                    // 继续递归子元素
                    for (const child of el.children) {{
                        extractTexts(child, false);
                    }}
                    return;
                }}

                // 检查是否有文本内容
                const hasText = el.textContent && el.textContent.trim().length > 0;

                // 检查是否只包含文本节点或行内元素
                const hasOnlyTextNodes = Array.from(el.childNodes).every(node =>
                    node.nodeType === Node.TEXT_NODE ||
                    (node.nodeType === Node.ELEMENT_NODE && [
                        'BR', 'B', 'I', 'EM', 'STRONG', 'SPAN', 'A', 'CODE', 'SMALL', 'SUB', 'SUP'
                    ].includes(node.tagName))
                );

                // 检查子元素是否都是行内元素
                const hasOnlyInlineChildren = el.children.length === 0 || Array.from(el.children).every(child =>
                    ['SPAN', 'A', 'STRONG', 'EM', 'B', 'I', 'CODE', 'BR', 'SMALL', 'SUB', 'SUP'].includes(child.tagName)
                );

                // 判断是否应该提取当前元素
                let shouldExtract = false;
                let skipChildren = false;

                // 只提取真正的叶子节点
                if (hasText && el.children.length === 0 && !parentExtracted) {{
                    // 纯文本叶子节点（没有子元素）
                    shouldExtract = true;
                }} else if (el.classList.contains('row-label') && hasText && !parentExtracted) {{
                    // row-label 元素即使有子元素（如 <br>），也要提取整个元素
                    shouldExtract = true;
                }} else if (!parentExtracted && el.children.length > 0) {{
                    // 检查所有子元素是否都是纯文本叶子节点
                    const allChildrenAreLeaves = Array.from(el.children).every(child =>
                        child.children.length === 0 &&  // 子元素没有孙子元素
                        child.textContent && child.textContent.trim().length > 0
                    );

                    if (allChildrenAreLeaves && el.children.length <= 5) {{
                        // 这是一个小型的文本容器，包含多个叶子节点
                        // 提取子元素而不是这个容器
                        for (const child of el.children) {{
                            if (child.textContent && child.textContent.trim().length > 0) {{
                                const childRect = child.getBoundingClientRect();
                                const childStyles = window.getComputedStyle(child);
                                textElements.push({{
                                    element: child,
                                    rect: childRect,
                                    styles: childStyles
                                }});
                            }}
                        }}
                        skipChildren = true;  // 已处理子元素
                    }}
                }}

                if (shouldExtract) {{
                    const styles = window.getComputedStyle(el);

                    textElements.push({{
                        element: el,
                        rect: rect,
                        styles: styles
                    }});
                }}

                // 递归处理子元素
                if (!skipChildren) {{
                    for (const child of el.children) {{
                        extractTexts(child, shouldExtract || parentExtracted);
                    }}
                }}
            }}

            // 执行提取
            for (const child of root.children) {{
                extractBackgrounds(child);
            }}

            for (const child of root.children) {{
                extractTexts(child, false);
            }}

            // 合并结果
            const result = [];

            // 添加背景元素
            for (const bg of backgroundElements) {{
                const relativeX = bg.rect.left - containerRect.left;
                const relativeY = bg.rect.top - containerRect.top;

                result.push({{
                    tagName: bg.element.tagName.toLowerCase(),
                    text: '',
                    x: relativeX,
                    y: relativeY,
                    width: bg.rect.width,
                    height: bg.rect.height,
                    styles: {{
                        backgroundColor: bg.styles.backgroundColor,
                        color: bg.styles.color,
                        fontSize: bg.styles.fontSize,
                        fontWeight: bg.styles.fontWeight,
                        fontFamily: bg.styles.fontFamily,
                        borderRadius: bg.styles.borderRadius,
                        textAlign: bg.styles.textAlign,
                        display: bg.styles.display,
                    }},
                    className: bg.element.className,
                    id: bg.element.id,
                    _isBackground: true
                }});
            }}

            // 添加文本元素
            for (const txt of textElements) {{
                const relativeX = txt.rect.left - containerRect.left;
                const relativeY = txt.rect.top - containerRect.top;

                result.push({{
                    tagName: txt.element.tagName.toLowerCase(),
                    text: txt.element.textContent.trim(),
                    x: relativeX,
                    y: relativeY,
                    width: txt.rect.width,
                    height: txt.rect.height,
                    styles: {{
                        backgroundColor: txt.styles.backgroundColor,
                        color: txt.styles.color,
                        fontSize: txt.styles.fontSize,
                        fontWeight: txt.styles.fontWeight,
                        fontFamily: txt.styles.fontFamily,
                        borderRadius: txt.styles.borderRadius,
                        textAlign: txt.styles.textAlign,
                        display: txt.styles.display,
                    }},
                    className: txt.element.className,
                    id: txt.element.id,
                    _isBackground: false
                }});
            }}

            // 返回结果和根容器信息
            return {{
                elements: result,
                container: {{
                    width: containerRect.width,
                    height: containerRect.height,
                    x: containerRect.left,
                    y: containerRect.top
                }}
            }};
        }}'''

        data = await self.page.evaluate(js_code, selector)
        elements_data = data['elements']
        container_info = data['container']

        logger.info(f"提取了 {len(elements_data)} 个可渲染元素（背景: {sum(1 for e in elements_data if e.get('_isBackground'))}, 文本: {sum(1 for e in elements_data if not e.get('_isBackground'))}），根容器尺寸: {container_info['width']:.1f}x{container_info['height']:.1f}")

        # 将容器信息存储在结果中，供后续使用
        for element in elements_data:
            element['_container'] = container_info

        return elements_data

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
