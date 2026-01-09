"""
HTML to PPTX Converter - 命令行接口

使用方法：
    python -m html2pptx.cli input.html output.pptx [options]
"""

import argparse
import sys
from pathlib import Path

from . import convert_html_to_pptx


def main():
    parser = argparse.ArgumentParser(
        description='将 HTML 文件转换为 PowerPoint (PPTX) 格式',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog='''
示例:
  %(prog)s input.html output.pptx
  %(prog)s input.html output.pptx --width 16 --height 9
  %(prog)s input.html output.pptx --advanced
  %(prog)s input.html output.pptx --slide-size 16:9
        '''
    )

    parser.add_argument(
        'input',
        help='输入的 HTML 文件路径'
    )

    parser.add_argument(
        'output',
        help='输出的 PPTX 文件路径'
    )

    parser.add_argument(
        '-w', '--width',
        type=float,
        default=14,
        help='幻灯片宽度（英寸），默认 14'
    )

    parser.add_argument(
        '--height',
        type=float,
        default=9,
        help='幻灯片高度（英寸），默认 9'
    )

    parser.add_argument(
        '--slide-size',
        choices=['4:3', '16:9', '16:10', 'A4', 'letter'],
        help='预设的幻灯片尺寸（会覆盖 --width 和 --height）'
    )

    parser.add_argument(
        '-v', '--verbose',
        action='store_true',
        help='显示详细输出'
    )

    args = parser.parse_args()

    # 验证输入文件
    input_path = Path(args.input)
    if not input_path.exists():
        print(f'错误: 输入文件不存在: {args.input}', file=sys.stderr)
        sys.exit(1)

    if not input_path.suffix.lower() in ['.html', '.htm']:
        print(f'警告: 输入文件可能不是 HTML 文件: {args.input}')

    # 处理预设尺寸
    if args.slide_size:
        size_map = {
            '4:3': (10, 7.5),
            '16:9': (14, 7.875),
            '16:10': (14, 8.75),
            'A4': (11.69, 8.27),
            'letter': (10, 7.5),
        }
        args.width, args.height = size_map[args.slide_size]

    # 确保输出目录存在
    output_path = Path(args.output)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    # 执行转换
    if args.verbose:
        print(f'输入文件: {input_path}')
        print(f'输出文件: {output_path}')
        print(f'幻灯片尺寸: {args.width}" x {args.height}"')
        print()

    try:
        convert_html_to_pptx(
            str(input_path),
            str(output_path),
            slide_width=args.width,
            slide_height=args.height
        )
    except Exception as e:
        print(f'错误: 转换失败 - {e}', file=sys.stderr)
        if args.verbose:
            import traceback
            traceback.print_exc()
        sys.exit(1)


if __name__ == '__main__':
    main()
