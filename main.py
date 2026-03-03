import argparse
import sys
from pathlib import Path
from docx import Document


def strip_chapter_number(title: str) -> str:
    """去除章节编号前缀，支持中文和数字编号"""
    import re
    # 匹配模式: 第x章、第x节、x.、x) 等
    patterns = [
        r'^第[一二三四五六七八九十百千0-9ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+[章节]',
        r'^[0-9]+[\.．)）]',
        r'^[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+[\.．)）]',
    ]
    for pattern in patterns:
        title = re.sub(pattern, '', title)
    return title.strip()


def read_sorted_toc(txt_path: Path) -> list[str]:
    """读取txt文件并排序"""
    with open(txt_path, 'r', encoding='utf-8') as f:
        lines = [line.strip() for line in f if line.strip()]
    return sorted(lines)


def diff_tocs(left_lines: list[str], right_lines: list[str]) -> None:
    """显示两个目录的差异，类似diff格式"""
    left_set = set(left_lines)
    right_set = set(right_lines)

    only_left = left_set - right_set  # 只在左边
    only_right = right_set - left_set  # 只在右边
    common = left_set & right_set  # 两者都有

    print("\n=== 差异比对结果 ===\n")

    if only_left:
        print(f"--- 仅在左侧 ({len(only_left)} 项) ---")
        for line in sorted(only_left):
            print(f"  < {line}")
        print()

    if only_right:
        print(f"+++ 仅在右侧 ({len(only_right)} 项) +++")
        for line in sorted(only_right):
            print(f"  > {line}")
        print()

    if common:
        print(f"=== 两者相同 ({len(common)} 项) ===")
        for line in sorted(common)[:10]:
            print(f"    {line}")
        if len(common) > 10:
            print(f"    ... 还有 {len(common) - 10} 项")
        print()

    # 汇总
    print("--- 汇总 ---")
    print(f"左侧独有: {len(only_left)}")
    print(f"右侧独有: {len(only_right)}")
    print(f"双方共有: {len(common)}")


def extract_toc(docx_path: Path) -> list[tuple[int, str]]:
    """从 Word 文档提取目录，返回 (级别, 标题) 列表"""
    doc = Document(docx_path)
    toc = []
    for para in doc.paragraphs:
        style = para.style
        if style and style.name.startswith('Heading'):
            level = int(style.name.split()[-1])
            text = strip_chapter_number(para.text.strip())
            if text:
                toc.append((level, text))
    return toc


def extract_tocs_from_dir(dir_path: Path) -> list[tuple[int, str]]:
    """遍历文件夹，提取所有docx文件的目录"""
    all_tocs = []
    for docx_path in sorted(dir_path.glob("*.docx")):
        toc = extract_toc(docx_path)
        all_tocs.extend(toc)
    return all_tocs


def save_toc(toc: list[tuple[int, str]], output_path: Path):
    """保存目录为纯文本"""
    with open(output_path, 'w', encoding='utf-8') as f:
        for level, title in toc:
            f.write(f"{title}\n")


def main():
    parser = argparse.ArgumentParser(description='从 Word 文档提取目录')
    subparsers = parser.add_subparsers(dest='command', help='可用的子命令')

    # 提取目录命令
    extract_parser = subparsers.add_parser('extract', help='提取目录')
    extract_parser.add_argument('input', nargs='?', help='输入 .docx 文件路径或文件夹路径')
    extract_parser.add_argument('-d', '--dir', help='输入文件夹路径，处理所有.docx文件')
    extract_parser.add_argument('-o', '--output', help='输出 .txt 文件路径')

    # diff 命令
    diff_parser = subparsers.add_parser('diff', help='比对两个目录文件的差异')
    diff_parser.add_argument('left', help='左侧目录文件 (.txt)')
    diff_parser.add_argument('right', help='右侧目录文件 (.txt)')

    args = parser.parse_args()

    if args.command == 'diff':
        left_path = Path(args.left)
        right_path = Path(args.right)

        if not left_path.exists():
            print(f"错误: 文件不存在: {left_path}")
            sys.exit(1)
        if not right_path.exists():
            print(f"错误: 文件不存在: {right_path}")
            sys.exit(1)

        left_lines = read_sorted_toc(left_path)
        right_lines = read_sorted_toc(right_path)
        diff_tocs(left_lines, right_lines)

    elif args.command == 'extract' or getattr(args, 'input', None):
        input_arg = getattr(args, 'input', None)
        dir_arg = args.dir
        output_arg = args.output

        if dir_arg:
            # 文件夹模式
            dir_path = Path(dir_arg)
            if not dir_path.exists() or not dir_path.is_dir():
                print(f"错误: 文件夹不存在: {dir_path}")
                sys.exit(1)

            output_path = Path(output_arg) if output_arg else Path("toc.txt")
            toc = extract_tocs_from_dir(dir_path)
            save_toc(toc, output_path)
            print(f"目录已保存至: {output_path}")
        elif input_arg:
            # 单文件模式
            input_path = Path(input_arg)
            if not input_path.exists():
                print(f"错误: 文件不存在: {input_path}")
                sys.exit(1)

            output_path = Path(output_arg) if output_arg else input_path.with_suffix('.toc.txt')

            toc = extract_toc(input_path)
            save_toc(toc, output_path)
            print(f"目录已保存至: {output_path}")
        else:
            parser.print_help()
    else:
        parser.print_help()


if __name__ == "__main__":
    main()
