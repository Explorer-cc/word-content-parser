"""
DOCX内容提取命令行工具
支持从Word文档中提取页眉、页脚、正文、公式、脚注、尾注等内容
"""
import argparse
import sys
from pathlib import Path

from docx_extractor import (
    scan_directory,
    extract_from_files,
    clean_text,
    extract_equations_from_paragraph,
    process_file
)


def parse_arguments():
    """
    解析命令行参数

    Returns:
        解析后的参数命名空间
    """
    parser = argparse.ArgumentParser(
        description="DOCX Content Extractor - Extract content from Word documents",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  # 提取当前目录下所有文件的正文
  python main.py

  # 提取指定目录下的页眉和页脚
  python main.py -d ./documents -p header footer

  # 提取单个文件的公式
  python main.py -f document.docx -p equations

  # 递归扫描目录并提取所有内容
  python main.py -d ./documents -r -p header text equations footer footnotes endnotes

  # 指定输出文件
  python main.py -d ./documents -o output.txt
        """
    )

    parser.add_argument(
        "-d", "--directory",
        type=str,
        help="Directory containing DOCX files to process"
    )

    parser.add_argument(
        "-f", "--file",
        type=str,
        help="Single DOCX file to process"
    )

    parser.add_argument(
        "-p", "--parts",
        nargs="+",
        choices=["header", "footer", "footnotes", "endnotes", "text", "equations"],
        default=["text"],
        help="Content parts to extract (default: text)"
    )

    parser.add_argument(
        "-o", "--output",
        type=str,
        default="output_result.txt",
        help="Output file path (default: output_result.txt)"
    )

    parser.add_argument(
        "-r", "--recursive",
        action="store_true",
        help="Recursively scan subdirectories"
    )

    return parser.parse_args()


def main():
    """主函数"""
    args = parse_arguments()

    # 获取要处理的文件列表
    file_paths = []

    if args.file:
        # 单文件模式
        file_path = Path(args.file)
        if not file_path.exists():
            print(f"Error: File not found: {args.file}", file=sys.stderr)
            sys.exit(1)
        if not file_path.suffix.lower() == ".docx":
            print(f"Error: Not a DOCX file: {args.file}", file=sys.stderr)
            sys.exit(1)
        file_paths.append(str(file_path.resolve()))

    elif args.directory:
        # 目录模式
        try:
            file_paths = scan_directory(args.directory, args.recursive)
        except FileNotFoundError as e:
            print(f"Error: {e}", file=sys.stderr)
            sys.exit(1)

    else:
        # 默认处理当前目录
        try:
            file_paths = scan_directory(".", False)
        except FileNotFoundError as e:
            print(f"Error: {e}", file=sys.stderr)
            sys.exit(1)

    if not file_paths:
        print("No DOCX files found to process.", file=sys.stderr)
        sys.exit(1)

    # 显示处理信息
    print(f"Found {len(file_paths)} file(s) to process")
    print(f"Extracting: {', '.join(args.parts)}")
    print(f"Output: {args.output}")
    print("Processing...")

    # 提取内容
    try:
        result = extract_from_files(file_paths, args.parts, args.output)

        # 统计结果
        success_count = sum(1 for f in result["files"] if f["status"] == "success")
        error_count = len(result["files"]) - success_count

        print(f"\nCompleted!")
        print(f"  Total files: {len(result['files'])}")
        print(f"  Successful: {success_count}")
        if error_count > 0:
            print(f"  Errors: {error_count}")
        print(f"  Output saved to: {Path(args.output).resolve()}")

        # 显示错误文件
        if error_count > 0:
            print("\nFiles with errors:")
            for file_info in result["files"]:
                if file_info["status"] == "error":
                    print(f"  - {file_info['filename']}")

    except Exception as e:
        print(f"\nError: {e}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
