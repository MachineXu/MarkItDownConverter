#!/usr/bin/env python3
"""
MarkItDown 文件转换器 - 主程序
支持: Excel(.xlsx), Word(.docx), PPT(.pptx), PDF(.pdf)
"""

import sys
import os
import argparse
from pathlib import Path
from typing import List, Optional
import traceback

# PyInstaller 下确保能找到本地插件
if getattr(sys, 'frozen', False):
    plugins_dir = Path(sys._MEIPASS) / 'plugins'
    if plugins_dir.exists():
        sys.path.insert(0, str(plugins_dir.parent))

def check_and_install_markitdown():
    """检查并安装 markitdown（在虚拟环境中通常已安装）"""
    try:
        from markitdown import MarkItDown
        return MarkItDown
    except ImportError:
        print("错误: 请在虚拟环境中安装依赖")
        print("运行: uv pip install -e .")
        sys.exit(1)

def convert_file(file_path: str, output_dir: Optional[str] = None) -> bool:
    """
    转换单个文件为 Markdown
    
    Args:
        file_path: 输入文件路径
        output_dir: 输出目录（默认为文件所在目录）
    
    Returns:
        bool: 转换是否成功
    """
    try:
        path = Path(file_path)
        if not path.exists():
            print(f"ERROR 文件不存在: {file_path}")
            return False

        # 检查文件格式
        valid_extensions = {'.docx', '.xlsx', '.pptx', '.pdf'}
        if path.suffix.lower() not in valid_extensions:
            print(f"ERROR 不支持的文件格式: {path.suffix}")
            print(f"  支持格式: {', '.join(valid_extensions)}")
            return False
        
        # 准备输出路径
        if output_dir:
            output_path = Path(output_dir) / f"{path.stem}.md"
        else:
            output_path = path.parent / f"{path.stem}.md"
        
        print(f"正在转换: {path.name}")

        # 导入并初始化转换器
        MarkItDown = check_and_install_markitdown()
        is_docx = path.suffix.lower() == '.docx'

        if is_docx:
            # DOCX：手动注册本地图片提取插件
            try:
                from plugins.docx_image_plugin import DocxImageExtractorConverter
                md_converter = MarkItDown(enable_plugins=False)
                md_converter.register_converter(DocxImageExtractorConverter(), priority=-1.0)
            except ImportError:
                print(f"WARNING DOCX图片提取插件未安装，使用默认转换器")
                md_converter = MarkItDown()
            image_dir = f"{path.stem}_docx_images"
            result = md_converter.convert(str(path), image_output_dir=image_dir)

            # 提取内嵌附件（OLE对象）
            try:
                from plugins.embedded_attachment_plugin import (
                    extract_ole_from_docx,
                    convert_embedded_files,
                )
                embed_dir = f"{path.stem}_embeddings"
                embedded = extract_ole_from_docx(str(path), embed_dir)
                if embedded:
                    converted = convert_embedded_files(embedded, embed_dir, md_converter)
                    # 替换原位 OLE 链接占位符为实际路径
                    for orig_path, out_path, ext, placeholder_id in converted:
                        out_path = Path(out_path)
                        try:
                            rel_path = str(out_path.relative_to(path.parent)).replace('\\', '/')
                        except ValueError:
                            rel_path = out_path.name
                        result.markdown = result.markdown.replace(
                            f'__OLE_LINK_{placeholder_id}__', rel_path
                        )
            except ImportError:
                pass
        else:
            md_converter = MarkItDown()
            result = md_converter.convert(str(path))

        # 保存结果
        output_path.write_text(result.markdown, encoding='utf-8')
        
        print(f"OK 转换成功: {output_path}")
        print(f"  字符数: {len(result.text_content)}")
        return True

    except Exception as e:
        print(f"ERROR 转换失败: {str(e)}")
        if "--debug" in sys.argv:
            traceback.print_exc()
        return False

def batch_convert(files: List[str], output_dir: Optional[str] = None):
    """批量转换文件"""
    successful = 0
    total = len(files)
    
    print(f"\n开始批量转换 ({total} 个文件)")
    print("=" * 50)
    
    for i, file_path in enumerate(files, 1):
        print(f"\n[{i}/{total}] ", end="")
        if convert_file(file_path, output_dir):
            successful += 1
    
    print("\n" + "=" * 50)
    print(f"转换完成: {successful}/{total} 成功")
    
    if successful < total:
        print("提示: 失败的转换可能是由于文件损坏或不支持的内容")

def interactive_mode():
    """交互式模式"""
    print("=" * 50)
    print("MarkItDown 文件转换器")
    print("支持格式: .docx, .xlsx, .pptx, .pdf")
    print("=" * 50)
    
    while True:
        print("\n请选择操作:")
        print("1. 转换单个文件")
        print("2. 转换多个文件")
        print("3. 指定输出目录")
        print("4. 退出")
        
        choice = input("\n请输入选项 (1-4): ").strip()
        
        if choice == "1":
            file_path = input("请输入文件路径: ").strip('"').strip("'")
            if file_path and Path(file_path).exists():
                convert_file(file_path)
            else:
                print("文件不存在或路径无效")
        
        elif choice == "2":
            files_input = input("请输入文件路径(用空格分隔): ").strip('"').strip("'")
            files = [f.strip() for f in files_input.split() if f.strip()]
            valid_files = []
            for f in files:
                if Path(f).exists():
                    valid_files.append(f)
                else:
                    print(f"警告: 文件不存在 - {f}")
            
            if valid_files:
                batch_convert(valid_files)
            else:
                print("没有有效的文件可转换")
        
        elif choice == "3":
            output_dir = input("请输入输出目录: ").strip('"').strip("'")
            if output_dir and Path(output_dir).exists():
                print(f"输出目录已设置为: {output_dir}")
                # 这里可以保存到全局变量
            else:
                print("目录不存在")
        
        elif choice == "4":
            print("感谢使用，再见！")
            break
        
        else:
            print("无效选项，请重新输入")

def main():
    """主函数"""
    parser = argparse.ArgumentParser(
        description="MarkItDown 文件转换器 - 将 Office 和 PDF 转换为 Markdown",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
使用示例:
  %(prog)s document.docx           # 转换单个文件
  %(prog)s file1.pdf file2.pptx    # 转换多个文件
  %(prog)s -o ./output *.docx      # 指定输出目录
  %(prog)s --interactive           # 交互式模式
  %(prog)s --debug                 # 调试模式
        """
    )
    
    parser.add_argument(
        "files", 
        nargs="*",
        help="要转换的文件路径"
    )
    
    parser.add_argument(
        "-o", "--output",
        help="输出目录"
    )
    
    parser.add_argument(
        "-i", "--interactive",
        action="store_true",
        help="进入交互式模式"
    )
    
    parser.add_argument(
        "--debug",
        action="store_true",
        help="启用调试输出"
    )
    
    args = parser.parse_args()
    
    try:
        # 检查并安装 markitdown
        check_and_install_markitdown()
        
        if args.interactive or not args.files:
            interactive_mode()
        else:
            if len(args.files) == 1:
                convert_file(args.files[0], args.output)
            else:
                batch_convert(args.files, args.output)
                
    except KeyboardInterrupt:
        print("\n\n程序被用户中断")
        sys.exit(0)
    except Exception as e:
        print(f"\n程序出错: {str(e)}")
        if args.debug:
            traceback.print_exc()
        sys.exit(1)

if __name__ == "__main__":
    main()
