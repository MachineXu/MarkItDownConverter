"""
MarkItDown插件: DOCX内嵌附件提取器

从 DOCX 文件中提取 OLE 内嵌对象（嵌入的 Excel、PDF、Word 等文件），
并使用 markitdown 递归转换为 Markdown。
"""
import os
import sys
import uuid
import struct
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET
from warnings import warn

__plugin_interface_version__ = 1

# 依赖检查
_dependency_exc_info = None
try:
    import olefile
except ImportError:
    _dependency_exc_info = sys.exc_info()

# 文件魔数 → 扩展名映射
MAGIC_SIGNATURES = [
    (b'\x89PNG\r\n\x1a\n', '.png'),
    (b'\xff\xd8\xff', '.jpg'),
    (b'GIF87a', '.gif'),
    (b'GIF89a', '.gif'),
    (b'%PDF', '.pdf'),
    (b'PK\x03\x04', '.zip'),  # 需要进一步判断
    (b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1', '.ole'),  # CFB / 旧版 Office
]

# ZIP 内文件特征 → Office 格式
ZIP_OFFICE_SIGNATURES = [
    ('word/document.xml', '.docx'),
    ('xl/workbook.xml', '.xlsx'),
    ('ppt/presentation.xml', '.pptx'),
]


def guess_file_extension(data: bytes) -> str:
    """根据文件头推测文件扩展名"""
    for sig, ext in MAGIC_SIGNATURES:
        if data[:len(sig)] == sig:
            if ext == '.zip':
                return _guess_zip_type(data)
            return ext
    return '.bin'


def _guess_zip_type(data: bytes) -> str:
    """判断 ZIP 包是否为 Office 文档"""
    try:
        import io
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            names = z.namelist()
            for marker, ext in ZIP_OFFICE_SIGNATURES:
                if marker in names:
                    return ext
            return '.zip'
    except Exception:
        return '.zip'


def extract_ole_native(ole_path: str, output_dir: str) -> list:
    """
    从 OLE 复合文档中提取嵌入的原始文件

    Returns:
        list of (output_path, file_ext) tuples
    """
    results = []
    if not olefile.isOleFile(ole_path):
        return results
    try:
        with olefile.OleFileIO(ole_path) as ole:
            # 尝试 OLE10Native 流（最常见）
            native_stream = '\x01Ole10Native'
            if ole.exists(native_stream):
                data = ole.openstream(native_stream).read()
                extracted = _parse_ole10native(data, output_dir)
                if extracted:
                    results.append(extracted)
                    return results

            # 尝试 Contents 流
            if ole.exists('Contents'):
                data = ole.openstream('Contents').read()
                ext = guess_file_extension(data)
                fname = f"{uuid.uuid4().hex[:12]}{ext}"
                out_path = Path(output_dir) / fname
                out_path.write_bytes(data)
                results.append((out_path, ext))

            # 尝试 Package 流
            if ole.exists('Package'):
                data = ole.openstream('Package').read()
                ext = guess_file_extension(data)
                fname = f"{uuid.uuid4().hex[:12]}{ext}"
                out_path = Path(output_dir) / fname
                out_path.write_bytes(data)
                results.append((out_path, ext))
    except Exception as e:
        warn(f"OLE 文件解析失败 {ole_path}: {e}")

    return results


def _parse_ole10native(data: bytes, output_dir: str):
    """
    解析 OLE10Native 流格式

    格式:
      - 4 bytes: 临时文件名长度 (uint32 LE)
      - N bytes: 临时文件名 (UTF-16LE)
      - 4 bytes: 原始数据长度 (uint32 LE)
      - N bytes: 原始文件数据
    """
    try:
        offset = 0
        temp_name_len = struct.unpack_from('<I', data, offset)[0]
        offset += 4
        # 读取原始文件名（UTF-16LE）
        raw_name = data[offset:offset + temp_name_len * 2].decode('utf-16-le', errors='replace').rstrip('\x00')
        offset += temp_name_len * 2
        # 对齐到 4 字节
        if offset % 4 != 0:
            offset += 4 - (offset % 4)

        data_len = struct.unpack_from('<I', data, offset)[0]
        offset += 4
        file_data = data[offset:offset + data_len]

        ext = guess_file_extension(file_data)
        # 使用原始文件名（去掉扩展名），加 UUID 防冲突
        stem = Path(raw_name).stem if raw_name else uuid.uuid4().hex[:12]
        fname = f"{stem}_{uuid.uuid4().hex[:8]}{ext}"
        out_path = Path(output_dir) / fname
        out_path.write_bytes(file_data)
        return (out_path, ext)
    except Exception as e:
        warn(f"OLE10Native 解析失败: {e}")
        return None


def extract_ole_from_docx(docx_path: str, output_dir: str) -> list:
    """
    从 DOCX 中提取所有 OLE 内嵌对象

    Args:
        docx_path: DOCX 文件路径
        output_dir: 输出目录

    Returns:
        list of (output_path, file_ext, placeholder_id) tuples
    """
    results = []
    output_path = Path(output_dir)

    try:
        with zipfile.ZipFile(docx_path, 'r') as z:
            # 检查是否有 embeddings 目录
            embed_files = [f for f in z.namelist() if 'embeddings' in f and not f.endswith('/')]
            if not embed_files:
                return results

            # 有嵌入文件才创建目录
            output_path.mkdir(parents=True, exist_ok=True)

            # 读取关系文件，建立 rId → 目标路径 映射
            rels_map = {}
            for rels_path in [f for f in z.namelist() if f.endswith('.rels')]:
                try:
                    rels_xml = z.read(rels_path)
                    rels_root = ET.fromstring(rels_xml)
                    ns = {'r': 'http://schemas.openxmlformats.org/package/2006/relationships'}
                    for rel in rels_root.findall('r:Relationship', ns):
                        rels_map[rel.get('Id')] = rel.get('Target')
                except Exception:
                    continue

            # 读取 document.xml 获取 oleObject 的 ProgID
            ole_progids = {}
            if 'word/document.xml' in z.namelist():
                doc_xml = z.read('word/document.xml')
                doc_root = ET.fromstring(doc_xml)
                ole_ns = 'urn:schemas-microsoft-com:office:office'
                r_ns = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
                for ole in doc_root.iter(f'{{{ole_ns}}}OLEObject'):
                    r_id = ole.get(f'{{{r_ns}}}id')
                    prog_id = ole.get('ProgID', '')
                    if r_id and r_id in rels_map:
                        target = rels_map[r_id]
                        ole_progids[target] = prog_id

            # 提取每个 embeddings 文件
            for idx, embed_path in enumerate(embed_files, 1):
                try:
                    ole_data = z.read(embed_path)
                    embed_name = Path(embed_path).stem

                    # 获取 ProgID 用于命名
                    prog_id = ole_progids.get(embed_path, '')
                    type_name = _progid_to_name(prog_id)

                    ole_tmp = output_path / f"_tmp_{embed_name}"
                    ole_tmp.write_bytes(ole_data)

                    # 先尝试作为 OLE 复合文档解析
                    is_ole = False
                    try:
                        extracted = extract_ole_native(str(ole_tmp), str(output_path))
                        if extracted:
                            for orig_path, ext in extracted:
                                # 重命名为有意义的名字
                                old_path = Path(orig_path)
                                new_name = f"{type_name}_{idx}{ext}"
                                new_path = output_path / new_name
                                if old_path.exists():
                                    old_path.rename(new_path)
                                results.append((new_path, ext, f"OLE_{idx}"))
                            is_ole = True
                    except Exception:
                        pass

                    if not is_ole:
                        # 不是 OLE 格式，直接作为内嵌文件保存
                        ext = guess_file_extension(ole_data)
                        fname = f"{type_name}_{idx}{ext}"
                        out_path = output_path / fname
                        out_path.write_bytes(ole_data)
                        results.append((out_path, ext, f"OLE_{idx}"))

                    # 清理临时文件
                    ole_tmp.unlink(missing_ok=True)
                except Exception as e:
                    warn(f"提取 {embed_path} 失败: {e}")

    except Exception as e:
        warn(f"DOCX 解析失败 {docx_path}: {e}")

    return results


def _progid_to_name(prog_id: str) -> str:
    """将 ProgID 映射为可读的名称"""
    mapping = {
        'Excel.Sheet': 'Excel',
        'Excel.Sheet.12': 'Excel',
        'Excel.Sheet.8': 'Excel',
        'Excel.Chart': 'ExcelChart',
        'Word.Document': 'Word',
        'Word.Document.12': 'Word',
        'Word.Document.8': 'Word',
        'PowerPoint.Show': 'PowerPoint',
        'PowerPoint.Show.12': 'PowerPoint',
        'PowerPoint.Slide': 'PowerPoint',
        'Visio.Drawing': 'Visio',
        'Visio.Drawing.11': 'Visio',
        'Visio.Drawing.12': 'Visio',
        'Acrobat.PDF': 'PDF',
        'Acrobat.Document': 'PDF',
        'Package': '附件',
    }
    for key, name in mapping.items():
        if prog_id.startswith(key):
            return name
    return '附件'


def convert_embedded_files(embedded_files: list, output_dir: str, md_converter=None) -> list:
    """
    递归转换内嵌文件为 Markdown，并处理嵌套的图片和附件

    Args:
        embedded_files: list of (file_path, ext, placeholder_id) tuples
        output_dir: 输出目录
        md_converter: MarkItDown 实例（可选）

    Returns:
        list of (original_path, markdown_path_or_link, ext, placeholder_id) tuples
    """
    if md_converter is None:
        from markitdown import MarkItDown
        md_converter = MarkItDown()

    results = []
    output_path = Path(output_dir)

    for file_path, ext, placeholder_id in embedded_files:
        file_path = Path(file_path)
        try:
            if ext in ('.docx', '.xlsx', '.pptx', '.pdf'):
                md_stem = file_path.stem
                # 嵌套图片目录
                img_dir = output_path / f"{md_stem}_docx_images"
                result = md_converter.convert(str(file_path), image_output_dir=str(img_dir))

                # 嵌套内嵌附件
                nested_embed_dir = output_path / f"{md_stem}_embeddings"
                nested = extract_ole_from_docx(str(file_path), str(nested_embed_dir))
                if nested:
                    nested_converted = convert_embedded_files(nested, str(nested_embed_dir), md_converter)
                    nested_refs = generate_embedded_refs(nested_converted, str(nested_embed_dir))
                    result.markdown += nested_refs

                md_name = f"{md_stem}.md"
                md_out = output_path / md_name
                md_out.write_text(result.markdown, encoding='utf-8')
                results.append((file_path, md_out, ext, placeholder_id))
            else:
                # 不支持转换的格式，直接保留文件链接
                results.append((file_path, file_path, ext, placeholder_id))
        except Exception as e:
            warn(f"内嵌文件转换失败 {file_path.name}: {e}")
            results.append((file_path, file_path, ext, placeholder_id))

    return results


def generate_embedded_refs(converted_files: list, embed_dir: str) -> str:
    """
    生成内嵌附件的 Markdown 引用文本

    Args:
        converted_files: list of (original_path, output_path, ext, placeholder_id) tuples
        embed_dir: 附件目录（用于计算相对路径）

    Returns:
        markdown 引用文本
    """
    if not converted_files:
        return ""

    lines = []

    for orig_path, out_path, ext, placeholder_id in converted_files:
        out_path = Path(out_path)
        # 计算相对路径，统一使用 /
        try:
            rel_path = str(out_path.relative_to(Path(embed_dir).parent)).replace('\\', '/')
        except ValueError:
            rel_path = out_path.name

        # 图标
        icon_map = {
            '.docx': '📄', '.xlsx': '📊', '.pptx': '📽️',
            '.pdf': '📕', '.zip': '📦', '.png': '🖼️',
            '.jpg': '🖼️', '.gif': '🖼️',
        }
        icon = icon_map.get(ext, '📎')

        if ext in ('.docx', '.xlsx', '.pptx', '.pdf'):
            lines.append(f"- {icon} [{out_path.stem}]({rel_path})")
        else:
            lines.append(f"- {icon} [{orig_path.name}]({rel_path})")

    lines.append("")
    return "\n".join(lines)
