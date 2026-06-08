"""
MarkItDown插件: DOCX图片提取器

使用mammoth自定义图片转换器，确保图片位置完全正确
同时支持数学公式的正确转换
"""
import io
import os
import sys
import uuid
from pathlib import Path
from typing import BinaryIO, Any
from warnings import warn

from markitdown import (
    MarkItDown,
    DocumentConverter,
    DocumentConverterResult,
    StreamInfo,
)

__plugin_interface_version__ = 1

# 尝试导入依赖
_dependency_exc_info = None
try:
    import mammoth
    from markdownify import markdownify
    from markitdown.converter_utils.docx.pre_process import pre_process_docx
except ImportError:
    _dependency_exc_info = sys.exc_info()

ACCEPTED_MIME_TYPE_PREFIXES = [
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
]

ACCEPTED_FILE_EXTENSIONS = [".docx"]


def register_converters(markitdown: MarkItDown, **kwargs):
    """
    注册图片提取的DOCX转换器
    
    优先级说明：
    - markitdown 使用升序排序，优先级低的先被尝试
    - markitdown 的内置 DocxConverter 优先级为 0.0
    - 我们设置为 -1.0，使其在标准转换器之前被尝试
    """
    # 优先级设为 -1.0，使其在标准DOCX转换器(0.0)之前被尝试
    markitdown.register_converter(
        DocxImageExtractorConverter(),
        priority=-1.0
    )


class DocxImageExtractorConverter(DocumentConverter):
    """
    将DOCX文件转换为Markdown，同时提取图片到目录中
    使用mammoth的自定义图片转换器确保图片位置正确
    """

    def __init__(self):
        super().__init__()

    def accepts(
        self,
        file_stream: BinaryIO,
        stream_info: StreamInfo,
        **kwargs: Any,
    ) -> bool:
        """检查是否是DOCX文件"""
        mimetype = (stream_info.mimetype or "").lower()
        extension = (stream_info.extension or "").lower()

        # 如果extension为空，尝试从filename提取
        if not extension and stream_info.filename:
            import os
            extension = os.path.splitext(stream_info.filename.lower())[1]

        if extension in ACCEPTED_FILE_EXTENSIONS:
            return True

        for prefix in ACCEPTED_MIME_TYPE_PREFIXES:
            if mimetype.startswith(prefix):
                return True

        return False

    def convert(
        self,
        file_stream: BinaryIO,
        stream_info: StreamInfo,
        **kwargs: Any,
    ) -> DocumentConverterResult:
        """转换DOCX文件并提取图片"""

        # 检查依赖
        if _dependency_exc_info is not None:
            raise ImportError(
                "缺少必需的依赖包。请安装: pip install mammoth markdownify"
            ) from _dependency_exc_info[1]

        # 获取配置
        image_dir = kwargs.get("image_output_dir", "docx_images")
        # 统一使用 / 路径分隔符
        image_dir = image_dir.replace('\\', '/')
        # 图片src使用相对于md文件的路径（取最后一级目录名）
        src_dir = Path(image_dir).name
        
        # 获取文件基础名称
        base_name = self._get_base_name(stream_info)
        
        # 创建图片输出目录
        image_output_path = Path(image_dir)
        image_output_path.mkdir(parents=True, exist_ok=True)
        
        # 图片计数器和保存列表
        image_counter = {'count': 0}
        saved_images = []
        
        def convert_image(image):
            """
            自定义图片转换函数
            mammoth会对每个图片调用这个函数
            """
            try:
                image_counter['count'] += 1
                img_index = image_counter['count']

                # 读取图片数据
                with image.open() as image_file:
                    image_bytes = image_file.read()
                
                # 跳过空图片
                if len(image_bytes) == 0:
                    warn(f"跳过空图片 (index {img_index})")
                    return {}
                
                # 确定文件扩展名
                content_type = image.content_type or 'image/png'
                ext_map = {
                    'image/png': '.png',
                    'image/jpeg': '.jpg',
                    'image/jpg': '.jpg',
                    'image/gif': '.gif',
                    'image/bmp': '.bmp',
                    'image/tiff': '.tiff',
                }
                ext = ext_map.get(content_type, '.png')
                
                # 生成唯一文件名（使用UUID确保唯一性）
                unique_id = uuid.uuid4().hex[:12]  # 使用12位UUID
                filename = f"{base_name}_image{img_index}_{unique_id}{ext}"
                filepath = image_output_path / filename
                
                # 保存图片
                with open(filepath, 'wb') as f:
                    f.write(image_bytes)
                
                saved_images.append(filename)
                
                # 返回图片src（支持从环境变量读取图片服务器host）
                image_host = os.environ.get('IMAGE_SERVER_HOST', '').strip()
                if image_host:
                    # 确保host不以/结尾
                    image_host = image_host.rstrip('/')
                    src = f"{image_host}/{src_dir}/{filename}"
                else:
                    # 使用相对路径（相对于md文件）
                    src = f"{src_dir}/{filename}"
                
                return {
                    "src": src
                }
                
            except Exception as e:
                warn(f"图片 {img_index} 处理失败: {e}")
                # 返回空，但不中断处理
                return {}
        
        # 预处理公式（OMML → LaTeX）
        file_stream.seek(0)
        try:
            preprocessed_stream = pre_process_docx(file_stream)
        except Exception:
            file_stream.seek(0)
            preprocessed_stream = file_stream

        # 预处理 OLE 对象
        ole_placeholders = {}
        try:
            preprocessed_stream.seek(0)
            ole_placeholders = self._inject_ole_placeholders(preprocessed_stream)
            preprocessed_stream.seek(0)
        except Exception:
            preprocessed_stream.seek(0)

        # 使用mammoth转换，指定自定义图片转换器
        result = mammoth.convert_to_html(
            preprocessed_stream,
            convert_image=mammoth.images.img_element(convert_image),
            # 不忽略空段落，保留更多结构
            ignore_empty_paragraphs=False
        )
        html_content = result.value

        # 替换 OLE 占位符为 Markdown 链接标记
        if ole_placeholders:
            for placeholder_id, info in ole_placeholders.items():
                html_content = html_content.replace(
                    f'__OLE_PLACEHOLDER_{placeholder_id}__',
                    f'<p><a href="__OLE_LINK_{placeholder_id}__">{info["type_name"]}</a></p>'
                )

        # 预处理HTML：将只包含图片的表格转换为段落
        # 因为markdownify会丢弃表格中的图片
        html_content = self._extract_images_from_tables(html_content)

        # 转换HTML为Markdown
        markdown_content = markdownify(html_content)

        return DocumentConverterResult(
            markdown=markdown_content,
            title=None,
        )

    def _inject_ole_placeholders(self, docx_stream) -> dict:
        """
        在 DOCX XML 中查找 OLEObject，在其父段落注入占位符文本，
        并移除 OLEObject 元素，防止 mammoth 报警。

        Returns:
            dict: {placeholder_id: {type_name: str}}
        """
        import zipfile, io
        from xml.etree import ElementTree as ET

        placeholders = {}
        try:
            data = docx_stream.read()
            with zipfile.ZipFile(io.BytesIO(data), 'r') as z:
                if 'word/document.xml' not in z.namelist():
                    return placeholders

                doc_xml = z.read('word/document.xml')
                root = ET.fromstring(doc_xml)

                w_ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
                ole_ns = 'urn:schemas-microsoft-com:office:office'

                # 查找所有 OLEObject
                ole_list = list(root.iter(f'{{{ole_ns}}}OLEObject'))
                if not ole_list:
                    return placeholders

                # 构建父节点映射
                parent_map = {c: p for p in root.iter() for c in p}

                for idx, ole_elem in enumerate(ole_list, 1):
                    placeholder_id = f"OLE_{idx}"
                    prog_id = ole_elem.get('ProgID', '')
                    type_name = self._progid_to_name(prog_id)
                    placeholders[placeholder_id] = {'type_name': type_name}

                    # 向上找到父段落 <w:p>
                    cur = ole_elem
                    while cur is not None:
                        if cur.tag == f'{{{w_ns}}}p':
                            # 在段落末尾添加占位符文本
                            run = ET.SubElement(cur, f'{{{w_ns}}}r')
                            t = ET.SubElement(run, f'{{{w_ns}}}t')
                            t.text = f' __OLE_PLACEHOLDER_{placeholder_id}__ '
                            t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
                            break
                        cur = parent_map.get(cur)

                    # 移除 OLEObject 元素，防止 mammoth 报警
                    parent = parent_map.get(ole_elem)
                    if parent is not None:
                        parent.remove(ole_elem)

                modified_xml = ET.tostring(root, xml_declaration=True, encoding='UTF-8')

            # 重新打包 DOCX
            output = io.BytesIO()
            with zipfile.ZipFile(io.BytesIO(data), 'r') as zin:
                with zipfile.ZipFile(output, 'w', zipfile.ZIP_DEFLATED) as zout:
                    for item in zin.infolist():
                        if item.filename == 'word/document.xml':
                            zout.writestr(item, modified_xml)
                        else:
                            zout.writestr(item, zin.read(item.filename))

            output.seek(0)
            docx_stream.truncate(0)
            docx_stream.write(output.read())
            docx_stream.seek(0)

        except Exception:
            pass

        return placeholders

    def _progid_to_name(self, prog_id: str) -> str:
        """将 ProgID 映射为可读的名称"""
        mapping = {
            'Excel.Sheet': 'Excel',
            'Excel.Sheet.12': 'Excel',
            'Word.Document': 'Word',
            'Word.Document.12': 'Word',
            'PowerPoint.Show': 'PowerPoint',
            'PowerPoint.Show.12': 'PowerPoint',
            'Visio.Drawing': 'Visio',
            'Visio.Drawing.11': 'Visio',
            'Acrobat.PDF': 'PDF',
            'Package': '附件',
        }
        for key, name in mapping.items():
            if prog_id.startswith(key):
                return name
        return '附件'

    def _get_base_name(self, stream_info: StreamInfo) -> str:
        """获取文件的基础名称（不含扩展名）"""
        if stream_info.filename:
            return Path(stream_info.filename).stem
        elif stream_info.local_path:
            return Path(stream_info.local_path).stem
        else:
            return "document"
    
    def _extract_images_from_tables(self, html_content: str) -> str:
        """
        预处理HTML：将表格中的 <img> 标签替换为 Markdown 图片语法
        这样 markdownify 会保留图片引用在原始单元格位置
        """
        try:
            from bs4 import BeautifulSoup

            soup = BeautifulSoup(html_content, 'html.parser')

            for table in soup.find_all('table'):
                for img in table.find_all('img'):
                    src = img.get('src', '')
                    alt = img.get('alt', '')
                    # 替换为 Markdown 图片语法文本节点
                    md_img = f"![{alt}]({src})"
                    img.replace_with(md_img)

            return str(soup)

        except Exception as e:
            warn(f"处理表格中的图片时出错: {e}")
            return html_content
