---
name: markitdown-converter
description: 当需要将Office文档（Word/Excel/PPT/PDF）转为Markdown格式供LLM处理时使用，支持图片提取和内嵌附件递归转换
---

# MarkItDownConverter.exe

将 Office 文档（DOCX、XLSX、PPTX、PDF）转换为 Markdown 格式的 CLI 工具，支持图片提取和内嵌附件递归转换。

## 使用时机

| 场景 | 说明 |
|------|------|
| 需要将 Word/Excel/PPT/PDF 转为 Markdown 供 LLM 处理 | 文档内容结构化提取 |
| DOCX 文档含图片，需要提取为独立文件而非 base64 | 避免 Markdown 文件过大 |
| DOCX 文档含内嵌附件（嵌入的 Excel、Word 等） | 递归提取并转换为 Markdown |
| 批量转换多个 Office 文件 | 支持通配符批量处理 |

## 使用方法

```bash
# 转换单个文件
MarkItDownConverter.exe document.docx

# 转换多个文件
MarkItDownConverter.exe file1.docx file2.pdf

# 批量转换
MarkItDownConverter.exe *.docx

# 指定输出目录
MarkItDownConverter.exe -o ./output document.docx
```

## 输出结构

### DOCX 转换

```
document.md                          ← 转换结果
document_docx_images/                ← 提取的图片
├── document_image1_a1b2c3d4e5f6.png
└── document_image2_f6e5d4c3b2a1.jpg
document_embeddings/                 ← 内嵌附件（仅当有嵌入时创建）
├── Excel_1.xlsx.md                  ← 内嵌 Excel 的转换结果
├── Excel_1_docx_images/             ← 内嵌 Excel 的图片
└── Excel_1_embeddings/              ← 内嵌 Excel 的内嵌附件（递归）
    └── ...
```

### 其他格式

```
data.xlsx → data.md
slides.pptx → slides.md
report.pdf → report.md
```

## 支持格式

| 格式 | 扩展名 | 说明 |
|------|--------|------|
| Word | `.docx` | 支持图片提取、内嵌附件、公式转换 |
| Excel | `.xlsx` | 表格转 Markdown 表格 |
| PowerPoint | `.pptx` | 幻灯片文本提取 |
| PDF | `.pdf` | PDF 文本提取 |

## 内嵌附件

DOCX 中的 OLE 嵌入对象（如嵌入的 Excel 表格、Word 文档）会被自动提取并递归转换：

- 内嵌文件保存在 `{文档名}_embeddings/` 目录
- 可转换的格式（DOCX/XLSX/PPTX/PDF）会转为 `.md`
- 内嵌文件的图片保存在 `{文件名}_docx_images/` 目录
- 多层嵌套递归处理
- 引用链接出现在文档中的原始位置
