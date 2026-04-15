# -*- coding: utf-8 -*-
from docx import Document
from docx.shared import Pt, Cm, RGBColor, Inches
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ROW_HEIGHT_RULE
from docx.enum.section import WD_SECTION
from typing import Dict, Any, List, Tuple, Literal, Optional
from pydantic import BaseModel, Field, field_validator, ConfigDict
from enum import Enum
import logging
from pathlib import Path
import platform

# 配置日志
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)


# 1. 增强的文档元素类型
class DocElementType(str, Enum):
    TITLE = "title"
    HEADING1 = "heading1"
    HEADING2 = "heading2"
    HEADING3 = "heading3"
    BODY = "body"
    TABLE = "table"
    IMAGE = "image"
    PAGE_BREAK = "page_break"
    LIST = "list"


# 2. 增强的样式模型
class FontStyle(BaseModel):
    model_config = ConfigDict(validate_default=True)

    name: str = "宋体"
    size: int = Field(default=12, ge=8, le=72)
    color: Tuple[int, int, int] = (0, 0, 0)
    bold: bool = False
    italic: bool = False
    underline: bool = False
    highlight: Optional[Tuple[int, int, int]] = None

    @field_validator('color', 'highlight')
    @classmethod
    def validate_color(cls, v):
        if v is not None:
            for val in v:
                if not 0 <= val <= 255:
                    raise ValueError("RGB值必须在0-255范围内")
        return v

    def apply_to_run(self, run):
        run.font.name = self.name
        run.font.size = Pt(self.size)
        run.font.color.rgb = RGBColor(*self.color)
        run.bold = self.bold
        run.italic = self.italic
        run.underline = self.underline
        if self.highlight:
            run.font.highlight_color = self._get_highlight_color(self.highlight)

    @staticmethod
    def _get_highlight_color(rgb: Tuple[int, int, int]):
        colors = {
            (255, 255, 0): 7,  # 黄色
            (0, 255, 0): 4,  # 亮绿色
            (255, 0, 0): 6  # 红色
        }
        return colors.get(rgb, 0)


class ParagraphStyle(BaseModel):
    alignment: WD_PARAGRAPH_ALIGNMENT = WD_PARAGRAPH_ALIGNMENT.LEFT
    line_spacing: float = Field(default=1.5, gt=0)
    space_before: float = Field(default=0, ge=0)
    space_after: float = Field(default=0, ge=0)
    first_line_indent: float = Field(default=0, ge=0)
    keep_with_next: bool = False
    keep_together: bool = True

    def apply_to_paragraph(self, paragraph):
        paragraph.alignment = self.alignment
        paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        paragraph.paragraph_format.line_spacing = self.line_spacing
        paragraph.paragraph_format.space_before = Pt(self.space_before)
        paragraph.paragraph_format.space_after = Pt(self.space_after)
        paragraph.paragraph_format.first_line_indent = Cm(self.first_line_indent)
        paragraph.paragraph_format.keep_with_next = self.keep_with_next
        paragraph.paragraph_format.keep_together = self.keep_together


class TableStyle(BaseModel):
    alignment: WD_TABLE_ALIGNMENT = WD_TABLE_ALIGNMENT.CENTER
    width: float = Field(default=15.0, gt=0)
    row_height: float = Field(default=0.8, gt=0)
    header: bool = True
    borders: Dict[str, bool] = {
        "top": True, "right": True, "bottom": True,
        "left": True, "inside_h": True, "inside_v": True
    }
    font_style: FontStyle = FontStyle()

    def apply_to_table(self, table):
        table.alignment = self.alignment
        table.width = Cm(self.width)

        for row in table.rows:
            row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
            row.height = Cm(self.row_height)

            for cell in row.cells:
                if not cell.paragraphs:
                    # 确保单元格有段落
                    paragraph = cell.add_paragraph()
                    run = paragraph.add_run("")
                    self.font_style.apply_to_run(run)
                else:
                    for paragraph in cell.paragraphs:
                        if paragraph.runs:
                            self.font_style.apply_to_run(paragraph.runs[0])
                        else:
                            run = paragraph.add_run("")
                            self.font_style.apply_to_run(run)


# 3. 文档元素模型
class DocumentElement(BaseModel):
    model_config = ConfigDict(validate_default=True)

    type: DocElementType
    text: Optional[str] = None
    table_data: Optional[List[List[str]]] = None
    image_path: Optional[str] = None
    image_width: Optional[float] = None
    list_items: Optional[List[str]] = None
    style_override: Optional[Dict[str, Any]] = None

    @field_validator('table_data')
    @classmethod
    def validate_table_data(cls, v, info):
        if info.data['type'] == DocElementType.TABLE and v is None:
            raise ValueError("表格类型必须提供table_data")
        if v is not None:
            if not all(isinstance(row, list) for row in v):
                raise ValueError("table_data必须是二维列表")
            if len(v) > 0 and not all(len(row) == len(v[0]) for row in v):
                raise ValueError("表格每行列数必须一致")
        return v

    @field_validator('image_path')
    @classmethod
    def validate_image_path(cls, v, info):
        if info.data['type'] == DocElementType.IMAGE and v is None:
            raise ValueError("图片类型必须提供image_path")
        if v is not None and not Path(v).exists():
            raise FileNotFoundError(f"图片文件不存在: {v}")
        return v


# 4. 增强的文档生成器
class AdvancedDocumentGenerator:
    def __init__(self, template_file: Optional[str] = None):
        try:
            self.document = Document(template_file) if template_file else Document()
            self._setup_default_styles()
            self._setup_page_settings()
            logger.info("文档生成器初始化完成")
        except Exception as e:
            logger.error(f"文档生成器初始化失败: {str(e)}")
            raise

    def _setup_default_styles(self):
        self.style_map = {
            DocElementType.TITLE: {
                "font": FontStyle(name="黑体", size=16, bold=True),
                "paragraph": ParagraphStyle(
                    alignment=WD_PARAGRAPH_ALIGNMENT.CENTER,
                    space_after=24
                )
            },
            DocElementType.HEADING1: {
                "font": FontStyle(name="黑体", size=14, bold=True),
                "paragraph": ParagraphStyle(
                    space_before=18,
                    space_after=12,
                    keep_with_next=True
                )
            },
            DocElementType.HEADING2: {
                "font": FontStyle(name="黑体", size=12, bold=True),
                "paragraph": ParagraphStyle(
                    space_before=12,
                    space_after=6,
                    keep_with_next=True
                )
            },
            DocElementType.HEADING3: {
                "font": FontStyle(name="黑体", size=11, bold=True),
                "paragraph": ParagraphStyle(
                    space_before=6,
                    space_after=3,
                    keep_with_next=True
                )
            },
            DocElementType.BODY: {
                "font": FontStyle(name="宋体", size=12),
                "paragraph": ParagraphStyle(
                    first_line_indent=0.35,
                    line_spacing=1.25
                )
            },
            DocElementType.LIST: {
                "font": FontStyle(name="宋体", size=12),
                "paragraph": ParagraphStyle(
                    line_spacing=1.25
                )
            }
        }

    def _setup_page_settings(self):
        section = self.document.sections[0]
        section.left_margin = Cm(2.54)
        section.right_margin = Cm(2.54)
        section.top_margin = Cm(2.54)
        section.bottom_margin = Cm(2.54)
        section.header_distance = Cm(1.25)
        section.footer_distance = Cm(1.25)

    def add_custom_style(self,
                         element_type: DocElementType,
                         font_style: Optional[FontStyle] = None,
                         paragraph_style: Optional[ParagraphStyle] = None):
        if element_type not in self.style_map:
            self.style_map[element_type] = {}

        if font_style:
            self.style_map[element_type]["font"] = font_style
        if paragraph_style:
            self.style_map[element_type]["paragraph"] = paragraph_style

    def _add_paragraph(self,
                       element_type: DocElementType,
                       text: str,
                       style_override: Optional[Dict[str, Any]] = None):
        style = self._get_style(element_type, style_override)
        paragraph = self.document.add_paragraph()

        style["paragraph"].apply_to_paragraph(paragraph)
        run = paragraph.add_run(text)
        style["font"].apply_to_run(run)

        return paragraph

    def _add_table(self,
                   table_data: List[List[str]],
                   style_override: Optional[Dict[str, Any]] = None):
        if not table_data:
            raise ValueError("表格数据不能为空")

        table = self.document.add_table(
            rows=len(table_data),
            cols=len(table_data[0]) if table_data else 0
        )

        table_style = TableStyle(**(style_override or {}))
        table_style.apply_to_table(table)

        for i, row in enumerate(table_data):
            for j, cell in enumerate(row):
                table.cell(i, j).text = str(cell)

        return table

    def _add_image(self,
                   image_path: str,
                   width: Optional[float] = None):
        try:
            width_cm = Cm(width) if width else Cm(10)
            paragraph = self.document.add_paragraph()
            paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
            run = paragraph.add_run()
            run.add_picture(image_path, width=width_cm)
            return paragraph
        except Exception as e:
            logger.error(f"添加图片失败: {str(e)}")
            raise

    def _add_list(self,
                  items: List[str],
                  style_override: Optional[Dict[str, Any]] = None):
        style = self._get_style(DocElementType.LIST, style_override)

        for item in items:
            paragraph = self.document.add_paragraph(style="List Bullet")
            run = paragraph.add_run(item)
            style["font"].apply_to_run(run)
            style["paragraph"].apply_to_paragraph(paragraph)

    def _get_style(self,
                   element_type: DocElementType,
                   style_override: Optional[Dict[str, Any]] = None):
        base_style = self.style_map.get(element_type, {})

        if style_override:
            font_style = base_style.get("font", FontStyle()).model_copy()
            para_style = base_style.get("paragraph", ParagraphStyle()).model_copy()

            if "font" in style_override:
                font_style = font_style.model_copy(update=style_override["font"])
            if "paragraph" in style_override:
                para_style = para_style.model_copy(update=style_override["paragraph"])

            return {"font": font_style, "paragraph": para_style}

        return base_style

    def generate(self, elements: List[DocumentElement]) -> Document:
        try:
            logger.info(f"开始生成文档，共 {len(elements)} 个元素")

            for i, element in enumerate(elements, 1):
                logger.debug(f"正在处理第 {i} 个元素: {element.type}")

                if element.type == DocElementType.PAGE_BREAK:
                    self.document.add_page_break()
                elif element.type == DocElementType.TABLE:
                    self._add_table(
                        element.table_data,
                        element.style_override
                    )
                elif element.type == DocElementType.IMAGE:
                    self._add_image(
                        element.image_path,
                        element.image_width
                    )
                elif element.type == DocElementType.LIST:
                    self._add_list(
                        element.list_items,
                        element.style_override
                    )
                else:
                    self._add_paragraph(
                        element.type,
                        element.text,
                        element.style_override
                    )

            logger.info("文档生成成功")
            return self.document
        except Exception as e:
            logger.error(f"文档生成失败: {str(e)}")
            raise

    def save(self, file_path: str):
        try:
            path = Path(file_path)
            if not path.parent.exists():
                path.parent.mkdir(parents=True)
            self.document.save(file_path)
            logger.info(f"文档已保存到: {file_path}")
        except Exception as e:
            logger.error(f"文档保存失败: {str(e)}")
            raise


# 5. 使用示例
def generate_sample_document():
    try:
        logger.info("开始生成示例文档")

        generator = AdvancedDocumentGenerator()

        generator.add_custom_style(
            DocElementType.HEADING1,
            font_style=FontStyle(
                name="微软雅黑",
                size=16,
                color=(0, 0, 139)
            )
        )

        elements = [
            DocumentElement(
                type=DocElementType.TITLE,
                text="2023年度业务报告"
            ),
            DocumentElement(
                type=DocElementType.HEADING1,
                text="一、市场分析"
            ),
            DocumentElement(
                type=DocElementType.BODY,
                text="本年度市场总体呈现增长态势..."
            ),
            DocumentElement(
                type=DocElementType.HEADING2,
                text="1.1 区域销售情况"
            ),
            DocumentElement(
                type=DocElementType.TABLE,
                table_data=[
                    ["区域", "Q1", "Q2", "Q3", "Q4"],
                    ["华东", "1200", "1500", "1800", "2100"],
                    ["华北", "800", "950", "1100", "1300"],
                    ["华南", "1000", "1200", "1400", "1600"]
                ],
                style_override={
                    "header": True,
                    "font_style": {
                        "name": "宋体",
                        "bold": True
                    }
                }
            ),
            DocumentElement(
                type=DocElementType.PAGE_BREAK
            ),
            DocumentElement(
                type=DocElementType.HEADING1,
                text="二、技术发展"
            ),
            DocumentElement(
                type=DocElementType.LIST,
                list_items=[
                    "人工智能技术取得突破性进展",
                    "云计算平 ** 成升级",
                    "大数据分析能力提升"
                ]
            )
        ]

        doc = generator.generate(elements)
        output_path = "年度业务报告.docx"
        generator.save(output_path)

        logger.info(f"示例文档生成完成，已保存到: {output_path}")
        return output_path
    except Exception as e:
        logger.error(f"示例文档生成失败: {str(e)}")
        raise


if __name__ == "__main__":
    # 生成示例文档
    generate_sample_document()
