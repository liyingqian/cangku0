# -*- coding: utf-8 -*-
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ROW_HEIGHT_RULE
from typing import Dict, Any, List, Tuple, Literal
from pydantic import BaseModel, Field, ConfigDict
from enum import Enum
import logging

# 配置日志
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)


# 1. 定义文档元素类型
class DocElementType(str, Enum):
    TITLE = "title"
    HEADING1 = "heading1"
    HEADING2 = "heading2"
    BODY = "body"
    TABLE = "table"


# 2. 样式模型
class FontStyle(BaseModel):
    name: str = "宋体"
    size: int = 12
    color: Tuple[int, int, int] = (0, 0, 0)
    bold: bool = False
    italic: bool = False
    underline: bool = False

    def apply_to_run(self, run):
        run.font.name = self.name
        run.font.size = Pt(self.size)
        run.font.color.rgb = RGBColor(*self.color)
        run.bold = self.bold
        run.italic = self.italic
        run.underline = self.underline


class ParagraphStyle(BaseModel):
    alignment: WD_PARAGRAPH_ALIGNMENT = WD_PARAGRAPH_ALIGNMENT.LEFT
    line_spacing: float = 1.5
    space_before: float = 0
    space_after: float = 0
    first_line_indent: float = 0
    keep_with_next: bool = False

    def apply_to_paragraph(self, paragraph):
        paragraph.alignment = self.alignment
        paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        paragraph.paragraph_format.line_spacing = self.line_spacing
        paragraph.paragraph_format.space_before = Pt(self.space_before)
        paragraph.paragraph_format.space_after = Pt(self.space_after)
        paragraph.paragraph_format.first_line_indent = Cm(self.first_line_indent)
        paragraph.paragraph_format.keep_with_next = self.keep_with_next


class TableStyle(BaseModel):
    alignment: WD_TABLE_ALIGNMENT = WD_TABLE_ALIGNMENT.LEFT
    width: float = 15.0
    row_height: float = 0.8
    borders: Dict[str, bool] = {
        "top": True, "right": True, "bottom": True,
        "left": True, "inside_h": True, "inside_v": True
    }

    def apply_to_table(self, table):
        table.alignment = self.alignment
        table.width = Cm(self.width)
        for row in table.rows:
            row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
            row.height = Cm(self.row_height)


# 3. 文档生成器（简化版）
class DocumentGenerator:
    def __init__(self):
        self.document = Document()
        # 预定义样式
        self.style_map = {
            DocElementType.TITLE: {
                "alignment": WD_PARAGRAPH_ALIGNMENT.CENTER,
                "font": {"size": 16, "bold": True, "name": "黑体"}
            },
            DocElementType.HEADING1: {
                "alignment": WD_PARAGRAPH_ALIGNMENT.LEFT,
                "font": {"size": 14, "bold": True, "name": "黑体"},
                "space_after": 12
            },
            DocElementType.HEADING2: {
                "alignment": WD_PARAGRAPH_ALIGNMENT.LEFT,
                "font": {"size": 12, "bold": True, "name": "黑体"},
                "space_after": 8
            },
            DocElementType.BODY: {
                "alignment": WD_PARAGRAPH_ALIGNMENT.LEFT,
                "first_line_indent": 0.35,
                "font": {"name": "宋体"}
            }
        }

    def _add_paragraph(self, element_type: DocElementType, text: str):
        paragraph = self.document.add_paragraph(text)
        style = self.style_map.get(element_type, {})

        # 应用段落样式
        paragraph.alignment = style.get("alignment", WD_PARAGRAPH_ALIGNMENT.LEFT)
        paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        paragraph.paragraph_format.line_spacing = style.get("line_spacing", 1.5)
        paragraph.paragraph_format.space_before = Pt(style.get("space_before", 0))
        paragraph.paragraph_format.space_after = Pt(style.get("space_after", 0))
        paragraph.paragraph_format.first_line_indent = Cm(style.get("first_line_indent", 0))

        # 应用字体样式
        font_style = style.get("font", {})
        run = paragraph.runs[0]
        run.font.name = font_style.get("name", "宋体")
        run.font.size = Pt(font_style.get("size", 12))
        run.bold = font_style.get("bold", False)
        run.italic = font_style.get("italic", False)

    def _add_table(self, table_data: List[List[str]]):
        if not isinstance(table_data, list) or not all(isinstance(row, list) for row in table_data):
            raise ValueError("表格数据必须是二维列表")

        table = self.document.add_table(rows=len(table_data), cols=len(table_data[0]) if table_data else 0)
        table.alignment = WD_TABLE_ALIGNMENT.LEFT
        table.width = Cm(15.0)

        for row in table.rows:
            row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
            row.height = Cm(0.8)

        for i, row in enumerate(table_data):
            for j, cell in enumerate(row):
                table.cell(i, j).text = str(cell)

    def generate(self, sections: List[Dict]) -> Document:
        """生成文档
        Args:
            sections: 每个section必须包含:
                - type: title/heading1/heading2/body/table
                - text: 文本内容(段落必需)
                - table_data: 表格数据(表格必需)
        """
        try:
            logger.info("开始生成文档...")

            # 验证输入数据
            valid_types = [t.value for t in DocElementType]
            for i, section in enumerate(sections, 1):
                if not isinstance(section, dict):
                    raise ValueError(f"第{i}节不是字典类型")

                if "type" not in section:
                    raise ValueError(f"第{i}节缺少type字段")

                if section["type"] not in valid_types:
                    raise ValueError(f"第{i}节type无效: {section['type']}")

                if section["type"] != "table" and "text" not in section:
                    raise ValueError(f"第{i}节缺少text字段")

                if section["type"] == "table" and "table_data" not in section:
                    raise ValueError(f"第{i}节缺少table_data字段")

                logger.info(f"处理第 {i}/{len(sections)} 节: {section['type']}")

                # 根据类型添加内容
                if section["type"] == "table":
                    self._add_table(section["table_data"])
                else:
                    self._add_paragraph(DocElementType(section["type"]), section["text"])

            logger.info("文档生成成功")
            return self.document
        except Exception as e:
            logger.error(f"文档生成失败: {str(e)}")
            raise


# 4. 使用示例
if __name__ == "__main__":
    try:
        generator = DocumentGenerator()

        # 测试文档结构
        document_sections = [
            {
                "type": "title",
                "text": "测试报告"
            },
            {
                "type": "heading1",
                "text": "第一章 简介"
            },
            {
                "type": "body",
                "text": "这是报告的正文内容，包含详细的分析和说明。"
            },
            {
                "type": "heading2",
                "text": "1.1 数据统计"
            },
            {
                "type": "table",
                "table_data": [
                    ["项目", "数值", "单位"],
                    ["产量", "1200", "吨"],
                    ["销量", "980", "吨"],
                    ["库存", "220", "吨"]
                ]
            }
        ]

        doc = generator.generate(document_sections)
        doc.save("test_report.docx")
        print("文档已成功生成: test_report.docx")
    except Exception as e:
        print(f"程序运行出错: {str(e)}")
