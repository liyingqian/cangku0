# -*- coding: utf-8 -*-
"""
基于LangGraph的智能文档生成系统 v1.3
====================================
修复内容：
1. 补全缺失的DocumentInput类定义
2. 修复所有类型引用问题
3. 完善工作流节点函数
"""

from typing import TypedDict, Optional, Annotated, Union, List, Dict, Literal
from langgraph.graph import StateGraph, END
from pydantic import BaseModel, Field, field_validator
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from pathlib import Path
import logging


# === 数据模型 ===
class DocumentInput(BaseModel):
    """文档生成输入参数"""
    topic: Annotated[str, Field(min_length=2, max_length=100)]
    sections: Annotated[list[str], Field(min_length=1)]
    output_path: Path = Field(default=Path("output.docx"))

    @field_validator('output_path')
    @classmethod
    def validate_path(cls, v: Path) -> Path:
        if v.suffix.lower() != '.docx':
            raise ValueError("必须使用.docx格式")
        v.parent.mkdir(parents=True, exist_ok=True)
        return v


# === 类型定义 ===
class TableConfig(BaseModel):
    """表格配置参数"""
    rows: int = Field(ge=1, le=20)
    cols: int = Field(ge=1, le=10)
    style: str = Field(default="Light Grid")
    header: bool = True
    col_widths: Optional[List[float]] = None


class ContentBlock(TypedDict):
    type: Literal["text", "table"]
    data: Union[str, Dict[str, Union[List[List[str]], TableConfig]]]


class DocumentState(TypedDict):
    doc: Document
    topic: str
    sections: list[str]
    current_section: Optional[str]
    content: List[ContentBlock]
    style: dict


# === 表格生成器 ===
class TableGenerator:
    @staticmethod
    def create_table(doc: Document, config: TableConfig, data: List[List[str]]):
        """创建带样式的表格"""
        table = doc.add_table(rows=config.rows, cols=config.cols, style=config.style)

        # 设置表格宽度
        if config.col_widths:
            for idx, width in enumerate(config.col_widths):
                for cell in table.columns[idx].cells:
                    cell.width = Inches(width)

        # 填充数据
        for i, row_data in enumerate(data):
            for j, cell_data in enumerate(row_data):
                cell = table.cell(i, j)
                cell.text = cell_data
                # 设置单元格样式
                cell.paragraphs[0].runs[0].font.name = 'Microsoft YaHei'
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

                # 表头特殊处理
                if config.header and i == 0:
                    cell.paragraphs[0].runs[0].bold = True
                    cell.paragraphs[0].alignment = WD_TABLE_ALIGNMENT.CENTER

        # 中文表格边框修复
        tbl = table._tbl
        tbl.tblPr.tblStyle.attrib[qn('w:val')] = config.style
        return table


# === 节点函数 ===
def init_workflow(state: DocumentState) -> DocumentState:
    """初始化工作流"""
    state["doc"] = Document()
    state["doc"].add_heading(state["topic"], level=1)
    return state


def prepare_section(state: DocumentState) -> DocumentState:
    """准备当前章节"""
    state["current_section"] = state["sections"].pop(0)
    return state


def generate_content(state: DocumentState) -> DocumentState:
    """生成混合内容（文本+表格）"""
    section = state["current_section"]

    # 文本内容
    text_content = {
        "type": "text",
        "data": f"# {section}\n\n这是关于'{section}'的详细分析..."
    }

    # 表格内容（示例）
    table_config = TableConfig(
        rows=4,
        cols=3,
        style="LightShading-Accent1",
        col_widths=[1.5, 3.0, 2.0]
    )
    table_data = [
        ["指标", "2022", "2023"],
        ["市场规模", "100亿", "150亿"],
        ["增长率", "15%", "20%"],
        ["主要厂商", "A,B,C", "A,D,E"]
    ]

    table_content = {
        "type": "table",
        "data": {
            "config": table_config.dict(),
            "content": table_data
        }
    }

    state["content"] = [text_content, table_content]
    return state


def render_content(state: DocumentState) -> DocumentState:
    """渲染混合内容"""
    doc = state["doc"]
    doc.add_heading(state["current_section"], level=2)

    for block in state["content"]:
        if block["type"] == "text":
            paragraph = doc.add_paragraph()
            for line in block["data"].split('\n'):
                if line.startswith('#'):
                    run = paragraph.add_run(line[2:])
                    run.bold = True
                    run.font.size = Pt(14)
                elif line.startswith('-'):
                    run = paragraph.add_run('• ' + line[2:])
                    run.font.size = Pt(12)
                else:
                    run = paragraph.add_run(line)
                    run.font.size = Pt(12)
                paragraph.add_run().add_break()

        elif block["type"] == "table":
            # 表格渲染
            config = TableConfig(**block["data"]["config"])
            TableGenerator.create_table(
                doc=doc,
                config=config,
                data=block["data"]["content"]
            )
            doc.add_paragraph()  # 表格后空行

    # 统一设置中文字体
    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            run.font.name = 'Microsoft YaHei'

    return state


# === 工作流构建 ===
def build_workflow() -> StateGraph:
    workflow = StateGraph(DocumentState)

    # 添加节点
    workflow.add_node("init", init_workflow)
    workflow.add_node("prepare", prepare_section)
    workflow.add_node("generate", generate_content)
    workflow.add_node("render", render_content)

    # 设置工作流
    workflow.set_entry_point("init")
    workflow.add_edge("init", "prepare")
    workflow.add_edge("prepare", "generate")
    workflow.add_edge("generate", "render")

    # 条件循环
    workflow.add_conditional_edges(
        "render",
        lambda state: END if not state["sections"] else "prepare"
    )

    return workflow.compile()


# === 文档生成器 ===
class DocumentGenerator:
    def __init__(self):
        self.workflow = build_workflow()
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s'
        )
        self.logger = logging.getLogger("DocGen")

    def generate(self, params: DocumentInput) -> Path:
        """执行文档生成"""
        try:
            # 初始化状态
            initial_state = {
                "topic": params.topic,
                "sections": params.sections.copy(),
                "current_section": None,
                "content": None,
                "style": {
                    "font": "Microsoft YaHei",
                    "size": 12,
                    "color": [0, 0, 0]  # 黑色
                }
            }

            # 执行工作流
            final_state = self.workflow.invoke(initial_state)

            # 保存文档
            final_state["doc"].save(params.output_path)
            self.logger.info(f"文档生成成功: {params.output_path}")
            return params.output_path

        except Exception as e:
            self.logger.error(f"生成失败: {str(e)}")
            raise


# === 使用示例 ===
if __name__ == "__main__":
    # 输入配置
    config = {
        "topic": "人工智能技术发展报告",
        "sections": [
            "机器学习最新进展",
            "自然语言处理应用",
            "计算机视觉突破"
        ],
        "output_path": "AI_Technology_Report2.docx"
    }

    # 生成文档
    try:
        inputs = DocumentInput(**config)
        generator = DocumentGenerator()
        result_path = generator.generate(inputs)
        print(f"✅ 文档已生成: {result_path}")
    except Exception as e:
        print(f"❌ 生成失败: {str(e)}")
