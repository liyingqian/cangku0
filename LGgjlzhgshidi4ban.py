# -*- coding: utf-8 -*-
"""
基于JSON配置的智能文档生成系统 v2.1 (修复版)
====================================
修复内容：
1. 解决表格数据越界访问问题
2. 增强数据维度自动适应能力
3. 优化错误处理机制
"""

from typing import TypedDict, Optional, Union, List, Dict, Literal
from langgraph.graph import StateGraph, END
from pydantic import BaseModel, Field, field_validator
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from pathlib import Path
import logging
import json


# === 数据模型 ===
class TableConfig(BaseModel):
    """表格配置参数（带自动修正）"""
    rows: int = Field(default=0, ge=0, le=50, description="0表示自动适应数据行数")
    cols: int = Field(default=0, ge=0, le=15, description="0表示自动适应数据列数")
    style: str = Field(default="Light Grid")
    header: bool = True
    col_widths: Optional[List[float]] = None
    font_size: int = Field(default=11, ge=8, le=36)

    @field_validator('col_widths')
    @classmethod
    def validate_widths(cls, v):
        if v is not None:
            return [max(0.1, min(w, 10.0)) for w in v]  # 限制宽度在0.1-10英寸之间
        return v


class DocumentInput(BaseModel):
    """文档生成输入参数"""
    topic: str = Field(min_length=2, max_length=100)
    sections: List[Union[str, Dict]] = Field(min_length=1)
    output_path: Path = Field(default=Path("output.docx"))
    author: str = "智能文档系统"
    company: Optional[str] = None

    @field_validator('output_path')
    @classmethod
    def validate_path(cls, v: Path) -> Path:
        if v.suffix.lower() != '.docx':
            v = v.with_suffix('.docx')
        v.parent.mkdir(parents=True, exist_ok=True)
        return v


# === 类型定义 ===
class ContentBlock(TypedDict):
    type: Literal["text", "table"]
    data: Union[str, Dict[str, Union[List[List[str]], Dict]]]


class DocumentState(TypedDict):
    doc: Document
    topic: str
    sections: list
    current_section: Optional[Union[str, Dict]]
    content: List[ContentBlock]
    metadata: dict


# === 表格生成器 ===
class TableGenerator:
    @staticmethod
    def create_table(doc: Document, config: dict, data: List[List[str]]):
        """安全创建表格（自动适应数据维度）"""
        cfg = TableConfig(**config)

        # 数据验证与预处理
        if not isinstance(data, list) or not all(isinstance(row, list) for row in data):
            data = [["数据格式错误"]]

        # 计算实际数据维度
        actual_rows = max(1, len(data))
        actual_cols = max(len(row) for row in data) if data else 1

        # 确定最终行列数（优先使用配置值，但不超过数据维度）
        rows = cfg.rows if cfg.rows > 0 else actual_rows
        cols = cfg.cols if cfg.cols > 0 else actual_cols
        rows = min(rows, actual_rows)
        cols = min(cols, actual_cols)

        # 确保最小表格结构
        rows = max(rows, 1)
        cols = max(cols, 1)

        # 创建表格
        table = doc.add_table(rows=rows, cols=cols, style=cfg.style)

        # 设置列宽（安全处理）
        if cfg.col_widths:
            for idx, width in enumerate(cfg.col_widths[:cols]):
                for cell in table.columns[idx].cells:
                    cell.width = Inches(width)

        # 填充数据（带边界保护）
        for i in range(rows):
            row_data = data[i] if i < len(data) else []
            for j in range(cols):
                cell = table.cell(i, j)
                cell.text = str(row_data[j]) if j < len(row_data) else ""

                # 统一设置样式
                paragraph = cell.paragraphs[0]
                run = paragraph.runs[0]
                run.font.name = 'Microsoft YaHei'
                run.font.size = Pt(cfg.font_size)
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

                # 表头样式
                if cfg.header and i == 0:
                    run.bold = True
                    paragraph.alignment = WD_TABLE_ALIGNMENT.CENTER

        # 修复中文表格样式
        tbl = table._tbl
        tbl.tblPr.tblStyle.attrib[qn('w:val')] = cfg.style
        return table


# === 节点函数 ===
def init_workflow(state: DocumentState) -> DocumentState:
    """初始化工作流"""
    doc = Document()

    # 设置文档属性
    core_properties = doc.core_properties
    core_properties.title = state["topic"]
    if state["metadata"].get("author"):
        core_properties.author = state["metadata"]["author"]
    if state["metadata"].get("company"):
        core_properties.company = state["metadata"]["company"]

    # 添加主标题
    heading = doc.add_heading(level=0)
    run = heading.add_run(state["topic"])
    run.font.name = 'Microsoft YaHei'

    state["doc"] = doc
    return state


def prepare_section(state: DocumentState) -> DocumentState:
    """准备当前章节（带空列表保护）"""
    if not state["sections"]:
        state["current_section"] = "未命名章节"
    else:
        state["current_section"] = state["sections"].pop(0)
    return state


def generate_content(state: DocumentState) -> DocumentState:
    """安全生成内容（带错误处理）"""
    section = state["current_section"]
    content_blocks = []

    try:
        if isinstance(section, dict):
            # 处理字典配置的章节
            title = section.get("title", "未命名章节")
            content_blocks.append({
                "type": "text",
                "data": f"## {title}"
            })

            # 处理章节内容
            content = section.get("content", [])
            if not isinstance(content, list):
                content = [content]

            for item in content:
                if isinstance(item, dict):
                    if item.get("type") == "text":
                        content_blocks.append({
                            "type": "text",
                            "data": item.get("text", "")
                        })
                    elif item.get("type") == "table":
                        content_blocks.append({
                            "type": "table",
                            "data": {
                                "config": item.get("config", {}),
                                "content": item.get("data", [["无数据"]])
                            }
                        })
                else:
                    content_blocks.append({
                        "type": "text",
                        "data": str(item)
                    })
        else:
            # 处理简单文本章节
            content_blocks.append({
                "type": "text",
                "data": f"## {section}\n\n这是关于'{section}'的详细分析..."
            })

    except Exception as e:
        logging.warning(f"内容生成错误: {str(e)}")
        content_blocks.append({
            "type": "text",
            "data": f"⚠️ 内容生成错误: {str(e)}"
        })

    state["content"] = content_blocks
    return state


def render_content(state: DocumentState) -> DocumentState:
    """安全渲染内容（带错误隔离）"""
    doc = state["doc"]

    try:
        for block in state["content"]:
            try:
                if block["type"] == "text":
                    # 处理多行文本
                    for line in str(block["data"]).split('\n'):
                        if line.startswith('##'):
                            # 二级标题
                            heading = doc.add_heading(level=2)
                            run = heading.add_run(line[2:].strip())
                            run.font.name = 'Microsoft YaHei'
                        elif line.startswith('#'):
                            #  ** 标题
                            heading = doc.add_heading(level=3)
                            run = heading.add_run(line[1:].strip())
                            run.font.name = 'Microsoft YaHei'
                        elif line.startswith('-'):
                            # 列表项
                            p = doc.add_paragraph(style='List Bullet')
                            run = p.add_run(line[1:].strip())
                            run.font.name = 'Microsoft YaHei'
                        else:
                            # 普通段落
                            p = doc.add_paragraph()
                            run = p.add_run(line.strip())
                            run.font.name = 'Microsoft YaHei'

                elif block["type"] == "table":
                    TableGenerator.create_table(
                        doc=doc,
                        config=block["data"].get("config", {}),
                        data=block["data"].get("content", [["无数据"]])
                    )
                    doc.add_paragraph()  # 表格后空行

            except Exception as block_error:
                logging.warning(f"内容块渲染失败: {str(block_error)}")
                doc.add_paragraph(f"⚠️ 内容渲染错误: {str(block_error)}")

    except Exception as e:
        logging.error(f"渲染过程失败: {str(e)}")
        doc.add_paragraph(f"⚠️ 严重错误: {str(e)}")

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

    def generate_from_json(self, json_config: Union[dict, str, Path]) -> Path:
        """从JSON配置生成文档（带完整错误处理）"""
        try:
            # 解析配置
            if isinstance(json_config, (str, Path)):
                with open(json_config, 'r', encoding='utf-8') as f:
                    config = json.load(f)
            else:
                config = json_config

            # 验证输入
            inputs = DocumentInput(**config)

            # 初始化状态
            initial_state = {
                "topic": inputs.topic,
                "sections": inputs.sections.copy(),
                "current_section": None,
                "content": [],
                "metadata": {
                    "author": inputs.author,
                    "company": inputs.company
                }
            }

            # 执行工作流
            final_state = self.workflow.invoke(initial_state)

            # 保存文档
            final_state["doc"].save(inputs.output_path)
            self.logger.info(f"文档生成成功: {inputs.output_path}")
            return inputs.output_path

        except Exception as e:
            self.logger.error(f"生成失败: {str(e)}")
            # 创建错误报告文档
            error_doc = Document()
            error_doc.add_heading("文档生成错误", level=0)
            error_doc.add_paragraph(f"错误详情: {str(e)}")
            error_path = Path("error_report.docx")
            error_doc.save(error_path)
            raise RuntimeError(f"生成失败，错误报告已保存到: {error_path}") from e


# === 使用示例 ===
if __name__ == "__main__":
    # 示例JSON配置（包含边界情况测试）
    sample_config = {
        "topic": "2023年度销售报告",
        "author": "销售分析部",
        "company": "ABC科技有限公司",
        "output_path": "年度销售报告.docx",
        "sections": [
            {  # 完整表格
                "title": "销售概览",
                "content": [
                    {
                        "type": "text",
                        "text": "## 整体表现\n\n2023年公司整体销售额达到1.2亿元，同比增长25%。"
                    },
                    {
                        "type": "table",
                        "config": {
                            "rows": 0,  # 自动适应
                            "cols": 0,  # 自动适应
                            "style": "LightShading-Accent1"
                        },
                        "data": [
                            ["季度", "销售额", "同比增长"],
                            ["Q1", "¥2800万", "18%"],
                            ["Q2", "¥3200万", "22%"]
                        ]
                    }
                ]
            },
            {  # 数据不全的表格
                "title": "产品分析",
                "content": [
                    {
                        "type": "table",
                        "config": {
                            "rows": 5,  # 超过实际行数
                            "cols": 4  # 超过实际列数
                        },
                        "data": [
                            ["产品线", "Q1"],
                            ["智能手机", "1200万"],
                            ["笔记本", "800万"]
                        ]
                    }
                ]
            },
            "市场展望与2024年计划"  # 简单章节
        ]
    }

    # 生成文档
    try:
        generator = DocumentGenerator()
        result_path = generator.generate_from_json(sample_config)
        print(f"✅ 文档已生成: {result_path}")
    except Exception as e:
        print(f"❌ 生成失败: {str(e)}")
