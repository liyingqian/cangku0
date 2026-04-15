# -*- coding: utf-8 -*-
"""
基于LangGraph的智能文档生成系统 v1.1
====================================
修复内容：
1. 修复Pydantic V2警告(min_items→min_length)
2. 修复状态管理错误
3. 完善工作流逻辑
"""

from typing import TypedDict, Optional, Annotated
from langgraph.graph import StateGraph, END
from pydantic import BaseModel, Field, field_validator
from docx import Document
from docx.shared import Pt, RGBColor
from pathlib import Path
import logging


# === 类型定义 ===
class DocumentState(TypedDict):
    doc: Document
    topic: str
    sections: list[str]
    current_section: Optional[str]
    content: Optional[str]
    style: dict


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
    """生成章节内容"""
    section = state["current_section"]
    state["content"] = (
        f"# {section}\n\n"
        f"这是关于'{section}'的详细分析内容...\n\n"
        f"- 关键点1\n- 关键点2\n- 关键点3\n\n"
        f"总结：{section}是当前领域的重要发展方向。"
    )
    return state


def render_content(state: DocumentState) -> DocumentState:
    """渲染内容到文档"""
    doc = state["doc"]
    doc.add_heading(state["current_section"], level=2)

    paragraph = doc.add_paragraph()
    for line in state["content"].split('\n'):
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

    # 设置中文字体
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
        "output_path": "AI_Technology_Reportyuan.docx"
    }

    # 生成文档
    try:
        inputs = DocumentInput(**config)
        generator = DocumentGenerator()
        result_path = generator.generate(inputs)
        print(f"✅ 文档已生成: {result_path}")
    except Exception as e:
        print(f"❌ 生成失败: {str(e)}")
