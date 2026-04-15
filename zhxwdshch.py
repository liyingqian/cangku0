# -*- coding: utf-8 -*-
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from langgraph.graph import StateGraph, END
from typing import Literal, Dict, Any, List, Optional
from pydantic import BaseModel, Field, ConfigDict


class ParagraphStyle(BaseModel):
    font_name: str = Field(default="宋体", alias="fontName")
    font_size: int = Field(default=12, alias="fontSize")
    bold: bool = False
    alignment: str = "LEFT"

    def get_alignment(self):
        mapping = {
            "LEFT": WD_PARAGRAPH_ALIGNMENT.LEFT,
            "CENTER": WD_PARAGRAPH_ALIGNMENT.CENTER,
            "RIGHT": WD_PARAGRAPH_ALIGNMENT.RIGHT
        }
        return mapping.get(self.alignment.upper(), WD_PARAGRAPH_ALIGNMENT.LEFT)


class TableStyle(BaseModel):
    borders: bool = True
    header_row: bool = Field(default=True, alias="headerRow")
    width: float = Field(default=15.0, ge=1.0)


class DocGenState(BaseModel):
    model_config = ConfigDict(
        arbitrary_types_allowed=True,
        extra="allow"
    )

    document: Any = Field(default=None, exclude=True)
    content: str = ""
    table_data: List[List[str]] = Field(default_factory=list)
    paragraphs: List[str] = Field(default_factory=list)  # 存储所有段落内容
    generated_tables: List[List[List[str]]] = Field(default_factory=list)  # 存储所有表格数据
    styles: Dict[str, Any] = Field(
        default_factory=lambda: {
            "paragraph": ParagraphStyle().model_dump(),
            "table": TableStyle().model_dump()
        }
    )
    processed: Dict[str, bool] = Field(
        default_factory=lambda: {"paragraph": False, "table": False}
    )

    @property
    def next_action(self) -> Literal["add_para", "add_table", "end"]:
        if self.content and not self.processed["paragraph"]:
            return "add_para"
        elif self.table_data and not self.processed["table"]:
            return "add_table"
        return "end"

    def ensure_document(self) -> "DocGenState":
        """确保document存在"""
        if self.document is None:
            self.document = Document()
            # 重新添加所有内容
            for para in self.paragraphs:
                self._add_paragraph(para)
            for table_data in self.generated_tables:
                self._add_table(table_data)
        return self

    def _add_paragraph(self, text: str):
        """内部方法：添加段落"""
        paragraph = self.document.add_paragraph(text)
        run = paragraph.runs[0]
        style = ParagraphStyle(**self.styles["paragraph"])
        run.font.name = style.font_name
        run.font.size = Pt(style.font_size)
        run.bold = style.bold
        paragraph.alignment = style.get_alignment()

    def _add_table(self, table_data: List[List[str]]):
        """内部方法：添加表格"""
        style = TableStyle(**self.styles["table"])
        table = self.document.add_table(
            rows=len(table_data),
            cols=len(table_data[0]) if table_data else 0
        )
        table.style = "Table Grid" if style.borders else None
        table.width = Cm(style.width)
        for i, row in enumerate(table_data):
            for j, cell in enumerate(row):
                table.cell(i, j).text = str(cell)


def add_paragraph(state: Dict) -> Dict:
    """处理段落添加"""
    state_obj = DocGenState.model_validate(state)

    if state_obj.content:
        state_obj.paragraphs.append(state_obj.content)
        if state_obj.document is not None:
            state_obj._add_paragraph(state_obj.content)

    state_obj.processed["paragraph"] = True
    state_obj.content = ""  # 清空当前内容
    return state_obj.model_dump()


def add_table(state: Dict) -> Dict:
    """处理表格添加"""
    state_obj = DocGenState.model_validate(state)

    if state_obj.table_data:
        state_obj.generated_tables.append(state_obj.table_data)
        if state_obj.document is not None:
            state_obj._add_table(state_obj.table_data)

    state_obj.processed["table"] = True
    state_obj.table_data = []  # 清空当前表格数据
    return state_obj.model_dump()


def build_workflow():
    workflow = StateGraph(DocGenState)
    workflow.add_node("add_para", add_paragraph)
    workflow.add_node("add_table", add_table)

    def decide_next_step(state: Dict):
        state_obj = DocGenState.model_validate(state)
        return state_obj.next_action

    workflow.add_conditional_edges(
        "add_para",
        decide_next_step,
        {
            "add_table": "add_table",
            "end": END
        }
    )

    workflow.add_conditional_edges(
        "add_table",
        decide_next_step,
        {
            "add_para": "add_para",
            "end": END
        }
    )

    workflow.set_entry_point("add_para")
    return workflow.compile()


def generate_document():
    try:
        # 初始化状态
        initial_state = DocGenState(
            content="这是测试段落文字",
            styles={
                "paragraph": ParagraphStyle(alignment="CENTER").model_dump(),
                "table": TableStyle().model_dump()
            },
            table_data=[["姓名", "年龄"], ["张三", "25"], ["李四", "30"]]
        ).ensure_document()

        # 执行工作流
        graph = build_workflow()
        result = graph.invoke(initial_state.model_dump())

        # 重建文档对象
        final_state = DocGenState.model_validate(result).ensure_document()
        output_path = "generated_document.docx"
        final_state.document.save(output_path)

        # 验证文档内容
        doc = Document(output_path)
        print(f"✅ 文档生成成功: {output_path}")
        print(f"段落数: {len(doc.paragraphs)}")
        print(f"表格数: {len(doc.tables)}")

        # 打印内容验证
        for i, para in enumerate(doc.paragraphs, 1):
            print(f"段落{i}: {para.text}")

        for i, table in enumerate(doc.tables, 1):
            print(f"\n表格{i}:")
            for row in table.rows:
                print(" | ".join(cell.text for cell in row.cells))

        return True
    except Exception as e:
        print(f"❌ 生成失败: {type(e).__name__} - {str(e)}")
        import traceback
        traceback.print_exc()
        return False


if __name__ == "__main__":
    generate_document()
