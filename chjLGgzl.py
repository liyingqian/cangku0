from langgraph.graph import StateGraph, END

from docx import Document
from docx.shared import Pt, Cm
from typing import Literal


# 状态定义（继承dict以保持灵活性）
class DocGenState(dict):
    @property
    def next_action(self) -> Literal["add_para", "add_table", "end"]:
        """决定下一步操作的逻辑"""
        if "content" in self and not self.get("table_processed", False):
            return "add_para"
        elif "table_data" in self:
            return "add_table"
        else:
            return "end"


# 节点函数：添加段落（保持不变）
def add_paragraph(state: DocGenState):
    doc = state["document"]
    content = state["content"]
    style = state["styles"]["paragraph"]

    paragraph = doc.add_paragraph(content)
    run = paragraph.runs[0]
    run.font.name = style.font_name
    run.font.size = Pt(style.font_size)
    run.bold = style.bold
    paragraph.alignment = style.alignment

    # 标记内容已处理
    state.pop("content")
    return state


# 节点函数：添加表格（保持不变）
def add_table(state: DocGenState):
    doc = state["document"]
    data = state["table_data"]
    style = state["styles"]["table"]

    table = doc.add_table(rows=len(data), cols=len(data[0]))
    table.style = "Table Grid" if style.borders else None
    table.width = Cm(style.width)

    for i, row in enumerate(data):
        for j, cell in enumerate(row):
            table.cell(i, j).text = str(cell)

    # 标记表格已处理
    state["table_processed"] = True
    return state


# 构建图
workflow = StateGraph(DocGenState)

# 添加节点
workflow.add_node("add_para", add_paragraph)
workflow.add_node("add_table", add_table)


# 设置条件分支
def decide_next_step(state: DocGenState) -> str:
    return state.next_action


workflow.add_conditional_edges(
    "add_para",  # 起始节点
    decide_next_step,  # 条件判断函数
    {
        "add_table": "add_table",  # 如果返回"add_table"则跳转到表格节点
        "end": END  # 结束流程
    }
)

workflow.add_conditional_edges(
    "add_table",
    decide_next_step,
    {
        "add_para": "add_para",  # 允许循环添加内容
        "end": END
    }
)

# 设置入口和结束
workflow.set_entry_point("add_para")
graph = workflow.compile()
