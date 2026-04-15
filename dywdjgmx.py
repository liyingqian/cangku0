from pydantic import BaseModel, Field
from typing import List

class ParagraphStyle(BaseModel):
    font_name: str = "宋体"
    font_size: int = 12
    bold: bool = False
    alignment: str = "left"  # left/center/right

class TableStyle(BaseModel):
    borders: bool = True
    header_row: bool = True
    width: float = 15.0  # 厘米

class WordDocument(BaseModel):
    title: str
    paragraphs: List[dict] = Field(default_factory=list)
    tables: List[List[List[str]]] = Field(default_factory=list)
    styles: dict = {"paragraph": ParagraphStyle(), "table": TableStyle()}
