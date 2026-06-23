from typing import Any

from pydantic import BaseModel, Field


class UserData(BaseModel):
    org_name: str | None = Field(default="", examples=['ООО "Пример"'])
    director_fio: str | None = Field(default="", examples=["Иванов Иван Иванович"])
    director_position: str | None = Field(default="", examples=["Генеральный директор"])
    doc_number: str | None = Field(default="", examples=["12-ЛНА"])
    doc_date: str | None = Field(default="", examples=["23.06.2026"])
    subject: str | None = None
    additional_details: str | None = None


class Section(BaseModel):
    section_number: str | None = None
    section_title: str | None = Field(default="", examples=["1. Общие положения"])
    content: str | None = Field(default="", examples=["Настоящий локальный нормативный акт определяет порядок работы."])
    paragraphs: list[Any] = Field(default_factory=list)


class TableData(BaseModel):
    title: str | None = None
    columns: list[str] = Field(default_factory=list)
    rows: list[list[Any]] = Field(default_factory=list)


class RenderLnaDocxRequest(BaseModel):
    generation_request_id: str | None = None
    document_title: str
    generated_content: str | None = ""

    domain: str | None = None
    doc_type: str | None = None
    subcategory: str | None = None
    industry: str | None = None
    render_profile: str | None = None

    user_data: UserData = Field(default_factory=UserData)

    sections: list[Section] = Field(default_factory=list)
    tables: list[TableData] = Field(default_factory=list)
    blocks: list[dict[str, Any]] = Field(default_factory=list)