from pydantic import BaseModel, Field


class UserData(BaseModel):
    org_name: str = Field(..., examples=["ООО \"Пример\""])
    director_fio: str = Field(..., examples=["Иванов Иван Иванович"])
    director_position: str = Field(..., examples=["Генеральный директор"])
    doc_number: str = Field(..., examples=["12-ЛНА"])
    doc_date: str = Field(..., examples=["23.06.2026"])


class Section(BaseModel):
    section_title: str = Field(..., examples=["1. Общие положения"])
    content: str = Field(..., examples=["Настоящий локальный нормативный акт определяет порядок работы."])


class RenderLnaDocxRequest(BaseModel):
    generation_request_id: str
    document_title: str
    generated_content: str = ""
    user_data: UserData
    sections: list[Section] = Field(default_factory=list)
