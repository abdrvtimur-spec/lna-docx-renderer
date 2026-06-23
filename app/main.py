from urllib.parse import quote

from fastapi import FastAPI
from fastapi.responses import StreamingResponse

from app.docx_renderer import render_lna_docx
from app.schemas import RenderLnaDocxRequest


app = FastAPI(title="LNA DOCX Renderer", version="1.0.0")


@app.get("/health")
def health() -> dict[str, str]:
    return {"status": "ok"}


@app.post("/render-lna-docx")
def render_lna_docx_endpoint(payload: RenderLnaDocxRequest) -> StreamingResponse:
    buffer = render_lna_docx(payload)
    filename = f"{payload.generation_request_id or 'lna-document'}.docx"
    encoded_filename = quote(filename)

    return StreamingResponse(
        buffer,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={
            "Content-Disposition": f"attachment; filename*=UTF-8''{encoded_filename}",
        },
    )
