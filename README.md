# LNA DOCX Renderer

FastAPI-сервис генерирует оформленный DOCX-файл локального нормативного акта из JSON.

## Установка

```powershell
cd C:\AI\lna-docx-renderer
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

## Запуск

```powershell
uvicorn app.main:app --reload --host 127.0.0.1 --port 8000
```

Проверка:

```powershell
curl http://127.0.0.1:8000/health
```

Генерация DOCX:

```powershell
curl.exe -X POST "http://127.0.0.1:8000/render-lna-docx" `
  -H "Content-Type: application/json" `
  --data-binary "@test_payload.json" `
  --output "lna-document.docx"
```

## Формат входного JSON

```json
{
  "generation_request_id": "...",
  "document_title": "...",
  "generated_content": "...",
  "user_data": {
    "org_name": "...",
    "director_fio": "...",
    "director_position": "...",
    "doc_number": "...",
    "doc_date": "..."
  },
  "sections": [
    {
      "section_title": "...",
      "content": "..."
    }
  ]
}
```
