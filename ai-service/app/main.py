
from fastapi import FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware

from app.correction import generate_corrected_text
from app.schemas import (
    SpellingCheckRequest,
    SpellingCheckResponse,
)
from app.suggestion_extractor import (
    extract_spelling_suggestions,
)

app = FastAPI(
    title="Word Format Assistant - AI Spelling Service",
    version="0.1.0",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["https://localhost:3000"],
    allow_methods=["POST", "GET"],
    allow_headers=["Content-Type"],
)


@app.get("/health")
def health():
    return {
        "status": "ok",
        "model_loaded": True,
    }


@app.post(
    "/api/spelling/check",
    response_model=SpellingCheckResponse,
)
def check_spelling(request: SpellingCheckRequest):
    try:
        corrected_text = generate_corrected_text(
            request.text
        )

        suggestions = extract_spelling_suggestions(
            request.text,
            corrected_text,
        )

        return {
            "suggestions": [
                {
                    **suggestion,
                    "confidence": 0.5,
                }
                for suggestion in suggestions
            ]
        }

    except Exception as exc:
        raise HTTPException(
            status_code=500,
            detail=f"Lỗi xử lý chính tả AI: {exc}",
        ) from exc
