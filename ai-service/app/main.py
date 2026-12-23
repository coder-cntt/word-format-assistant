from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware

from app.schemas import (
    SpellingCheckRequest,
    SpellingCheckResponse,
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
        "model_loaded": False,
    }


@app.post(
    "/api/spelling/check",
    response_model=SpellingCheckResponse,
)
def check_spelling(request: SpellingCheckRequest):
    # Sẽ kết nối mô hình AI cục bộ ở bước tiếp theo.
    raise NotImplementedError(
        "Local spelling model has not been loaded."
    )