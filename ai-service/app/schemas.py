from pydantic import BaseModel, Field


class SpellingCheckRequest(BaseModel):
    text: str = Field(min_length=1)


class SpellingSuggestion(BaseModel):
    original: str
    replacement: str
    explanation: str
    start: int
    length: int
    confidence: float = Field(ge=0, le=1)


class SpellingCheckResponse(BaseModel):
    suggestions: list[SpellingSuggestion]