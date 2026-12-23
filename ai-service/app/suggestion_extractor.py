
import re
import unicodedata
from difflib import SequenceMatcher


TOKEN_PATTERN = re.compile(r"\S+")


def normalize_vietnamese_base(word: str) -> str:
    """Chuẩn hóa chữ cái, loại bỏ dấu thanh và dấu nguyên âm."""
    normalized = unicodedata.normalize("NFD", word.lower())

    result = "".join(
        char
        for char in normalized
        if unicodedata.category(char) != "Mn"
    )

    return result.replace("đ", "d")


def split_word_token(token: str):
    """Tách dấu câu đầu, phần chữ và dấu câu cuối."""
    start = 0
    end = len(token)

    while start < end and not unicodedata.category(token[start]).startswith("L"):
        start += 1

    while end > start and not unicodedata.category(token[end - 1]).startswith("L"):
        end -= 1

    prefix = token[:start]
    word = token[start:end]
    suffix = token[end:]

    if not word or not all(
        unicodedata.category(char).startswith("L")
        for char in word
    ):
        return None

    return prefix, word, suffix


def to_utf16_length(text: str) -> int:
    """Chuyển số ký tự Python sang độ dài UTF-16 của JavaScript."""
    return len(text.encode("utf-16-le")) // 2


def extract_spelling_suggestions(
    original_text: str,
    corrected_text: str,
) -> list[dict]:
    original_tokens = list(TOKEN_PATTERN.finditer(original_text))
    corrected_tokens = list(TOKEN_PATTERN.finditer(corrected_text))

    original_words = [match.group() for match in original_tokens]
    corrected_words = [match.group() for match in corrected_tokens]

    matcher = SequenceMatcher(
        None,
        original_words,
        corrected_words,
        autojunk=False,
    )

    suggestions = []

    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        # Chỉ nhận thay thế đúng một token bằng một token.
        if tag != "replace" or i2 - i1 != 1 or j2 - j1 != 1:
            continue

        source_token = original_words[i1]
        target_token = corrected_words[j1]

        source_parts = split_word_token(source_token)
        target_parts = split_word_token(target_token)

        if not source_parts or not target_parts:
            continue

        source_prefix, source_word, source_suffix = source_parts
        target_prefix, target_word, target_suffix = target_parts

        # Không cho phép thay đổi dấu câu.
        if source_prefix != target_prefix or source_suffix != target_suffix:
            continue

        # Bảo vệ tên riêng và từ viết hoa.
        if not source_word.islower() or not target_word.islower():
            continue

        # Chỉ nhận thay đổi dấu tiếng Việt ở giai đoạn đầu.
        # Không nhận thay đổi cấu trúc chữ cái hoặc thay từ.
        if normalize_vietnamese_base(source_word) != normalize_vietnamese_base(target_word):
            continue

        match = original_tokens[i1]
        start = to_utf16_length(original_text[:match.start()])
        length = to_utf16_length(source_token)

        suggestions.append({
            "original": source_token,
            "replacement": target_token,
            "start": start,
            "length": length,
            "explanation": "AI đề xuất sửa dấu tiếng Việt.",
        })

    return suggestions
