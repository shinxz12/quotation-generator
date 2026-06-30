import re
import unicodedata


def normalize_unit_name(value: str) -> str:
    text = unicodedata.normalize("NFC", value or "").strip().casefold()
    text = re.sub(r"^\d+\.\s*", "", text)
    text = re.sub(r"\b(ủy ban nhân dân|uỷ ban nhân dân)\b", "ubnd", text)
    text = re.sub(r"\s+", " ", text)
    return text

