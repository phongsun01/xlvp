"""Thuật toán cắt gọt từ ngữ điều hành: tối đa 80-140 từ/slide, Action Title 1 dòng <= 65 ký tự."""
def distill_action_title(raw_title: str, max_chars: int = 65) -> str:
    cleaned = raw_title.strip()
    if len(cleaned) <= max_chars:
        return cleaned
    return cleaned[:max_chars - 3].rsplit(" ", 1)[0] + "..."
