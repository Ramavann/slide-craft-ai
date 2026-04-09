"""Text processing utilities."""

import re


def truncate(text: str, max_chars: int = 200, suffix: str = "...") -> str:
    if len(text) <= max_chars:
        return text
    return text[:max_chars - len(suffix)].rsplit(" ", 1)[0] + suffix


def count_lines(text: str, chars_per_line: int = 80) -> int:
    lines = text.split("\n")
    total = 0
    for line in lines:
        total += max(1, (len(line) + chars_per_line - 1) // chars_per_line)
    return total


def strip_markdown_formatting(text: str) -> str:
    text = re.sub(r'\*\*(.+?)\*\*', r'\1', text)
    text = re.sub(r'\*(.+?)\*', r'\1', text)
    text = re.sub(r'`(.+?)`', r'\1', text)
    text = re.sub(r'\[([^\]]+)\]\([^)]+\)', r'\1', text)
    text = re.sub(r'\[\d+\]', '', text)
    return text.strip()


def extract_bold_segments(text: str) -> list[tuple[str, bool]]:
    """Split text into (content, is_bold) segments."""
    segments = []
    parts = re.split(r'(\*\*.*?\*\*)', text)
    for part in parts:
        if part.startswith('**') and part.endswith('**'):
            segments.append((part[2:-2], True))
        elif part:
            segments.append((part, False))
    return segments


def clean_bullet(text: str) -> str:
    text = re.sub(r'^[\s]*[-*+]\s+', '', text)
    return strip_markdown_formatting(text)


def split_into_chunks(text: str, max_lines: int = 6) -> list[str]:
    """Split long text into chunks suitable for slides."""
    sentences = re.split(r'(?<=[.!?])\s+', text)
    chunks = []
    current = []
    current_lines = 0
    for sent in sentences:
        sent_lines = count_lines(sent)
        if current_lines + sent_lines > max_lines and current:
            chunks.append(" ".join(current))
            current = [sent]
            current_lines = sent_lines
        else:
            current.append(sent)
            current_lines += sent_lines
    if current:
        chunks.append(" ".join(current))
    return chunks
