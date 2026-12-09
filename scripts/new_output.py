"""Display text and publish newly generated Office files."""
import os
from pathlib import Path
import re
import tempfile


PADDING_ENTITY = re.compile(r"&#(?:[xX]0*3000|0*12288);")
BOLD_MARKS = re.compile(r"(?<!\\)(\*\*)")


def inline_bold_content(text):
    return bool(text.strip() and text == text.strip() and "\r" not in text and "\n" not in text)


def normalize_padding(text):
    """Expose layout padding before its width is used for native indentation."""
    text = PADDING_ENTITY.sub("\u3000", text)
    if "\u3000" not in text or "**" not in text:
        return text

    parts = BOLD_MARKS.split(text)  # Text at even positions, double asterisks at odd positions.
    for i in range(2, len(parts) - 1, 2):
        content = parts[i]
        if "\u3000" not in content or content.strip(" \t\u3000") or not parts[i - 1]:
            continue
        # In **left** SPACE **right**, both neighboring words already own the marks.
        if (i >= 4 and i + 4 < len(parts) and parts[i - 3]
                and inline_bold_content(parts[i - 2]) and inline_bold_content(parts[i + 2])):
            continue
        parts[i - 1:i + 2] = ["", "\u3000" * content.count("\u3000"), ""]
    return "".join(parts)


def display_text(text):
    text = normalize_padding(text)
    if "\u3000" not in text:
        return text
    # Keep adjacent emphasis spans distinct and preserve Latin word boundaries.
    text = re.sub(r"(?<=\*\*)\u3000+(?=\*\*)", " ", text)
    text = re.sub(r"(?:(?<=[A-Za-z0-9])|(?<=[A-Za-z0-9]\*\*))\u3000+(?=(?:\*\*)?[A-Za-z0-9])", " ", text)
    return text.replace("\u3000", "")


def publish(output, suffix, save):
    output = Path(output)
    if output.suffix.lower() != suffix:
        raise ValueError(f"输出文件应以 {suffix} 结尾")
    if output.exists():
        raise FileExistsError(f"输出已存在，请指定新版本：{output}")
    output.parent.mkdir(parents=True, exist_ok=True)
    fd, name = tempfile.mkstemp(dir=output.parent, prefix=".bid-", suffix=suffix)
    os.close(fd)
    temporary = Path(name)
    try:
        save(temporary)
        if os.name == "nt":
            os.rename(temporary, output)
        else:
            os.link(temporary, output)
    finally:
        temporary.unlink(missing_ok=True)

