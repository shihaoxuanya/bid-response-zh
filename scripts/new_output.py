"""Display text and publish newly generated Office files."""
import os
from pathlib import Path
import re
import tempfile


def display_text(text):
    # Keep a word boundary where the ideographic space separated English words or numbers.
    text = re.sub(r"(?<=[A-Za-z0-9])\u3000+(?=[A-Za-z0-9])", " ", text)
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

