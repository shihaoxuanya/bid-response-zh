"""Compare verified letter text against the original with only recorded edits applied."""
import argparse
import json
from pathlib import Path


def filled_text(template, edits):
    if not template.strip() or not isinstance(edits, list):
        raise ValueError("原函须有正文，填报清单须为数组")
    lines = template.split("\n")
    rows = {}
    for i, e in enumerate(edits, 1):
        if not isinstance(e, dict) or set(e) != {"line", "column", "expect", "value", "basis"}:
            raise ValueError(f"第{i}项须包含 line、column、expect、value、basis")
        line, col, old, new = e["line"], e["column"], e["expect"], e["value"]
        if (type(line) is not int or not 1 <= line <= len(lines)
                or type(col) is not int or col < 1
                or not isinstance(e["basis"], str) or not e["basis"].strip()
                or not isinstance(old, str) or not old or not isinstance(new, str)
                or any(c in old + new for c in "\r\n")):
            raise ValueError(f"第{i}项须有有效行列、单行原值、单行填入值和依据")
        if not lines[line - 1].startswith(old, col - 1):
            raise ValueError(f"第{i}项与原函第{line}行第{col}列不符")
        rows.setdefault(line - 1, []).append((col - 1, old, new))
    for row, changes in rows.items():
        # Right to left keeps every position tied to the unchanged source.
        end = len(lines[row])
        for start, old, new in sorted(changes, reverse=True):
            if start + len(old) > end:
                raise ValueError(f"第{row + 1}行存在重叠填报位置")
            lines[row] = lines[row][:start] + new + lines[row][start + len(old):]
            end = start
    return "\n".join(lines)


def compare(template, actual, edits):
    expected = filled_text(template, edits)
    if expected == actual:
        return {"matched": True, "edits": len(edits)}
    pos = next((i for i, (a, b) in enumerate(zip(expected, actual)) if a != b),
               min(len(expected), len(actual)))
    return {"matched": False, "line": expected.count("\n", 0, pos) + 1,
            "column": pos - expected.rfind("\n", 0, pos),
            "expected": expected[pos:pos + 18], "actual": actual[pos:pos + 18]}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("template", type=Path)
    parser.add_argument("actual", type=Path)
    parser.add_argument("--edits", type=Path)
    args = parser.parse_args()
    try:
        if args.template.samefile(args.actual):
            raise ValueError("请分别提供原函和独立回读的成稿文本")
        edits = json.loads(args.edits.read_text("utf-8-sig")) if args.edits else []
        result = compare(args.template.read_text("utf-8-sig"), args.actual.read_text("utf-8-sig"), edits)
    except (OSError, ValueError) as exc:
        parser.error(str(exc))
    print(json.dumps(result, ensure_ascii=False))
    return 0 if result["matched"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
