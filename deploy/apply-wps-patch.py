"""Apply the exact reviewed changes to the three pinned upstream WPS files."""
from pathlib import Path
import re
import sys

FILES = {"package.json", "package-lock.json", "scripts/wps-com.ps1"}
HEADER = re.compile(r"^diff --git a/wps-office-mcp/(\S+) b/wps-office-mcp/\1$")
HUNK = re.compile(r"^@@ -(\d+)(?:,(\d+))? \+(\d+)(?:,(\d+))? @@")


def apply(root, patch):
    changed = set()
    for chunk in re.split(r"(?m)(?=^diff --git )", patch):
        if not chunk.strip():
            continue
        rows = chunk.splitlines()
        match = HEADER.fullmatch(rows.pop(0))
        if not match or match[1] not in FILES or match[1] in changed:
            raise ValueError("Unexpected WPS patch target")
        name = match[1]
        path = root / name
        data = path.read_bytes()
        text = data.decode("utf-8")
        eol = "\r\n" if "\r\n" in text else "\n"
        src = text.splitlines()
        out = []
        old_pos = 0
        while rows and not rows[0].startswith("@@ "):
            rows.pop(0)
        while rows:
            m = HUNK.match(rows.pop(0))
            if not m:
                raise ValueError(f"Malformed patch hunk in {name}")
            old_count = int(m[2] or "1")
            new_count = int(m[4] or "1")
            old_index = int(m[1]) - int(old_count > 0)
            if old_index < old_pos or old_index > len(src):
                raise ValueError(f"Bad patch position in {name}")
            out.extend(src[old_pos:old_index])
            old_pos = old_index
            old_seen = new_seen = 0
            while rows and not rows[0].startswith("@@ "):
                line = rows.pop(0)
                if line.startswith((" ", "-")):
                    if old_pos >= len(src) or src[old_pos] != line[1:]:
                        raise ValueError(f"Upstream WPS patch context mismatch in {name}")
                    old_pos += 1
                    old_seen += 1
                if line.startswith((" ", "+")):
                    out.append(line[1:])
                    new_seen += 1
                if not line.startswith((" ", "+", "-")):
                    raise ValueError(f"Unexpected patch operation in {name}")
            if (old_seen, new_seen) != (old_count, new_count):
                raise ValueError(f"Incomplete WPS patch hunk in {name}")
        out.extend(src[old_pos:])
        path.write_bytes((eol.join(out) + (eol if text.endswith("\n") else "")).encode("utf-8"))
        changed.add(name)
    if changed != FILES:
        raise ValueError("Incomplete WPS patch")


if __name__ == "__main__":
    apply(Path(sys.argv[1]), Path(sys.argv[2]).read_text(encoding="utf-8"))
