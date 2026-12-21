"""Register missing entries only; keep existing TOML and user-owned skills intact."""
import hashlib
import json
import os
from pathlib import Path
import shutil
import sys
import tempfile
import time
import tomllib


NAME = "chinese-thesis-writing"



# Only replace the unmodified bundled entry point. Preserve local references
# and extra files. Normalize Git's line endings, but not whitespace or edits.
LEGACY_ENTRY = "4b5a01db74d5d39e9eb6eeba54b7f326b44751d83d233aebb943e897b6acb618"

def upgrade_skill(source, target):
    entry = target / "SKILL.md"
    if (target.is_symlink() or entry.is_symlink() or not entry.is_file()
            or getattr(target, "is_junction", lambda: False)()):
        return False
    old = entry.read_bytes()
    if hashlib.sha256(old.replace(b"\r\n", b"\n")).hexdigest() != LEGACY_ENTRY:
        return False
    new = (source / "SKILL.md").read_bytes()
    if new.replace(b"\r\n", b"\n") == old.replace(b"\r\n", b"\n"):
        return False
    with tempfile.TemporaryDirectory(prefix=".skill-update-", dir=target.parent) as tmp:
        stage = Path(tmp) / "SKILL.md"
        stage.write_bytes(new)
        if entry.is_symlink() or entry.read_bytes() != old:
            return False
        os.replace(stage, entry)
    return True


def toml_string(value):
    # JSON escapes are compatible here; use ASCII-free Unicode for paths.
    return json.dumps(str(value), ensure_ascii=False).replace("\x7f", r"\u007f")


def configure(root, home, source=None):
    node = root / "runtime/node/node.exe"
    python = root / "runtime/python/python.exe"
    src_skill = (source or root) / "skills" / NAME
    for required in (node, python, src_skill / "SKILL.md",
                     root / "mathtype-wps/server.cjs", root / "endnote-wps/server.cjs"):
        if not required.is_file():
            raise RuntimeError(f"Missing bundle file: {required.name}")
    config = home / "config.toml"
    if config.is_symlink():
        raise RuntimeError("config.toml is a symbolic link; use the repo's manual setup instructions.")
    original = config.read_bytes() if config.exists() else None
    old = tomllib.loads((original or b"").decode("utf-8-sig"))
    existing = old.get("mcp_servers", {})
    if not isinstance(existing, dict):
        raise RuntimeError("Unsupported mcp_servers format; existing config not changed.")

    addons = root / "addons"
    specs = {
        "mathtype-wps": (node, [root / "mathtype-wps/server.cjs"], ["tool_timeout_sec = 300"]),
        "endnote-wps": (node, [root / "endnote-wps/server.cjs"], ["tool_timeout_sec = 300"]),
        "wps-office": (node, [addons / "wps-office/dist/index.js"], ["tool_timeout_sec = 120"]),
        "matlab": (
            addons / "matlab/matlab-mcp-server-windows-x64.exe",
            ["--matlab-session-mode=new", "--matlab-display-mode=nodesktop",
             "--initialize-matlab-on-startup=false", "--disable-telemetry=true"],
            ['env_vars = ["WINDIR"]', 'startup_timeout_sec = 30'],
        ),
        "origin-pro": (python, ["-I", "-B", addons / "origin/run.py"], ["startup_timeout_sec = 35", "tool_timeout_sec = 180", 'disabled_tools = ["run_labtalk"]']),
    }
    lines = []
    for name, (command, args, settings) in specs.items():
        if name in existing:
            print(f"Kept existing {name} unchanged.")
            continue
        lines.extend(("", f"[mcp_servers.{name}]", f"command = {toml_string(command)}",
                      "args = [" + ", ".join(toml_string(a) for a in args) + "]", *settings))
        if name == "endnote-wps":
            lines.extend(("", f"[mcp_servers.{name}.env]",
                          f"ENDNOTE_PYTHON = {toml_string(python)}"))

    updated = None
    if lines:
        updated = (original or b"") + ("\n" + "\n".join(lines) + "\n").encode("utf-8")
        tomllib.loads(updated.decode("utf-8-sig"))

    target_skill = home / "skills" / NAME
    standard_skill = Path(os.environ.get("USERPROFILE", str(Path.home()))) / ".agents" / "skills" / NAME
    if upgrade_skill(src_skill, target_skill):
        print("Updated the bundled thesis Skill.")
    elif target_skill.exists() or target_skill.is_symlink():
        print("Kept the existing Skill under CODEX_HOME.")
    elif standard_skill.exists() or standard_skill.is_symlink():
        print("Kept the existing Skill under .agents/skills.")
    else:
        target_skill.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory(prefix=".thesis-stage-", dir=target_skill.parent) as tmp:
            temp_skill = Path(tmp) / NAME
            shutil.copytree(src_skill, temp_skill)
            temp_skill.rename(target_skill)
        print(f"Installed {NAME}.")

    if updated is not None:
        home.mkdir(parents=True, exist_ok=True)
        fd, temp_name = tempfile.mkstemp(prefix=".wps-install-", suffix=".toml", dir=home)
        temp_config = Path(temp_name)
        try:
            with os.fdopen(fd, "wb") as file:
                file.write(updated)
            if config.is_symlink() or (config.read_bytes() if config.exists() else None) != original:
                raise RuntimeError("Codex config changed during installation; rerun after closing the settings editor.")
            if original is not None:
                backup = home / f"config.toml.wps-academic-{time.time_ns()}.bak"
                with backup.open("xb") as file:
                    file.write(original)
                print(f"Config backup: {backup.name}")
            os.replace(temp_config, config)
        finally:
            temp_config.unlink(missing_ok=True)
        print("Registered missing MCP servers.")
    else:
        print("No changes needed in config.toml.")


if __name__ == "__main__":
    try:
        configure(Path(sys.argv[1]).resolve(strict=True), Path(sys.argv[2]).absolute(),
                  Path(sys.argv[3]).resolve(strict=True) if len(sys.argv) > 3 else None)
    except (OSError, ValueError, RuntimeError, TypeError, AttributeError) as exc:
        # Do not print the original TOML or its values.
        print(f"Codex setup failed: {type(exc).__name__}: {exc}", file=sys.stderr)
        sys.exit(1)
