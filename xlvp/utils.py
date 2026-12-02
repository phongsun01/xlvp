import json
import os
import shutil
import sys
from pathlib import Path


def resolve_binary_path():
    """Resolve the OfficeCLI binary path across Windows, macOS, and Linux."""
    env_bin = os.environ.get("OFFICECLI_PATH")
    if env_bin and Path(env_bin).exists():
        return env_bin

    base_dir = Path(__file__).resolve().parent.parent
    is_win = sys.platform.startswith("win")
    exe_name = "officecli.exe" if is_win else "officecli"

    candidates = []
    if is_win:
        candidates.append(base_dir / "resources" / "bin" / exe_name)
    candidates.append(Path.home() / ".officecli" / "bin" / exe_name)
    if not is_win:
        candidates.append(Path("/usr/local/bin/officecli"))

    for cand in candidates:
        if cand.exists():
            return str(cand)

    found = shutil.which("officecli")
    if found:
        return found
    return exe_name

def load_nd30_spec():
    """
    Load the structured NĐ 30 specification from nd30.json.
    """
    base_dir = Path(__file__).resolve().parent.parent
    spec_path = base_dir / "standards" / "nd30.json"
    if not spec_path.exists():
        raise FileNotFoundError(f"Specification file not found at: {spec_path}")
    
    with open(spec_path, "r", encoding="utf-8") as f:
        return json.load(f)
