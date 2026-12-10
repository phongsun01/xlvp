import os
import sys
import json
from pathlib import Path

def resolve_binary_path():
    """
    Resolve the correct OfficeCLI binary path depending on the operating system.
    - Inside Linux container: always use /usr/local/bin/officecli
    - On Windows Host: use resources/bin/officecli.exe relative to package root
    """
    if sys.platform.startswith("win"):
        base_dir = Path(__file__).resolve().parent.parent
        windows_bin = base_dir / "resources" / "bin" / "officecli.exe"
        if windows_bin.exists():
            return str(windows_bin)
        return "officecli.exe"
    else:
        linux_bin = Path("/usr/local/bin/officecli")
        if linux_bin.exists():
            return str(linux_bin)
        return "officecli"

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
