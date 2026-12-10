from __future__ import annotations

import hashlib
import json
import os
import shutil
import sys
import tempfile
import time
import uuid
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Dict, Iterator, List, Optional, Union


PathLike = Union[str, os.PathLike]


def _sha256_file(path: Path) -> str:
    """Compute SHA-256 hex digest of a file."""
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _normalize_target(target_path: PathLike) -> Path:
    """Resolve target path (handles symlinks, relative segments, and win32 case)."""
    resolved = Path(target_path).expanduser().resolve(strict=False)
    if sys.platform == "win32":
        return Path(os.path.normcase(str(resolved)))
    return resolved


class CheckpointManager:
    """Cross-platform snapshot & undo manager for office documents.

    Stores snapshots under ``Path(tempfile.gettempdir()) / "xlvp_checkpoints"``
    by default (or ``XLVP_CHECKPOINT_DIR`` / explicit ``checkpoint_dir``) so
    user document folders stay clean.
    """

    def __init__(
        self,
        checkpoint_dir: Optional[PathLike] = None,
        max_history: int = 20,
    ) -> None:
        if checkpoint_dir is not None:
            self.root_dir = Path(checkpoint_dir).expanduser().resolve(strict=False)
        else:
            env_dir = os.environ.get("XLVP_CHECKPOINT_DIR")
            if env_dir:
                self.root_dir = Path(env_dir).expanduser().resolve(strict=False)
            else:
                self.root_dir = Path(tempfile.gettempdir()) / "xlvp_checkpoints"
        self.max_history = max(1, int(max_history))

    def _bucket_dir(self, resolved_target: Path) -> Path:
        key_hash = hashlib.sha256(str(resolved_target).encode("utf-8")).hexdigest()[:16]
        return self.root_dir / key_hash

    def _manifest_path(self, bucket: Path) -> Path:
        return bucket / "manifest.json"

    def _load_manifest(self, bucket: Path, resolved_target: Path) -> Dict[str, Any]:
        mf = self._manifest_path(bucket)
        if mf.exists():
            try:
                with mf.open("r", encoding="utf-8") as f:
                    data = json.load(f)
                if isinstance(data, dict) and isinstance(data.get("entries"), list):
                    return data
            except (json.JSONDecodeError, OSError, ValueError) as exc:
                print(
                    f"[xlvp.checkpoint] Warning: corrupted manifest {mf} ({exc}); resetting.",
                    file=sys.stderr,
                )
        return {
            "target_path": str(resolved_target),
            "entries": [],
        }

    def _save_manifest(self, bucket: Path, manifest: Dict[str, Any]) -> None:
        bucket.mkdir(parents=True, exist_ok=True)
        mf = self._manifest_path(bucket)
        tmp = bucket / f"manifest.{uuid.uuid4().hex}.tmp"
        with tmp.open("w", encoding="utf-8") as f:
            json.dump(manifest, f, ensure_ascii=False, indent=2)
        tmp.replace(mf)

    def begin_checkpoint(self, target_path: PathLike, label: str = "edit") -> Dict[str, Any]:
        """Capture a pre-mutation snapshot for ``target_path``."""
        resolved = _normalize_target(target_path)
        bucket = self._bucket_dir(resolved)
        bucket.mkdir(parents=True, exist_ok=True)

        cp_id = f"{int(time.time() * 1000)}_{uuid.uuid4().hex[:8]}"
        existed = resolved.exists() and resolved.is_file()
        sha_before: Optional[str] = None
        snapshot_name: Optional[str] = None

        if existed:
            sha_before = _sha256_file(resolved)
            snapshot_name = f"{cp_id}.bak"
            shutil.copy2(resolved, bucket / snapshot_name)

        return {
            "checkpoint_id": cp_id,
            "target_path": str(resolved),
            "bucket": str(bucket),
            "label": label,
            "timestamp": time.time(),
            "existed_before": existed,
            "sha256_before": sha_before,
            "snapshot_file": snapshot_name,
        }

    def commit_checkpoint(self, handle: Dict[str, Any]) -> Dict[str, Any]:
        """Finalize a checkpoint after mutation and append it to history.

        If the target file was not modified (identical SHA-256 or still absent),
        the temporary snapshot is discarded and no empty entry is recorded.
        """
        resolved = Path(handle["target_path"])
        bucket = Path(handle["bucket"])

        sha_after: Optional[str] = None
        exists_after = resolved.exists() and resolved.is_file()
        if exists_after:
            sha_after = _sha256_file(resolved)

        existed_before = bool(handle.get("existed_before"))
        no_change = (
            (existed_before and exists_after and sha_after == handle.get("sha256_before"))
            or (not existed_before and not exists_after)
        )
        if no_change:
            snap_name = handle.get("snapshot_file")
            if snap_name:
                (bucket / snap_name).unlink(missing_ok=True)
            return {
                "checkpoint_id": handle["checkpoint_id"],
                "skipped": True,
                "reason": "no_change",
            }

        manifest = self._load_manifest(bucket, resolved)

        entry = {
            "checkpoint_id": handle["checkpoint_id"],
            "label": handle["label"],
            "timestamp": handle["timestamp"],
            "existed_before": handle["existed_before"],
            "sha256_before": handle["sha256_before"],
            "sha256_after": sha_after,
            "snapshot_file": handle["snapshot_file"],
        }
        manifest["target_path"] = str(resolved)
        manifest["entries"].append(entry)

        # Prune oldest snapshots beyond max_history
        while len(manifest["entries"]) > self.max_history:
            removed = manifest["entries"].pop(0)
            snap = removed.get("snapshot_file")
            if snap:
                snap_path = bucket / snap
                if snap_path.exists():
                    snap_path.unlink()

        self._save_manifest(bucket, manifest)
        return entry

    def rollback_checkpoint(self, handle: Dict[str, Any]) -> Dict[str, Any]:
        """Immediately restore ``target_path`` from an uncommitted handle."""
        resolved = Path(handle["target_path"])
        bucket = Path(handle["bucket"])
        existed_before = bool(handle.get("existed_before"))
        snap_name = handle.get("snapshot_file")

        if not existed_before:
            deleted = False
            if resolved.exists():
                try:
                    resolved.unlink()
                    deleted = True
                except PermissionError as exc:
                    print(
                        f"[xlvp.checkpoint] Warning: could not remove {resolved} during rollback ({exc}).",
                        file=sys.stderr,
                    )
            return {
                "target_path": str(resolved),
                "restored": True,
                "deleted": deleted,
                "sha256": None,
            }

        if not snap_name:
            raise FileNotFoundError("Checkpoint handle is missing snapshot_file")
        snap_path = bucket / snap_name
        if not snap_path.exists():
            raise FileNotFoundError(f"Checkpoint snapshot missing: {snap_path}")

        resolved.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(snap_path, resolved)
        restored_sha = _sha256_file(resolved)
        expected_sha = handle.get("sha256_before")
        if expected_sha and restored_sha != expected_sha:
            raise IOError(
                f"Restored checksum mismatch for {resolved}: expected {expected_sha}, got {restored_sha}"
            )
        snap_path.unlink(missing_ok=True)
        return {
            "target_path": str(resolved),
            "restored": True,
            "deleted": False,
            "sha256": restored_sha,
        }

    @contextmanager
    def checkpoint(
        self,
        target_path: PathLike,
        label: str = "edit",
        rollback_on_error: bool = True,
    ) -> Iterator[Dict[str, Any]]:
        """Context manager that snapshots before work and commits (or rolls back)."""
        handle = self.begin_checkpoint(target_path, label=label)
        try:
            yield handle
        except Exception:
            if rollback_on_error:
                self.rollback_checkpoint(handle)
            else:
                snap = handle.get("snapshot_file")
                if snap:
                    (Path(handle["bucket"]) / snap).unlink(missing_ok=True)
            raise
        else:
            self.commit_checkpoint(handle)

    def history(self, target_path: PathLike) -> List[Dict[str, Any]]:
        """Return recorded checkpoint entries for ``target_path`` (oldest to newest)."""
        resolved = _normalize_target(target_path)
        bucket = self._bucket_dir(resolved)
        if not self._manifest_path(bucket).exists():
            return []
        manifest = self._load_manifest(bucket, resolved)
        return list(manifest.get("entries", []))

    def undo(self, target_path: PathLike, steps: int = 1) -> Dict[str, Any]:
        """Restore ``target_path`` back ``steps`` committed checkpoints."""
        if steps < 1:
            raise ValueError("steps must be >= 1")

        resolved = _normalize_target(target_path)
        bucket = self._bucket_dir(resolved)
        manifest = self._load_manifest(bucket, resolved)
        entries: List[Dict[str, Any]] = manifest.get("entries", [])

        if not entries:
            raise FileNotFoundError(f"No checkpoint history found for: {resolved}")
        if steps > len(entries):
            raise ValueError(
                f"Cannot undo {steps} step(s); only {len(entries)} checkpoint(s) available"
            )

        popped = entries[-steps:]
        target_entry = popped[0]
        existed_before = bool(target_entry.get("existed_before"))
        snap_name = target_entry.get("snapshot_file")
        expected_sha = target_entry.get("sha256_before")

        # Validate & restore BEFORE deleting intermediate snapshots or mutating manifest
        deleted = False
        restored_sha: Optional[str] = None
        snap_path: Optional[Path] = None
        if not existed_before:
            if resolved.exists():
                resolved.unlink()
                deleted = True
        else:
            if not snap_name:
                raise FileNotFoundError("Checkpoint entry is missing snapshot_file")
            snap_path = bucket / snap_name
            if not snap_path.exists():
                raise FileNotFoundError(f"Checkpoint snapshot missing: {snap_path}")
            resolved.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(snap_path, resolved)
            restored_sha = _sha256_file(resolved)
            if expected_sha and restored_sha != expected_sha:
                raise IOError(
                    f"Restored checksum mismatch for {resolved}: expected {expected_sha}, got {restored_sha}"
                )

        # Only prune manifest & snapshots after restore + checksum verification succeed
        del entries[-steps:]
        if snap_path is not None:
            snap_path.unlink(missing_ok=True)
        for later_entry in popped[1:]:
            later_snap = later_entry.get("snapshot_file")
            if later_snap:
                (bucket / later_snap).unlink(missing_ok=True)

        self._save_manifest(bucket, manifest)
        return {
            "target_path": str(resolved),
            "steps_undone": steps,
            "restored_checkpoint_id": target_entry["checkpoint_id"],
            "label": target_entry.get("label"),
            "deleted": deleted,
            "sha256": restored_sha,
            "remaining_checkpoints": len(entries),
        }

    def clear_history(self, target_path: PathLike) -> None:
        """Delete all checkpoints for ``target_path``."""
        resolved = _normalize_target(target_path)
        bucket = self._bucket_dir(resolved)
        if bucket.exists():
            shutil.rmtree(bucket, ignore_errors=True)
