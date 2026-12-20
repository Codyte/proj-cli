"""Safe ZIP transmittal inspection with zip-slip and zip-bomb guards."""

from __future__ import annotations

import hashlib
import os
import posixpath
import re
import shutil
import subprocess
import zipfile
from typing import Callable, Dict, List, Optional, Set, Tuple

from .paths import SUPPORTED_EXTS, long_path

MAX_ZIP_ENTRIES = 2000
MAX_ZIP_ENTRY_UNCOMPRESSED_BYTES = 100 * 1024 * 1024  # 100 MiB per entry
MAX_ZIP_TOTAL_UNCOMPRESSED_BYTES = 500 * 1024 * 1024  # 500 MiB total archive
MAX_ZIP_COMPRESSION_RATIO = 100.0
_RATIO_MIN_UNCOMPRESSED_BYTES = 64 * 1024  # 64 KiB floor avoids false positives on tiny blank files

_WIN_DRIVE_RE = re.compile(r"^[A-Za-z]:")


def validate_zip_entry_name(raw_name: str) -> str:
    """Validate and normalize a ZIP entry path, raising ValueError on zip-slip attempts."""
    if not raw_name or "\x00" in raw_name:
        raise ValueError(f"zip_slip: invalid or null-byte entry name {raw_name!r}")

    norm = raw_name.replace("\\", "/")
    if norm.startswith("/") or norm.startswith("//") or _WIN_DRIVE_RE.match(norm):
        raise ValueError(f"zip_slip: absolute path rejected: {raw_name!r}")

    parts = norm.split("/")
    if any(p == ".." for p in parts):
        raise ValueError(f"zip_slip: parent traversal rejected: {raw_name!r}")

    cleaned = posixpath.normpath(norm).lstrip("./")
    if not cleaned or cleaned == ".." or cleaned.startswith("../") or cleaned.startswith("/"):
        raise ValueError(f"zip_slip: normalized traversal rejected: {raw_name!r}")

    return cleaned


def check_zip_entry_limits(
    info: zipfile.ZipInfo,
    *,
    max_entry_bytes: int = MAX_ZIP_ENTRY_UNCOMPRESSED_BYTES,
    max_ratio: float = MAX_ZIP_COMPRESSION_RATIO,
) -> Optional[str]:
    """Return a rejection reason string if a single ZipInfo violates bomb limits, else None."""
    uncompressed = int(info.file_size or 0)
    compressed = int(info.compress_size or 0)

    if uncompressed < 0 or compressed < 0:
        return "zip_bomb_invalid_size"
    if uncompressed > max_entry_bytes:
        return f"zip_bomb_entry_size: {uncompressed} > {max_entry_bytes}"
    if uncompressed >= _RATIO_MIN_UNCOMPRESSED_BYTES:
        if compressed == 0:
            return f"zip_bomb_ratio: infinite ratio ({uncompressed} bytes / 0 compressed)"
        ratio = uncompressed / float(compressed)
        if ratio > max_ratio:
            return f"zip_bomb_ratio: {ratio:.1f}x > {max_ratio:.1f}x"
    return None


def read_zip_entry_bounded(
    zf: zipfile.ZipFile,
    info: zipfile.ZipInfo,
    *,
    max_bytes: int = MAX_ZIP_ENTRY_UNCOMPRESSED_BYTES,
    chunk_size: int = 65536,
) -> bytes:
    """Stream-read a ZIP entry enforcing a hard byte cap even if the ZIP header lies."""
    chunks: List[bytes] = []
    total = 0
    with zf.open(info, "r") as stream:
        while True:
            buf = stream.read(chunk_size)
            if not buf:
                break
            total += len(buf)
            if total > max_bytes:
                raise ValueError(f"zip_bomb_stream_limit: {info.filename!r} exceeded {max_bytes} bytes")
            chunks.append(buf)
    return b"".join(chunks)


def inspect_zip_transmittal(
    zip_path: str,
    *,
    supported_exts: Optional[Set[str]] = None,
    max_entries: int = MAX_ZIP_ENTRIES,
    max_entry_bytes: int = MAX_ZIP_ENTRY_UNCOMPRESSED_BYTES,
    max_total_bytes: int = MAX_ZIP_TOTAL_UNCOMPRESSED_BYTES,
    max_ratio: float = MAX_ZIP_COMPRESSION_RATIO,
) -> Tuple[List[Dict[str, object]], List[Dict[str, str]]]:
    """Inspect a .zip archive safely without extracting to disk.

    Returns (accepted_entries, rejected_entries).
    Each accepted entry contains: inner_path, ext, size, sha256, zip_info_name.
    """
    exts = supported_exts if supported_exts is not None else SUPPORTED_EXTS
    accepted: List[Dict[str, object]] = []
    rejected: List[Dict[str, str]] = []

    with zipfile.ZipFile(long_path(zip_path), "r") as zf:
        infos = zf.infolist()
        if len(infos) > max_entries:
            rejected.append(
                {
                    "entry": "<archive>",
                    "reason": f"zip_bomb_entry_count: {len(infos)} > {max_entries}",
                }
            )
            return accepted, rejected

        total_uncompressed = 0
        for info in infos:
            if info.is_dir():
                continue
            try:
                inner_norm = validate_zip_entry_name(info.filename)
            except ValueError as exc:
                rejected.append({"entry": info.filename, "reason": str(exc)})
                continue

            base = posixpath.basename(inner_norm)
            if base.startswith("~$") or base.startswith("."):
                continue

            ext = os.path.splitext(base)[1].lower()
            if ext not in exts:
                continue

            limit_err = check_zip_entry_limits(
                info,
                max_entry_bytes=max_entry_bytes,
                max_ratio=max_ratio,
            )
            if limit_err:
                rejected.append({"entry": inner_norm, "reason": limit_err})
                continue

            total_uncompressed += int(info.file_size or 0)
            if total_uncompressed > max_total_bytes:
                rejected.append(
                    {
                        "entry": inner_norm,
                        "reason": f"zip_bomb_total_size: {total_uncompressed} > {max_total_bytes}",
                    }
                )
                break

            try:
                raw_bytes = read_zip_entry_bounded(zf, info, max_bytes=max_entry_bytes)
            except ValueError as exc:
                rejected.append({"entry": inner_norm, "reason": str(exc)})
                continue

            sha = hashlib.sha256(raw_bytes).hexdigest()
            accepted.append(
                {
                    "inner_path": inner_norm,
                    "zip_info_name": info.filename,
                    "ext": ext,
                    "size": len(raw_bytes),
                    "sha256": sha,
                }
            )

    return accepted, rejected


def find_rar_tool() -> Optional[Tuple[str, str]]:
    """Detect a local CLI capable of zero-extract RAR inspection/streaming (7z, 7za, or unrar)."""
    for name in ("7z", "7za"):
        found = shutil.which(name)
        if found:
            return ("7z", found)
    if os.name == "nt":
        for cand in (
            r"C:\Program Files\7-Zip\7z.exe",
            r"C:\Program Files (x86)\7-Zip\7z.exe",
        ):
            if os.path.isfile(cand):
                return ("7z", cand)
    unrar = shutil.which("unrar")
    if unrar:
        return ("unrar", unrar)
    return None


def _parse_7z_slt_output(text: str) -> List[Tuple[str, int, bool]]:
    """Parse `7z l -slt` blocks into [(raw_path, uncompressed_size, is_dir), ...]."""
    entries: List[Tuple[str, int, bool]] = []
    in_list = False
    cur_path: Optional[str] = None
    cur_size = 0
    cur_dir = False

    def _flush() -> None:
        nonlocal cur_path, cur_size, cur_dir
        if cur_path:
            entries.append((cur_path, cur_size, cur_dir))
        cur_path = None
        cur_size = 0
        cur_dir = False

    for line in text.splitlines():
        s = line.strip()
        if s == "----------":
            in_list = True
            continue
        if not in_list:
            continue
        if not s:
            _flush()
            continue
        if "=" not in line:
            continue
        k, v = line.split("=", 1)
        key = k.strip().lower()
        val = v.strip()
        if key == "path":
            cur_path = val
        elif key == "size" and val.isdigit():
            cur_size = int(val)
        elif key == "folder":
            cur_dir = val == "+"
        elif key == "attributes" and val.upper().startswith("D"):
            cur_dir = True
    _flush()
    return entries


def read_rar_entry_bounded(
    rar_path: str,
    raw_name: str,
    tool: Tuple[str, str],
    *,
    max_bytes: int = MAX_ZIP_ENTRY_UNCOMPRESSED_BYTES,
    expected_size: Optional[int] = None,
    timeout_sec: int = 60,
) -> bytes:
    """Stream a single RAR entry to memory via 7z/unrar stdout enforcing a hard byte cap."""
    kind, exe = tool
    clean_path = rar_path[4:] if rar_path.startswith("\\\\?\\") else rar_path
    cmd = (
        [exe, "e", "-so", "-sccUTF-8", clean_path, raw_name]
        if kind == "7z"
        else [exe, "p", "-inul", clean_path, raw_name]
    )
    proc = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
    chunks: List[bytes] = []
    total = 0
    try:
        assert proc.stdout is not None
        while True:
            buf = proc.stdout.read(65536)
            if not buf:
                break
            total += len(buf)
            if total > max_bytes:
                proc.kill()
                raise ValueError(f"rar_bomb_stream_limit: {raw_name!r} exceeded {max_bytes} bytes")
            chunks.append(buf)
        proc.wait(timeout=timeout_sec)
        if proc.returncode != 0:
            err = (proc.stderr.read() if proc.stderr else b"").decode("utf-8", errors="replace").strip()
            raise RuntimeError(f"{kind} extract failed (rc={proc.returncode}) for {raw_name!r}: {err}")
    finally:
        if proc.stdout:
            proc.stdout.close()
        if proc.stderr:
            proc.stderr.close()
    raw_bytes = b"".join(chunks)
    if expected_size is not None and expected_size > 0 and len(raw_bytes) == 0:
        raise RuntimeError(
            f"rar_empty_extract: {raw_name!r} declared {expected_size} bytes but extracted 0 bytes"
        )
    return raw_bytes


def inspect_rar_transmittal(
    rar_path: str,
    *,
    supported_exts: Optional[Set[str]] = None,
    max_entries: int = MAX_ZIP_ENTRIES,
    max_entry_bytes: int = MAX_ZIP_ENTRY_UNCOMPRESSED_BYTES,
    max_total_bytes: int = MAX_ZIP_TOTAL_UNCOMPRESSED_BYTES,
    tool: Optional[Tuple[str, str]] = None,
    list_fn: Optional[Callable[[str, Tuple[str, str]], List[Tuple[str, int, bool]]]] = None,
    read_fn: Optional[Callable[[str, str, Tuple[str, str], int], bytes]] = None,
) -> Tuple[List[Dict[str, object]], List[Dict[str, str]]]:
    """Inspect a .rar archive safely without extracting to disk (same guards as .zip)."""
    active_tool = tool or find_rar_tool()
    if active_tool is None:
        raise FileNotFoundError("No RAR extractor (7z/7za/unrar) found on PATH")

    exts = supported_exts if supported_exts is not None else SUPPORTED_EXTS
    accepted: List[Dict[str, object]] = []
    rejected: List[Dict[str, str]] = []

    clean_path = rar_path[4:] if rar_path.startswith("\\\\?\\") else rar_path
    if list_fn is not None:
        raw_entries = list_fn(rar_path, active_tool)
    else:
        kind, exe = active_tool
        if kind == "7z":
            proc = subprocess.run([exe, "l", "-slt", "-sccUTF-8", clean_path], capture_output=True, timeout=60)
            if proc.returncode != 0:
                raise RuntimeError(proc.stderr.decode("utf-8", errors="replace").strip() or "7z list failed")
            raw_entries = _parse_7z_slt_output(proc.stdout.decode("utf-8", errors="replace"))
        else:
            proc = subprocess.run([exe, "lb", clean_path], capture_output=True, timeout=60)
            if proc.returncode != 0:
                raise RuntimeError(proc.stderr.decode("utf-8", errors="replace").strip() or "unrar list failed")
            raw_entries = [
                (ln.strip(), 0, ln.strip().endswith(("/", "\\")))
                for ln in proc.stdout.decode("utf-8", errors="replace").splitlines()
                if ln.strip()
            ]

    if len(raw_entries) > max_entries:
        rejected.append(
            {
                "entry": "<archive>",
                "reason": f"rar_bomb_entry_count: {len(raw_entries)} > {max_entries}",
            }
        )
        return accepted, rejected

    total_uncompressed = 0
    for raw_name, declared_size, is_dir in raw_entries:
        if is_dir:
            continue
        try:
            inner_norm = validate_zip_entry_name(raw_name)
        except ValueError as exc:
            rejected.append({"entry": raw_name, "reason": str(exc)})
            continue

        base = posixpath.basename(inner_norm)
        if base.startswith("~$") or base.startswith("."):
            continue

        ext = os.path.splitext(base)[1].lower()
        if ext not in exts:
            continue

        if declared_size > max_entry_bytes:
            rejected.append(
                {
                    "entry": inner_norm,
                    "reason": f"rar_bomb_entry_size: {declared_size} > {max_entry_bytes}",
                }
            )
            continue

        archive_label = os.path.basename(clean_path) or clean_path
        vpath = f"{archive_label}!/{inner_norm}"
        try:
            raw_bytes = (
                read_fn(rar_path, raw_name, active_tool, max_entry_bytes)
                if read_fn is not None
                else read_rar_entry_bounded(
                    rar_path,
                    raw_name,
                    active_tool,
                    max_bytes=max_entry_bytes,
                    expected_size=declared_size,
                )
            )
            if declared_size > 0 and len(raw_bytes) == 0:
                raise RuntimeError(
                    f"rar_empty_extract: {vpath} declared {declared_size} bytes but extracted 0 bytes"
                )
        except Exception as exc:
            msg = str(exc)
            if msg.startswith("rar_empty_extract:"):
                msg = f"rar_empty_extract: {vpath} declared {declared_size} bytes but extracted 0 bytes"
            elif vpath not in msg:
                msg = f"{msg} ({vpath})"
            rejected.append({"entry": inner_norm, "reason": msg})
            continue

        total_uncompressed += len(raw_bytes)
        if total_uncompressed > max_total_bytes:
            rejected.append(
                {
                    "entry": inner_norm,
                    "reason": f"rar_bomb_total_size: {total_uncompressed} > {max_total_bytes}",
                }
            )
            break

        sha = hashlib.sha256(raw_bytes).hexdigest()
        accepted.append(
            {
                "inner_path": inner_norm,
                "rar_entry_name": raw_name,
                "ext": ext,
                "size": len(raw_bytes),
                "sha256": sha,
                "raw_bytes": raw_bytes,
            }
        )

    return accepted, rejected
