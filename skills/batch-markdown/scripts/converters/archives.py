"""Unified safe recursive archive unpacker (.zip, .tar*, .gz/.bz2/.xz, optional .7z/.rar)."""

from __future__ import annotations

import bz2
import gzip
import lzma
from pathlib import Path, PurePosixPath
import re
import shutil
import tarfile
import tempfile
from typing import Callable
import zipfile

from .common import (
    ARCHIVE_MAX_DEPTH,
    ARCHIVE_MAX_UNPACKED_BYTES,
    BINARY_SKIP_EXTS,
    is_junk_name,
    sanitize_filename,
)


def _decode_zip_member_name(zi: zipfile.ZipInfo) -> str:
    name = zi.filename
    if not (zi.flag_bits & 0x800):
        try:
            name = name.encode("cp437").decode("gb18030")
        except Exception:
            pass
    return name.replace("\\", "/")


def _is_safe_archive_path(name: str) -> bool:
    if not name or name.startswith("/") or re.match(r"^[A-Za-z]:", name):
        return False
    parts = PurePosixPath(name).parts
    return ".." not in parts


def _compound_suffix(name: str) -> str:
    low = name.lower()
    for suf in (".tar.gz", ".tar.bz2", ".tar.xz"):
        if low.endswith(suf):
            return suf
    return Path(name).suffix.lower()


def _detect_compound_archive_ext(path: Path) -> str:
    return _compound_suffix(path.name)


def _convert_inner_file(
    tmp_file: Path,
    decoded_name: str,
    idx: int,
    dst: Path,
    dst_root: Path,
    asset_subdir: Path,
    dispatch_fn: Callable[..., tuple[str | None, list[str], str, dict[str, object]]],
    depth: int,
) -> tuple[str | None, list[str]]:
    ext = Path(decoded_name).suffix.lower()
    if ext in BINARY_SKIP_EXTS:
        return None, []
    inner_asset_sub = asset_subdir / sanitize_filename(f"arc_{idx}_{Path(decoded_name).stem}")
    body_md, inner_flags, _inner_note, _inner_meta = dispatch_fn(
        tmp_file,
        dst=dst,
        dst_root=dst_root,
        asset_subdir=inner_asset_sub,
        archive_depth=depth + 1,
    )
    return body_md, inner_flags


def convert_archive(
    src: Path,
    dst: Path,
    dst_root: Path,
    asset_subdir: Path,
    dispatch_fn: Callable[..., tuple[str | None, list[str], str, dict[str, object]]],
    depth: int = 0,
) -> tuple[str, list[str], str, dict[str, object]]:
    """Safely unpack and convert supported archive formats recursively."""
    if depth >= ARCHIVE_MAX_DEPTH:
        return (
            f"# {src.name}\n\n> 已跳过：超过压缩包最大嵌套深度（{ARCHIVE_MAX_DEPTH}）。\n",
            [f"archive_depth_limit({depth})"],
            f"archive skipped (depth>={ARCHIVE_MAX_DEPTH})",
            {},
        )

    ext = _detect_compound_archive_ext(src)
    sections: list[str] = [f"# {src.name}"]
    flags: list[str] = []
    conv_ok = 0
    conv_skip = 0
    conv_fail = 0
    junk_skip = 0
    total_unpacked = 0

    def handle_member(decoded_name: str, tmp_file: Path, idx: int) -> None:
        nonlocal conv_ok, conv_skip, conv_fail
        try:
            body_md, inner_flags = _convert_inner_file(
                tmp_file, decoded_name, idx, dst, dst_root, asset_subdir, dispatch_fn, depth
            )
            if body_md is None:
                conv_skip += 1
                return
            conv_ok += 1
            flag_tag = f"\n\n> 风险标记: `{', '.join(inner_flags)}`" if inner_flags else ""
            sections.append(f"## File: {decoded_name}{flag_tag}\n\n{body_md.strip()}")
        except Exception as exc:
            conv_fail += 1
            sections.append(f"## File: {decoded_name}\n\n> 转换失败（{type(exc).__name__}）: {exc}")

    with tempfile.TemporaryDirectory() as td:
        td_path = Path(td)

        if ext == ".zip":
            with zipfile.ZipFile(src, "r") as zf:
                for idx, zi in enumerate(zf.infolist(), start=1):
                    if zi.is_dir():
                        continue
                    decoded_name = _decode_zip_member_name(zi)
                    if not _is_safe_archive_path(decoded_name):
                        conv_skip += 1
                        flags.append("archive_unsafe_entry_skipped")
                        continue
                    parts = PurePosixPath(decoded_name).parts
                    base_name = parts[-1] if parts else decoded_name
                    if "__MACOSX" in parts or is_junk_name(base_name):
                        junk_skip += 1
                        continue
                    total_unpacked += zi.file_size
                    if total_unpacked > ARCHIVE_MAX_UNPACKED_BYTES:
                        flags.append("archive_size_cap_reached")
                        sections.append(f"> 警告：压缩包解压累计超过 {ARCHIVE_MAX_UNPACKED_BYTES // (1024*1024)} MB 上限，剩余条目已跳过。")
                        break
                    m_ext = _compound_suffix(base_name)
                    if m_ext in BINARY_SKIP_EXTS:
                        conv_skip += 1
                        continue
                    tmp_file = td_path / f"item_{idx}{m_ext}"
                    with zf.open(zi, "r") as z_in, tmp_file.open("wb") as f_out:
                        shutil.copyfileobj(z_in, f_out)
                    handle_member(decoded_name, tmp_file, idx)
            engine_lbl = "zip-native"

        elif ext in {".tar", ".tar.gz", ".tgz", ".tar.bz2", ".tbz2", ".tar.xz", ".txz"}:
            with tarfile.open(src, "r:*") as tf:
                for idx, ti in enumerate(tf.getmembers(), start=1):
                    if not ti.isfile():
                        continue
                    decoded_name = ti.name.replace("\\", "/")
                    if not _is_safe_archive_path(decoded_name):
                        conv_skip += 1
                        flags.append("archive_unsafe_entry_skipped")
                        continue
                    parts = PurePosixPath(decoded_name).parts
                    base_name = parts[-1] if parts else decoded_name
                    if "__MACOSX" in parts or is_junk_name(base_name):
                        junk_skip += 1
                        continue
                    total_unpacked += ti.size
                    if total_unpacked > ARCHIVE_MAX_UNPACKED_BYTES:
                        flags.append("archive_size_cap_reached")
                        sections.append(f"> 警告：压缩包解压累计超过 {ARCHIVE_MAX_UNPACKED_BYTES // (1024*1024)} MB 上限，剩余条目已跳过。")
                        break
                    m_ext = _compound_suffix(base_name)
                    if m_ext in BINARY_SKIP_EXTS:
                        conv_skip += 1
                        continue
                    extracted = tf.extractfile(ti)
                    if extracted is None:
                        continue
                    tmp_file = td_path / f"item_{idx}{m_ext}"
                    with extracted, tmp_file.open("wb") as f_out:
                        shutil.copyfileobj(extracted, f_out)
                    handle_member(decoded_name, tmp_file, idx)
            engine_lbl = "tar-native"

        elif ext in {".gz", ".bz2", ".xz"}:
            opener = {".gz": gzip.open, ".bz2": bz2.open, ".xz": lzma.open}[ext]
            inner_name = src.name[: -len(ext)] or "content.txt"
            inner_ext = Path(inner_name).suffix.lower()
            tmp_file = td_path / f"item_1{inner_ext}"
            with opener(src, "rb") as f_in, tmp_file.open("wb") as f_out:
                copied = 0
                while True:
                    chunk = f_in.read(65536)
                    if not chunk:
                        break
                    copied += len(chunk)
                    if copied > ARCHIVE_MAX_UNPACKED_BYTES:
                        flags.append("archive_size_cap_reached")
                        break
                    f_out.write(chunk)
            handle_member(inner_name, tmp_file, 1)
            engine_lbl = f"{ext.lstrip('.')}-native"

        elif ext == ".7z":
            try:
                import py7zr  # type: ignore
            except ImportError as exc:
                raise RuntimeError("py7zr is required for .7z archives. Install with: pip install py7zr") from exc
            with py7zr.SevenZipFile(src, mode="r") as sz:
                sz.extractall(path=td_path)
            for idx, p in enumerate(sorted(td_path.rglob("*")), start=1):
                if not p.is_file():
                    continue
                decoded_name = p.relative_to(td_path).as_posix()
                if is_junk_name(p.name):
                    junk_skip += 1
                    continue
                total_unpacked += p.stat().st_size
                if total_unpacked > ARCHIVE_MAX_UNPACKED_BYTES:
                    flags.append("archive_size_cap_reached")
                    break
                handle_member(decoded_name, p, idx)
            engine_lbl = "7z-py7zr"

        elif ext == ".rar":
            try:
                import rarfile  # type: ignore
            except ImportError as exc:
                raise RuntimeError("rarfile is required for .rar archives. Install with: pip install rarfile") from exc
            with rarfile.RarFile(src) as rf:
                for idx, ri in enumerate(rf.infolist(), start=1):
                    if ri.is_dir():
                        continue
                    decoded_name = ri.filename.replace("\\", "/")
                    if not _is_safe_archive_path(decoded_name):
                        conv_skip += 1
                        flags.append("archive_unsafe_entry_skipped")
                        continue
                    if is_junk_name(Path(decoded_name).name):
                        junk_skip += 1
                        continue
                    total_unpacked += ri.file_size
                    if total_unpacked > ARCHIVE_MAX_UNPACKED_BYTES:
                        flags.append("archive_size_cap_reached")
                        break
                    m_ext = Path(decoded_name).suffix.lower()
                    tmp_file = td_path / f"item_{idx}{m_ext}"
                    with rf.open(ri) as r_in, tmp_file.open("wb") as f_out:
                        shutil.copyfileobj(r_in, f_out)
                    handle_member(decoded_name, tmp_file, idx)
            engine_lbl = "rar-rarfile"
        else:
            raise ValueError(f"Unsupported archive format: {ext}")

    if junk_skip:
        flags.append(f"archive_filtered_junk({junk_skip})")
    if conv_fail:
        flags.append(f"archive_inner_failed({conv_fail})")
    note = f"{engine_lbl} (ok={conv_ok}, skip={conv_skip}, junk={junk_skip}, fail={conv_fail})"
    return "\n\n".join(sections), flags, note, {"archive_entries_ok": conv_ok}
