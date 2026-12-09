#!/usr/bin/env python3
"""Solid OPC Repack + Zstandard compressor for .xlsx, .xlsm, .docx, and .pptx files."""

from __future__ import annotations

import argparse
import hashlib
import struct
import time
import zipfile
from pathlib import Path

try:
    from compression import zstd as _stdlib_zstd  # Python 3.14+
except ImportError:
    _stdlib_zstd = None
    try:
        import zstandard as _zstd_pkg
    except ImportError as exc:
        raise SystemExit("Install dependency first: pip install zstandard") from exc

MAGIC = b"OPCZSTD\x01"
ENTRY_HDR = struct.Struct("<HB7sIH")  # orig_idx, compress_type, date_time, ext_attr, name_len


def compress_zstd(data: bytes, level: int = 9) -> bytes:
    """Compress raw bytes with Zstandard."""
    if _stdlib_zstd is not None:
        return _stdlib_zstd.compress(data, level=level)
    return _zstd_pkg.ZstdCompressor(level=level).compress(data)


def decompress_zstd(data: bytes) -> bytes:
    """Decompress Zstandard payload."""
    if _stdlib_zstd is not None:
        return _stdlib_zstd.decompress(data)
    return _zstd_pkg.ZstdDecompressor().decompress(data)


def read_opc_entries(opc_path: Path) -> list[dict]:
    """Extract all uncompressed parts and ZIP metadata from an OPC file."""
    entries = []
    with zipfile.ZipFile(opc_path, "r") as zf:
        for idx, info in enumerate(zf.infolist()):
            entries.append({
                "orig_idx": idx,
                "name": info.filename,
                "compress_type": info.compress_type,
                "dt_bytes": struct.pack("<H5B", *info.date_time),
                "ext_attr": info.external_attr,
                "data": zf.read(info.filename),
            })
    return entries


def build_solid_stream(entries: list[dict]) -> bytes:
    """Group parts by file extension to maximize cross-sheet Zstd dictionary matches."""
    grouped = sorted(entries, key=lambda e: (Path(e["name"]).suffix, e["name"]))
    manifest = bytearray(struct.pack("<H", len(grouped)))
    payload = bytearray()
    for ent in grouped:
        name_b = ent["name"].encode("utf-8")
        manifest += ENTRY_HDR.pack(
            ent["orig_idx"], ent["compress_type"], ent["dt_bytes"], ent["ext_attr"], len(name_b)
        )
        manifest += name_b + struct.pack("<I", len(ent["data"]))
        payload += ent["data"]
    return bytes(manifest + payload)


def parse_solid_stream(solid: bytes) -> list[dict]:
    """Reconstruct entries and restore original archive order from solid stream."""
    count = struct.unpack_from("<H", solid, 0)[0]
    ptr, meta = 2, []
    for _ in range(count):
        orig_idx, ctype, dt_b, ext_attr, nlen = ENTRY_HDR.unpack_from(solid, ptr)
        ptr += ENTRY_HDR.size
        name = solid[ptr : ptr + nlen].decode("utf-8")
        ptr += nlen
        raw_len = struct.unpack_from("<I", solid, ptr)[0]
        ptr += 4
        meta.append((orig_idx, ctype, dt_b, ext_attr, name, raw_len))

    entries = []
    for orig_idx, ctype, dt_b, ext_attr, name, raw_len in meta:
        entries.append({
            "orig_idx": orig_idx,
            "name": name,
            "compress_type": ctype,
            "dt_bytes": dt_b,
            "ext_attr": ext_attr,
            "data": solid[ptr : ptr + raw_len],
        })
        ptr += raw_len
    return sorted(entries, key=lambda e: e["orig_idx"])


def write_opc_entries(entries: list[dict], out_path: Path, exact: bool = False) -> None:
    """Write restored parts into a valid .xlsx/.docx/.pptx archive."""
    with zipfile.ZipFile(out_path, "w") as zf:
        for ent in entries:
            zi = zipfile.ZipInfo(ent["name"], date_time=struct.unpack("<H5B", ent["dt_bytes"]))
            zi.external_attr = ent["ext_attr"]
            ctype = ent["compress_type"] if exact else zipfile.ZIP_STORED
            zf.writestr(zi, ent["data"], compress_type=ctype)


def pack_opc(input_path: Path, output_path: Path, level: int = 9) -> tuple[int, int]:
    """Pack an OPC file (.xlsx) into a solid Zstd archive (.opcz)."""
    solid = build_solid_stream(read_opc_entries(input_path))
    compressed = MAGIC + compress_zstd(solid, level=level)
    output_path.write_bytes(compressed)
    return input_path.stat().st_size, len(compressed)


def unpack_opc(archive_path: Path, output_path: Path, exact: bool = False) -> tuple[int, int]:
    """Restore an .opcz archive back into an Excel-compatible .xlsx file."""
    blob = archive_path.read_bytes()
    if not blob.startswith(MAGIC):
        raise ValueError(f"Invalid archive header in {archive_path}")
    entries = parse_solid_stream(decompress_zstd(blob[len(MAGIC) :]))
    write_opc_entries(entries, output_path, exact=exact)
    return len(blob), output_path.stat().st_size


def verify_roundtrip(opc_path: Path, level: int = 9) -> bool:
    """Verify every internal XML/media file matches SHA-256 after round-trip."""
    orig = read_opc_entries(opc_path)
    restored = parse_solid_stream(decompress_zstd(compress_zstd(build_solid_stream(orig), level)))
    if len(orig) != len(restored):
        return False
    return all(
        a["name"] == b["name"] and hashlib.sha256(a["data"]).digest() == hashlib.sha256(b["data"]).digest()
        for a, b in zip(orig, restored)
    )


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Solid OPC Repack + Zstandard compressor for .xlsx")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_pack = sub.add_parser("pack", help="Compress .xlsx into .opcz")
    p_pack.add_argument("input", type=Path, help="Input .xlsx file")
    p_pack.add_argument("-o", "--output", type=Path, help="Output .opcz path (default: <input>.opcz)")
    p_pack.add_argument("-l", "--level", type=int, default=9, help="Zstd level 1-22 (default: 9)")

    p_unpack = sub.add_parser("unpack", help="Restore .opcz back to .xlsx")
    p_unpack.add_argument("input", type=Path, help="Input .opcz archive")
    p_unpack.add_argument("-o", "--output", type=Path, help="Output .xlsx path")
    p_unpack.add_argument("--exact", action="store_true", help="Re-DEFLATE inner entries (smaller .xlsx, slower)")

    p_ver = sub.add_parser("verify", help="Verify lossless SHA-256 round-trip of all internal files")
    p_ver.add_argument("input", type=Path, help="Input .xlsx file")
    p_ver.add_argument("-l", "--level", type=int, default=9, help="Zstd level 1-22 (default: 9)")
    return parser


def main() -> None:
    args = build_parser().parse_args()
    t0 = time.perf_counter()
    if args.cmd == "pack":
        out = args.output or args.input.with_suffix(args.input.suffix + ".opcz")
        in_sz, out_sz = pack_opc(args.input, out, level=args.level)
        ms = (time.perf_counter() - t0) * 1000
        print(f"Packed {args.input} -> {out}: {in_sz:,} B -> {out_sz:,} B ({out_sz/in_sz*100:.1f}%) in {ms:.1f} ms")
    elif args.cmd == "unpack":
        out = args.output or Path(str(args.input).removesuffix(".opcz"))
        in_sz, out_sz = unpack_opc(args.input, out, exact=args.exact)
        ms = (time.perf_counter() - t0) * 1000
        mode = "exact-DEFLATE" if args.exact else "fast-STORED"
        print(f"Unpacked {args.input} -> {out} [{mode}]: {in_sz:,} B -> {out_sz:,} B in {ms:.1f} ms")
    elif args.cmd == "verify":
        ok = verify_roundtrip(args.input, level=args.level)
        print(f"Verification {'PASSED' if ok else 'FAILED'} for {args.input}")
        raise SystemExit(0 if ok else 1)


if __name__ == "__main__":
    main()
