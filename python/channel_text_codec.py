#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Channel Text Codec
==================

Streaming Base64/Hex encoder-decoder for binary-to-text workflows.

This CLI is designed to stay compatible with the Excel/VBA implementation:
- no inserted line breaks
- no BOM
- tolerant Base64 decoding
- support for Base64 and Hex modes
- chunked processing for large files

Examples
--------
Encode a ZIP file to Base64 text:
    python channel_text_codec.py encode input.zip output.txt --mode base64

Decode Base64 text back to binary:
    python channel_text_codec.py decode input.txt output.zip --mode base64

Encode a binary file to Hex text:
    python channel_text_codec.py encode input.zip output.txt --mode hex

Decode Hex text back to binary:
    python channel_text_codec.py decode input.txt output.zip --mode hex
"""

import os
import sys
import argparse
import base64

# ==================== Optional progress bar ====================

try:
    from tqdm import tqdm
except Exception:  # pragma: no cover
    class tqdm:
        """Minimal fallback progress bar when tqdm is not available."""
        def __init__(self, total=None, unit="", unit_scale=False, desc=""):
            self.total = total

        def update(self, n):
            pass

        def close(self):
            pass

        def __enter__(self):
            return self

        def __exit__(self, exc_type, exc, tb):
            pass


# ==================== Chunk sizes ====================

ENCODE_BIN_CHUNK = 1 * 1024 * 1024      # 1 MiB binary per read operation
DECODE_TXT_CHUNK = 1536 * 1024          # ~1.5 MiB text per read operation


# ==================== Public API ====================

def encode_file_to_text(input_path: str, output_txt: str, mode: str = "base64"):
    """Encode a binary file into a text representation (Base64 or Hex)."""
    if not os.path.exists(input_path):
        raise FileNotFoundError(input_path)

    mode = mode.lower()
    if mode not in ("base64", "hex"):
        raise ValueError("mode must be 'base64' or 'hex'")

    size = os.path.getsize(input_path)

    with open(input_path, "rb") as fin, open(output_txt, "wb") as fout, \
         tqdm(total=size, unit="B", unit_scale=True, desc=f"Encode {mode}") as pbar:
        if mode == "base64":
            _encode_base64_stream(fin, fout, pbar)
        else:
            _encode_hex_stream(fin, fout, pbar)


def decode_text_to_file(input_txt: str, output_path: str, mode: str = "base64"):
    """Decode a text representation (Base64 or Hex) back into a binary file."""
    if not os.path.exists(input_txt):
        raise FileNotFoundError(input_txt)

    mode = mode.lower()
    if mode not in ("base64", "hex"):
        raise ValueError("mode must be 'base64' or 'hex'")

    size = os.path.getsize(input_txt)

    with open(input_txt, "rb") as fin, open(output_path, "wb") as fout, \
         tqdm(total=size, unit="B", unit_scale=True, desc=f"Decode {mode}") as pbar:
        if mode == "base64":
            _decode_base64_stream(fin, fout, pbar)
        else:
            _decode_hex_stream(fin, fout, pbar)


# ==================== Base64 streaming ====================

_B64_ALPHABET = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/"

# Lookup map for valid Base64 characters, including URL-safe variants.
_B64_MAP = {c: i for i, c in enumerate(_B64_ALPHABET)}
_B64_MAP["-"] = 62
_B64_MAP["_"] = 63


def _encode_base64_stream(fin, fout, pbar):
    """
    Stream Base64 encoding in a way that mirrors the VBA implementation:
    - process full 3-byte groups
    - only emit '=' padding at the very end
    - never insert line breaks
    """
    leftover = b""

    while True:
        chunk = fin.read(ENCODE_BIN_CHUNK)
        if not chunk:
            break

        data = leftover + chunk
        full = (len(data) // 3) * 3

        if full:
            # Encoding a multiple of 3 produces no '=' padding.
            out = base64.b64encode(data[:full])
            fout.write(out)
            leftover = data[full:]
        else:
            leftover = data

        pbar.update(len(chunk))

    if leftover:
        # Final 1-2 bytes with standard Base64 padding.
        fout.write(base64.b64encode(leftover))


def _decode_base64_stream(fin, fout, pbar):
    """
    Stream Base64 decoding in a tolerant way, similar to the VBA implementation:
    - ignores whitespace and unrelated characters
    - accepts URL-safe '-' and '_'
    - handles final 2- or 3-character tails without '=' padding
    """
    carry = ""

    while True:
        raw = fin.read(DECODE_TXT_CHUNK)
        if not raw:
            break

        s = carry + raw.decode("ascii", errors="ignore")
        s = _clean_base64(s)

        # Process complete quartets.
        proc = (len(s) // 4) * 4
        if proc:
            out = _b64_decode_quartets(s[:proc])
            if out:
                fout.write(out)

        carry = s[proc:]
        pbar.update(len(raw))

    # Process the final tail (length 2 or 3) if present.
    if carry:
        out = _b64_decode_final(carry)
        if out:
            fout.write(out)


def _clean_base64(s: str) -> str:
    """Keep only valid Base64 / URL-safe Base64 characters."""
    allowed = set("ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/=-_")
    return "".join(ch for ch in s if ch in allowed)


def _b64_decode_quartets(s: str) -> bytes:
    """
    Decode a Base64 string whose length is divisible by 4.
    Supports '=' padding in positions 3 and/or 4 of each quartet.
    """
    length = len(s)
    if length % 4 != 0:
        raise ValueError("Base64 length not divisible by 4")

    out = bytearray()

    for i in range(0, length, 4):
        a_ch, b_ch, c_ch, d_ch = s[i], s[i + 1], s[i + 2], s[i + 3]

        a = _B64_MAP.get(a_ch, -1)
        b = _B64_MAP.get(b_ch, -1)
        if a < 0 or b < 0:
            raise ValueError("Invalid Base64 quartet")

        if c_ch == "=":
            # xx== -> 1 byte
            val = (a << 18) | (b << 12)
            out.append((val >> 16) & 0xFF)

        elif d_ch == "=":
            # xxx= -> 2 bytes
            c = _B64_MAP.get(c_ch, -1)
            if c < 0:
                raise ValueError("Invalid Base64 quartet")
            val = (a << 18) | (b << 12) | (c << 6)
            out.append((val >> 16) & 0xFF)
            out.append((val >> 8) & 0xFF)

        else:
            c = _B64_MAP.get(c_ch, -1)
            d = _B64_MAP.get(d_ch, -1)
            if c < 0 or d < 0:
                raise ValueError("Invalid Base64 quartet")
            val = (a << 18) | (b << 12) | (c << 6) | d
            out.append((val >> 16) & 0xFF)
            out.append((val >> 8) & 0xFF)
            out.append(val & 0xFF)

    return bytes(out)


def _b64_decode_final(s: str) -> bytes:
    """
    Decode a trailing Base64 remainder of length 2 or 3 without '=' padding.
    Compatible with the VBA final-tail handling.
    """
    s = _clean_base64(s)
    length = len(s)

    if length == 0:
        return b""
    if length == 1:
        raise ValueError("Invalid trailing Base64 length of 1")

    if length % 4 == 0:
        return _b64_decode_quartets(s)

    out = bytearray()

    if length == 2:
        a = _B64_MAP.get(s[0], -1)
        b = _B64_MAP.get(s[1], -1)
        if a < 0 or b < 0:
            raise ValueError("Invalid trailing Base64 sequence (length 2)")
        x = (a << 6) | b
        out.append((x >> 4) & 0xFF)

    elif length == 3:
        a = _B64_MAP.get(s[0], -1)
        b = _B64_MAP.get(s[1], -1)
        c = _B64_MAP.get(s[2], -1)
        if a < 0 or b < 0 or c < 0:
            raise ValueError("Invalid trailing Base64 sequence (length 3)")
        x = (a << 12) | (b << 6) | c
        out.append((x >> 10) & 0xFF)
        out.append((x >> 2) & 0xFF)

    else:
        raise ValueError("Invalid trailing Base64 length")

    return bytes(out)


# ==================== Hex streaming ====================

_HEX_ALLOWED = set("0123456789abcdefABCDEF")


def _encode_hex_stream(fin, fout, pbar):
    """Stream binary data to uppercase hexadecimal ASCII text."""
    while True:
        chunk = fin.read(ENCODE_BIN_CHUNK)
        if not chunk:
            break

        fout.write(chunk.hex().upper().encode("ascii"))
        pbar.update(len(chunk))


def _decode_hex_stream(fin, fout, pbar):
    """Stream hexadecimal text back into binary data."""
    carry = ""

    while True:
        raw = fin.read(DECODE_TXT_CHUNK)
        if not raw:
            break

        s = carry + raw.decode("ascii", errors="ignore")
        s = _filter_hex(s)

        proc = (len(s) // 2) * 2
        if proc:
            out = bytes(int(s[i:i + 2], 16) for i in range(0, proc, 2))
            fout.write(out)

        carry = s[proc:]
        pbar.update(len(raw))

    if carry:
        raise ValueError("Odd number of hex digits at end of file")


def _filter_hex(s: str) -> str:
    """Keep only valid hexadecimal characters."""
    return "".join(ch for ch in s if ch in _HEX_ALLOWED)


# ==================== CLI ====================

def main():
    parser = argparse.ArgumentParser(
        description=(
            "Streaming Base64/Hex codec compatible with the Excel/VBA workflow "
            "(no inserted line breaks, no BOM)."
        )
    )
    sub = parser.add_subparsers(dest="cmd", required=True)

    enc = sub.add_parser("encode", help="Binary file -> text file")
    enc.add_argument("input", help="Input binary file (for example .zip)")
    enc.add_argument("output", help="Output text file (Base64 or Hex)")
    enc.add_argument(
        "--mode",
        choices=["base64", "hex"],
        default="base64",
        help="Encoding mode (default: base64)",
    )

    dec = sub.add_parser("decode", help="Text file -> binary file")
    dec.add_argument("input", help="Input text file (Base64 or Hex)")
    dec.add_argument("output", help="Output binary file")
    dec.add_argument(
        "--mode",
        choices=["base64", "hex"],
        default="base64",
        help="Encoding mode of the input text file (default: base64)",
    )

    args = parser.parse_args()

    try:
        if args.cmd == "encode":
            encode_file_to_text(args.input, args.output, args.mode)
        else:
            decode_text_to_file(args.input, args.output, args.mode)
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()