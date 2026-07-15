"""Minimal pure-stdlib PDF text extractor (FlateDecode + Tj/TJ/' operators).

Good enough for machine-generated data sheets; not a general PDF library.
Supports simple encodings and CID fonts with ToUnicode CMaps.
"""
import re
import zlib


def _decompress_streams(data: bytes):
    """Yield decompressed content of every FlateDecode stream in the file."""
    for m in re.finditer(rb"stream\r?\n", data):
        start = m.end()
        end = data.find(b"endstream", start)
        if end == -1:
            continue
        raw = data[start:end].rstrip(b"\r\n")
        try:
            yield zlib.decompress(raw)
        except zlib.error:
            # Not flate-compressed (image, or raw stream) — try as-is if it
            # looks like a content stream.
            if b"Tj" in raw or b"TJ" in raw:
                yield raw


def _parse_tounicode_cmaps(data: bytes):
    """Collect code->unicode mappings from all ToUnicode CMap streams."""
    cmap = {}
    for stream in _decompress_streams(data):
        if b"beginbfchar" not in stream and b"beginbfrange" not in stream:
            continue
        for m in re.finditer(rb"beginbfchar(.*?)endbfchar", stream, re.S):
            for src, dst in re.findall(rb"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>", m.group(1)):
                code = int(src, 16)
                text = bytes.fromhex(dst.decode()).decode("utf-16-be", "ignore")
                cmap[code] = text
        for m in re.finditer(rb"beginbfrange(.*?)endbfrange", stream, re.S):
            for lo, hi, dst in re.findall(
                rb"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>", m.group(1)
            ):
                lo_i, hi_i = int(lo, 16), int(hi, 16)
                base = int(dst, 16)
                for i in range(hi_i - lo_i + 1):
                    cmap[lo_i + i] = chr(base + i)
    return cmap


_ESCAPES = {
    b"n": "\n", b"r": "\r", b"t": "\t", b"b": "\b", b"f": "\f",
    b"(": "(", b")": ")", b"\\": "\\",
}


def _decode_pdf_string(body: bytes, cmap):
    """Decode a (...) literal string body."""
    if cmap:
        # CID font: bytes are (usually 2-byte) codes. Try 2-byte first.
        out = []
        i = 0
        raw = _unescape_bytes(body)
        while i + 1 < len(raw):
            code = (raw[i] << 8) | raw[i + 1]
            if code in cmap:
                out.append(cmap[code])
                i += 2
                continue
            if raw[i] in cmap:
                out.append(cmap[raw[i]])
                i += 1
                continue
            out.append(chr(raw[i]) if 32 <= raw[i] < 127 else "")
            i += 1
        if i < len(raw):
            b = raw[i]
            out.append(cmap.get(b, chr(b) if 32 <= b < 127 else ""))
        return "".join(out)
    return _decode_plain(_unescape_bytes(body))


def _decode_plain(raw: bytes) -> str:
    """Decode a non-CID string, detecting UTF-16 (BOM or NUL-heavy) input."""
    if raw.startswith(b"\xfe\xff"):
        return raw[2:].decode("utf-16-be", "ignore")
    if len(raw) >= 2 and raw.count(0) >= len(raw) // 2 - 1 and raw[0] == 0:
        return raw.decode("utf-16-be", "ignore")
    return raw.decode("latin-1", "ignore").replace("\x00", "")


def _unescape_bytes(body: bytes) -> bytes:
    out = bytearray()
    i = 0
    while i < len(body):
        c = body[i:i + 1]
        if c == b"\\" and i + 1 < len(body):
            nxt = body[i + 1:i + 2]
            if nxt in _ESCAPES:
                out.extend(_ESCAPES[nxt].encode("latin-1"))
                i += 2
                continue
            if nxt.isdigit():  # octal \ddd
                j = i + 1
                oct_digits = b""
                while j < len(body) and len(oct_digits) < 3 and body[j:j + 1].isdigit():
                    oct_digits += body[j:j + 1]
                    j += 1
                out.append(int(oct_digits, 8) & 0xFF)
                i = j
                continue
            i += 2
            continue
        out.extend(c)
        i += 1
    return bytes(out)


_STRING_RE = re.compile(rb"\((?:[^()\\]|\\.)*\)|<[0-9A-Fa-f\s]+>")
_TEXTOP_RE = re.compile(
    rb"(\((?:[^()\\]|\\.)*\)|<[0-9A-Fa-f\s]+>|\[(?:[^\[\]\\]|\\.)*\])\s*(Tj|TJ|')"
)
_TD_RE = re.compile(rb"(-?[\d.]+)\s+(-?[\d.]+)\s+(Td|TD)|T\*|(BT)|(ET)")


def _extract_page_text(content: bytes, cmap) -> str:
    """Walk a content stream, emitting text with rough line breaks."""
    lines = []
    current = []

    def flush():
        if current:
            lines.append("".join(current))
            current.clear()

    # Interleave text-showing ops and line-move ops in document order.
    events = []
    for m in _TEXTOP_RE.finditer(content):
        events.append((m.start(), "text", m.group(1), m.group(2)))
    for m in _TD_RE.finditer(content):
        events.append((m.start(), "move", m.group(0), None))
    events.sort(key=lambda e: e[0])

    for _, kind, payload, op in events:
        if kind == "move":
            flush()
            continue
        if op in (b"Tj", b"'"):
            current.append(_decode_one(payload, cmap))
        else:  # TJ array
            for sm in _STRING_RE.finditer(payload):
                current.append(_decode_one(sm.group(0), cmap))
    flush()
    return "\n".join(l for l in lines if l.strip())


def _decode_one(token: bytes, cmap) -> str:
    if token.startswith(b"("):
        return _decode_pdf_string(token[1:-1], cmap)
    if token.startswith(b"<"):
        hexstr = re.sub(rb"\s", b"", token[1:-1])
        if len(hexstr) % 2:
            hexstr += b"0"
        raw = bytes.fromhex(hexstr.decode())
        if cmap:
            out = []
            i = 0
            while i + 1 < len(raw):
                code = (raw[i] << 8) | raw[i + 1]
                out.append(cmap.get(code, ""))
                i += 2
            return "".join(out)
        return _decode_plain(raw)
    return ""


def extract_pages(path):
    """Return a list of text blocks, one per content stream (≈ one per page)."""
    data = open(path, "rb").read()
    cmap = _parse_tounicode_cmaps(data)
    pages = []
    for stream in _decompress_streams(data):
        if b"Tj" not in stream and b"TJ" not in stream and b"'" not in stream:
            continue
        text = _extract_page_text(stream, cmap)
        if text.strip():
            pages.append(text)
    return pages


def extract_text(path) -> str:
    return "\n\n".join(extract_pages(path))


if __name__ == "__main__":
    import sys
    print(extract_text(sys.argv[1]))
