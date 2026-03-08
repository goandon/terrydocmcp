"""
Terry Document MCP Server - Read and extract text from various document formats.

Supports:
  - HWP / HWPX (Korean word processor)
  - DOCX / XLSX / PPTX (Microsoft Office)
  - PDF
  - Plain text (TXT, MD, CSV, JSON, etc.)

Parsing logic ported from terryragsys/crawler.py.

Author: Terry kim <goandonh@gmail.com>
Co-Author: Claudie

Version: 0.1.0
"""

__version__ = "0.1.0"

import struct
import time
import zlib
import zipfile
from pathlib import Path
from typing import Optional

from fastmcp import FastMCP

mcp = FastMCP(
    "terry-doc",
    instructions="Extract text content from documents: HWP, HWPX, DOCX, XLSX, PPTX, PDF, and plain text files.",
)

# ---------------------------------------------------------------------------
# Text extraction helpers (ported from terryragsys/crawler.py)
# ---------------------------------------------------------------------------

TEXT_EXTENSIONS = {".md", ".txt", ".py", ".js", ".ts", ".yaml", ".yml", ".json", ".csv", ".log", ".ini", ".toml"}
KREUZBERG_EXTENSIONS = {".docx", ".pdf", ".pptx", ".xlsx"}


def _read_text_file(fp: Path) -> str:
    for enc in ("utf-8", "cp949", "euc-kr", "latin-1"):
        try:
            return fp.read_text(encoding=enc)
        except (UnicodeDecodeError, ValueError):
            continue
    return ""


def _extract_with_kreuzberg(fp: Path) -> str:
    from kreuzberg import extract_file_sync, ParsingError

    for attempt in range(2):
        try:
            result = extract_file_sync(fp)
            return result.content if result else ""
        except ParsingError as e:
            raise ValueError(f"Cannot parse {fp.name}: {e}") from e
        except RuntimeError as e:
            err_msg = str(e).lower()
            if "poison" in err_msg or "lock" in err_msg or "panic" in err_msg:
                if attempt == 0:
                    time.sleep(1)
                    continue
                raise RuntimeError(f"PDFium lock error on {fp.name}") from e
            raise
    return ""


def _extract_hwpx(fp: Path) -> str:
    try:
        from hwpx import TextExtractor
        paragraphs = []
        for section in TextExtractor(str(fp)):
            for para in section.paragraphs:
                text = para.text
                if text and text.strip():
                    paragraphs.append(text.strip())
        return "\n".join(paragraphs)
    except Exception as e:
        return _extract_hwpx_fallback(fp, e)


def _extract_hwpx_fallback(fp: Path, original_error: Exception) -> str:
    from bs4 import BeautifulSoup

    try:
        texts = []
        with zipfile.ZipFile(fp, "r") as zf:
            for name in sorted(zf.namelist()):
                if name.startswith("Contents/section") and name.endswith(".xml"):
                    with zf.open(name) as f:
                        soup = BeautifulSoup(f.read(), "lxml-xml")
                        for t_tag in soup.find_all("hp:t"):
                            if t_tag.string and t_tag.string.strip():
                                texts.append(t_tag.string.strip())
        if texts:
            return "\n".join(texts)
    except Exception:
        pass
    raise ValueError(f"Failed to extract HWPX: {original_error}")


def _extract_hwp(fp: Path) -> str:
    import olefile

    try:
        ole = olefile.OleFileIO(str(fp))
    except Exception as e:
        raise ValueError(f"Cannot open HWP file: {e}") from e

    try:
        if ole.exists("PrvText"):
            raw = ole.openstream("PrvText").read()
            text = raw.decode("utf-16-le", errors="ignore").strip()
            if len(text) > 50:
                return text
        return _extract_hwp_bodytext(ole)
    finally:
        ole.close()


def _extract_hwp_bodytext(ole) -> str:
    header = ole.openstream("FileHeader").read()
    is_compressed = (header[36] & 0x01) != 0

    paragraphs = []
    section_idx = 0

    while True:
        section_name = f"BodyText/Section{section_idx}"
        if not ole.exists(section_name):
            break

        data = ole.openstream(section_name).read()
        if is_compressed:
            try:
                data = zlib.decompress(data, -15)
            except zlib.error:
                section_idx += 1
                continue

        offset = 0
        while offset + 4 <= len(data):
            header_val = struct.unpack_from("<I", data, offset)[0]
            tag_id = header_val & 0x3FF
            size = (header_val >> 20) & 0xFFF
            offset += 4

            if size == 0xFFF:
                if offset + 4 > len(data):
                    break
                size = struct.unpack_from("<I", data, offset)[0]
                offset += 4

            if tag_id == 67 and offset + size <= len(data):
                chars = []
                i = 0
                while i + 1 < size:
                    code = struct.unpack_from("<H", data, offset + i)[0]
                    i += 2
                    if code < 0x0020:
                        if code in (
                            0x0001, 0x0002, 0x0003, 0x000B,
                            0x000C, 0x000D, 0x000E, 0x000F,
                            0x0010, 0x0011, 0x0012, 0x0013,
                            0x0014, 0x0015, 0x0016, 0x0017,
                        ):
                            i += 14
                        elif code == 0x0009:
                            chars.append("\t")
                        elif code == 0x000A:
                            chars.append("\n")
                    else:
                        chars.append(chr(code))
                text = "".join(chars).strip()
                if text:
                    paragraphs.append(text)

            offset += size

        section_idx += 1

    return "\n".join(paragraphs)


def _extract_text(fp: Path) -> str:
    ext = fp.suffix.lower()

    if ext in TEXT_EXTENSIONS:
        return _read_text_file(fp)
    if ext in KREUZBERG_EXTENSIONS:
        return _extract_with_kreuzberg(fp)
    if ext == ".hwpx":
        return _extract_hwpx(fp)
    if ext == ".hwp":
        return _extract_hwp(fp)

    raise ValueError(f"Unsupported file format: {ext}")


# ---------------------------------------------------------------------------
# MCP Tools
# ---------------------------------------------------------------------------

@mcp.tool()
def doc_read(
    file_path: str,
    max_chars: Optional[int] = None,
) -> str:
    """Extract text content from a document file.

    Supports HWP, HWPX, DOCX, XLSX, PPTX, PDF, and plain text formats.

    Args:
        file_path: Absolute path to the document file.
        max_chars: Optional limit on returned characters (default: no limit).

    Returns:
        Extracted plain text content.
    """
    fp = Path(file_path)
    if not fp.exists():
        raise FileNotFoundError(f"File not found: {file_path}")
    if not fp.is_file():
        raise ValueError(f"Not a file: {file_path}")

    text = _extract_text(fp)

    if max_chars and len(text) > max_chars:
        text = text[:max_chars] + f"\n\n[... truncated at {max_chars} chars, total {len(text)} chars]"

    return text


@mcp.tool()
def doc_info(file_path: str) -> dict:
    """Get basic info about a document file without extracting full text.

    Args:
        file_path: Absolute path to the document file.

    Returns:
        Dict with file name, size, format, and whether it's supported.
    """
    fp = Path(file_path)
    if not fp.exists():
        raise FileNotFoundError(f"File not found: {file_path}")

    ext = fp.suffix.lower()
    supported = ext in TEXT_EXTENSIONS | KREUZBERG_EXTENSIONS | {".hwp", ".hwpx"}

    return {
        "name": fp.name,
        "size_bytes": fp.stat().st_size,
        "extension": ext,
        "supported": supported,
        "format": _format_label(ext),
    }


def _format_label(ext: str) -> str:
    labels = {
        ".hwp": "HWP (Hangul Word Processor)",
        ".hwpx": "HWPX (Hangul Word Processor XML)",
        ".docx": "Microsoft Word",
        ".xlsx": "Microsoft Excel",
        ".pptx": "Microsoft PowerPoint",
        ".pdf": "PDF",
        ".txt": "Plain Text",
        ".md": "Markdown",
        ".csv": "CSV",
        ".json": "JSON",
    }
    return labels.get(ext, f"Unknown ({ext})")


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    mcp.run()
