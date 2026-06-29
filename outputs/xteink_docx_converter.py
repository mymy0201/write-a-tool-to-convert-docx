#!/usr/bin/env python3
"""
Convert DOCX files into Xteink-friendly reading files.

Public Xteink X3/X4 coverage documents EPUB and TXT support. A public binary
spec for a proprietary .xtc ebook container was not available from Xteink, but
liashkov.site's EPUB-to-XTC converter exposes a client-side XTC/XTCH page-image
container. This tool follows that container layout for --format xtc/xtch and
also emits optimized EPUB/TXT fallback files.
"""

from __future__ import annotations

import argparse
import html
import io
import math
import mimetypes
import posixpath
import re
import struct
import sys
import textwrap
import uuid
import zipfile
from dataclasses import dataclass
from datetime import UTC, datetime
from pathlib import Path
from typing import Iterable
from xml.etree import ElementTree as ET

try:
    import numpy as np
    from PIL import Image, ImageDraw, ImageFont
except ImportError:  # pragma: no cover - handled at runtime for optional paths
    np = None
    Image = None
    ImageDraw = None
    ImageFont = None


NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "v": "urn:schemas-microsoft-com:vml",
}

W = f"{{{NS['w']}}}"
R = f"{{{NS['r']}}}"
REL = f"{{{NS['rel']}}}"
A = f"{{{NS['a']}}}"
V = f"{{{NS['v']}}}"

FORMAT_DESCRIPTIONS = {
    "xtc": "Fast 1-bit Xteink page-image container (.xtc, XTC/XTG).",
    "xtch": "High-quality 2-bit grayscale Xteink page-image container (.xtch, XTCH/XTH).",
    "epub": "Optimized EPUB fallback with grayscale JPEG images and e-paper CSS.",
    "txt": "UTF-8 plain text fallback with optional image placeholders.",
}


class DocxError(RuntimeError):
    """Raised when the input file is not a readable DOCX document."""


@dataclass(frozen=True)
class Block:
    kind: str
    text: str
    level: int = 0
    asset_name: str = ""


@dataclass(frozen=True)
class ImageAsset:
    name: str
    source_path: str
    data: bytes
    media_type: str


@dataclass(frozen=True)
class ConvertedDocument:
    blocks: list[Block]
    images: list[ImageAsset]


def _read_zip_xml(docx: zipfile.ZipFile, name: str) -> ET.Element:
    try:
        data = docx.read(name)
    except KeyError as exc:
        raise DocxError(f"Missing required DOCX part: {name}") from exc
    try:
        return ET.fromstring(data)
    except ET.ParseError as exc:
        raise DocxError(f"Invalid XML in DOCX part: {name}") from exc


def _relationship_targets(docx: zipfile.ZipFile) -> dict[str, str]:
    try:
        root = ET.fromstring(docx.read("word/_rels/document.xml.rels"))
    except KeyError:
        return {}
    except ET.ParseError as exc:
        raise DocxError("Invalid XML in word/_rels/document.xml.rels") from exc

    targets: dict[str, str] = {}
    for rel in root.findall(f"{REL}Relationship"):
        rel_id = rel.attrib.get("Id")
        target = rel.attrib.get("Target")
        if rel_id and target:
            targets[rel_id] = target
    return targets


class ImageRegistry:
    def __init__(self, docx: zipfile.ZipFile, rels: dict[str, str]) -> None:
        self._docx = docx
        self._rels = rels
        self._by_rel_id: dict[str, ImageAsset] = {}
        self._assets: list[ImageAsset] = []

    @property
    def assets(self) -> list[ImageAsset]:
        return list(self._assets)

    def register(self, rel_id: str) -> ImageAsset | None:
        if not rel_id:
            return None
        if rel_id in self._by_rel_id:
            return self._by_rel_id[rel_id]

        target = self._rels.get(rel_id)
        if not target:
            return None
        source_path = _word_part_path(target)
        try:
            data = self._docx.read(source_path)
        except (KeyError, zipfile.BadZipFile) as exc:
            print(f"Warning: Could not read image asset '{source_path}': {exc}", file=sys.stderr)
            return None

        suffix = Path(source_path).suffix.lower() or ".bin"
        name = f"image{len(self._assets) + 1:03d}{suffix}"
        media_type = mimetypes.guess_type(name)[0] or "application/octet-stream"
        asset = ImageAsset(name=name, source_path=source_path, data=data, media_type=media_type)
        self._by_rel_id[rel_id] = asset
        self._assets.append(asset)
        return asset


def _word_part_path(target: str) -> str:
    if target.startswith("/"):
        return posixpath.normpath(target.lstrip("/"))
    return posixpath.normpath(posixpath.join("word", target))


def _node_items(node: ET.Element, rels: dict[str, str], images: ImageRegistry) -> list[Block]:
    items: list[Block] = []
    text_chunks: list[str] = []

    def flush_text() -> None:
        text = normalize_inline_whitespace("".join(text_chunks))
        if text:
            items.append(Block("text", text))
        text_chunks.clear()

    def append_image(rel_id: str) -> None:
        asset = images.register(rel_id)
        if asset is None:
            return
        flush_text()
        items.append(Block("image", f"[Image: {asset.name}]", asset_name=asset.name))

    def walk(elem: ET.Element) -> None:
        tag = elem.tag
        if tag in {f"{W}del", f"{W}delText"}:
            return
        if tag == f"{W}t":
            text_chunks.append(elem.text or "")
        elif tag == f"{W}tab":
            text_chunks.append("\t")
        elif tag == f"{W}br":
            text_chunks.append("\n")
        elif tag == f"{W}cr":
            text_chunks.append("\n")
        elif tag == f"{W}noBreakHyphen":
            text_chunks.append("-")
        elif tag == f"{W}softHyphen":
            text_chunks.append("-")
        elif tag == f"{W}sym":
            symbol = elem.attrib.get(f"{W}char")
            if symbol:
                text_chunks.append(chr(int(symbol, 16)))
        elif tag == f"{A}blip":
            append_image(elem.attrib.get(f"{R}embed", ""))
            return
        elif tag == f"{V}imagedata":
            append_image(elem.attrib.get(f"{R}id", ""))
            return
        elif tag == f"{W}hyperlink":
            before = len(text_chunks)
            for child in elem:
                walk(child)
            rel_id = elem.attrib.get(f"{R}id")
            target = rels.get(rel_id or "")
            if target and len(text_chunks) > before:
                text_chunks.append(f" ({target})")
            return

        for child in elem:
            walk(child)

    walk(node)
    flush_text()
    return items


def _paragraph_style(paragraph: ET.Element) -> str:
    style = paragraph.find("w:pPr/w:pStyle", NS)
    return style.attrib.get(f"{W}val", "") if style is not None else ""


def _heading_level(paragraph: ET.Element) -> int:
    style = _paragraph_style(paragraph)
    match = re.search(r"heading\s*(\d+)$|Heading(\d+)$", style, re.I)
    if match:
        return int(match.group(1) or match.group(2))
    outline = paragraph.find("w:pPr/w:outlineLvl", NS)
    if outline is not None:
        try:
            return int(outline.attrib.get(f"{W}val", "0")) + 1
        except ValueError:
            return 0
    return 0


def _is_list_item(paragraph: ET.Element) -> bool:
    if paragraph.find("w:pPr/w:numPr", NS) is not None:
        return True
    style = _paragraph_style(paragraph).lower()
    compact = re.sub(r"[^a-z0-9]+", "", style)
    return compact.startswith(("listbullet", "listnumber", "listparagraph"))


def _classify_paragraph_items(paragraph: ET.Element, rels: dict[str, str], images: ImageRegistry) -> list[Block]:
    items = _node_items(paragraph, rels, images)
    if not items:
        return []

    level = _heading_level(paragraph)
    is_list = _is_list_item(paragraph)
    blocks: list[Block] = []
    for item in items:
        if item.kind == "image":
            blocks.append(item)
        elif level:
            blocks.append(Block("heading", item.text, min(level, 6)))
        elif is_list:
            blocks.append(Block("list_item", item.text))
        else:
            blocks.append(Block("paragraph", item.text))
    return blocks


def _iter_table_rows(table: ET.Element, rels: dict[str, str], images: ImageRegistry) -> Iterable[Block]:
    for row in table.findall("w:tr", NS):
        cells: list[str] = []
        for cell in row.findall("w:tc", NS):
            parts: list[str] = []
            for paragraph in cell.findall(".//w:p", NS):
                for block in _node_items(paragraph, rels, images):
                    if block.kind == "image":
                        parts.append(block.text)
                    elif block.text:
                        parts.append(block.text)
            cells.append(" ".join(parts))
        if any(cells):
            yield Block("table_row", " | ".join(cells))


def extract_docx_document(input_docx: Path) -> ConvertedDocument:
    if not input_docx.is_file():
        raise DocxError(f"Input file does not exist: {input_docx}")
    if input_docx.suffix.lower() != ".docx":
        raise DocxError("Input must be a .docx file")

    try:
        with zipfile.ZipFile(input_docx) as docx:
            document = _read_zip_xml(docx, "word/document.xml")
            rels = _relationship_targets(docx)
            images = ImageRegistry(docx, rels)
            blocks = _extract_body_blocks(document, rels, images)
            return ConvertedDocument(blocks=blocks, images=images.assets)
    except zipfile.BadZipFile as exc:
        raise DocxError("Input is not a valid DOCX/ZIP file") from exc


def _extract_body_blocks(
    document: ET.Element,
    rels: dict[str, str],
    images: ImageRegistry,
) -> list[Block]:

    body = document.find("w:body", NS)
    if body is None:
        raise DocxError("DOCX document has no word/body element")

    blocks: list[Block] = []
    for child in body:
        if child.tag == f"{W}p":
            blocks.extend(_classify_paragraph_items(child, rels, images))
        elif child.tag == f"{W}tbl":
            blocks.extend(_iter_table_rows(child, rels, images))

    return blocks


def normalize_inline_whitespace(text: str) -> str:
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    lines = [re.sub(r"[ \t]+", " ", line).strip() for line in text.split("\n")]
    return "\n".join(line for line in lines if line).strip()


def _wrap_preserving_newlines(text: str, width: int) -> str:
    if width <= 0:
        return text
    wrapped_lines: list[str] = []
    for line in text.splitlines() or [""]:
        if not line:
            wrapped_lines.append("")
        else:
            wrapped_lines.extend(
                textwrap.wrap(
                    line,
                    width=width,
                    break_long_words=False,
                    break_on_hyphens=False,
                    replace_whitespace=False,
                )
                or [line]
            )
    return "\n".join(wrapped_lines)


def blocks_to_text(
    blocks: Iterable[Block],
    *,
    wrap_width: int = 0,
    image_placeholders: bool = True,
) -> str:
    rendered: list[str] = []
    for block in blocks:
        if block.kind == "image":
            if image_placeholders:
                rendered.append(block.text)
            continue
        text = _wrap_preserving_newlines(block.text, wrap_width)
        if block.kind == "heading":
            marker = "#" * max(1, min(block.level, 6))
            rendered.append(f"{marker} {text}")
        elif block.kind == "list_item":
            rendered.append(f"- {text}")
        else:
            rendered.append(text)
    return "\n\n".join(rendered).strip() + "\n"


def _guess_title(input_path: Path, blocks: list[Block]) -> str:
    for block in blocks:
        if block.kind == "heading":
            return block.text[:120]
    return input_path.stem


def blocks_to_html(blocks: Iterable[Block], title: str) -> str:
    parts = [
        "<?xml version='1.0' encoding='utf-8'?>",
        "<!DOCTYPE html>",
        "<html xmlns='http://www.w3.org/1999/xhtml'>",
        "<head>",
        f"<title>{html.escape(title)}</title>",
        "<meta charset='utf-8' />",
        "<style>body{font-family:serif;line-height:1.35;} img{max-width:100%;height:auto;} figure{margin:1em 0;} table{border-collapse:collapse;} td{border:1px solid #999;padding:0.25em;}</style>",
        "</head>",
        "<body>",
    ]

    open_list = False
    open_table = False

    def close_open_blocks() -> None:
        nonlocal open_list, open_table
        if open_list:
            parts.append("</ul>")
            open_list = False
        if open_table:
            parts.append("</table>")
            open_table = False

    for block in blocks:
        if block.kind == "image":
            close_open_blocks()
            alt = html.escape(block.text.strip("[]"))
            src = html.escape(f"images/{block.asset_name}")
            parts.append(f"<figure><img src=\"{src}\" alt=\"{alt}\" /></figure>")
            continue

        escaped = html.escape(block.text).replace("\n", "<br />")
        if block.kind == "list_item":
            if open_table:
                parts.append("</table>")
                open_table = False
            if not open_list:
                parts.append("<ul>")
                open_list = True
            parts.append(f"<li>{escaped}</li>")
            continue

        if block.kind == "table_row":
            if open_list:
                parts.append("</ul>")
                open_list = False
            if not open_table:
                parts.append("<table>")
                open_table = True
            cells = "".join(
                f"<td>{html.escape(cell.strip())}</td>" for cell in block.text.split(" | ")
            )
            parts.append(f"<tr>{cells}</tr>")
            continue

        close_open_blocks()

        if block.kind == "heading":
            level = max(1, min(block.level, 6))
            parts.append(f"<h{level}>{escaped}</h{level}>")
        else:
            parts.append(f"<p>{escaped}</p>")

    close_open_blocks()
    parts.extend(["</body>", "</html>"])
    return "\n".join(parts)


def write_text_output(path: Path, text: str, *, bom: bool = False) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    encoding = "utf-8-sig" if bom else "utf-8"
    path.write_text(text, encoding=encoding, newline="\n")


def write_extracted_images(path: Path, images: list[ImageAsset]) -> None:
    path.mkdir(parents=True, exist_ok=True)
    for image in images:
        (path / image.name).write_bytes(image.data)


def require_imaging() -> None:
    if Image is None or ImageDraw is None or ImageFont is None or np is None:
        raise DocxError("Pillow and NumPy are required for optimized EPUB images and real XTC output")


def optimize_image_asset(
    image: ImageAsset,
    *,
    index: int,
    max_width: int,
    grayscale: bool,
) -> ImageAsset | None:
    require_imaging()
    try:
        with Image.open(io.BytesIO(image.data)) as src:
            if src.width < 20 or src.height < 20:
                return None
            width, height = src.size
            if width > max_width:
                height = round(height * (max_width / width))
                width = max_width
            if height > 3072:
                width = round(width * (3072 / height))
                height = 3072

            canvas = Image.new("RGB", (width, height), "white")
            frame = src.convert("RGBA")
            if frame.size != (width, height):
                frame = frame.resize((width, height), Image.Resampling.LANCZOS)
            canvas.paste(frame, (0, 0), frame)
            if grayscale:
                canvas = canvas.convert("L").convert("RGB")

            buffer = io.BytesIO()
            canvas.save(buffer, format="JPEG", quality=85, optimize=True, progressive=False)
    except Exception:
        return image

    return ImageAsset(
        name=f"image{index:03d}.jpg",
        source_path=image.source_path,
        data=buffer.getvalue(),
        media_type="image/jpeg",
    )


def optimized_image_map(
    images: list[ImageAsset],
    *,
    max_width: int,
    grayscale: bool,
) -> tuple[list[ImageAsset], dict[str, str]]:
    optimized: list[ImageAsset] = []
    rename_map: dict[str, str] = {}
    for index, image in enumerate(images, start=1):
        processed = optimize_image_asset(
            image,
            index=index,
            max_width=max_width,
            grayscale=grayscale,
        )
        if processed is None:
            rename_map[image.name] = ""
            continue
        optimized.append(processed)
        rename_map[image.name] = processed.name
    return optimized, rename_map


def remap_image_blocks(blocks: list[Block], rename_map: dict[str, str]) -> list[Block]:
    remapped: list[Block] = []
    for block in blocks:
        if block.kind != "image":
            remapped.append(block)
            continue
        new_name = rename_map.get(block.asset_name, block.asset_name)
        if not new_name:
            continue
        remapped.append(Block("image", f"[Image: {new_name}]", asset_name=new_name))
    return remapped


def find_font_path(*names: str) -> str | None:
    candidates: list[Path] = []
    font_dirs = [
        Path("C:/Windows/Fonts"),
        Path("/usr/share/fonts/truetype/dejavu"),
        Path("/usr/share/fonts/truetype/liberation2"),
    ]
    for directory in font_dirs:
        for name in names:
            candidates.append(directory / name)
    for candidate in candidates:
        if candidate.is_file():
            return str(candidate)
    return None


def load_font(size: int, *, bold: bool = False):
    require_imaging()
    if bold:
        font_path = find_font_path("arialbd.ttf", "DejaVuSans-Bold.ttf", "LiberationSans-Bold.ttf")
    else:
        font_path = find_font_path("arial.ttf", "DejaVuSans.ttf", "LiberationSans-Regular.ttf")
    if font_path:
        return ImageFont.truetype(font_path, size)
    return ImageFont.load_default()


def text_width(draw, text: str, font) -> int:
    bbox = draw.textbbox((0, 0), text, font=font)
    return bbox[2] - bbox[0]


def wrap_for_pixels(draw, text: str, font, max_width: int) -> list[str]:
    wrapped: list[str] = []
    for logical_line in text.splitlines() or [""]:
        words = logical_line.split()
        if not words:
            wrapped.append("")
            continue
        line = words[0]
        for word in words[1:]:
            candidate = f"{line} {word}"
            if text_width(draw, candidate, font) <= max_width:
                line = candidate
            else:
                wrapped.append(line)
                line = word
        wrapped.append(line)
    return wrapped


def render_document_pages(
    document: ConvertedDocument,
    *,
    width: int,
    height: int,
    margin: int,
    font_size: int,
    line_height_percent: int,
) -> list:
    require_imaging()
    body_font = load_font(font_size)
    body_bold = load_font(font_size, bold=True)
    heading_font = load_font(max(font_size + 4, round(font_size * 1.15)), bold=True)
    image_lookup = {image.name: image for image in document.images}
    content_width = width - margin * 2
    content_height = height - margin * 2
    line_height = max(font_size + 4, round(font_size * line_height_percent / 100))

    pages = [Image.new("RGB", (width, height), "white")]
    draw = ImageDraw.Draw(pages[-1])
    y = margin

    def new_page() -> None:
        nonlocal draw, y
        pages.append(Image.new("RGB", (width, height), "white"))
        draw = ImageDraw.Draw(pages[-1])
        y = margin

    def ensure_space(required: int) -> None:
        if y > margin and y + required > height - margin:
            new_page()

    for block in document.blocks:
        if block.kind == "image":
            asset = image_lookup.get(block.asset_name)
            if not asset:
                continue
            try:
                with Image.open(io.BytesIO(asset.data)) as src:
                    frame = src.convert("RGB")
            except Exception:
                continue
            scale = min(content_width / frame.width, content_height / frame.height, 1.0)
            image_size = (max(1, round(frame.width * scale)), max(1, round(frame.height * scale)))
            if image_size != frame.size:
                frame = frame.resize(image_size, Image.Resampling.LANCZOS)
            ensure_space(frame.height + line_height // 2)
            x = margin + max(0, (content_width - frame.width) // 2)
            pages[-1].paste(frame, (x, y))
            y += frame.height + line_height // 2
            continue

        if block.kind == "heading":
            font = heading_font
            prefix = ""
            spacing_before = line_height // 2
            spacing_after = line_height // 2
        elif block.kind == "list_item":
            font = body_font
            prefix = "- "
            spacing_before = 0
            spacing_after = line_height // 3
        else:
            font = body_font if block.kind != "table_row" else body_bold
            prefix = ""
            spacing_before = 0
            spacing_after = line_height // 2

        lines = wrap_for_pixels(draw, prefix + block.text, font, content_width)
        block_height = len(lines) * line_height + spacing_before + spacing_after
        ensure_space(block_height)
        y += spacing_before
        for line in lines:
            if y + line_height > height - margin:
                new_page()
            draw.text((margin, y), line, fill="black", font=font)
            y += line_height
        y += spacing_after

    return pages


def apply_floyd_steinberg(gray: np.ndarray, *, bits: int, strength: float) -> np.ndarray:
    work = gray.astype(np.float32).copy()
    height, width = work.shape
    for y in range(height):
        for x in range(width):
            old = work[y, x]
            if bits == 1:
                new = 0.0 if old < 128 else 255.0
            elif old > 212:
                new = 255.0
            elif old > 127:
                new = 170.0
            elif old > 42:
                new = 85.0
            else:
                new = 0.0
            work[y, x] = new
            error = (old - new) * strength
            if x + 1 < width:
                work[y, x + 1] += error * 7 / 16
            if y + 1 < height:
                if x > 0:
                    work[y + 1, x - 1] += error * 3 / 16
                work[y + 1, x] += error * 5 / 16
                if x + 1 < width:
                    work[y + 1, x + 1] += error * 1 / 16
    return np.clip(np.rint(work), 0, 255).astype(np.uint8)


def page_to_gray_array(page, *, dither: bool, bits: int, dither_strength: float, negative: bool) -> np.ndarray:
    require_imaging()
    gray = np.asarray(page.convert("L"), dtype=np.uint8)
    if dither:
        gray = apply_floyd_steinberg(gray, bits=bits, strength=dither_strength)
    if negative:
        gray = 255 - gray
    return gray


def encode_xtg(gray: np.ndarray) -> bytes:
    height, width = gray.shape
    row_bytes = math.ceil(width / 8)
    bitmap = bytearray(row_bytes * height)
    for y in range(height):
        for x in range(width):
            if gray[y, x] >= 128:
                bitmap[y * row_bytes + x // 8] |= 1 << (7 - (x % 8))
    header = bytearray(22)
    header[0:4] = b"XTG\0"
    struct.pack_into("<HHBBI", header, 4, width, height, 0, 0, len(bitmap))
    return bytes(header + bitmap)


def encode_xth(gray: np.ndarray) -> bytes:
    height, width = gray.shape
    col_bytes = math.ceil(height / 8)
    plane0 = bytearray(col_bytes * width)
    plane1 = bytearray(col_bytes * width)
    for x in range(width - 1, -1, -1):
        col_idx = width - 1 - x
        for y in range(height):
            value = gray[y, x]
            if value > 212:
                level = 0b00
            elif value > 127:
                level = 0b10
            elif value > 42:
                level = 0b01
            else:
                level = 0b11
            byte_idx = col_idx * col_bytes + y // 8
            bit = 1 << (7 - (y % 8))
            if level & 0b01:
                plane0[byte_idx] |= bit
            if level & 0b10:
                plane1[byte_idx] |= bit
    data_size = len(plane0) + len(plane1)
    header = bytearray(22)
    header[0:4] = b"XTH\0"
    struct.pack_into("<HHBBI", header, 4, width, height, 0, 0, data_size)
    return bytes(header + plane0 + plane1)


def utf8_field(text: str, size: int) -> bytes:
    encoded = text.encode("utf-8")[: max(0, size - 1)]
    return encoded + b"\0" * (size - len(encoded))


def build_xtc_container(
    pages: list[bytes],
    *,
    title: str,
    author: str,
    width: int,
    height: int,
    high_quality: bool,
) -> bytes:
    header_size = 56
    metadata_size = 256
    chapters_size = 0
    index_entry_size = 16
    metadata_offset = header_size
    chapter_offset = metadata_offset + metadata_size
    index_offset = chapter_offset + chapters_size
    page_data_offset = index_offset + len(pages) * index_entry_size

    page_offsets: list[tuple[int, int]] = []
    current_offset = page_data_offset
    for page in pages:
        page_offsets.append((current_offset, len(page)))
        current_offset += len(page)

    output = bytearray(current_offset)
    output[0:4] = b"XTCH" if high_quality else b"XTC\0"
    struct.pack_into("<HHBBBBIQQQQQ", output, 4, 1, len(pages), 0, 1, 0, 0, 1, metadata_offset, index_offset, page_data_offset, 0, chapter_offset)
    output[metadata_offset : metadata_offset + 128] = utf8_field(title, 128)
    output[metadata_offset + 128 : metadata_offset + 192] = utf8_field(author, 64)
    struct.pack_into("<IH", output, metadata_offset + 192, int(datetime.now(UTC).timestamp()), 0)

    index_pos = index_offset
    for offset, size in page_offsets:
        struct.pack_into("<Q I H H", output, index_pos, offset, size, width, height)
        index_pos += index_entry_size

    data_pos = page_data_offset
    for page in pages:
        output[data_pos : data_pos + len(page)] = page
        data_pos += len(page)
    return bytes(output)


def write_xtc_output(
    path: Path,
    title: str,
    document: ConvertedDocument,
    *,
    width: int,
    height: int,
    margin: int,
    font_size: int,
    line_height_percent: int,
    high_quality: bool,
    dither: bool,
    dither_strength: float,
    negative: bool,
) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    pages = render_document_pages(
        document,
        width=width,
        height=height,
        margin=margin,
        font_size=font_size,
        line_height_percent=line_height_percent,
    )
    bits = 2 if high_quality else 1
    encoded_pages = []
    for page in pages:
        gray = page_to_gray_array(
            page,
            dither=dither,
            bits=bits,
            dither_strength=dither_strength,
            negative=negative,
        )
        encoded_pages.append(encode_xth(gray) if high_quality else encode_xtg(gray))
    path.write_bytes(
        build_xtc_container(
            encoded_pages,
            title=title,
            author="",
            width=width,
            height=height,
            high_quality=high_quality,
        )
    )


def write_epub_output(
    path: Path,
    title: str,
    document: ConvertedDocument,
    *,
    language: str,
    max_image_width: int,
    grayscale_images: bool,
) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    book_id = f"urn:uuid:{uuid.uuid4()}"
    modified = datetime.now(UTC).strftime("%Y-%m-%dT%H:%M:%SZ")
    images, rename_map = optimized_image_map(
        document.images,
        max_width=max_image_width,
        grayscale=grayscale_images,
    )
    epub_document = ConvertedDocument(
        blocks=remap_image_blocks(document.blocks, rename_map),
        images=images,
    )
    content = blocks_to_html(epub_document.blocks, title)
    escaped_title = html.escape(title)
    image_manifest = "\n".join(
        f'    <item id="img{index:03d}" href="images/{html.escape(image.name)}" media-type="{html.escape(image.media_type)}"/>'
        for index, image in enumerate(epub_document.images, start=1)
    )
    if image_manifest:
        image_manifest = "\n" + image_manifest

    container_xml = """<?xml version="1.0" encoding="UTF-8"?>
<container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container">
  <rootfiles>
    <rootfile full-path="EPUB/package.opf" media-type="application/oebps-package+xml"/>
  </rootfiles>
</container>
"""
    package_opf = f"""<?xml version="1.0" encoding="UTF-8"?>
<package xmlns="http://www.idpf.org/2007/opf" version="3.0" unique-identifier="book-id">
  <metadata xmlns:dc="http://purl.org/dc/elements/1.1/">
    <dc:identifier id="book-id">{book_id}</dc:identifier>
    <dc:title>{escaped_title}</dc:title>
    <dc:language>{html.escape(language)}</dc:language>
    <meta property="dcterms:modified">{modified}</meta>
  </metadata>
  <manifest>
    <item id="nav" href="nav.xhtml" media-type="application/xhtml+xml" properties="nav"/>
    <item id="content" href="content.xhtml" media-type="application/xhtml+xml"/>{image_manifest}
  </manifest>
  <spine>
    <itemref idref="content"/>
  </spine>
</package>
"""
    nav_xhtml = f"""<?xml version="1.0" encoding="utf-8"?>
<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops">
<head><title>{escaped_title}</title></head>
<body><nav epub:type="toc"><h1>{escaped_title}</h1><ol><li><a href="content.xhtml">{escaped_title}</a></li></ol></nav></body>
</html>
"""

    with zipfile.ZipFile(path, "w") as epub:
        info = zipfile.ZipInfo("mimetype")
        info.compress_type = zipfile.ZIP_STORED
        epub.writestr(info, "application/epub+zip")
        epub.writestr("META-INF/container.xml", container_xml)
        epub.writestr("EPUB/package.opf", package_opf)
        epub.writestr("EPUB/nav.xhtml", nav_xhtml)
        epub.writestr("EPUB/content.xhtml", content)
        for image in epub_document.images:
            epub.writestr(f"EPUB/images/{image.name}", image.data)


def default_output_path(input_path: Path, output_format: str) -> Path:
    suffix = f".{output_format}"
    return input_path.with_suffix(suffix)


def device_dimensions(args: argparse.Namespace) -> tuple[int, int]:
    if args.device == "xteink-x3":
        return 528, 792
    if args.device == "custom":
        return args.width, args.height
    return 480, 800


def requested_format(args: argparse.Namespace) -> str:
    explicit_exports = [
        name
        for name in ("xtc", "xtch", "epub", "txt")
        if getattr(args, f"export_{name}")
    ]
    if len(explicit_exports) > 1:
        raise DocxError("Choose only one export switch at a time")
    if explicit_exports:
        return explicit_exports[0]
    return args.format.lower()


def convert(args: argparse.Namespace) -> Path:
    if not args.input:
        raise DocxError("Input .docx path is required")
    input_path = Path(args.input).expanduser().resolve()
    output_format = requested_format(args)
    output_path = (
        Path(args.output).expanduser().resolve()
        if args.output
        else default_output_path(input_path, output_format)
    )

    document = extract_docx_document(input_path)
    if not document.blocks:
        raise DocxError("No readable text was found in the DOCX")

    if output_format == "txt":
        text = blocks_to_text(
            document.blocks,
            wrap_width=args.wrap_width,
            image_placeholders=not args.no_image_placeholders,
        )
        write_text_output(output_path, text, bom=args.bom)
    elif output_format == "epub":
        title = args.title or _guess_title(input_path, document.blocks)
        width, _ = device_dimensions(args)
        write_epub_output(
            output_path,
            title,
            document,
            language=args.language,
            max_image_width=args.max_image_width or width,
            grayscale_images=not args.keep_color_images,
        )
    elif output_format in {"xtc", "xtch"}:
        title = args.title or _guess_title(input_path, document.blocks)
        width, height = device_dimensions(args)
        high_quality = output_format == "xtch" or args.xtc_quality == "hq"
        write_xtc_output(
            output_path,
            title,
            document,
            width=width,
            height=height,
            margin=args.margin,
            font_size=args.font_size,
            line_height_percent=args.line_height,
            high_quality=high_quality,
            dither=not args.no_dither,
            dither_strength=args.dither_strength / 100,
            negative=args.negative,
        )
    else:
        raise DocxError(f"Unsupported output format: {output_format}")

    if args.extract_images:
        write_extracted_images(Path(args.extract_images).expanduser().resolve(), document.images)

    return output_path


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Convert DOCX to an Xteink-friendly .xtc, .txt, or .epub file.",
    )
    parser.add_argument("input", nargs="?", help="Path to the input .docx file")
    parser.add_argument("-o", "--output", help="Output path. Defaults beside the input file.")
    parser.add_argument(
        "-f",
        "--format",
        choices=("xtc", "xtch", "txt", "epub"),
        default="xtc",
        help="Output format. xtc/xtch are Xteink page-image containers.",
    )
    export_group = parser.add_argument_group("individual export shortcuts")
    export_group.add_argument("--export-xtc", action="store_true", help=FORMAT_DESCRIPTIONS["xtc"])
    export_group.add_argument("--export-xtch", action="store_true", help=FORMAT_DESCRIPTIONS["xtch"])
    export_group.add_argument("--export-epub", action="store_true", help=FORMAT_DESCRIPTIONS["epub"])
    export_group.add_argument("--export-txt", action="store_true", help=FORMAT_DESCRIPTIONS["txt"])
    parser.add_argument(
        "--list-formats",
        action="store_true",
        help="Print available individual output formats and exit.",
    )
    parser.add_argument(
        "--wrap-width",
        type=int,
        default=0,
        help="Wrap text to this many characters for tiny screens. 0 disables wrapping.",
    )
    parser.add_argument(
        "--bom",
        action="store_true",
        help="Write UTF-8 with BOM for older TXT readers that mis-detect UTF-8.",
    )
    parser.add_argument(
        "--extract-images",
        help="Write embedded DOCX images to this folder as sidecar files.",
    )
    parser.add_argument(
        "--no-image-placeholders",
        action="store_true",
        help="Do not insert [Image: ...] markers in text-based outputs.",
    )
    parser.add_argument("--title", help="EPUB title override")
    parser.add_argument("--language", default="und", help="EPUB language code. Default: und")
    parser.add_argument(
        "--device",
        choices=("xteink-x4", "xteink-x3", "custom"),
        default="xteink-x4",
        help="Device preset for XTC rendering and EPUB image width. Default: xteink-x4.",
    )
    parser.add_argument("--width", type=int, default=480, help="Custom XTC screen width")
    parser.add_argument("--height", type=int, default=800, help="Custom XTC screen height")
    parser.add_argument(
        "--xtc-quality",
        choices=("fast", "hq"),
        default="fast",
        help="For --format xtc: fast writes 1-bit XTC, hq writes XTCH-style 2-bit data.",
    )
    parser.add_argument("--font-size", type=int, default=34, help="XTC render font size in px")
    parser.add_argument("--line-height", type=int, default=120, help="XTC render line height percent")
    parser.add_argument("--margin", type=int, default=16, help="XTC render margin in px")
    parser.add_argument("--no-dither", action="store_true", help="Disable Floyd-Steinberg dithering")
    parser.add_argument("--dither-strength", type=int, default=70, help="Dither strength percent")
    parser.add_argument("--negative", action="store_true", help="Invert XTC pages for dark mode")
    parser.add_argument(
        "--max-image-width",
        type=int,
        default=0,
        help="EPUB image max width. Default uses device width.",
    )
    parser.add_argument(
        "--keep-color-images",
        action="store_true",
        help="Do not convert EPUB images to grayscale JPEG.",
    )
    parser.add_argument(
        "--version",
        action="version",
        version="xteink-docx-converter 1.0.0",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    parser = build_parser()
    args = parser.parse_args(argv)
    if args.list_formats:
        print("Available output formats:")
        for name, description in FORMAT_DESCRIPTIONS.items():
            print(f"  {name:5} {description}")
        return 0
    try:
        output_path = convert(args)
    except DocxError as exc:
        parser.exit(2, f"error: {exc}\n")

    suffix = output_path.suffix.lower()
    kind = (
        "application/x-xteink-xtc"
        if suffix in {".xtc", ".xtch"}
        else mimetypes.guess_type(output_path.name)[0] or "text/plain"
    )
    print(f"Wrote {output_path} ({kind})")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
