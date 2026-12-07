"""Read one explicitly selected drawing image from a verified XLSX snapshot."""

from dataclasses import asdict, dataclass, field
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree
from zipfile import BadZipFile, ZipFile
from zlib import error as ZlibError

from .workbook_compatibility import MAX_FILE_BYTES, _InspectionError, _inspect_package, _regular_size


MAX_IMAGE_BYTES = 5_000_000
MAX_IMAGE_EDGE = 4096
MAX_IMAGE_PIXELS = 8_000_000
_FORMATS = {"image/png": "PNG", "image/jpeg": "JPEG"}


class ImageExtractionError(ValueError):
    """A fixed, safe error message for a rejected extraction."""


@dataclass(frozen=True)
class ImageProvenance:
    workbook_sha256: str
    worksheet_index: int
    placement_id: str
    anchor: dict
    media_id: str
    mime_type: str
    byte_size: int
    width: int
    height: int
    image_sha256: str

    def to_dict(self) -> dict:
        return asdict(self)


@dataclass(frozen=True)
class ExtractedImage:
    provenance: ImageProvenance
    data: bytes = field(repr=False)


def _verify_image(data: bytes, image_format: str) -> tuple[int, int]:
    try:
        from PIL import Image
    except ImportError:
        raise ImageExtractionError("Image extraction requires Pillow from the SheetWise UI extra.") from None
    try:
        with Image.open(BytesIO(data), formats=[image_format]) as image:
            width, height = image.size
            if max(width, height) > MAX_IMAGE_EDGE or width * height > MAX_IMAGE_PIXELS:
                raise ImageExtractionError("Selected image exceeds the dimension limit.")
            if getattr(image, "n_frames", 1) != 1:
                raise ImageExtractionError("Selected image must have exactly one frame.")
            image.verify()
        with Image.open(BytesIO(data), formats=[image_format]) as image:
            image.load()
    except Image.DecompressionBombError:
        raise ImageExtractionError("Selected image exceeds the dimension limit.") from None
    except ImageExtractionError:
        raise
    except (OSError, EOFError, ValueError, SyntaxError, OverflowError):
        raise ImageExtractionError("Selected image is malformed or disagrees with its package MIME type.") from None
    return width, height


def extract_embedded_image(
    workbook: str | Path, *, placement_id: str, expected_workbook_sha256: str,
) -> ExtractedImage:
    """Resolve a preflight placement for these exact bytes, then open only its image payload."""
    if not isinstance(placement_id, str) or not placement_id.strip():
        raise ImageExtractionError("An explicit image placement is required.")
    path = Path(workbook)
    try:
        if path.suffix.lower() != ".xlsx" or _regular_size(path) > MAX_FILE_BYTES:
            raise ImageExtractionError("A bounded local XLSX workbook is required.")
        with path.open("rb") as stream:
            data = stream.read(MAX_FILE_BYTES + 1)
        if len(data) > MAX_FILE_BYTES:
            raise ImageExtractionError("A bounded local XLSX workbook is required.")
        workbook_sha256 = sha256(data).hexdigest()
        if workbook_sha256 != expected_workbook_sha256:
            raise ImageExtractionError("Workbook SHA-256 differs from the inspected selection.")

        sources: dict[str, tuple[str, str]] = {}
        with ZipFile(BytesIO(data)) as archive:
            report = _inspect_package(archive, len(data), None, None, image_sources=sources)
            if placement_id not in sources:
                raise ImageExtractionError("Selected placement has no supported internal image relationship.")
            part, mime = sources[placement_id]
            if mime not in _FORMATS:
                raise ImageExtractionError("Selected image format is unsupported. Use PNG or JPEG.")
            member = archive.getinfo(part)
            if not 0 < member.file_size <= MAX_IMAGE_BYTES:
                raise ImageExtractionError("Selected image has an invalid or excessive byte size.")
            with archive.open(member) as stream:
                image_bytes = stream.read(MAX_IMAGE_BYTES + 1)
            if not 0 < len(image_bytes) <= MAX_IMAGE_BYTES:
                raise ImageExtractionError("Selected image has an invalid or excessive byte size.")
    except ImageExtractionError:
        raise
    except (_InspectionError, BadZipFile, ElementTree.ParseError, OSError, RuntimeError, EOFError,
            ValueError, TypeError, KeyError, ZlibError, NotImplementedError):
        raise ImageExtractionError("Workbook package is malformed, unsafe, or exceeds inspection limits.") from None

    width, height = _verify_image(image_bytes, _FORMATS[mime])
    worksheet, placement = next(
        (sheet["worksheet_index"], item)
        for sheet in report["embedded_objects"]["image_placements_by_worksheet"]
        for item in sheet["placements"]
        if item["placement_id"] == placement_id
    )
    anchor = {key: value for key, value in placement.items() if key not in {"placement_id", "media_id"}}
    return ExtractedImage(
        ImageProvenance(workbook_sha256, worksheet, placement_id, anchor, placement["media_id"],
                        mime, len(image_bytes), width, height, sha256(image_bytes).hexdigest()),
        image_bytes,
    )
