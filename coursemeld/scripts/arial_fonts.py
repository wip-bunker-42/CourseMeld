"""Read licensed local Arial faces for editable Office document embedding."""

from io import BytesIO
import os
from pathlib import Path
from struct import pack

from fontTools.ttLib import TTFont, TTLibError


FAMILY = "Arial"
FACES = {
    "Regular": ("arial.ttf", "arial regular.ttf"),
    "Bold": ("arialbd.ttf", "arial bold.ttf"),
    "Italic": ("ariali.ttf", "arial italic.ttf"),
    "BoldItalic": ("arialbi.ttf", "arial bold italic.ttf"),
}
PANOSE_FIELDS = (
    "bFamilyType", "bSerifStyle", "bWeight", "bProportion", "bContrast",
    "bStrokeVariation", "bArmStyle", "bLetterForm", "bMidline", "bXHeight",
)


def system_font_directories():
    if os.environ.get("WINDIR"):
        yield Path(os.environ["WINDIR"], "Fonts")
    yield Path.home() / "AppData/Local/Microsoft/Windows/Fonts"
    yield Path("/System/Library/Fonts/Supplemental")
    yield Path("/Library/Fonts")
    yield Path.home() / "Library/Fonts"
    yield Path("/usr/share/fonts/truetype/msttcorefonts")


def arial_faces(directory=None):
    """Return a map of style to original TTF bytes and its Office EOT wrapper."""
    directories = [directory] if directory is not None else system_font_directories()
    for folder in directories:
        if not folder.is_dir():
            continue
        files = {path.name.casefold(): path for path in folder.iterdir() if path.is_file()}
        paths = {face: next((files[n] for n in choices if n in files), None) for face, choices in FACES.items()}
        if all(paths.values()):
            return {face: read_face(path, face) for face, path in paths.items()}
    where = f" in {directory}" if directory is not None else " in the usual system font directories"
    raise ValueError(f"the four Arial TrueType faces were not found{where}. Supply a licensed directory with --font-dir")


def read_face(path, face):
    data = path.read_bytes()
    try:
        with TTFont(BytesIO(data)) as font:
            names = font["name"]
            if "glyf" not in font or "fvar" in font or names.getDebugName(1) != FAMILY:
                raise ValueError(f"{path.name}: expected a static Arial TrueType face")
            if "".join((names.getDebugName(2) or "").split()).casefold() != face.casefold():
                raise ValueError(f"{path.name}: expected the Arial {face} face")
            metrics = font["OS/2"]
            permissions = metrics.fsType & 0x000E
            if (permissions and not permissions & 0x0008) or metrics.fsType & 0x0200:
                raise ValueError(f"{path.name}: font permissions do not allow editable embedding of outlines")
            return data, wrap_eot(data, font, metrics)
    except (KeyError, TTLibError) as error:
        raise ValueError(f"{path.name}: invalid Arial TrueType file") from error


def wrap_eot(data, font, metrics):
    # EOT 2.1 stores the original, uncompressed TrueType bytes after the
    # metadata and an empty RootString. This is the PPTX font part only.
    names = font["name"]
    name_block = bytearray()
    for name_id in (1, 2, 5, 4):
        value = (names.getDebugName(name_id) or "").encode("utf-16-le")
        name_block.extend(pack("<HH", 0, len(value)))
        name_block.extend(value)
    name_block.extend(b"\0\0\0\0")
    panose = bytes(getattr(metrics.panose, name) for name in PANOSE_FIELDS)
    header = pack(
        "<4I10s2BI2H11I",
        80 + len(name_block) + len(data), len(data), 0x00020001, 0,
        panose, 1, metrics.fsSelection & 1, metrics.usWeightClass, metrics.fsType, 0x504C,
        metrics.ulUnicodeRange1, metrics.ulUnicodeRange2, metrics.ulUnicodeRange3, metrics.ulUnicodeRange4,
        getattr(metrics, "ulCodePageRange1", 0), getattr(metrics, "ulCodePageRange2", 0),
        font["head"].checkSumAdjustment, 0, 0, 0, 0,
    )
    return header + name_block + data
