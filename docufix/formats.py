"""PDF 편집기가 쓰는 최소한의 이미지 읽기 (아라리뷰 formats 의 가벼운 대체)"""
import os
import re
from dataclasses import dataclass

from PIL import Image, ImageOps

try:
    import pillow_heif
    pillow_heif.register_heif_opener()
except Exception:
    pass

IMAGE_EXT = {".jpg", ".jpeg", ".png", ".bmp", ".gif", ".webp", ".tif", ".tiff", ".heic", ".heif"}
DOC_EXT = {".pdf"}


def ext_of(p):
    return os.path.splitext(p)[1].lower()


def natural_key(s):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", s)]


class FolderSource:
    def __init__(self, path):
        self.path = path


@dataclass
class Item:
    source: object
    name: str
    size: int = 0


@dataclass
class Decoded:
    images: list


def decode(item, full_raw=0, max_frames=1, **_):
    im = Image.open(item.name)
    im = ImageOps.exif_transpose(im)
    if im.mode not in ("RGB", "RGBA"):
        im = im.convert("RGBA" if "A" in im.getbands() else "RGB")
    return Decoded([im])
