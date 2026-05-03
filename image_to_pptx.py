from __future__ import annotations

import argparse
import io
import os
import re
import zipfile
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Callable, Iterable

from PIL import Image, ImageSequence


EMU_PER_INCH = 914400
SLIDE_WIDE = (int(13.333333 * EMU_PER_INCH), int(7.5 * EMU_PER_INCH))
SLIDE_STANDARD = (int(10 * EMU_PER_INCH), int(7.5 * EMU_PER_INCH))

SUPPORTED_EXTENSIONS = {
    ".png",
    ".jpg",
    ".jpeg",
    ".gif",
    ".bmp",
    ".tif",
    ".tiff",
    ".webp",
}

DIRECT_MEDIA_EXTENSIONS = {
    ".png": "png",
    ".jpg": "jpg",
    ".jpeg": "jpeg",
    ".gif": "gif",
}

CONTENT_TYPES = {
    "png": "image/png",
    "jpg": "image/jpeg",
    "jpeg": "image/jpeg",
    "gif": "image/gif",
}

ProgressCallback = Callable[[int, str], None]


class PptxBuildError(Exception):
    """Raised when the PowerPoint file cannot be generated."""


@dataclass(frozen=True)
class PreparedImage:
    data: bytes
    extension: str
    width: int
    height: int


def natural_sort_key(path: Path) -> list[object]:
    parts = re.split(r"(\d+)", path.name.casefold())
    return [int(part) if part.isdigit() else part for part in parts]


def collect_images_from_folder(folder: Path, include_subfolders: bool = False) -> list[Path]:
    if not folder.exists() or not folder.is_dir():
        raise PptxBuildError(f"Folder ảnh không tồn tại: {folder}")

    iterator = folder.rglob("*") if include_subfolders else folder.iterdir()
    images = [
        path
        for path in iterator
        if path.is_file() and path.suffix.casefold() in SUPPORTED_EXTENSIONS
    ]
    return sorted(images, key=natural_sort_key)


def create_pptx_from_images(
    image_paths: Iterable[Path | str],
    output_file: Path | str,
    *,
    slide_mode: str = "match_first",
    progress_callback: ProgressCallback | None = None,
) -> Path:
    paths = [Path(path).expanduser().resolve() for path in image_paths]
    paths = [path for path in paths if path.suffix.casefold() in SUPPORTED_EXTENSIONS]

    if not paths:
        raise PptxBuildError("Chưa có ảnh đầu vào hợp lệ.")

    for path in paths:
        if not path.exists() or not path.is_file():
            raise PptxBuildError(f"Không tìm thấy ảnh: {path}")

    output_path = Path(output_file).expanduser().resolve()
    if output_path.suffix.casefold() != ".pptx":
        output_path = output_path.with_suffix(".pptx")
    output_path.parent.mkdir(parents=True, exist_ok=True)

    temp_path = output_path.with_name(f".{output_path.name}.tmp")

    _report(progress_callback, 0, "Bắt đầu tạo PowerPoint...")

    try:
        _write_pptx(paths, temp_path, slide_mode, progress_callback)
        os.replace(temp_path, output_path)
    except Exception as exc:
        if temp_path.exists():
            temp_path.unlink()
        if isinstance(exc, PptxBuildError):
            raise
        raise PptxBuildError(str(exc)) from exc

    _report(progress_callback, 100, f"Hoàn thành: {output_path.name}")
    return output_path


def _write_pptx(
    paths: list[Path],
    temp_path: Path,
    slide_mode: str,
    progress_callback: ProgressCallback | None,
) -> None:
    first_image = _prepare_image(paths[0])
    slide_cx, slide_cy = _slide_size_for_mode(slide_mode, first_image.width, first_image.height)

    used_media_extensions: set[str] = set()

    with zipfile.ZipFile(temp_path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        _write_static_package_files(archive, len(paths))

        for index, path in enumerate(paths, start=1):
            image = first_image if index == 1 else _prepare_image(path)
            media_name = f"image{index}.{image.extension}"
            x, y, cx, cy = _fit_to_slide(
                image.width,
                image.height,
                slide_cx,
                slide_cy,
            )

            archive.writestr(f"ppt/media/{media_name}", image.data)
            archive.writestr(f"ppt/slides/slide{index}.xml", _slide_xml(index, x, y, cx, cy))
            archive.writestr(
                f"ppt/slides/_rels/slide{index}.xml.rels",
                _slide_rels_xml(media_name),
            )

            used_media_extensions.add(image.extension)
            percent = int(index / len(paths) * 96)
            _report(progress_callback, percent, f"Đang xử lý {index}/{len(paths)}: {path.name}")

        archive.writestr("[Content_Types].xml", _content_types_xml(len(paths), used_media_extensions))
        archive.writestr("ppt/presentation.xml", _presentation_xml(len(paths), slide_cx, slide_cy))
        archive.writestr("ppt/_rels/presentation.xml.rels", _presentation_rels_xml(len(paths)))


def _prepare_image(path: Path) -> PreparedImage:
    suffix = path.suffix.casefold()

    try:
        with Image.open(path) as image:
            frame = next(ImageSequence.Iterator(image))
            width, height = frame.size

            if width <= 0 or height <= 0:
                raise PptxBuildError(f"Ảnh không có kích thước hợp lệ: {path.name}")

            if suffix in DIRECT_MEDIA_EXTENSIONS:
                return PreparedImage(
                    data=path.read_bytes(),
                    extension=DIRECT_MEDIA_EXTENSIONS[suffix],
                    width=width,
                    height=height,
                )

            converted = _convert_image_to_png(frame)
            return PreparedImage(data=converted, extension="png", width=width, height=height)
    except PptxBuildError:
        raise
    except Exception as exc:
        raise PptxBuildError(f"Không đọc được ảnh '{path.name}': {exc}") from exc


def _convert_image_to_png(image: Image.Image) -> bytes:
    if image.mode in {"RGBA", "LA"} or (
        image.mode == "P" and "transparency" in image.info
    ):
        converted = image.convert("RGBA")
    else:
        converted = image.convert("RGB")

    buffer = io.BytesIO()
    converted.save(buffer, format="PNG", optimize=True)
    return buffer.getvalue()


def _slide_size_for_mode(mode: str, image_width: int, image_height: int) -> tuple[int, int]:
    if mode == "wide":
        return SLIDE_WIDE
    if mode == "standard":
        return SLIDE_STANDARD
    if mode != "match_first":
        raise PptxBuildError(f"Kiểu kích thước slide không hợp lệ: {mode}")

    aspect = image_width / image_height
    max_cx, max_cy = SLIDE_WIDE
    if aspect >= max_cx / max_cy:
        return max_cx, int(max_cx / aspect)
    return int(max_cy * aspect), max_cy


def _fit_to_slide(
    image_width: int,
    image_height: int,
    slide_cx: int,
    slide_cy: int,
) -> tuple[int, int, int, int]:
    scale = min(slide_cx / image_width, slide_cy / image_height)
    cx = int(image_width * scale)
    cy = int(image_height * scale)
    x = int((slide_cx - cx) / 2)
    y = int((slide_cy - cy) / 2)
    return x, y, cx, cy


def _write_static_package_files(archive: zipfile.ZipFile, slide_count: int) -> None:
    archive.writestr("_rels/.rels", _root_rels_xml())
    archive.writestr("docProps/core.xml", _core_props_xml())
    archive.writestr("docProps/app.xml", _app_props_xml(slide_count))
    archive.writestr("ppt/theme/theme1.xml", _theme_xml())
    archive.writestr("ppt/slideMasters/slideMaster1.xml", _slide_master_xml())
    archive.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", _slide_master_rels_xml())
    archive.writestr("ppt/slideLayouts/slideLayout1.xml", _slide_layout_xml())
    archive.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", _slide_layout_rels_xml())
    archive.writestr("ppt/viewProps.xml", _view_props_xml())


def _report(callback: ProgressCallback | None, percent: int, message: str) -> None:
    if callback:
        callback(max(0, min(100, percent)), message)


def _content_types_xml(slide_count: int, media_extensions: set[str]) -> str:
    media_defaults = "\n".join(
        f'  <Default Extension="{ext}" ContentType="{CONTENT_TYPES.get(ext, "image/png")}"/>'
        for ext in sorted(media_extensions)
    )
    slide_overrides = "\n".join(
        f'  <Override PartName="/ppt/slides/slide{i}.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
        for i in range(1, slide_count + 1)
    )

    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
{media_defaults}
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  <Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>
{slide_overrides}
</Types>'''


def _root_rels_xml() -> str:
    return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>'''


def _presentation_rels_xml(slide_count: int) -> str:
    slide_relationships = "\n".join(
        f'  <Relationship Id="rId{i + 1}" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" '
        f'Target="slides/slide{i}.xml"/>'
        for i in range(1, slide_count + 1)
    )
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
{slide_relationships}
</Relationships>'''


def _presentation_xml(slide_count: int, slide_cx: int, slide_cy: int) -> str:
    slide_ids = "\n".join(
        f'    <p:sldId id="{255 + i}" r:id="rId{i + 1}"/>'
        for i in range(1, slide_count + 1)
    )
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst>
    <p:sldMasterId id="2147483648" r:id="rId1"/>
  </p:sldMasterIdLst>
  <p:sldIdLst>
{slide_ids}
  </p:sldIdLst>
  <p:sldSz cx="{slide_cx}" cy="{slide_cy}" type="custom"/>
  <p:notesSz cx="6858000" cy="9144000"/>
  <p:defaultTextStyle>
    <a:defPPr>
      <a:defRPr lang="en-US"/>
    </a:defPPr>
  </p:defaultTextStyle>
</p:presentation>'''


def _slide_xml(index: int, x: int, y: int, cx: int, cy: int) -> str:
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr>
        <a:xfrm>
          <a:off x="0" y="0"/>
          <a:ext cx="0" cy="0"/>
          <a:chOff x="0" y="0"/>
          <a:chExt cx="0" cy="0"/>
        </a:xfrm>
      </p:grpSpPr>
      <p:pic>
        <p:nvPicPr>
          <p:cNvPr id="{index + 1}" name="Image {index}"/>
          <p:cNvPicPr>
            <a:picLocks noChangeAspect="1"/>
          </p:cNvPicPr>
          <p:nvPr/>
        </p:nvPicPr>
        <p:blipFill>
          <a:blip r:embed="rId1"/>
          <a:stretch>
            <a:fillRect/>
          </a:stretch>
        </p:blipFill>
        <p:spPr>
          <a:xfrm>
            <a:off x="{x}" y="{y}"/>
            <a:ext cx="{cx}" cy="{cy}"/>
          </a:xfrm>
          <a:prstGeom prst="rect">
            <a:avLst/>
          </a:prstGeom>
        </p:spPr>
      </p:pic>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr>
    <a:masterClrMapping/>
  </p:clrMapOvr>
</p:sld>'''


def _slide_rels_xml(media_name: str) -> str:
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/{media_name}"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>'''


def _slide_master_xml() -> str:
    return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr/>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst>
    <p:sldLayoutId id="2147483649" r:id="rId1"/>
  </p:sldLayoutIdLst>
  <p:txStyles>
    <p:titleStyle/>
    <p:bodyStyle/>
    <p:otherStyle/>
  </p:txStyles>
</p:sldMaster>'''


def _slide_master_rels_xml() -> str:
    return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>'''


def _slide_layout_xml() -> str:
    return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">
  <p:cSld name="Blank">
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr/>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr>
    <a:masterClrMapping/>
  </p:clrMapOvr>
</p:sldLayout>'''


def _slide_layout_rels_xml() -> str:
    return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>'''


def _theme_xml() -> str:
    return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">
  <a:themeElements>
    <a:clrScheme name="Office">
      <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
      <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="1F1F1F"/></a:dk2>
      <a:lt2><a:srgbClr val="F2F2F2"/></a:lt2>
      <a:accent1><a:srgbClr val="4472C4"/></a:accent1>
      <a:accent2><a:srgbClr val="ED7D31"/></a:accent2>
      <a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>
      <a:accent4><a:srgbClr val="FFC000"/></a:accent4>
      <a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>
      <a:accent6><a:srgbClr val="70AD47"/></a:accent6>
      <a:hlink><a:srgbClr val="0563C1"/></a:hlink>
      <a:folHlink><a:srgbClr val="954F72"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="Office">
      <a:majorFont><a:latin typeface="Aptos Display"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Aptos"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Office">
      <a:fillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"/></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>
        <a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"/></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>
      </a:fillStyleLst>
      <a:lnStyleLst>
        <a:ln w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>
        <a:ln w="12700" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>
        <a:ln w="19050" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>
      </a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
  <a:objectDefaults/>
  <a:extraClrSchemeLst/>
</a:theme>'''


def _app_props_xml(slide_count: int) -> str:
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>Image to PPTX Tool</Application>
  <PresentationFormat>Custom</PresentationFormat>
  <Slides>{slide_count}</Slides>
  <Notes>0</Notes>
  <HiddenSlides>0</HiddenSlides>
  <MMClips>0</MMClips>
  <ScaleCrop>false</ScaleCrop>
  <HeadingPairs>
    <vt:vector size="2" baseType="variant">
      <vt:variant><vt:lpstr>Slides</vt:lpstr></vt:variant>
      <vt:variant><vt:i4>{slide_count}</vt:i4></vt:variant>
    </vt:vector>
  </HeadingPairs>
  <TitlesOfParts>
    <vt:vector size="{slide_count}" baseType="lpstr">
      {''.join(f'<vt:lpstr>Slide {i}</vt:lpstr>' for i in range(1, slide_count + 1))}
    </vt:vector>
  </TitlesOfParts>
  <Company>VinGroupWay</Company>
  <LinksUpToDate>false</LinksUpToDate>
  <SharedDoc>false</SharedDoc>
  <HyperlinksChanged>false</HyperlinksChanged>
  <AppVersion>16.0000</AppVersion>
</Properties>'''


def _core_props_xml() -> str:
    timestamp = datetime.now(timezone.utc).isoformat(timespec="seconds").replace("+00:00", "Z")
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>Images to PowerPoint</dc:title>
  <dc:creator>Image to PPTX Tool</dc:creator>
  <cp:lastModifiedBy>Image to PPTX Tool</cp:lastModifiedBy>
  <dcterms:created xsi:type="dcterms:W3CDTF">{timestamp}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">{timestamp}</dcterms:modified>
</cp:coreProperties>'''


def _view_props_xml() -> str:
    return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:viewPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:normalViewPr>
    <p:restoredLeft sz="15620"/>
    <p:restoredTop sz="94660"/>
  </p:normalViewPr>
  <p:slideViewPr>
    <p:cSldViewPr>
      <p:cViewPr varScale="1">
        <p:scale><a:sx n="100" d="100"/><a:sy n="100" d="100"/></p:scale>
        <p:origin x="0" y="0"/>
      </p:cViewPr>
      <p:guideLst/>
    </p:cSldViewPr>
  </p:slideViewPr>
  <p:notesTextViewPr>
    <p:cViewPr>
      <p:scale><a:sx n="100" d="100"/><a:sy n="100" d="100"/></p:scale>
      <p:origin x="0" y="0"/>
    </p:cViewPr>
  </p:notesTextViewPr>
  <p:gridSpacing cx="72008" cy="72008"/>
</p:viewPr>'''


def main() -> None:
    parser = argparse.ArgumentParser(description="Convert images to a PowerPoint file.")
    parser.add_argument("input", help="Folder ảnh đầu vào")
    parser.add_argument("output", help="File .pptx đầu ra")
    parser.add_argument(
        "--recursive",
        action="store_true",
        help="Lấy cả ảnh trong thư mục con",
    )
    parser.add_argument(
        "--slide-mode",
        default="match_first",
        choices=["match_first", "wide", "standard"],
        help="Kích thước slide: match_first, wide hoặc standard",
    )
    args = parser.parse_args()

    images = collect_images_from_folder(Path(args.input), include_subfolders=args.recursive)

    def print_progress(percent: int, message: str) -> None:
        print(f"{percent:3d}% - {message}")

    create_pptx_from_images(
        images,
        Path(args.output),
        slide_mode=args.slide_mode,
        progress_callback=print_progress,
    )


if __name__ == "__main__":
    main()
