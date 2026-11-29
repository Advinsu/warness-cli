"""Slide-local picture identity and optimistic updates for editable presentations."""
import base64
import hashlib
import io
from pathlib import Path
import zipfile

from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

SOURCE = "{urn:warness:provenance:v1}source"
SOURCE_HASH = "{urn:warness:provenance:v1}sha256"


def digest(data):
    return hashlib.sha256(data).hexdigest()


def mark_picture(shape, source):
    # 把来源路径与当前图片字节的 SHA-256 成对写入 cNvPr 扩展属性；
    # 后续读取时校验哈希是否一致，避免用户手工换图后仍沿用过期的溯源记录
    props = shape._element.nvPicPr.cNvPr
    props.set(SOURCE, source)
    props.set(SOURCE_HASH, digest(shape.image.blob))


def pictures(shapes):
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from pictures(shape.shapes)
        elif shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
            yield shape


def image_objects(params):
    data = Path(params["path"]).read_bytes()
    deck = Presentation(io.BytesIO(data))
    slide = deck.slides[params["slideNumber"] - 1]
    objects = []
    for shape in pictures(slide.shapes):
        props = shape._element.nvPicPr.cNvPr
        if shape._element.blipFill.blip.get(qn("r:embed")) is None:
            continue
        image_hash = digest(shape.image.blob)
        objects.append({
            "objectId": shape.shape_id,
            "name": shape.name,
            "sha256": image_hash,
            "source": props.get(SOURCE) if props.get(SOURCE_HASH) == image_hash else None,
            "left": shape.left,
            "top": shape.top,
            "width": shape.width,
            "height": shape.height,
        })

    def describe_shapes(shapes):
        for shape in shapes:
            yield {
                "objectId": shape.shape_id,
                "kind": str(shape.shape_type),
                "name": shape.name,
                "left": shape.left,
                "top": shape.top,
                "width": shape.width,
                "height": shape.height,
                "text": shape.text[:240] if shape.has_text_frame else None,
            }
            if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                yield from describe_shapes(shape.shapes)

    return {
        "objects": list(describe_shapes(slide.shapes)),
        "deckHash": digest(data),
        "slideId": slide.slide_id,
        "slideNumber": params["slideNumber"],
        "pictures": objects,
    }


def replace_picture(params):
    data = Path(params["path"]).read_bytes()
    if digest(data) != params["deckHash"]:
        raise ValueError("PRESENTATION_VERSION_CONFLICT")
    deck = Presentation(io.BytesIO(data))
    slide = deck.slides.get(params["slideId"])
    if slide is None:
        raise ValueError("SLIDE_NOT_FOUND")
    shape = next((s for s in pictures(slide.shapes) if s.shape_id == params["objectId"]), None)
    if shape is None:
        raise ValueError("PICTURE_NOT_FOUND")
    part, rid = slide.part.get_or_add_image_part(params["imagePath"])
    shape._element.blipFill.blip.set(qn("r:embed"), rid)
    mark_picture(shape, params["imageRelPath"])
    rebuilt = io.BytesIO()
    deck.save(rebuilt)
    slide_part = str(slide.part.partname).lstrip("/")
    folder, name = slide_part.rsplit("/", 1)
    affected = {slide_part, folder + "/_rels/" + name + ".rels", "[Content_Types].xml", str(part.partname).lstrip("/")}
    result = io.BytesIO()
    # python-pptx 全量保存可能会改写其不支持的 SmartArt/动画/扩展 XML；
    # 此处仅将受影响的 4 个部件（目标 slide、其 .rels、新图片、合并后的 [Content_Types].xml）缝回原 ZIP 实现最小侵入更新
    with zipfile.ZipFile(io.BytesIO(data)) as original, zipfile.ZipFile(rebuilt) as changed, zipfile.ZipFile(result, "w") as out:
        types_name = "[Content_Types].xml"
        original_types = etree.fromstring(original.read(types_name))
        existing = {(e.tag, e.get("Extension"), e.get("PartName")) for e in original_types}
        for entry in etree.fromstring(changed.read(types_name)):
            signature = (entry.tag, entry.get("Extension"), entry.get("PartName"))
            if signature not in existing:
                original_types.append(entry)
        for entry in original.infolist():
            payload = changed.read(entry.filename) if entry.filename in affected else original.read(entry)
            if entry.filename == types_name:
                payload = original.read(entry) if len(original_types) == len(existing) else etree.tostring(original_types, encoding="UTF-8", xml_declaration=True)
            out.writestr(entry, payload)
        for key in affected - set(original.namelist()):
            out.writestr(changed.getinfo(key), changed.read(key))
    return {"contentBase64": base64.b64encode(result.getvalue()).decode("ascii")}
