"""Image preview and non-destructive crop operations."""
import base64
import io
from typing import Any, Dict

from PIL import Image, ImageOps


def preview_image(params: Dict[str, Any]) -> Dict[str, Any]:
    with Image.open(params["path"]) as image:
        # 先纠正 EXIF 旋转再缩略，确保预览朝向与后续裁切的归一化坐标一致
        preview = ImageOps.exif_transpose(image)
        preview.thumbnail((1100, 1100))
        image_bytes = io.BytesIO()
        preview.convert("RGB").save(image_bytes, format="PNG")
        return {"contentBase64": base64.b64encode(image_bytes.getvalue()).decode("ascii"), "mimeType": "image/png"}


def crop_image(params: Dict[str, Any]) -> Dict[str, Any]:
    with Image.open(params["path"]) as source:
        image = ImageOps.exif_transpose(source)
        left, top, right, bottom = params["box"]
        bounds = (
            round(left * image.width),
            round(top * image.height),
            round(right * image.width),
            round(bottom * image.height),
        )
        if bounds[2] <= bounds[0] or bounds[3] <= bounds[1]:
            raise ValueError("Crop region is smaller than one pixel")
        output = io.BytesIO()
        image.crop(bounds).save(output, format="PNG")
        return {"contentBase64": base64.b64encode(output.getvalue()).decode("ascii")}
