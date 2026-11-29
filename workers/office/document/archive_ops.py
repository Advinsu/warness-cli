"""ZIP archive non-destructive inspection."""
import zipfile
from typing import Any, Dict


def archive_inspect(params: Dict[str, Any]) -> Dict[str, Any]:
    with zipfile.ZipFile(params["path"]) as archive:
        entries = [i for i in archive.infolist() if not i.is_dir()]
        previews = {}
        for name in params.get("members", []):
            with archive.open(name) as f:
                # 仅截取前 8 KiB 预览以防大文件撑爆 RPC 载荷；utf-8-sig 兼容 Windows 带 BOM 文本
                previews[name] = f.read(8192).decode("utf-8-sig", errors="replace")
        return {"count": len(entries), "files": [i.filename for i in entries[:250]], "previews": previews}
