"""ZIP archive non-destructive inspection."""
import zipfile
from typing import Any, Dict


def archive_inspect(params: Dict[str, Any]) -> Dict[str, Any]:
    with zipfile.ZipFile(params["path"]) as archive:
        entries = [i for i in archive.infolist() if not i.is_dir()]
        previews = {}
        for name in params.get("members", []):
            with archive.open(name) as f:
                previews[name] = f.read(8192).decode("utf-8-sig", errors="replace")
        return {"count": len(entries), "files": [i.filename for i in entries[:250]], "previews": previews}
