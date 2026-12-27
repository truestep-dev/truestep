"""ローカルの Orchestrator 代替アセット。"""

from typing import Any


def _read_robot_asset(name: str) -> "Any":
    import json
    import os
    from pathlib import Path

    path = Path(os.environ.get("TRUESTEP_ASSETS_FILE", "assets.json"))
    try:
        with path.open(encoding="utf-8") as stream:
            assets = json.load(stream)
    except FileNotFoundError as exc:
        raise FileNotFoundError(f"Asset {name!r}: file not found: {path}") from exc
    if not isinstance(assets, dict):
        raise ValueError(f"Expected a JSON object in {path}")
    if name not in assets:
        raise KeyError(f"Asset {name!r} not found in {path}")
    return assets[name]


# 公開の名前(生成コードは `from pad2py_runtime import assets` で `assets.<名前>` と使う)
read_robot_asset = _read_robot_asset
