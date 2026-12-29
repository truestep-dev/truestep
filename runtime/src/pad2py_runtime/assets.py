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


def _set_robot_asset(name: "Any", value: "Any", kind: str) -> None:
    # 知見472: UiPath の SetAsset(22.4.5・24.2 の逆コンパイル)。Value と AssetName が null・空白だけなら例外、
    # アセットの型(Text・Bool・Integer。JSON の値の型で決める)と値の型が厳密に合わなければ InvalidCastException
    import json
    import os
    import re
    import shutil
    import tempfile
    from pathlib import Path

    def blank(text: "Any") -> bool:  # String.IsNullOrWhiteSpace(Python の空白から U+001C〜U+001F を除く)
        return text is None or (isinstance(text, str) and re.fullmatch(r"[^\S\x1c-\x1f]*", text) is not None)

    if blank(value):
        raise ValueError("SetAsset: Value is not set (ArgumentValueNotSetException in UiPath)")
    if blank(name):
        raise ValueError("SetAsset: AssetName is not set (ArgumentValueNotSetException in UiPath)")
    path = Path(os.environ.get("TRUESTEP_ASSETS_FILE", "assets.json"))
    try:
        with path.open(encoding="utf-8") as stream:
            assets = json.load(stream)
    except FileNotFoundError as exc:
        raise FileNotFoundError(f"Asset {name!r}: file not found: {path}") from exc
    if not isinstance(assets, dict):
        raise ValueError(f"Expected a JSON object in {path}")  # noqa: TRY004 - _read_robot_asset と同じ
    if name not in assets:
        raise KeyError(f"Asset {name!r} not found in {path}")
    python_type = {"Text": str, "Bool": bool, "Integer": int}[kind]
    current = {str: "Text", bool: "Bool", int: "Integer"}.get(type(assets[name]))
    if current != kind or type(value) is not python_type:
        raise TypeError(
            f"Asset {name!r} ({current or 'unknown type'}) cannot be set to a {type(value).__name__} value "
            "(InvalidCastException in UiPath)"
        )
    if kind == "Integer" and not -(2**31) <= value < 2**31:  # Int32 の変数の範囲の外の値(生成コードは桁あふれを止めない)
        raise OverflowError("Value was either too large or too small for an Int32.")
    assets[name] = value
    # 標準の JSON で書けない値(Infinity など)は書き戻す前に止める。一意な一時ファイルから置き換え、元の権限を写す
    text = json.dumps(assets, ensure_ascii=False, indent=2, allow_nan=False)
    with tempfile.NamedTemporaryFile("w", encoding="utf-8", dir=path.parent, delete=False, suffix=".tmp") as stream:
        temporary = stream.name
    try:
        with open(temporary, "w", encoding="utf-8") as stream:
            stream.write(text)
        shutil.copymode(path, temporary)
        os.replace(temporary, path)
    except BaseException:
        os.unlink(temporary)
        raise


# 公開の名前(生成コードは `from pad2py_runtime import assets` で `assets.<名前>` と使う)
read_robot_asset = _read_robot_asset
set_robot_asset = _set_robot_asset
