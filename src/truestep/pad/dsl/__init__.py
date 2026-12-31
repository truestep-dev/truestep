"""PADクリップボードDSLの字句・構文解析 core。

`parse_dsl()`(テキスト → フラットな`Record`列)・`build_block_tree()`(`Record`列 →
ブロック木`Node`)が本coreの公開APIの中心。内部は関心事ごとに以下のサブモジュールへ
分割している:

- `tokens`: エスケープ/マスキングの正規表現・解除関数
- `types`: `VarRef`/`RawExpr`/各種`*Record`/`Node`等の値・ASTノード型(他coreもここを参照)
- `line_parser`: 1行分のテキスト(マスキング済み)を`Record`へ変換する`_parse_line()`
- `block_tree`: フラットな`Record`列から`Node`のブロック木を組み立てる`build_block_tree()`

UI要素リポジトリJSON(`# [ControlRepository]...`節)は完全に別フォーマットのため、
`control_repository`coreとして独立させている——本モジュールは区切り行の位置を知って
テキストを前後に分割するだけで、JSON自体のパースには一切関与しない。
"""
from __future__ import annotations

import re

from truestep.pad.control_repository import _split_control_repository
from truestep.pad.clipboard_syntax import _CLIPBOARD_TOKEN_RE
from .block_tree import build_block_tree
from .line_parser import _AT_METADATA_RE, _parse_line
from .tokens import (
    _IMAGE_REPOSITORY_REF_RE,
    _UI_ELEMENT_SEGMENT_RE,
    _unescape_ui_element_segment,
)
from .types import (
    ActionRecord,
    BlockNode,
    BlockRecord,
    CallRecord,
    CaseDefaultRecord,
    CaseRecord,
    CommentRecord,
    ConditionalNode,
    DatatableLiteral,
    DpapiSensitiveLiteral,
    ElseIfActionRecord,
    ElseIfFunctionRecord,
    ElseIfRecord,
    EnumRef,
    FunctionNode,
    FunctionRecord,
    GuardedNode,
    IfActionRecord,
    IfFunctionRecord,
    IfRecord,
    IgnoredLineRecord,
    ImageRepositoryRefList,
    KeywordRecord,
    LoopForeachRecord,
    LoopRecord,
    LoopWhileRecord,
    Node,
    OnBlockErrorRecord,
    OnErrorNode,
    OnErrorRecord,
    OnErrorRepeatRecord,
    RawExpr,
    RawRecord,
    Record,
    SetVariableRecord,
    SwitchNode,
    SwitchRecord,
    UiElementRef,
    VarRef,
    WaitActionRecord,
)

__all__ = [
    "ActionRecord",
    "BlockNode",
    "BlockRecord",
    "CallRecord",
    "CaseDefaultRecord",
    "CaseRecord",
    "CommentRecord",
    "ConditionalNode",
    "DatatableLiteral",
    "DpapiSensitiveLiteral",
    "ElseIfActionRecord",
    "ElseIfFunctionRecord",
    "ElseIfRecord",
    "EnumRef",
    "FunctionNode",
    "FunctionRecord",
    "GuardedNode",
    "IfActionRecord",
    "IfFunctionRecord",
    "IfRecord",
    "IgnoredLineRecord",
    "ImageRepositoryRefList",
    "KeywordRecord",
    "LoopForeachRecord",
    "LoopRecord",
    "LoopWhileRecord",
    "Node",
    "OnBlockErrorRecord",
    "OnErrorNode",
    "OnErrorRecord",
    "OnErrorRepeatRecord",
    "RawExpr",
    "RawRecord",
    "Record",
    "SetVariableRecord",
    "SwitchNode",
    "SwitchRecord",
    "UiElementRef",
    "VarRef",
    "WaitActionRecord",
    "build_block_tree",
    "parse_dsl",
]


_FX_NUMBER_RE = re.compile(r"-?\d+(?:\.\d+)?")
# at most one `.`: `a.b.c` would read as an enum (`Display.Icon.Information`)
_FX_NAME_RE = re.compile(r"[^\W\d]\w*(?:\.[^\W\d]\w*)?")
# `${..}` interpolates inside a `"..."` too
_FX_STRING_RE = re.compile(r'"([^"\\%$]*)"')


def parse_dsl(text: str) -> list[Record]:
    text, _ = _split_control_repository(text)
    placeholders: dict[str, str | tuple[str, ...]] = {}

    def _stash_text_or_comment(match: re.Match[str]) -> str:
        if match.group("comment") is not None:
            key = f"\x00CMT{len(placeholders)}\x00"
            placeholders[key] = match.group("comment")
        else:
            key = f"\x00STR{len(placeholders)}\x00"
            placeholders[key] = match.group("string") if match.group("string") is not None else match.group("bare")
        return key

    def _stash_ui_element(m: re.Match[str]) -> str:
        key = f"\x00UIE{len(placeholders)}\x00"
        # 知見46: 各`['...']`セグメントを個別に取り出し、それぞれエスケープを解除してから
        # パス(祖先→対象の順のタプル)として保持する。
        placeholders[key] = tuple(
            _unescape_ui_element_segment(seg) for seg in _UI_ELEMENT_SEGMENT_RE.findall(m.group(0))
        )
        return key

    def _stash_image_repository_list(m: re.Match[str]) -> str:
        key = f"\x00IMG{len(placeholders)}\x00"
        # 知見58・206: `[imgrepo['A'], imgrepo['B']]`から各`imgrepo['...']`参照の表示名を
        # 出現順に取り出す(`appmask[...]`と違い`imgrepo[...]`は常に単一セグメント)。
        placeholders[key] = tuple(
            _unescape_ui_element_segment(name) for name in _IMAGE_REPOSITORY_REF_RE.findall(m.group(0))
        )
        return key

    def _stash_text(text: str) -> str:
        key = f"\x00STR{len(placeholders)}\x00"
        placeholders[key] = text
        return key

    def _power_fx_plain(body: str) -> str | None:
        """The classic token for a Power Fx value that is only a text, `=name`, `=name.prop`, `=number`
        or `="text"`; None for anything else (a formula, `${..}`, a `\\` whose escaping is unsure)."""
        if not body.startswith("="):
            # Power Fx text has no `%..%`; `${..}` interpolates. PAD before 2.41 read a bare number or
            # true/false as that value, not a text, so those are not read either.
            if any(c in body for c in ("\\", "%", "${")) or body.lower() in ("true", "false"):
                return None
            return None if _FX_NUMBER_RE.fullmatch(body.strip()) else _stash_text(body)
        expr = body[1:].strip()
        if expr in ("true", "false"):
            return expr.capitalize()
        if _FX_NUMBER_RE.fullmatch(expr):
            return expr
        if _FX_NAME_RE.fullmatch(expr):
            return expr  # a whole-variable value is a bare name (`Instance: ExcelInstance`)
        quoted = _FX_STRING_RE.fullmatch(expr)
        return _stash_text(quoted.group(1)) if quoted else None

    def _stash_token(match: re.Match[str]) -> str:
        if match.group("fx") is not None:
            plain = _power_fx_plain(match.group("fx"))
            if plain is not None:
                return plain
            # Other Power Fx is not supported: only keep a multi-line one on one line so
            # its lines are not read as statements (an `IF $fx'...' THEN` would lose its END).
            return match.group(0).replace("\r", " ").replace("\n", " ")
        if match.group("image_list") is not None:
            return _stash_image_repository_list(match)
        if match.group("ui_element") is not None:
            return _stash_ui_element(match)
        return _stash_text_or_comment(match)

    # 左端のトークン全体を退避し、その本文を別の字句として処理しない。
    masked = _CLIPBOARD_TOKEN_RE.sub(_stash_token, text)

    records: list[Record] = []
    meta_indent: int | None = None
    for raw_line in masked.split("\n"):
        if not raw_line.strip():
            continue
        stripped = raw_line.lstrip(" ")
        indent = (len(raw_line) - len(stripped)) // 4
        # PAD's export indents only the first `@@` line of an action: the later `@@` lines and
        # the action itself come at column 0, so they take the first `@@` line's depth.
        if meta_indent is not None and indent == 0:
            indent = meta_indent
        is_meta = _AT_METADATA_RE.match(stripped) is not None
        meta_indent = (indent if meta_indent is None else meta_indent) if is_meta else None
        records.append(_parse_line(stripped.rstrip(), placeholders, indent))
    return records

