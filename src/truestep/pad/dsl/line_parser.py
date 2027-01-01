"""DSLテキストの行(`truestep.pad.dsl.tokens`でプレースホルダ化済み)1行分を`Record`へ変換する。

`truestep.pad.dsl.tokens`(エスケープ解除)と`truestep.pad.dsl.types`(構築先の値・Record型)にのみ依存する。
複合式の構文木化は`pad_expr`core(Lark文法)に委譲するが、`pad_expr`側が本モジュールの
`_resolve_value`/`_stringify_resolved_expr_token`を参照する向きの依存があるため、循環を
避けて呼び出し時に遅延importする(`_render_raw_expr`参照)。
"""
from __future__ import annotations

import re
from typing import Any

from .tokens import _unescape, _unescape_comment, _unescape_ui_element_segment
from .types import (
    ActionRecord,
    BlockRecord,
    CallRecord,
    CaseDefaultRecord,
    CaseRecord,
    CommentRecord,
    DatatableLiteral,
    DpapiSensitiveLiteral,
    ElseIfActionRecord,
    ElseIfFunctionRecord,
    ElseIfRecord,
    EnumRef,
    FunctionRecord,
    IfActionRecord,
    IfFunctionRecord,
    IfRecord,
    IgnoredLineRecord,
    ImageRepositoryRefList,
    KeywordRecord,
    LoopForeachRecord,
    LoopRecord,
    LoopWhileRecord,
    OnBlockErrorRecord,
    OnErrorRecord,
    OnErrorRepeatRecord,
    RawExpr,
    RawRecord,
    Record,
    SetVariableRecord,
    SwitchRecord,
    UiElementRef,
    VarRef,
    WaitActionRecord,
)

_DOTTED_RE = re.compile(r"^[A-Za-z_][A-Za-z0-9_]*(\.[A-Za-z_][A-Za-z0-9_]*)+$")
# design/dsl_format_findings.md 知見55(実機検証済み)——`EnumRef`判定専用の、より厳しい版。
# `_DOTTED_RE`は1個以上のドットにマッチするため、`InnerVar.SomeProperty`のような
# `VariableTrailer`(ユーザー変数へのドット付きプロパティアクセス、`EnumRef`の
# 「既知の未解決の曖昧性」として上のクラスdocstringに記した形)も誤ってEnumRef扱いしてしまっていた。
# これまでに実機キャプチャした全てのEnumRef値(`Display.DefaultButton.Button1`等)・action_id
# (`MouseAndKeyboard.SendMouseClick.Click`等)は例外なく`Namespace.Enum.Value`という
# ちょうど3セグメント(ドット2個)だったため、EnumRef判定だけドット数2個以上を要求するよう
# 厳しくした。2セグメント(ドット1個)はVariableTrailerの可能性を優先してVarRefへフォールバックする
# (完全な曖昧性解消ではない——3セグメント以上のVariableTrailerや2セグメントのEnumRefが
# 実在すれば依然として誤判定しうるが、これまでの実機証拠に基づく最善の判断)。
_ENUM_REF_RE = re.compile(r"^[A-Za-z_][A-Za-z0-9_]*(\.[A-Za-z_][A-Za-z0-9_]*){2,}$")
# design/dsl_format_findings.md 知見72(実機検証済み)——`Sensitive`属性付きパラメータ
# (`Cryptography.*`/`Compression.*`の鍵・パスワード)はWindows DPAPI保護値
# `P'<base64>'`という専用構文で直列化される。Base64内部に空白/`'`は現れないため
# 単一トークンのまま、かつ既存のVarRefフォールバックより先に判定すれば十分。
_DPAPI_SENSITIVE_RE = re.compile(r"^P'([^']*)'$")
# a single-quoted text `'341'` (older or hand-written exports; the designer writes `$'''341'''`). One token only, so a
# text with a space is not read. A `%` in it is plain text: PAD does not interpolate `'...'` (checked on a real PAD,
# design/dsl_format_findings.md 214).
_SINGLE_QUOTED_RE = re.compile(r"'((?:\\.|[^'\\])*)'")
_INT_RE = re.compile(r"-?\d+")
_FLOAT_RE = re.compile(r"-?\d+\.\d+")
_FUNC_COND_RE = re.compile(r"^(IF|ELSE IF) ([A-Za-z_][A-Za-z0-9_]*)\((.*)\) THEN$")
_CASE_FUNC_RE = re.compile(r"^CASE ([A-Za-z_][A-Za-z0-9_]*)\((.*)\)$")
# design/dsl_format_findings.md 知見50(実機検証済み)——`[WaitAction]`カテゴリ(`Wait for window`等)は
# 単純な`WAIT <seconds>`キーワードとは全く別の構文で、`WAIT (<ActionId> <Param>: <Value> ...) FOR <秒数>`
# という、丸括弧で囲んだアクション呼び出し風の式を伴う。例:
# `WAIT (UIAutomation.WaitForWindow.ToOpen Window: appmask['...'] FocusWindow: False) FOR 5`
# `FOR <秒数>`句は「Fail with timeout error」トグルが有効な場合のみ付与され、無効な場合は
# `WAIT (...)`のみで終わる(知見50の追記で実機確認済み)——そのため`FOR`句全体を省略可能にしている。
# design/dsl_format_findings.md 知見66・67・70・71(実機検証済み、空の場合のみ)——
# バックティック1組``はPADの「中身を一度も編集せず保存した」空文字列の第3の直列化
# 構文(Text.CreateHTMLContentのHtmlEditor・Database.ExecuteSqlStatement.Executeの
# Statement・XML.WriteXmlToFile.WriteToFileFormattedのXml等、リッチテキスト/SQL/XML
# エディタ系の値で確認)。非空のバックティック文字列(中身がある場合の表現・
# エスケープ規則)は実機未確認のため、この空の形だけを認識する——`token == "``"`の
# 完全一致のみ扱い、それ以外のバックティックを含むトークンはVarRefへのフォールバックを
# 維持する(でっち上げない)。
_EMPTY_BACKTICK_STRING = "``"
_WAIT_ACTION_RE = re.compile(r"^WAIT \((.+)\)(?: FOR (.+))?$")
# design/dsl_format_findings.md 知見54(実機検証済み)——`[ConditionAction]`カテゴリ
# (`If window`/`If window contains element`/`If image`等)は、知見50の`WAIT (...)`と全く同じ丸括弧パターンを
# 条件式として再利用する。例:
# `IF (UIAutomation.IfWindow.IsOpen Window: appmask['...'] InstantCheck: False) THEN`
# `IfFunctionRecord`(`Contains(a, b) THEN`、知見18-2)とは異なり、丸括弧が`IF`/`ELSE IF`の
# 直後(関数名の前)から始まり、中身がPAD関数の位置引数ではなく`ActionRecord`と同じ
# `<ActionId> <Param>: <Value>`形式になる。
# Only an action ID with dots, alone or followed by `Name:` params: `IF (IsEmpty(x)) THEN` or
# `IF (a = 1) AND (b = 2) THEN` is an ordinary condition.
# Without params the ID needs an `If...` part (`UIAutomation.IfRemoteDesktopIsAvailable`), so `(x.Count)` is a condition.
_IF_ACTION_RE = re.compile(
    r"^(IF|ELSE IF) \(([A-Za-z]+(?:\.[A-Za-z]+)+ \w+:.*|[A-Za-z]+(?:\.[A-Za-z]+)*\.If[A-Za-z]*(?:\.[A-Za-z]+)*)\) THEN$"
)
# `ON ERROR REPEAT <n> TIMES WAIT <m>` (or `ON BLOCK ERROR REPEAT ...`): integer literals
# only (that is the only observed shape); anything else falls through to `RawRecord` as before.
_ON_ERROR_REPEAT_RE = re.compile(r"^ON (BLOCK )?ERROR REPEAT (\d+) TIMES WAIT (\d+)$")
# `FUNCTION <name> GLOBAL`: `<name>` is a bare token or `'quoted with spaces'`; the `GLOBAL`
# marker is always present in observed exports and is required here.
_FUNCTION_RE = re.compile(r"^FUNCTION\s+(.*)\s+GLOBAL$")
_FUNCTION_BARE_NAME_RE = re.compile(r"^\S+$")
_CALL_RE = re.compile(r"^CALL\s+(.*)$")
_CALL_QUOTED_NAME_RE = re.compile(r"^'([^']+)'(.*)$")
# `@@`-prefixed export metadata: `@@name: ...` or a quoted name (`@@'a/b': ...`). A bare `@@`
# prefix alone (e.g. `@@@ ...`) is not metadata and stays unrecognised.
_AT_METADATA_RE = re.compile(r"^@@('[^']*'|[A-Za-z_])")


_ACTION_ID_RE = _DOTTED_RE
# "REPEAT"は design/dsl_format_findings.md 知見37(実機検証済み)の`REPEAT ACTION`用。
# "NEXT"は既存の`NEXT LOOP`と`NEXT ACTION`(同じくON ERRORの本体内で使える——いずれも
# 同じ`"NEXT ACTION"`という2トークンのベアキーワードのため、追加の実装は不要)の両方で使われる。
# "THROW"は design/dsl_format_findings.md 知見41(実機検証済み)の`THROW ERROR`用——
# `ON BLOCK ERROR`の「Throw error」を選ぶと本体に追加される2トークンのベアキーワード。
# "LABEL"/"GOTO"は design/dsl_format_findings.md 知見48(実機検証済み)——`Label`アクション
# (フロー制御カテゴリ)が`LABEL <名前>`、`ON ERROR`/`ON BLOCK ERROR`の「Exception handling
# mode」を「Go to label」にすると本体に`GOTO <名前>`が追加される。いずれも2トークンの
# ベアキーワードで、`REPEAT ACTION`等と同じ`KeywordRecord`機構でそのまま表現できる。
# "ERROR"は「Get last error」の`ERROR => LastError Reset: True`(コーパスにある形、実機未確認)。
_KNOWN_KEYWORDS = {"WAIT", "END", "ELSE", "EXIT", "NEXT", "REPEAT", "THROW", "LABEL", "GOTO", "ERROR"}

# A `['...']` index after a name or `]` keeps its spaces (`row['Valor NF']`): PAD writes a bare column name
# this way. A `['...']` elsewhere (a list literal, a `'['` argument) is still split on spaces.
# A `'...'` text that is a whole token (`= 'SELF PAY')`) keeps its spaces too; no `\` in it, and not one starting `'%` (the closing quote of `%A + ' '%`).
_TOKEN_RE = re.compile(r"(?:(?<=[\w\]])\['[^'\n]*'\]|(?<![^\s(,])'(?!%)[^'\n\\]*'(?=[\s),]|$)|\S)+")


def _split_tokens(line: str) -> list[str]:
    return _TOKEN_RE.findall(line)


def _strip_parens(token: str) -> str:
    """`LOOP WHILE`のオペランド(`(LoopIndex)`等)を囲む丸括弧を取り除く。"""
    if token.startswith("(") and token.endswith(")"):
        depth = 0
        for ch in token[1:-1]:   # only when the outer pair encloses all of it: not `(a)+(b)`
            depth += {"(": 1, ")": -1}.get(ch, 0)
            if depth < 0:
                return token
        return token[1:-1]
    return token


def _merge_not_in(tokens: list[str]) -> list[str]:
    """隣接する`"NOT"`・`"IN"`の2トークンを1個の`"NOT IN"`トークンへ結合する。

    `NOT IN`は`"NOT IN"`(内部に空白を1つ持つ**1つの**文字列)として直列化されることが
    確定済み。`IF`/`ELSE IF`/`LOOP WHILE`の演算子は固定位置の
    トークン(`tokens[2]`等)として読むため、空白区切りで2トークンになる`NOT IN`を
    そのままにすると以降の全トークン位置がずれてしまう(以前から既知だったギャップ)。
    ここで先に1トークンへ結合しておくことで、既存の固定位置ロジックを変更せずに対応できる。
    """
    merged: list[str] = []
    i = 0
    while i < len(tokens):
        if tokens[i] == "NOT" and i + 1 < len(tokens) and tokens[i + 1] == "IN":
            merged.append("NOT IN")
            i += 2
        else:
            merged.append(tokens[i])
            i += 1
    return merged


def _resolve_value(token: str, placeholders: dict[str, str | tuple[str, ...]]) -> Any:
    if token.startswith("\x00UIE") and token in placeholders:
        path = placeholders[token]
        assert isinstance(path, tuple)
        return UiElementRef(path)
    if token.startswith("\x00IMG") and token in placeholders:
        names = placeholders[token]
        assert isinstance(names, tuple)
        return ImageRepositoryRefList(names)
    if token in placeholders:
        value = placeholders[token]
        assert isinstance(value, str)
        return _unescape(value)
    if token == _EMPTY_BACKTICK_STRING:
        return ""
    if token == "True":
        return True
    if token == "False":
        return False
    if _FLOAT_RE.fullmatch(token):
        return float(token)
    if _INT_RE.fullmatch(token):
        return int(token)
    if _ENUM_REF_RE.fullmatch(token):
        return EnumRef(token)
    single = _SINGLE_QUOTED_RE.fullmatch(token)
    if single:
        return _unescape_ui_element_segment(single.group(1))
    dpapi_match = _DPAPI_SENSITIVE_RE.fullmatch(token)
    if dpapi_match:
        return DpapiSensitiveLiteral(dpapi_match.group(1))
    return VarRef(token)


def _resolve_param_token(
    tokens: list[str], i: int, placeholders: dict[str, str | tuple[str, ...]]
) -> tuple[Any, int]:
    """パラメータ値1個を`tokens[i]`から読み、`(値, 消費後の次のインデックス)`を返す。

    design/dsl_format_findings.md 知見66(実機検証済み、空の場合のみ)——`{ }`(中に
    空白1個を挟んだ`{`/`}`のペア)は空の2次元配列リテラルの直列化で、空白区切りの
    `line.split()`では2トークンに分かれる。`_resolve_value()`は1トークンしか見ないため、
    ここで2トークン先読みして`{`直後が`}`の場合だけ空リストとして消費する。非空の
    `{ ^[列名, ...], [セル, ...] }`は`_datatable_literal()`で`DatatableLiteral`として読む
    (形はコーパスから読んだもので実機未確認)。形が合わなければ通常の`_resolve_value()`
    (未知の`{`は従来通りVarRefへフォールバック)に委ねる。
    """
    if tokens[i] == "{" and i + 1 < len(tokens) and tokens[i + 1] == "}":
        return [], i + 2
    if (tokens[i] == "{" or tokens[i].startswith("{[")) and "}" in tokens[i + 1:]:   # `{[a], ...}`: no space after `{`
        end = tokens.index("}", i + 1)
        body = " ".join([tokens[i][1:], *tokens[i + 1:end]]).strip()
        # a brace inside means the `}` closes a later value (`{[1]} Y: { [3] }`): strings are placeholders here
        table = None if "{" in body or "}" in body else _datatable_literal(body, placeholders)
        if table is not None:
            return table, end + 1
    if tokens[i].startswith("["):   # a list literal `[a, b]` (RowToAdd); the shape is from the corpus
        for end in range(i, len(tokens)):
            body = " ".join(tokens[i:end + 1])
            if body.endswith("]") and body.count("[") == body.count("]"):
                items = _cells(body[1:-1], placeholders)
                if items is not None:
                    return list(items), end + 1
                break
    return _resolve_value(tokens[i], placeholders), i + 1


def _split_top_level(s: str) -> list[str]:
    """`s`を括弧(`[]`・`()`)と`'...'`の外のカンマで分ける(`$'''...'''`はプレースホルダー済み)。"""
    parts: list[str] = []
    depth, start, quoted = 0, 0, False
    for k, c in enumerate(s):
        if c == "'":
            quoted = not quoted
        elif quoted:
            continue
        elif c in "[(":
            depth += 1
        elif c in "])":
            depth -= 1
        elif c == "," and depth == 0:
            parts.append(s[start:k].strip())
            start = k + 1
    parts.append(s[start:].strip())
    return parts


def _datatable_literal(body: str, placeholders: dict[str, str | tuple[str, ...]]) -> DatatableLiteral | None:
    """`{`と`}`の間(`^[列名, ...], [セル, ...], ...`、または見出しの無い`[セル, ...], ...`)を読む。形が合わなければ`None`(呼び出し側は従来どおり)。"""
    groups = _split_top_level(body)
    header = groups[0].startswith("^")
    if not all(g.startswith("[") and g.endswith("]") for g in (groups[0][header:], *groups[1:])):
        return None
    rows: list[tuple[Any, ...]] = []
    if header:
        columns = tuple(_quoted_name(c) for c in _split_top_level(groups[0][2:-1]))
    else:   # `{[...], [...]}` without `^`: PAD names the columns Column1, Column2, ... (checked on a real PAD, 知見214)
        columns = tuple(f"Column{k + 1}" for k in range(len(_split_top_level(groups[0][1:-1]))))
    for g in groups[header:]:
        cells = _cells(g[1:-1], placeholders)
        if cells is None:
            return None
        rows.append(cells)
    if None in columns or any(len(r) != len(columns) for r in rows):
        return None
    return DatatableLiteral(columns, tuple(rows))  # type: ignore[arg-type]


def _cells(body: str, placeholders: dict[str, str | tuple[str, ...]]) -> tuple[Any, ...] | None:
    """The comma-separated cells of a datatable row or a list literal (between `[` and `]`); `None` if one is
    empty or a quoted name it cannot read."""
    cells = _split_top_level(body)
    # `[a][0]`・`[[1,2],[3]]`: a cell that starts with `[` or closes a bracket it did not open is not one value
    if "" in cells or any(c.startswith("[") or _closes_early(c) for c in cells):
        return None
    out = tuple(_quoted_name(c) if c.startswith("'") else _resolve_value(c, placeholders)
                if len(c.split()) == 1 else _render_raw_expr(c.split(), placeholders) for c in cells)
    return None if None in out else out


def _closes_early(s: str) -> bool:
    depth = 0
    for c in s:
        depth += (c == "[") - (c == "]")
        if depth < 0:
            return True
    return False


def _quoted_name(cell: str) -> str | None:
    """見出しの`'列名'`とセルの`'文字列'`(コーパスでは空の`''`)。中に`'`があるもの(エスケープの規則が未確認)は`None`。
    shortcut: 行は空白で分けたトークンを1個の空白でつなぎ直すので、列名の中の連続した空白は1個になる。
    実在のフローに出たら元の行から切り出すこと。"""
    cell = cell.strip()
    if len(cell) >= 2 and cell[0] == cell[-1] == "'" and "'" not in cell[1:-1]:   # `'%a%'` is not interpolated (知見214)
        return cell[1:-1]
    return None


def _stringify_resolved_expr_token(value: Any) -> str:
    """`_resolve_value()`の戻り値を、人間可読な複合式テキストの断片として文字列化する。

    `RawExpr`はPythonへの意味論的な変換を行わないため、元のDSLテキストを極力忠実に
    再構成できればよく、`VarRef`はそのまま変数名(`AND`/`OR`/`mod`等の裸キーワードや
    `(1`のような括弧付き断片もここに落ちる)、数値/真偽値は`str()`、プレースホルダ由来の
    文字列は`repr()`で引用符を復元する。
    """
    if isinstance(value, VarRef):
        return value.name
    if isinstance(value, EnumRef):
        return value.value
    if isinstance(value, UiElementRef):
        return "appmask" + "".join(f"[{p!r}]" for p in value.path)
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, (int, float)):
        return str(value)
    if isinstance(value, str):
        return repr(value)
    return str(value)


_PLACEHOLDER_RE = re.compile(r"\x00([A-Z]+)\d+\x00")


def _restore_strings(line: str, placeholders: dict[str, str | tuple[str, ...]]) -> str:
    """The source line with string literals put back (parser placeholders removed)."""
    def sub(m: re.Match[str]) -> str:
        v = placeholders.get(m.group(0))
        if m.group(1) == "STR" and isinstance(v, str):
            return "$'''" + v + "'''"
        return "<" + m.group(1).lower() + ">"
    return _PLACEHOLDER_RE.sub(sub, line)


def _render_raw_expr(tokens: list[str], placeholders: dict[str, str | tuple[str, ...]]) -> RawExpr:
    # pad_exprコアがtruestep.pad.dsl.line_parser側のヘルパー(_resolve_value等)を参照する向きの
    # 依存があるため、モジュール読み込み順の循環を避けて呼び出し時に遅延importする。
    from truestep.pad.expr import parse_expr

    tree, text = parse_expr(tokens, placeholders)
    return RawExpr(text=text, tree=tree)


def _parse_action_call_body(
    inner: str, placeholders: dict[str, str | tuple[str, ...]]
) -> tuple[str, dict[str, Any]]:
    """`<ActionId> <Param>: <Value> ...`形式(`WAIT (...)`・`IF (...)`共通、知見50・54)を解析する。

    `ActionRecord`のパラメータ解析と同じ考え方で、`<Name>:`の形をしたトークンだけを
    パラメータ名として扱い、その直後のトークンを値として読む。
    """
    inner_tokens = _split_tokens(inner)
    action_id = inner_tokens[0]
    params: dict[str, Any] = {}
    i = 1
    while i < len(inner_tokens):
        tok = inner_tokens[i]
        if tok.endswith(":"):
            name = tok[:-1]
            if i + 1 >= len(inner_tokens):
                break
            params[name], i = _resolve_param_token(inner_tokens, i + 1, placeholders)
            continue
        i += 1
    return action_id, params


def _parse_trailing_params(
    tokens: list[str], start: int, placeholders: dict[str, str | tuple[str, ...]]
) -> tuple[dict[str, Any], str | None, dict[str, str]]:
    """`<Param>: <Value>` / `<OutParam>=> <Var>` pairs (actions and CALL share the rules).

    Extracted verbatim from the `ActionRecord` branch so both stay in sync: output
    parameters (`Name=> Var`, possibly several) are recorded in `output_vars`
    (`output_var` keeps the last one found), `<Name>:` takes the next token as its value,
    and unknown tokens are skipped.
    """
    params: dict[str, Any] = {}
    output_var: str | None = None
    output_vars: dict[str, str] = {}
    i = start
    while i < len(tokens):
        tok = tokens[i]
        if tok.endswith("=>"):
            # 出力パラメータ名(例: `ButtonPressed=>`の`ButtonPressed`)とVar名が同名の
            # ケースが多いが、必ずしも一致するとは限らない。1個のアクションが複数の出力を
            # 持つ場合(例: `WindowTitle=> WindowTitle WindowInstance=> AutomationWindow`)が
            # あるため、全ての束縛を output_vars(パラメータ名→変数名)に記録する。
            # output_var は後方互換のため最後に見つかったものを保持する(単一出力の
            # アクションではこれで十分だが、複数出力では output_vars を参照すること)。
            if i + 1 >= len(tokens):
                break
            param_name = tok[:-2]
            var_name = tokens[i + 1]
            output_var = var_name
            output_vars[param_name] = var_name
            i += 2
            continue
        if tok.endswith(":"):
            name = tok[:-1]
            if i + 1 >= len(tokens):
                break
            params[name], i = _resolve_param_token(tokens, i + 1, placeholders)
            continue
        # 未知のトークン形式。パラメータ値が空白を含む等、今回の文法理解を超えるケース。
        i += 1
    return params, output_var, output_vars


def _ignored_label(line: str, head: str) -> str:
    """Short report label for an ignored line: `DISABLE <first token>`, or the line's first
    token for `**REGION`/`@@` lines. Placeholders shorten to `...` (values stay stashed)."""
    if head == "DISABLE":
        rest = line[len(head):].strip()
        first = rest.split()[0] if rest.split() else ""
        label = head if not first else f"{head} {first}"
    else:
        label = line.split()[0] if line.split() else head
    return _PLACEHOLDER_RE.sub("...", label)


def _flow_name(text: str) -> str | None:
    """A FUNCTION/CALL subflow name: `'quoted with spaces'` or a bare token (None: malformed)."""
    text = text.strip()
    if text.startswith("'"):
        m = re.fullmatch(r"'([^']+)'", text)
        return m.group(1) if m else None
    return text if _FUNCTION_BARE_NAME_RE.match(text) else None


def _parse_line(line: str, placeholders: dict[str, str | tuple[str, ...]], indent: int = 0) -> Record:
    if line.startswith("\x00CMT") and line in placeholders:
        # DSL上のコメントは常に`"/# " + escaped + "#/"`という形で
        # `/#`の直後に1文字の空白を固定で挿入する(コメント本文自体が空白で始まる
        # 場合でも区別なく追加される)。そのためここでは「空白なら剥がす」のような
        # 条件分岐ではなく、常に先頭1文字をデリミタの一部として取り除く。
        comment_raw = placeholders[line]
        assert isinstance(comment_raw, str)
        return CommentRecord(text=_unescape_comment(comment_raw[1:]), indent=indent)
    if line.startswith("# "):
        return CommentRecord(text=line[2:], indent=indent)
    if line == "#":
        return CommentRecord(text="", indent=indent)

    if line == "DISABLE" or line.startswith("DISABLE "):
        return IgnoredLineRecord(
            ignored_kind="disabled", text=line, label=_ignored_label(line, "DISABLE"), indent=indent
        )
    if (
        line == "**REGION"
        or line.startswith("**REGION ")
        or line == "**ENDREGION"
        or line.startswith("**ENDREGION ")
    ):
        head = "**REGION" if line.startswith("**REGION") else "**ENDREGION"
        return IgnoredLineRecord(
            ignored_kind="region", text=line, label=_ignored_label(line, head), indent=indent
        )
    if _AT_METADATA_RE.match(line):
        return IgnoredLineRecord(
            ignored_kind="metadata", text=line, label=_ignored_label(line, ""), indent=indent
        )

    function_match = _FUNCTION_RE.match(line)
    if function_match:
        name = _flow_name(function_match.group(1))
        if name is not None:
            return FunctionRecord(name=name, indent=indent)
        # malformed name: fall through to RawRecord below

    call_match = _CALL_RE.match(line)
    if call_match:
        rest = call_match.group(1).strip()
        name: str | None = None
        param_tokens: list[str] = []
        if rest.startswith("'"):
            quoted = _CALL_QUOTED_NAME_RE.match(rest)
            if quoted:
                name = quoted.group(1)
                param_tokens = _split_tokens(quoted.group(2))
        elif rest:
            parts = _split_tokens(rest)
            name = parts[0]
            param_tokens = parts[1:]
        if name is not None:
            params, output_var, output_vars = _parse_trailing_params(param_tokens, 0, placeholders)
            return CallRecord(
                name=name,
                params=params,
                output_var=output_var,
                output_vars=output_vars,
                indent=indent,
            )
        # malformed (no name): fall through to RawRecord below

    repeat_match = _ON_ERROR_REPEAT_RE.match(line)
    if repeat_match:
        return OnErrorRepeatRecord(
            count=int(repeat_match.group(2)),
            wait_seconds=int(repeat_match.group(3)),
            indent=indent,
            block=repeat_match.group(1) is not None,
        )

    func_match = _FUNC_COND_RE.match(line)
    if func_match:
        keyword, func_name, args_str = func_match.groups()
        args = [_resolve_value(a.strip(), placeholders) for a in args_str.split(",")]
        if keyword == "IF":
            return IfFunctionRecord(function_name=func_name, args=args, indent=indent)
        return ElseIfFunctionRecord(function_name=func_name, args=args, indent=indent)

    wait_action_match = _WAIT_ACTION_RE.match(line)
    if wait_action_match:
        # design/dsl_format_findings.md 知見50(実機検証済み)。括弧の中身は`ActionRecord`と
        # 全く同じ`<ActionId> <Param>: <Value> ...`形式なので、共通ヘルパーで解析する。
        inner, duration_str = wait_action_match.groups()
        action_id, params = _parse_action_call_body(inner, placeholders)
        wait_record = WaitActionRecord(action_id=action_id, params=params, indent=indent)
        if duration_str is not None:
            wait_record.timeout_seconds = _resolve_value(duration_str.strip(), placeholders)
        return wait_record

    if_action_match = _IF_ACTION_RE.match(line)
    if if_action_match:
        # design/dsl_format_findings.md 知見54(実機検証済み)。知見50のWAIT (...)と同じ
        # 丸括弧パターンを再利用する`[ConditionAction]`カテゴリ用の条件式。
        keyword, inner = if_action_match.groups()
        action_id, params = _parse_action_call_body(inner, placeholders)
        if keyword == "IF":
            return IfActionRecord(action_id=action_id, params=params, indent=indent)
        return ElseIfActionRecord(action_id=action_id, params=params, indent=indent)

    tokens = _merge_not_in(_split_tokens(line))
    first = tokens[0]

    if first == "SET" and len(tokens) >= 4 and tokens[2] == "TO":
        expr_tokens = tokens[3:]
        listed = _resolve_param_token(expr_tokens, 0, placeholders) if expr_tokens[0].startswith("[") else None
        if listed is not None and isinstance(listed[0], list) and listed[1] == len(expr_tokens):
            value: Any = listed[0]   # `SET X TO ['a', 'b']`: a whole list literal, read as RowToAdd's
        elif expr_tokens == ["{{", "}}"]:
            value = {}   # an empty custom object (the corpus's only shape; not checked in PAD)
        elif len(expr_tokens) == 1:
            value = _resolve_value(expr_tokens[0], placeholders)
        else:
            # design/dsl_format_findings.md 知見53(実機検証済み): `SET ... TO`の右辺は
            # `AND`/`OR`/`XOR`/`NOT`で結合した論理式や`+`/`-`/`*`/`/`/`mod`の算術式のような
            # 複数トークンにまたがる複合式になりうる。以前は`tokens[3]`1つだけを読み、
            # 残りのトークンをサイレントに切り捨てていた(知見15・26・36・38・46・50と
            # 同系統の、気付かれにくいデータ消失バグ)。`RawExpr`としてトークン列全体を
            # 失わずに保持し、codegen側で安全にTODO化する。
            value = _render_raw_expr(expr_tokens, placeholders)
        return SetVariableRecord(
            var_name=tokens[1],
            value=value,
            indent=indent,
        )

    # A longer condition (`a = 1 AND b = 2`) is not cut to its first comparison: the whole condition is kept
    # as a RawExpr in operand1, with operator "" (no single comparison) and operand2 None.
    # So is any other count, or a token whose parentheses do not balance (`(NumLen = 8)`, `(f(a) AND f(b))`).
    # Or a logical operator where the comparison operator would be (`(f(a)) AND (f(b))`).
    # Or an operand that is a call (`(IsEmpty(x)) = True`): not a variable reference ('(x)' and r['c (1)'] are).
    unbalanced = any(t.count("(") != t.count(")") or "(" in re.sub(r"'[^']*'", "", _strip_parens(t))
                     for t in tokens) or (
        len(tokens) > 3 and tokens[-3] in ("AND", "OR", "XOR"))
    if first == "ELSE" and (len(tokens) != 6 or unbalanced) and tokens[1:2] == ["IF"] and tokens[-1] == "THEN" and len(tokens) > 3:
        return ElseIfRecord(_render_raw_expr(tokens[2:-1], placeholders), "", None, indent=indent)
    if first == "IF" and (len(tokens) != 5 or unbalanced) and tokens[-1] == "THEN" and len(tokens) > 2:
        return IfRecord(_render_raw_expr(tokens[1:-1], placeholders), "", None, indent=indent)
    if first == "LOOP" and (len(tokens) > 5 or unbalanced) and tokens[1:2] == ["WHILE"] and len(tokens) > 2:
        return LoopWhileRecord(_render_raw_expr(tokens[2:], placeholders), "", None, indent=indent)

    if first == "ELSE" and len(tokens) == 6 and tokens[1] == "IF" and tokens[-1] == "THEN":
        return ElseIfRecord(
            operand1=_resolve_value(_strip_parens(tokens[2]), placeholders),
            operator=tokens[3],
            operand2=_resolve_value(_strip_parens(tokens[4]), placeholders),
            indent=indent,
        )

    if first == "IF" and len(tokens) == 5 and tokens[-1] == "THEN":
        return IfRecord(
            operand1=_resolve_value(_strip_parens(tokens[1]), placeholders),
            operator=tokens[2],
            operand2=_resolve_value(_strip_parens(tokens[3]), placeholders),
            indent=indent,
        )

    if first == "LOOP" and len(tokens) >= 5 and tokens[1] == "FOREACH" and tokens[3] == "IN":
        return LoopForeachRecord(
            item_var=tokens[2],
            collection=_resolve_value(tokens[4], placeholders),
            indent=indent,
        )

    if first == "LOOP" and len(tokens) == 5 and tokens[1] == "WHILE":
        return LoopWhileRecord(
            operand1=_resolve_value(_strip_parens(tokens[2]), placeholders),
            operator=tokens[3],
            operand2=_resolve_value(_strip_parens(tokens[4]), placeholders),
            indent=indent,
        )

    if first == "LOOP" and len(tokens) >= 8 and tokens[2] == "FROM" and "TO" in tokens[4:] and "STEP" in tokens[6:]:
        # 境界は`X.RowsCount - 1`のような複数トークンの式にもなる(SETの右辺と同じくRawExprで保持する)。
        to = tokens.index("TO", 4)
        step = tokens.index("STEP", to + 2) if "STEP" in tokens[to + 2 :] else -1
        parts = (tokens[3:to], tokens[to + 1 : step], tokens[step + 1 :]) if step > 0 else ()
        if parts and all(parts):
            start, end, step_value = (
                _resolve_value(p[0], placeholders) if len(p) == 1 else _render_raw_expr(p, placeholders)
                for p in parts
            )
            return LoopRecord(loop_var=tokens[1], start=start, end=end, step=step_value, indent=indent)

    if first == "SWITCH" and len(tokens) == 2:
        return SwitchRecord(expression=_resolve_value(tokens[1], placeholders), indent=indent)

    case_func = _CASE_FUNC_RE.match(line) if first == "CASE" else None
    if case_func:
        func_name, args_str = case_func.groups()
        args = [_resolve_value(a.strip(), placeholders) for a in args_str.split(",")] if args_str.strip() else []
        return CaseRecord(operator=func_name, value=None, indent=indent, args=args)

    if first == "CASE" and len(tokens) == 3:
        # 実機検証済み(design/dsl_format_findings.md 知見33): `CASE = $'''a'''`のように
        # 演算子が明示される(`SemiComparison`のソース通り)。
        return CaseRecord(
            operator=tokens[1],
            value=_resolve_value(tokens[2], placeholders),
            indent=indent,
        )

    if first == "CASE" and len(tokens) == 2:
        # 演算子が省略される形(値だけが出力される場合)も理論上ありうるが、実機では未確認。
        return CaseRecord(operator=None, value=_resolve_value(tokens[1], placeholders), indent=indent)

    if first == "DEFAULT" and len(tokens) == 1:
        return CaseDefaultRecord(indent=indent)

    if first == "ON" and len(tokens) == 2 and tokens[1] == "ERROR":
        # design/dsl_format_findings.md 知見34(実機検証済み、名前無しcatch-allケース)。
        return OnErrorRecord(case_name=None, indent=indent)

    if first == "ON" and len(tokens) == 3 and tokens[1] == "ERROR":
        # design/dsl_format_findings.md 知見36(実機検証済み、名前付きケース。例:
        # `ON ERROR RunPythonScriptError`)。
        return OnErrorRecord(case_name=tokens[2], indent=indent)

    if first == "ON" and len(tokens) == 3 and tokens[1] == "BLOCK" and tokens[2] == "ERROR":
        # design/dsl_format_findings.md 知見40(実機検証済み、名前無しcatch-all)。
        return OnBlockErrorRecord(case_name=None, indent=indent)

    if tokens == ["ON", "BLOCK", "ERROR", "all"]:
        # 小文字の`all`はエラー名(PascalCase)ではなく全エラーを捕まえる指定と読む(コーパスの
        # 17例から推定、実機未確認)。catch-allとして扱う。
        return OnBlockErrorRecord(case_name=None, indent=indent)

    if first == "ON" and len(tokens) == 4 and tokens[1] == "BLOCK" and tokens[2] == "ERROR":
        # `ON ERROR <CaseName>`(知見36)との類推による実装。named caseの実機確認は
        # まだ無い(未検証の拡張)。
        return OnBlockErrorRecord(case_name=tokens[3], indent=indent)

    if first == "BLOCK" and len(tokens) == 1:
        # design/dsl_format_findings.md 知見40(実機検証済み、無名BLOCK)。
        return BlockRecord(name=None, indent=indent)

    if first == "BLOCK" and len(tokens) >= 2 and (block_name := _flow_name(line.split(None, 1)[1])) is not None:
        # 名前付きBLOCKの実機確認はまだ無い(未検証の拡張)。空白を含む名前は`'...'`で囲まれる
        # (FUNCTIONと同じ形、コーパスの`BLOCK 'Flow Error'`から)。
        return BlockRecord(name=block_name, indent=indent)

    if first in ("LABEL", "GOTO") and len(tokens) > 2 and _flow_name(line.split(None, 1)[1]) is not None:
        # `LABEL 'a b'`の空白入りの名前を1つの引数にする(引用符は1語の名前と同じく残す)。
        return KeywordRecord(name=first, args=[line.split(None, 1)[1].strip()], indent=indent)

    if first in _KNOWN_KEYWORDS:
        return KeywordRecord(name=first, args=tokens[1:], indent=indent)

    if not _ACTION_ID_RE.match(first):
        return RawRecord(text=line, indent=indent, restored=_restore_strings(line, placeholders))

    params, output_var, output_vars = _parse_trailing_params(tokens, 1, placeholders)
    return ActionRecord(
        action_id=first, params=params, output_var=output_var, output_vars=output_vars, indent=indent
    )
