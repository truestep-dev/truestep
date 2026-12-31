"""Tier1/Tier2(`truestep_actions`)系アクションのcodegen横断ヘルパー。

`truestep_actions`の各関数はこのcodegenとは独立に実装された純粋関数レイヤーで、
`design/dsl_format_findings.md`で実機確認したaction_id・パラメータ名を使って
呼び出す側(この`pad_codegen.actions`配下の各ファミリーモジュール)がそれぞれ
結線する。

パーサーには知見72で確認した3つの既知の制限があったが、知見74で空のバックティック
文字列` `` `・空の`{ }`配列リテラルの2つは解消した(`truestep.pad.dsl.line_parser`が
それぞれ空文字列`""`・空リスト`[]`として正しく解釈する——いずれも実機データが
「空の場合のみ」確認済みで、非空の場合の表現は未確認のため対応しない)。
`P'<base64>'`形式のDPAPI保護値は、知見112で`DpapiSensitiveLiteral`型として
正しく解釈され`render_value()`が`cryptography_actions.decrypt_dpapi_sensitive_value()`
呼び出しへ結線するようになった(元の値を作成したWindowsユーザー自身が生成スクリプトを
実行する場合のみ実際に復号できる)。正当なPython識別子にならない(でっち上げた
壊れたPythonコードになる)`VarRef`だけが`safe_render()`で`None`を返し、呼び出し元は
その場で`generate()`から`None`を返して`generate_action()`の汎用`# TODO`フォールバックに
委ねる。
"""
from __future__ import annotations


from truestep.pad.action_rules import validate_wait_timeout
from truestep.pad.dsl import DatatableLiteral, EnumRef, RawExpr, VarRef
from ..render import render_simple_var_ref, render_value


def safe_render(value: object) -> str | None:
    """`render_value()`のラッパー。識別子として安全でない(予約語を含む)`VarRef`と、
    予約語の`%X%`を含む文字列には`None`を返す。
    """
    if isinstance(value, VarRef) and render_simple_var_ref(value) is None:
        return None
    if isinstance(value, DatatableLiteral):  # 表を受け取る引数だけが render_table() で描画する
        return None
    if isinstance(value, list) and any(isinstance(x, RawExpr) for x in value):   # `[R['a b'], 1]`: 式は描画しない
        return None
    try:
        return render_value(value)
    except ValueError:  # 予約語の変数
        return None


def render_table(value: object) -> str | None:
    """表を受け取る引数用の`safe_render()`。表リテラルは各行を列名→セルの dict にした
    `variables_actions.DataTable`の式にする。式のセル(`RawExpr`)・同名の列・描画できないセルを含めば`None`。
    """
    if not isinstance(value, DatatableLiteral):
        return safe_render(value)
    if len(set(value.columns)) != len(value.columns):
        return None
    rows = []
    for row in value.rows:
        # shortcut: パーサーが単引用符のセルも $'''...''' と同じ str にするので %X% を展開してよいか
        # 区別できない。% を含む文字列セルは TODO に倒す。区別が要るならパーサーで型を分ける。
        if any(isinstance(cell, RawExpr) or (isinstance(cell, str) and "%" in cell) for cell in row):
            return None
        try:
            cells = [safe_render(cell) for cell in row]
        except TypeError:  # UiElementRef など render_value が描画しない型
            return None
        if None in cells:
            return None
        rows.append("{" + ", ".join(f"{name!r}: {cell}" for name, cell in zip(value.columns, cells)) + "}")
    return f"variables_actions.DataTable([{', '.join(rows)}], {list(value.columns)!r})"


def render_ui_wait_timeout(timeout: object) -> str | None:
    if isinstance(timeout, VarRef):
        variable = render_simple_var_ref(timeout)
        return f"ui_selector_actions.validate_wait_timeout({variable})" if variable is not None else None
    return render_value(validate_wait_timeout(timeout))


def enum_last(value: object) -> str | None:
    """`EnumRef`の最後のドット区切り要素(例: `Text.TrimOption.Both` → `"Both"`)。

    リテラルのenum値(PAD UIのドロップダウン選択、実機データでは常にこの形)以外
    (変数参照等、実機未確認)は`None`を返す。
    """
    if isinstance(value, EnumRef):
        return value.value.rsplit(".", 1)[-1]
    return None


#: `CSVColumnsSeparator`列挙型(`Microsoft.Flow.RPA.Desktop.Modules.Text.Utilities.dll`)の
#: 各選択肢が実際にどの区切り文字になるかを、VM上で`CSVSeparator(CSVColumnsSeparator)`の
#: コンストラクタを直接呼び出して実機確認した結果(知見127)。`SystemDefault`はOSの
#: カルチャ依存の「リスト区切り文字」だが、確認したVMの環境では`Comma`と同じ`","`。
CSV_PREDEFINED_SEPARATOR_TO_DELIMITER = {
    "SystemDefault": ",",
    "Comma": ",",
    "Semicolon": ";",
    "Tab": "\t",
}

#: `Separator`列挙型(`File.Actions.dll`の`RenameFilesAction`、`DateTimeSeparator`/
#: `SequenceSeparator`で使う)の各選択肢が実際にどの文字になるかを、decompileした
#: `RenameFilesAction.GetSeparator()`の実装から確認した結果(知見154)。
RENAME_SEPARATOR_TO_CHAR = {
    "Nothing": "",
    "Space": " ",
    "Dash": "-",
    "Period": ".",
    "Underscore": "_",
}
