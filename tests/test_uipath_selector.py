"""uipath_selector の単体テスト。

セレクタ文字列は design/uipath_xaml_findings.md 知見9で実機確認した
`ui:Click`の`Selector`属性の実例そのもの(でっち上げではない)。

`role`→`control_type`マッピングが実機(pad2py-pad-host VMの実Notepad)で
`KeyError`を起こすと確認された(知見38)ため、本モジュールは`role`を
意図的に未対応のままにしている——本テストもその挙動を前提にする。
"""
from __future__ import annotations

import re

from truestep.uipath.selector import (
    MappedNode,
    SelectorNode,
    map_selector_nodes,
    parse_selector,
    render_pywinauto_chain,
    selector_text_to_pywinauto,
)

# 知見9: ui:Clickの実例。
KNOWN_SELECTOR = (
    "<wnd app='notepad.exe' cls='Notepad' title='Untitled - Notepad' />"
    "<wnd aaname='Horizontal' cls='Edit' />"
    "<ctrl name='Text Editor' role='editable text' />"
)


def test_parse_selector_splits_into_nodes():
    nodes = parse_selector(KNOWN_SELECTOR)
    assert len(nodes) == 3
    assert nodes[0] == SelectorNode(
        tag="wnd",
        attrs={"app": "notepad.exe", "cls": "Notepad", "title": "Untitled - Notepad"},
    )
    assert nodes[1] == SelectorNode(tag="wnd", attrs={"aaname": "Horizontal", "cls": "Edit"})
    assert nodes[2] == SelectorNode(tag="ctrl", attrs={"name": "Text Editor", "role": "editable text"})


def test_map_selector_nodes_separates_mapped_and_unmapped():
    nodes = parse_selector(KNOWN_SELECTOR)
    mapped = map_selector_nodes(nodes)
    assert mapped[0].kwargs == {"class_name": "Notepad", "title": "Untitled - Notepad"}
    assert mapped[0].unmapped == {"app": "notepad.exe"}
    assert mapped[1].kwargs == {"class_name": "Edit"}
    assert mapped[1].unmapped == {"aaname": "Horizontal"}
    # roleは知見38で実機KeyErrorが確認されたため意図的に未対応(unmapped)
    assert mapped[2].kwargs == {"title": "Text Editor"}
    assert mapped[2].unmapped == {"role": "editable text"}


def test_render_pywinauto_chain_builds_expected_call_chain():
    """知見38: このチェーン(role/control_typeを含まない)は実機
    pad2py-pad-host VMの実Notepadで実際に対象要素を一意特定できることを
    確認済み。"""
    result = selector_text_to_pywinauto(KNOWN_SELECTOR)
    assert result.expr == (
        'Desktop(backend="uia")'
        ".window(class_name='Notepad', title='Untitled - Notepad')"
        ".child_window(class_name='Edit')"
        ".child_window(title='Text Editor')"
    )
    # unmapped属性(app/aaname/role)が無言で捨てられず警告として残っていること
    assert any("app" in w for w in result.warnings)
    assert any("aaname" in w for w in result.warnings)
    assert any("role" in w for w in result.warnings)


def test_node_with_no_mappable_attrs_is_skipped_not_fabricated():
    """知見37でマッピングが未確定の属性(例: `idx`)しか無いノードは、
    でっち上げたkwargsを出力せず、呼び出し自体を省略して警告に回す。"""
    mapped = [MappedNode(kwargs={}, unmapped={"idx": "2"}, source_tag="wnd")]
    result = render_pywinauto_chain(mapped)
    assert result.expr == 'Desktop(backend="uia")'
    assert any("no mappable attributes" in w for w in result.warnings)


def test_empty_selector_list_returns_bare_desktop():
    result = render_pywinauto_chain([])
    assert result.expr == 'Desktop(backend="uia")'
    assert result.warnings == []


def test_desktop_wildcards_become_anchored_regexes():
    """公式 Wildcards: * は 0 文字以上、? は 1 文字。値全体を大文字小文字を区別して照合する。"""
    wnd, ctrl = map_selector_nodes(
        parse_selector("<wnd cls='HwndWrapper*' title='* - Paint' /><ctrl name='Restore pages?' />")
    )
    assert set(wnd.kwargs) == {"class_name_re", "title_re"} and set(ctrl.kwargs) == {"title_re"}
    # pywinauto は re.compile(…).match で照合する
    title, cls, name = (re.compile(p).match for p in (wnd.kwargs["title_re"], wnd.kwargs["class_name_re"], ctrl.kwargs["title_re"]))
    assert title("x - Paint") and title(" - Paint") and title("a\nb - Paint")
    assert not title("x - Paint2") and not title("x - paint")
    assert cls("HwndWrapper[App;;1]") and not cls("XHwndWrapper")
    assert name("Restore pages?") and name("Restore pagesX")
    assert not name("Restore pages") and not name("Restore pages??")
    (report,) = map_selector_nodes(parse_selector("<wnd title='Report (1).txt*' />"))
    escaped = re.compile(report.kwargs["title_re"]).match
    assert escaped("Report (1).txt - Notepad") and not escaped("Report 1Xtxt")
    assert "title_re=" in selector_text_to_pywinauto("<wnd title='a*' />").expr


def test_wildcard_in_automationid_is_kept_literal_with_a_warning():
    rendered = selector_text_to_pywinauto("<wnd title='A' /><ctrl automationid='*' />")
    assert rendered.expr == "Desktop(backend=\"uia\").window(title='A').child_window(auto_id='*')"
    assert rendered.warnings == ["node 1 (ctrl): wildcard in automationid is matched literally"]


def test_unmappable_last_level_does_not_target_the_parent():
    """知見486: 最後の段を省くと親を操作してしまう(実例は Font ダイアログ全体の Get Text)。"""
    last = selector_text_to_pywinauto("<wnd cls='#32770' title='Font' /><wnd ctrlid='1001' />")
    assert last.expr == 'Desktop(backend="uia")'
    # 途中の段は省いても条件が広がるだけ
    middle = selector_text_to_pywinauto("<wnd cls='#32770' /><wnd ctrlid='1001' /><ctrl name='OK' />")
    assert middle.expr == "Desktop(backend=\"uia\").window(class_name='#32770').child_window(title='OK')"


def test_expression_selector_is_not_read_as_a_literal():
    """知見486: 連結の式の中の `<uia .../>` を文字どおりのセレクタとして写さない。"""
    rendered = selector_text_to_pywinauto(
        "[\"<uia automationid='NumberPad' /><uia automationid='num\" + CType(num, String) + \"Button' />\"]"
    )
    assert rendered.expr == 'Desktop(backend="uia")'
    assert rendered.warnings == ["selector is a VB expression"]


def test_unmappable_first_level_and_other_frameworks_are_not_mapped():
    """知見486: 最初の段を省くと Desktop に無い child_window を呼ぶ。uia・java などの属性は写さない。"""
    assert selector_text_to_pywinauto("<wnd app='notepad.exe' /><wnd cls='Edit' />").expr == 'Desktop(backend="uia")'
    java = selector_text_to_pywinauto("<wnd app='javaw.exe' title='App' /><java name='OK' role='push button' />")
    assert java.expr == 'Desktop(backend="uia")'
    assert any("name='OK'" in w for w in java.warnings)
    # 途中の java の段も省かない(省くと Java の部分木の外の OK を押しうる)
    middle = selector_text_to_pywinauto("<wnd app='javaw.exe' title='App' /><java role='panel' /><ctrl name='OK' />")
    assert middle.expr == 'Desktop(backend="uia")'
