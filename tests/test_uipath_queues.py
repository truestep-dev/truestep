import json
import sqlite3
from contextlib import closing

import pytest

from truestep.codegen.uipath import generate_python
from truestep.uipath.dsl import parse_workflow_file


def _generate(tmp_path, body, members=""):
    path = tmp_path / "Main.xaml"
    path.write_text(
        '<Activity x:Class="Main" xmlns="http://schemas.microsoft.com/netfx/2009/xaml/activities" '
        'xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" '
        'xmlns:ui="http://schemas.uipath.com/workflow/activities">'
        f"{members}<Sequence>{body}</Sequence></Activity>",
        encoding="utf-8",
    )
    return generate_python(parse_workflow_file(path))


def test_queue_workflow(tmp_path, monkeypatch):
    path = tmp_path / "local.db"
    monkeypatch.setenv("TRUESTEP_QUEUE_DB", str(path))
    add = _generate(tmp_path, '''
        <ui:AddQueueItem QueueType="[q]" Reference="[ref]" Priority="[priority]">
          <ui:AddQueueItem.ItemInformation>
            <InArgument x:Key="k">[number]</InArgument>
            <InArgument x:Key="label">hello</InArgument>
          </ui:AddQueueItem.ItemInformation>
        </ui:AddQueueItem>''')
    get = _generate(tmp_path, '''
        <Sequence.Variables><Variable Name="item" x:TypeArguments="ui:QueueItem"/></Sequence.Variables>
        <ui:GetQueueItem QueueType="orders" TransactionItem="[item]" ContinueOnError="{x:Null}"/>
        <WriteLine Text="[CStr(item Is Nothing)]"/>
        <WriteLine Text="[CStr(IsNothing(item))]"/>''')
    finish = _generate(tmp_path, '''
        <ui:SetTransactionStatus TransactionItem="[item]" Status="Failed" ErrorType="Business" Reason="bad">
          <ui:SetTransactionStatus.Details><InArgument /></ui:SetTransactionStatus.Details>
          <ui:SetTransactionStatus.Analytics><Dictionary /></ui:SetTransactionStatus.Analytics>
          <ui:SetTransactionStatus.Output>
            <InArgument x:Key="value">[item.SpecificContent("k").ToString]</InArgument>
            <InArgument x:Key="ref">[item.Reference]</InArgument>
          </ui:SetTransactionStatus.Output>
        </ui:SetTransactionStatus>''',
        '<x:Members><x:Property Name="item" Type="InArgument(ui:QueueItem)"/></x:Members>')
    assert "# TODO" not in add + get + finish
    assert "_add_queue_item(q," in add and "item = _get_queue_item(" in get
    assert "item.SpecificContent[" in finish and "item.Reference" in finish
    ns = {"q": "orders"}
    exec(add, ns)
    for i, priority in enumerate(["Low", "High", "Normal", "High"]):
        ns.update(priority=priority, ref=str(i), number=i)
        ns["Main"]()
    exec(get + "\n    return item\n", ns)
    take = ns["Main"]
    exec(finish, ns)
    for i in (1, 3, 2, 0):
        item = take()
        assert item.Id == i + 1 and item.QueueName == "orders"
        assert item.SpecificContent == {"k": i, "label": "hello"}
        ns["Main"](item)
        assert item.Output == {"value": str(i), "ref": str(i)}
        with pytest.raises(ValueError, match="InProgress"):
            ns["Main"](item)
    assert take() is None
    with closing(sqlite3.connect(path)) as db:
        rows = db.execute("SELECT status, reason, error_type, output, started, ended FROM queue_items").fetchall()
        assert len(rows) == 4
        for status, reason, error_type, output, started, ended in rows:
            assert (status, reason, error_type) == ("Failed", "bad", "Business")
            assert json.loads(output)["value"] == json.loads(output)["ref"] and started and ended


@pytest.mark.parametrize("activity", ["AddQueueItem", "GetQueueItem", "SetTransactionStatus"])
def test_queue_options(tmp_path, activity):
    code = _generate(tmp_path, f'<ui:{activity} FolderPath="Shared" ContinueOnError="False"/>')
    assert "# WARNING: FolderPath" in code
    assert "# TODO" in code and "ContinueOnError" in code


@pytest.mark.parametrize("expr", ['x.SpecificContent("k")', "x.Reference"])
def test_unknown_receiver(tmp_path, expr):
    code = _generate(tmp_path, f'<WriteLine Text="[{expr.replace(chr(34), "&quot;")}]"/>')
    assert "# TODO" in code and "unsupported" in code


@pytest.mark.parametrize(("activity", "prop"), [
    ("AddQueueItem", "ItemInformationCollection"),
    ("SetTransactionStatus", "Details"),
    ("SetTransactionStatus", "Analytics"),
])
def test_unsupported_queue_property(tmp_path, activity, prop):
    code = _generate(tmp_path, f'''
        <ui:{activity}>
          <ui:{activity}.{prop}><InArgument>[data]</InArgument></ui:{activity}.{prop}>
        </ui:{activity}>''')
    assert "# TODO" in code and prop in code


def test_queue_defaults_and_missing_key(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    monkeypatch.delenv("TRUESTEP_QUEUE_DB", raising=False)
    code = _generate(tmp_path, '''
        <Sequence.Variables><Variable Name="item" x:TypeArguments="ui:QueueItem"/></Sequence.Variables>
        <ui:AddQueueItem QueueType="a"/>
        <ui:GetQueueItem QueueType="a" TransactionItem="[item]"/>
        <ui:SetTransactionStatus TransactionItem="[item]" Status="Successful"/>
        <WriteLine Text="[item.SpecificContent(&quot;missing&quot;).ToString]"/>''')
    assert "# TODO" not in code and "# WARNING" not in code
    ns = {}
    exec(code, ns)
    with pytest.raises(KeyError, match="missing"):
        ns["Main"]()
    with closing(sqlite3.connect("queues.db")) as db:
        assert db.execute("SELECT status, priority, reference FROM queue_items").fetchone() == (
            "Successful", "Normal", None)


def test_queue_refuses_filters_and_stores_dates(tmp_path, monkeypatch):
    import datetime

    for body in ('<ui:GetQueueItem QueueType="q" Reference="abc" TransactionItem="[item]"/>',
                 '<ui:AddQueueItem QueueType="q" DeferDate="[Now]"/>',
                 '<ui:AddQueueItem QueueType="q" ServiceBaseAddress="https://o.example"/>'):
        assert "# TODO" in _generate(tmp_path, body)
    monkeypatch.setenv("TRUESTEP_QUEUE_DB", str(tmp_path / "d.db"))
    ns: dict = {}
    exec(_generate(tmp_path, '<ui:AddQueueItem QueueType="q"/>'), ns)  # 生成コードに入るヘルパーを使う
    ns["_add_queue_item"]("q", {"when": datetime.datetime(2026, 1, 2, 3, 4)})
    assert ns["_get_queue_item"]("q").SpecificContent == {"when": "2026-01-02T03:04:00"}
    with pytest.raises(TypeError):
        ns["_add_queue_item"]("q", {"bad": object()})
