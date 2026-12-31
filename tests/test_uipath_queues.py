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


@pytest.mark.parametrize("activity", ["AddQueueItem", "GetQueueItem", "SetTransactionStatus",
                                      "GetQueueItems", "SetTransactionProgress"])
def test_queue_options(tmp_path, activity):
    code = _generate(tmp_path, f'<ui:{activity} FolderPath="Shared" ContinueOnError="False"/>')
    assert "# WARNING: FolderPath" in code
    assert "# TODO" in code and "ContinueOnError" in code


@pytest.mark.parametrize("expr", ['x.SpecificContent("k")', "x.Reference", "x.Progress"])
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
                 '<ui:AddQueueItem QueueType="q" ServiceBaseAddress="https://o.example"/>',
                 '<ui:GetQueueItems QueueName="q" Result="[r]" ServiceBaseAddress="https://o.example"/>',
                 '<ui:SetTransactionProgress TransactionItem="[i]" Progress="p" ServiceBaseAddress="https://o.example"/>'):
        assert "# TODO" in _generate(tmp_path, body)
    monkeypatch.setenv("TRUESTEP_QUEUE_DB", str(tmp_path / "d.db"))
    ns: dict = {}
    exec(_generate(tmp_path, '<ui:AddQueueItem QueueType="q"/>'), ns)  # 生成コードに入るヘルパーを使う
    ns["_add_queue_item"]("q", {"when": datetime.datetime(2026, 1, 2, 3, 4)})
    assert ns["_get_queue_item"]("q").SpecificContent == {"when": "2026-01-02T03:04:00"}
    with pytest.raises(TypeError):
        ns["_add_queue_item"]("q", {"bad": object()})


@pytest.mark.parametrize("option", ["Priority", "From", "To", "Duration", "FilterStrategy",
                                    "QueueItemStates", "Skip", "Top"])
def test_queue_items_unsupported(tmp_path, option):
    code = _generate(tmp_path, f'<ui:GetQueueItems QueueName="q" Result="[items]" {option}="unknown"/>')
    assert "# TODO" in code and option in code


def test_queue_missing_arguments(tmp_path):
    code = _generate(tmp_path, '<ui:GetQueueItems QueueName="q"/><ui:SetTransactionProgress Progress="Tested"/>')
    assert "# WARNING: GetQueueItems without Result" in code
    assert "# TODO: SetTransactionProgress without TransactionItem" in code


def test_queue_items_for_each(tmp_path):
    code = _generate(tmp_path, '''
        <Sequence.Variables><Variable Name="items" x:TypeArguments="scg:IEnumerable(ui:QueueItem)"/></Sequence.Variables>
        <ui:GetQueueItems QueueName="q" Result="[items]" QueueItemStates="All"/>
        <ui:ForEach x:TypeArguments="ui:QueueItem" Values="[items]"><ui:ForEach.Body>
          <ActivityAction x:TypeArguments="ui:QueueItem"><ActivityAction.Argument>
            <DelegateInArgument x:TypeArguments="ui:QueueItem" Name="item"/>
          </ActivityAction.Argument><WriteLine Text="[item.SpecificContent(&quot;k&quot;).ToString]"/>
          </ActivityAction></ui:ForEach.Body></ui:ForEach>''')
    assert "# TODO" not in code and "item.SpecificContent[" in code


def test_queue_progress_and_listing(tmp_path, monkeypatch):
    monkeypatch.setenv("TRUESTEP_QUEUE_DB", str(tmp_path / "queue.db"))
    code = _generate(tmp_path, '''
        <Sequence.Variables><Variable Name="item" x:TypeArguments="ui:QueueItem"/></Sequence.Variables>
        <ui:AddQueueItem QueueType="q" Reference="A%_1"/>
        <ui:AddQueueItem QueueType="q" Reference="Axx1"/>
        <ui:AddQueueItem QueueType="q" Reference="A%a"/>
        <ui:AddQueueItem QueueType="q" Reference="a%_2"/>
        <ui:AddQueueItem QueueType="q" Reference="A%_2"/>
        <ui:GetQueueItem QueueType="q" TransactionItem="[item]"/>
        <ui:SetTransactionProgress ServiceBaseAddress="{x:Null}" ContinueOnError="{x:Null}">
          <ui:SetTransactionProgress.TransactionItem><InArgument>[item]</InArgument></ui:SetTransactionProgress.TransactionItem>
          <ui:SetTransactionProgress.Progress><InArgument>[msg]</InArgument></ui:SetTransactionProgress.Progress>
        </ui:SetTransactionProgress>
        <WriteLine Text="[item.Progress]"/>
        <ui:GetQueueItems QueueItemStates="InProgress, New, Deleted" Reference="A%_" FilterStrategy="StartsWith"
                          Result="[page]" Skip="1" Top="[limit]" Priority="{x:Null}" ServiceBaseAddress="{x:Null}">
          <ui:GetQueueItems.QueueName><InArgument>[name]</InArgument></ui:GetQueueItems.QueueName>
        </ui:GetQueueItems>
        <ui:GetQueueItems QueueName="q" QueueItemStates="InProgress" Reference="A%_1" Result="[exact]"/>''')
    assert "# TODO" not in code and "item.Progress" in code
    assert code.count("compares Reference case-sensitively") == 2
    ns = dict(name="q", msg="Tested", limit=1)
    exec(code + "\n    return item, page, exact\n", ns)
    item, page, exact = ns["Main"]()
    assert [row.Reference for row in page] == ["A%_2"]
    assert len(exact) == 1 and exact[0].Id == item.Id
    assert item.Progress == exact[0].Progress == "Tested"
    listing = ns["_get_queue_items"]
    assert len(listing("q", {"New"})) == 4
    assert [row.Id for row in listing("q", skip=1, top=2)] == [2, 3]
    assert listing("q", reference="A%_") == []
    assert listing("q", {"Abandoned", "Retried", "Deleted"}) == []
    for bad in ({"top": -1}, {"skip": -1}):
        with pytest.raises(ValueError):
            listing("q", **bad)
    ns["_set_transaction_status"](item, "Successful", output={"k": 3})
    assert listing("q", {"Successful"})[0].Output == {"k": 3}
    for row in (item, page[0]):
        with pytest.raises(ValueError) as exc:
            ns["_set_transaction_progress"](row, "late")
        assert exc.value.args[0] == f"Queue item {row.Id} is not InProgress"


def test_old_queue_db(tmp_path, monkeypatch):
    path = tmp_path / "old.db"
    monkeypatch.setenv("TRUESTEP_QUEUE_DB", str(path))
    with closing(sqlite3.connect(path)) as db, db:
        db.execute("""CREATE TABLE queue_items (
            id INTEGER PRIMARY KEY, queue TEXT, reference TEXT, priority TEXT, specific_content TEXT,
            status TEXT, reason TEXT, error_type TEXT, output TEXT, created TEXT, started TEXT, ended TEXT)""")
        db.execute("""INSERT INTO queue_items(id, queue, priority, specific_content, status, output)
                      VALUES (1, 'q', 'Normal', '{}', 'New', '{}')""")
    code = _generate(tmp_path, '''
        <ui:GetQueueItem QueueType="q" TransactionItem="[item]"/>
        <ui:SetTransactionProgress TransactionItem="[item]" Progress="Tested"/>
        <ui:GetQueueItems QueueName="q" Result="[rows]"/>''')
    ns = {}
    exec(code + "\n    return rows\n", ns)
    assert ns["Main"]()[0].Progress == "Tested"


def test_get_type_of_a_queue_item(tmp_path):
    # REFramework の SetTransactionStatus。Nothing の .GetType は NullReferenceException(AttributeError)
    code = _generate(tmp_path, '''
        <WriteLine Text="[CStr(in_T isNot Nothing AndAlso (in_T.GetType is GetType(Uipath.Core.QueueItem)))]"/>
        <WriteLine Text="[CStr(in_T.GetType() IsNot GetType(QueueItem))]"/>''',
        '<x:Members><x:Property Name="in_T" Type="InArgument(ui:QueueItem)"/></x:Members>')
    assert "# TODO" not in code
    ns = {}
    exec(code.replace("print(", "_out.append("), ns)
    ns["_out"] = out = []
    ns["Main"](object())
    assert out == ["True", "False"]
    with pytest.raises(AttributeError):
        ns["Main"](None)
    assert out[2:] == ["False"]
    code = _generate(tmp_path, '''
        <Sequence.Variables><Variable Name="Item" x:TypeArguments="ui:QueueItem"/></Sequence.Variables>
        <WriteLine Text="[CStr(ITEM.GetType Is GetType(uipath.core.queueitem))]"/>''')
    assert "# TODO" not in code and "(True if Item is not None else Item.GetType)" in code
    for expr in ("o.GetType Is GetType(QueueItem)", "in_T.GetType Is GetType(String)"):
        code = _generate(tmp_path, f'<WriteLine Text="[CStr({expr})]"/>',
                         '<x:Members><x:Property Name="in_T" Type="InArgument(ui:QueueItem)"/>'
                         '<x:Property Name="o" Type="InArgument(x:Object)"/></x:Members>')
        assert "# TODO" in code and ".GetType" in code
