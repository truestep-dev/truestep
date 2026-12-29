import json
import runpy
import sys
from types import SimpleNamespace

import pytest

from truestep.codegen.uipath import generate_python
from truestep.uipath.dsl import parse_workflow_file


def _generate(tmp_path, activity):
    path = tmp_path / "Main.xaml"
    path.write_text(
        '<Activity x:Class="Main" xmlns="http://schemas.microsoft.com/netfx/2009/xaml/activities" '
        'xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" '
        'xmlns:ui="http://schemas.uipath.com/workflow/activities">'
        f"<Sequence>{activity}</Sequence></Activity>",
        encoding="utf-8",
    )
    return generate_python(parse_workflow_file(path))


def test_robot_asset(tmp_path, monkeypatch):
    path = tmp_path / "assets.json"
    monkeypatch.setenv("TRUESTEP_ASSETS_FILE", str(path))
    code = _generate(tmp_path, '''
        <ui:GetRobotAsset AssetName="[key]" FolderPath="Shared">
          <ui:GetRobotAsset.Value><OutArgument>[value]</OutArgument></ui:GetRobotAsset.Value>
        </ui:GetRobotAsset>''')
    assert code.count("# WARNING") == 1 and "FolderPath" in code
    assert "# TODO" not in code
    ns = {"key": "missing"}
    exec(code + "\n    return value\n", ns)
    with pytest.raises(FileNotFoundError) as error:
        ns["Main"]()
    assert str(path) in str(error.value) and "missing" in str(error.value)
    path.write_text('{"text":"hello","num":12,"flag":false}', encoding="utf-8")
    with pytest.raises(KeyError) as error:
        ns["Main"]()
    assert str(path) in error.value.args[0] and "missing" in error.value.args[0]
    for key, expected in [("text", "hello"), ("num", 12), ("flag", False)]:
        ns["key"] = key
        actual = ns["Main"]()
        assert actual == expected
        assert type(actual) is type(expected)


@pytest.mark.parametrize("value", ["", 'Value=""'])
def test_robot_asset_without_output(tmp_path, monkeypatch, value):
    monkeypatch.chdir(tmp_path)
    monkeypatch.delenv("TRUESTEP_ASSETS_FILE", raising=False)
    code = _generate(tmp_path, f'<ui:GetRobotAsset AssetName="name" FolderPath="" {value}/>')
    assert "# WARNING" not in code and "= _read_robot_asset(" not in code
    ns = {}
    exec(code, ns)
    (tmp_path / "assets.json").write_text("{}", encoding="utf-8")
    with pytest.raises(KeyError, match="name"):
        ns["Main"]()


def test_robot_asset_invalid_target(tmp_path):
    code = _generate(tmp_path, '<ui:GetRobotAsset AssetName="a" Value="[1 + 2]"/>')
    assert "# TODO" in code
    compile(code, "Main", "exec")


def test_robot_credential(tmp_path, monkeypatch):
    code = _generate(tmp_path, '<ui:GetRobotCredential AssetName="login" FolderPath="Shared" '
                     'Username="[user]" Password="[pwd]"/>')
    assert code.count("# WARNING") == 1 and "_read_robot_asset" not in code
    assert "user = _cred['UserName']" in code and "pwd = _cred['CredentialBlob'].decode" in code

    class Missing(Exception):
        winerror = 1168

    def read(Type, TargetName):
        assert Type == 1 and TargetName == "login"
        raise Missing()

    monkeypatch.setitem(sys.modules, "win32cred", SimpleNamespace(CredRead=read, CRED_TYPE_GENERIC=1))
    monkeypatch.setitem(sys.modules, "pywintypes", SimpleNamespace(error=Missing))
    ns = {}
    exec(code, ns)
    with pytest.raises(LookupError, match="credential"):
        ns["Main"]()


def _set_asset_workflow(tmp_path, value, variable_type="x:String"):
    path = tmp_path / "Main.xaml"
    path.write_text(
        '<Activity x:Class="Main" xmlns="http://schemas.microsoft.com/netfx/2009/xaml/activities" '
        'xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" '
        'xmlns:ui="http://schemas.uipath.com/workflow/activities">'
        f'<Sequence><Sequence.Variables><Variable x:TypeArguments="{variable_type}" Name="v" /></Sequence.Variables>'
        f'<ui:SetAsset AssetName="[key]" Value="{value}" TimeoutMS="{{x:Null}}" /></Sequence></Activity>',
        encoding="utf-8",
    )
    return generate_python(parse_workflow_file(path))


def test_set_asset_writes_the_json_value(tmp_path, monkeypatch):
    """知見472: SetAsset はアセットの型(JSON の値の型)と値の型が合えば書き換え、ほかのアセットは残す。"""
    path = tmp_path / "assets.json"
    monkeypatch.setenv("TRUESTEP_ASSETS_FILE", str(path))
    path.write_text('{"text": "old", "num": 1, "flag": false, "名前": "x"}', encoding="utf-8")
    for value, key, expected in [("new", "text", "new"), ("[42]", "num", 42), ("[True]", "flag", True)]:
        code = _set_asset_workflow(tmp_path, value)
        assert "# TODO" not in code
        ns = {"key": key}
        exec(code, ns)  # noqa: S102 - テスト対象は信頼できる自作コード
        ns["Main"]()
        assert json.loads(path.read_text(encoding="utf-8"))[key] == expected
    assert json.loads(path.read_text(encoding="utf-8"))["名前"] == "x"


@pytest.mark.parametrize(
    ("key", "value", "error"),
    [
        ("text", "[42]", TypeError),  # Text のアセットに Int32
        ("num", "[True]", TypeError),  # Integer のアセットに Boolean
        ("flag", "abc", TypeError),
        ("missing", "abc", KeyError),
        ("text", "[&quot; &quot;]", ValueError),  # 空白だけの Value は ArgumentValueNotSetException
        ("text", "[v]", ValueError),  # Nothing
        (" ", "abc", ValueError),
    ],
)
def test_set_asset_raises_like_uipath(tmp_path, monkeypatch, key, value, error):
    path = tmp_path / "assets.json"
    monkeypatch.setenv("TRUESTEP_ASSETS_FILE", str(path))
    path.write_text('{"text": "old", "num": 1, "flag": false}', encoding="utf-8")
    ns = {"key": key}
    exec(_set_asset_workflow(tmp_path, value), ns)  # noqa: S102 - テスト対象は信頼できる自作コード
    with pytest.raises(error):
        ns["Main"]()
    assert json.loads(path.read_text(encoding="utf-8")) == {"text": "old", "num": 1, "flag": False}


@pytest.mark.parametrize(
    ("value", "variable_type"),
    [("[v]", "x:Int64"), ("[v]", "x:Object"), ("[v]", "x:Char"), ("[&quot;a&quot;c]", "x:String"), ("[1L]", "x:String"),
     ("[v &amp; &quot;x&quot;]", "x:String")],
)
def test_set_asset_value_of_unknown_type_is_todo(tmp_path, value, variable_type):
    """知見472: 値の実行時の型が厳密に String・Int32・Boolean でなければ InvalidCastException なので、静的に分からなければ TODO。"""
    assert "# TODO: SetAsset with a Value" in _set_asset_workflow(tmp_path, value, variable_type)


def test_set_asset_refuses_out_of_range_int_and_keeps_the_file_mode(tmp_path, monkeypatch):
    path = tmp_path / "assets.json"
    monkeypatch.setenv("TRUESTEP_ASSETS_FILE", str(path))
    path.write_text('{"num": 1, "text": "a"}', encoding="utf-8")
    path.chmod(0o600)
    from truestep.codegen.uipath.runtime_source import RUNTIME_DIR

    set_asset = runpy.run_path(str(RUNTIME_DIR / "assets.py"))["_set_robot_asset"]
    with pytest.raises(OverflowError):
        set_asset("num", 2**31, "Integer")  # Int32 の変数の桁あふれは生成コードでは止まらない
    ns = {"key": "text"}
    exec(_set_asset_workflow(tmp_path, "b"), ns)  # noqa: S102 - テスト対象は信頼できる自作コード
    ns["Main"]()
    assert json.loads(path.read_text(encoding="utf-8")) == {"num": 1, "text": "b"}
    if sys.platform != "win32":  # Windows の chmod は読み取り専用の印しか変えない
        assert path.stat().st_mode & 0o777 == 0o600
    assert [p.name for p in tmp_path.iterdir() if p.suffix == ".tmp"] == []


@pytest.mark.parametrize("value", [" a ", "a  b", "a&#xA;b"])
def test_set_asset_literal_with_unconfirmed_spaces_is_todo(tmp_path, value):
    assert "# TODO: SetAsset with a Value" in _set_asset_workflow(tmp_path, value)
