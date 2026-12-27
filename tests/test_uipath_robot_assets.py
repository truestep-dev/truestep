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
