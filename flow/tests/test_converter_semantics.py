"""Converter semantics that the placeholder tier-1 fixtures never reached: block-error modes,
interpolation, rollback, notes of containers, source error codes, source catalogs."""
from __future__ import annotations

import json
import re
from pathlib import Path

import pytest

from truestep.flow import pad2flow, source_catalog, uipath2flow
from truestep.flow.convert_common import SECRET_EXPR_NOTE, walk_statements
from test_spec_schemas import catalog_rule_violations, validator

FIX = Path(__file__).parent / "fixtures"
ROOT = Path(__file__).resolve().parents[1]


def pad(name):
    return pad2flow.convert_file(FIX / name)


def kinds(stmts):
    return [s["kind"] for s in stmts]


def test_block_repeat_wraps_each_action_not_the_block():
    p, r = pad("synth_block_error_repeat.txt")
    body = p["flows"]["main"]["body"]
    assert kinds(body) == ["retry", "retry"]
    assert [kinds(b["body"]) for b in body] == [["call"], ["call"]]   # copy and delete retried separately
    item = next(i for i in r["items"] if i["path"] == "main/0/onError")
    assert item["status"] == "approximated" and any("MaybeAfterEffect" in n for n in item["notes"])


def test_block_next_wraps_each_action_incl_nested():
    p, _ = pad("synth_block_error_next.txt")
    body = p["flows"]["main"]["body"]
    assert kinds(body) == ["try", "if", "forRange"]
    assert kinds(body[1]["then"]) == ["try"] and kinds(body[2]["body"]) == ["try"]


def test_block_default_is_one_try_and_unsupported_cases_stay_visible():
    p, _ = pad("synth_block_error_default.txt")
    assert kinds(p["flows"]["main"]["body"])[0] == "try"
    p, r = pad("synth_block_error_unsupported.txt")
    top = {i["path"]: i for i in r["items"] if i["path"].endswith("/onError")}
    assert all(i["status"] == "unsupported" for i in top.values()) and len(top) == 4


def test_action_level_modes_and_codes():
    p, r = pad("synth_action_error_modes.txt")
    body = p["flows"]["main"]["body"]
    assert body[0]["catch"][0]["codes"] == ["pad.scripting.RunPythonScriptError"]
    assert body[1]["kind"] == "retry" and body[1]["on"] == ["*"]
    assert body[2]["kind"] == "retry" and body[2]["on"] == ["pad.file.DeleteFileError"]
    assert body[3]["kind"] == "try" and body[3]["catch"][0]["body"] == []
    paths = {i["path"] for i in r["items"] if i["status"] == "unsupported"}
    assert "main/4/onError" in paths and "main/5/onError" in paths   # shadowed case; mixed modes


def test_interpolation_expressions_and_text():
    p, r = pad("synth_interpolation.txt")
    by = {s["origin"]["path"]: s for s in walk_statements(p["flows"]["main"]["body"])}
    assert by["main/3"]["value"]["args"][1] == {"op": "text", "args": [{"op": "pad.add", "args": [{"var": "A"}, {"var": "B"}]}]}
    assert by["main/6"]["value"] == "rate 5%"
    assert by["main/10/body/0"]["value"]["args"][1] == {"op": "text", "args": [{"var": "LoopIndex"}]}
    assert by["main/7"]["kind"] == by["main/8"]["kind"] == "unsupported"


def test_failed_container_leaves_one_item_per_construct_and_its_own_notes():
    _, r = pad("synth_interpolation.txt")
    keys = [i["path"] + "|" + i["kind"] for i in r["items"]]
    assert len(keys) == len(set(keys))
    assert {i["path"]: i["status"] for i in r["items"]}["main/13/arm0/0"] == "unsupported"
    loop = next(i for i in r["items"] if i["path"] == "main/12")
    assert loop["status"] == "approximated" and any("ordering" in n for n in loop["notes"])
    plain = next(i for i in r["items"] if i["path"] == "main/10")
    assert len(plain["notes"]) == 1 and "TO bound" in plain["notes"][0]   # its child's pad.add note is the child's


def test_uipath_codes_scope_path_and_container_notes():
    p, r = uipath2flow.convert_path(FIX / "uipath_conv" / "errors")
    body = p["flows"]["Main"]["body"]
    assert body[0]["body"][0]["code"] == "uipath.BusinessRuleException"
    assert [c["codes"] for c in body[0]["catch"]] == [["uipath.BusinessRuleException"], ["uipath.IOException"]]
    assert body[1]["body"][0]["code"] == "uipath.IOException" and body[1]["catch"][0]["codes"] == ["*"]
    st = {i["action"]: i for i in r["items"]}
    assert st["TryCatch"]["status"] == st["RetryScope"]["status"] == st["While"]["status"] == "approximated"
    assert any("MaybeAfterEffect" in n for n in st["RetryScope"]["notes"])
    p, _ = uipath2flow.convert_path(FIX / "uipath_conv" / "expression_scope")
    assert p["flows"]["Main"]["body"][0]["open"]["args"]["workbookPath"] == {"var": "who"}


def test_source_catalogs_are_current_valid_and_cover_the_goldens():
    assert source_catalog.main(["--check"]) == 0
    for ns in ("pad", "uipath"):
        cat = json.loads((ROOT / "catalogs" / f"{ns}.catalog.json").read_text(encoding="utf-8"))
        validator("catalog.schema.json").validate(cat)
        assert catalog_rule_violations(cat) == []
    caps = {}
    for ns in ("pad", "uipath"):
        for a in json.loads((ROOT / "catalogs" / f"{ns}.catalog.json").read_text(encoding="utf-8"))["actions"]:
            caps[a["id"]] = a
    for g in (ROOT / "tests" / "golden" / "flow").rglob("*.program.json"):
        prog = json.loads(g.read_text(encoding="utf-8"))
        for flow in prog["flows"].values():
            for st in walk_statements(flow["body"]):
                calls = [st] if st["kind"] == "call" else [st["open"], st["close"]] if st["kind"] == "scope" else []
                for c in calls:
                    if c["capability"].startswith(("pad.", "uipath.")):
                        assert c["capability"] in caps, (g.name, c["capability"])
                        assert set(c.get("args", {})) <= set(caps[c["capability"]]["inputSchema"]["properties"]), (g.name, c["capability"])


def test_loop_limit_is_uncatchable_in_the_spec_data():
    d = json.loads((ROOT / "spec" / "data" / "halting-codes.json").read_text(encoding="utf-8"))
    assert "LoopLimitExceeded" in d["uncatchableTerminal"]
    assert {"FocusLost", "ElementAmbiguous"} <= set(d["uncatchableTerminal"])


def test_interpolation_percent_escape_and_adjacent_markers():
    p, _ = pad("synth_interpolation.txt")
    by = {s["origin"]["path"]: s for s in walk_statements(p["flows"]["main"]["body"])}
    tail = [by[k]["value"] for k in sorted(by, key=lambda k: int(k.split("/")[1])) if by[k].get("var") in ("P1", "P2", "P3", "P4")]
    assert tail[0] == "%USERPROFILE%"                      # '%%' is a literal percent, not a variable read
    assert "USERPROFILE" not in p.get("inputs", {})
    assert tail[1]["args"][0] == "50% of "                 # literal percent before a real interpolation
    assert tail[2]["args"][1] == "%"                       # trailing '%%'
    assert tail[3]["args"][1:3] == [{"op": "text", "args": [{"var": "A"}]}, {"op": "text", "args": [{"var": "B"}]}]



def test_interpolation_of_a_quoted_text_literal():
    for text, want in (("%''%", ""), ("a%'x y'%b", "ax yb")):
        p, r = pad2flow.convert_text(f"SET X TO $'''{text}'''\n", "t.txt")
        assert [i["status"] for i in r["items"]] == ["converted"]
        assert p["flows"]["main"]["body"][0]["value"] == want


def test_interpolation_of_a_variable_only_ever_set_to_text_needs_no_text_call():
    src = ("SET N TO $'''a'''\nSET N TO $'''b%N%'''\nSET X TO $'''<%N%>'''\n"
           "SET M TO $'''x'''\nSET M TO 5\nSET Y TO $'''<%M%>'''\n")
    p, r = pad2flow.convert_text(src, "t.txt")
    body = p["flows"]["main"]["body"]
    assert body[2]["value"] == {"op": "concat", "args": ["<", {"var": "N"}, ">"]}
    assert body[5]["value"]["args"][1] == {"op": "text", "args": [{"var": "M"}]}   # M is also SET to a number
    assert [i["status"] for i in r["items"]] == ["converted"] * 5 + ["approximated"]
    inc = "SET K TO $'''5'''\nVariables.IncreaseVariable Value: K IncrementValue: 1\nSET Z TO $'''v=%K%'''\n"
    p, _ = pad2flow.convert_text(inc, "t.txt")   # IncreaseVariable leaves a number in K
    assert p["flows"]["main"]["body"][2]["value"]["args"][1] == {"op": "text", "args": [{"var": "K"}]}


def test_text_variable_compared_with_a_literal_without_digits_is_a_plain_eq():
    src = ("SET N TO $'''a'''\nIF N = $'''abc''' THEN\nEND\nIF N <> $'''''' THEN\nEND\n"
           "IF N = $'''1''' THEN\nEND\n")
    p, r = pad2flow.convert_text(src, "t.txt")
    body = p["flows"]["main"]["body"]
    assert body[1]["cond"] == {"op": "eq", "args": [{"var": "N"}, "abc"]}
    assert body[2]["cond"] == {"op": "ne", "args": [{"var": "N"}, ""]}
    assert body[3]["cond"]["op"] == "pad.eq"   # '1' may be read as a number
    assert [i["status"] for i in r["items"]] == ["converted"] * 3 + ["approximated"]

_SECRET_MARKERS = ("AQAAANCMnd8SYNTHETICCIPHERTEXT", "hunter2-synthetic")


def test_secrets_never_reach_programs_or_reports():
    import glob
    for f in glob.glob(str(ROOT / "tests" / "golden" / "flow" / "*" / "*.json")):
        text = Path(f).read_text(encoding="utf-8")
        for m in _SECRET_MARKERS:
            assert m not in text, (f, m)
    p, r = pad("synth_secret.txt")
    assert p["secrets"] == ["synth_secret.main-0.1"]
    assert p["flows"]["main"]["body"][0]["value"] == {"$secret": {"id": "synth_secret.main-0.1"}}
    assert any(a["code"] == "secret-to-provision" and "truestep secret set" in a["detail"] for a in r["assumptions"])
    blob = json.dumps(p) + json.dumps(r)
    assert all(m not in blob for m in _SECRET_MARKERS)
    assert "\\u0000" not in blob and "\x00" not in blob


def test_loop_limit_clamp_is_reported():
    _, r = pad("synth_secret.txt")
    assert any(a["code"] == "loop-max-clamped" and a["value"] == 10_000_000 for a in r["assumptions"])


_DP = "AQAASYNTHDPAPI"
_KEYWORD_LINES = [
    f"EXIT Code: 1 ErrorMessage: P'{_DP}'",
    f"THROW ERROR P'{_DP}'",
    f"GOTO P'{_DP}'",
    f"LABEL P'{_DP}'",
    f"WAIT P'{_DP}'",
    f"EXIT Code: 1 ErrorMessage: $'''boom''' P'{_DP}'",
    f"File.Delete Files: P'{_DP}'",
]


@pytest.mark.parametrize("line", _KEYWORD_LINES)
def test_dpapi_ciphertext_never_reaches_output_in_any_keyword_line(line):
    for text in (line + "\n", f"IF A = 1 THEN\n    {line}\nEND\n"):
        p, r = pad2flow.convert_text(text, "t.txt")
        blob = json.dumps(p, ensure_ascii=False) + json.dumps(r, ensure_ascii=False)
        assert _DP not in blob and "\\u0000" not in blob and "\x00" not in blob, blob


def test_choke_point_redacts_strings_that_bypass_call_sites():
    from truestep.flow.convert_common import redact_tree
    hits = []
    out = redact_tree({"a": [f"x P'{_DP}'", {"origin": {"path": "main/3"}, "k": f"DpapiSensitiveLiteral({_DP})"}]}, hits)
    assert _DP not in json.dumps(out) and hits == [None, "main/3"]


def test_padtext_is_copy_and_pickle_safe():
    import copy
    import pickle
    from truestep.pad.dsl.tokens import PadText
    t = PadText("%X%", "%%X%%")
    for c in (copy.copy(t), copy.deepcopy(t), pickle.loads(pickle.dumps(t))):
        assert c == "%X%" and c.raw == "%%X%%" and isinstance(c, PadText)


def test_pad_plaintext_password_becomes_secret_reference():
    p, r = pad2flow.convert_text("Compression.ZipFiles ArchivePath: $'''a''' FilesOrFoldersToZip: $'''b''' CompressionLevel: Compression.CompressionLevel.BestBalanceOfSpeedAndCompression Password: $'''hunter2-plain''' ArchiveComment: $'''c''' ZipFile=> ZipFile\n", "t.txt")
    blob = json.dumps(p) + json.dumps(r)
    assert "hunter2-plain" not in blob and p["secrets"]
    assert any(a["code"] == "secret-to-provision" and "plaintext password in source; provision as secret" in a["detail"]
               for a in r["assumptions"])


_UI_NS = ('xmlns="http://schemas.microsoft.com/netfx/2009/xaml/activities" '
          'xmlns:ui="http://schemas.uipath.com/workflow/activities" '
          'xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"')


def test_uipath_credential_outputs_are_assigned_from_secret_reference(tmp_path):
    (tmp_path / "Main.xaml").write_text(
        f'<Activity x:Class="Main" {_UI_NS}><Sequence DisplayName="Main"><Sequence.Variables>'
        '<Variable x:TypeArguments="x:String" Name="pw" /><Variable x:TypeArguments="x:String" Name="user" />'
        '<Variable x:TypeArguments="x:Boolean" Name="found" /></Sequence.Variables>'
        '<ui:GetSecureCredential CredentialType="Generic" Password="[pw]" PersistanceType="Enterprise" '
        'Result="[found]" Target="[&quot;tgt&quot;]" Username="[user]" />'
        '</Sequence></Activity>', encoding="utf-8")
    p, r = uipath2flow.convert_path(tmp_path)
    body = next(iter(p["flows"].values()))["body"]
    assigns = [s for s in body if s["kind"] == "assign" and s["var"] == "pw"]
    assert assigns and "$secret" in assigns[0]["value"] and p["secrets"]
    call = next(s for s in body if s["kind"] == "call")
    assert "Password" not in call["args"] and call["args"]["credentialType"] == "Generic"
    assert any(a["code"] == "secret-to-provision" for a in r["assumptions"])


def test_literals_with_key_colon_and_apostrophe_text_are_preserved():
    text = ("SET A TO $'''Hotkey: Ctrl+S'''\nSET B TO $'''Token: none'''\nSET C TO $'''It's P's turn, isn't it'''\n"
            "SET D TO $'''Enter key: value'''\nDisplay.ShowMessageDialog.ShowMessage Title: $'''Primary key: ID''' Message: $'''m''' Icon: Display.Icon.None Buttons: Display.Buttons.OK DefaultButton: Display.DefaultButton.Button1 IsTopMost: False ButtonPressed=> B\n")
    p, r = pad2flow.convert_text(text, "t.txt")
    vals = [s["value"] for s in p["flows"]["main"]["body"] if s["kind"] == "assign"]
    assert vals == ["Hotkey: Ctrl+S", "Token: none", "It's P's turn, isn't it", "Enter key: value"]
    assert "Primary key: ID" in json.dumps(p) and "<redacted>" not in json.dumps(p) and "<secret>" not in json.dumps(p)
    assert all(i["status"] == "converted" for i in r["items"] if i["path"] in ("main/0", "main/1", "main/2", "main/3"))
    assert not any(a["code"] == "secret-redacted" for a in r["assumptions"])


def test_report_messages_survive_the_safety_net():
    _, r = pad2flow.convert_text("Compression.ZipFiles ArchivePath: $'''a''' FilesOrFoldersToZip: $'''b''' CompressionLevel: Compression.CompressionLevel.BestBalanceOfSpeedAndCompression Password: $'''hunter2-plain''' ArchiveComment: $'''c''' ZipFile=> ZipFile\n", "t.txt")
    from truestep.flow.convert_common import PLAINTEXT_SECRET_DETAIL
    a = next(a for a in r["assumptions"] if a["code"] == "secret-to-provision")
    assert a["detail"] == PLAINTEXT_SECRET_DETAIL.format(field="Password", sid=a["value"])
    item = next(i for i in r["items"] if i["path"] == "main/0")
    assert item["status"] == "approximated" and any("plaintext" in n for n in item["notes"])


def test_safety_net_firing_marks_item_approximated():
    from truestep.flow.convert_common import Report, finish_redaction
    rep = Report("t", "c", "f.txt", "p")
    rep.item("main/0", "SET", "set", "converted", "assign")
    prog, out = finish_redaction(rep, {"flows": {"main": {"body": [{"origin": {"path": "main/0"}, "value": f"P'{_DP}'"}]}}})
    assert _DP not in json.dumps(prog) and _DP not in json.dumps(out)
    assert out["items"][0]["status"] == "approximated" and out["items"][0]["notes"]
    assert any(a["code"] == "secret-redacted" and a["path"] == "main/0" for a in out["assumptions"])


def test_pad_password_param_with_variable_read_keeps_the_read():
    text = ("SET Pw TO P'AQAASYNTH'\n"
            "Database.Connect ConnectionString: $'''Server=s;Pwd=%Pw%''' Connection=> C\n"
            "SET Key TO Other\n"
            "Cryptography.EncryptTextWithAES Text: $'''x''' EncryptionKey: $'''%Key%''' EncodingType: Cryptography.EncodingType.Base64 Encrypted=> E\n")
    p, r = pad2flow.convert_text(text, "t.txt")
    body = p["flows"]["main"]["body"]
    conn = next(s for s in body if s["kind"] == "call" and "ConnectionString" in s["args"])
    blob = json.dumps(conn["args"])
    assert "$secret" not in blob and '"var": "Pw"' in blob
    enc = next(s for s in body if s["kind"] == "call" and "ncrypt" in s["capability"])
    assert enc["args"]["EncryptionKey"] == {"op": "text", "args": [{"var": "Key"}]}
    assert p["secrets"] == ["t.main-0.1"]   # only the real DPAPI value
    for path in ("main/1", "main/3"):
        it = next(i for i in r["items"] if i["path"] == path)
        assert it["status"] == "approximated" and any("bound to a `$secret`" in n for n in it["notes"])


def test_uipath_password_expression_is_kept_literal_becomes_secret(tmp_path):
    def conv(expr):
        (tmp_path / "Main.xaml").write_text(
            f'<Activity x:Class="Main" {_UI_NS}><Sequence DisplayName="Main"><Sequence.Variables>'
            '<Variable x:TypeArguments="x:String" Name="pw" /></Sequence.Variables>'
            f'<ui:AddCredential Password="{expr}" Username="[&quot;u&quot;]" Target="[&quot;t&quot;]" /></Sequence></Activity>', encoding="utf-8")
        p, r = uipath2flow.convert_path(tmp_path)
        return next(iter(p["flows"].values()))["body"], p, r
    body, p, r = conv("[pw]")
    call = next(s for s in body if s["kind"] == "call")
    assert "$secret" not in json.dumps(call["args"]) and "pw" in json.dumps(call["args"]) and not p.get("secrets")
    body, p, r = conv("[&quot;hunter2-x&quot;]")
    call = next(s for s in body if s["kind"] == "call")
    assert "$secret" in json.dumps(call["args"]) and "hunter2-x" not in json.dumps(p) + json.dumps(r) and p["secrets"]


# ---- round 5: inline credentials in mixed values / connection strings
_INLINE = "inline credential in connection string/value; move the credential into the binding as a secret"
Q = "$" + "'" * 3


def _q(s):
    return Q + s + "'" * 3


def _no_leak(p, r, *needles):
    blob = json.dumps(p, ensure_ascii=False) + json.dumps(r, ensure_ascii=False)
    for n in needles:
        assert n not in blob, n


def _pad_unsupported(text, needle="hunter2"):
    p, r = pad2flow.convert_text(text, "t.txt")
    its = [i for i in r["items"] if i["status"] == "unsupported"]
    assert its and all(_INLINE in i["reason"] for i in its)
    assert not p.get("secrets")
    _no_leak(p, r, needle)
    return p, r


def test_pad_password_literal_mixed_with_variable_is_unsupported():
    _pad_unsupported(f"Ftp.OpenFTPConnection Host: {_q('h')} Password: {_q('hunter2%S%')} Connection=> C\n")


def test_pad_connection_string_inline_password_is_unsupported_and_redacted():
    p, r = _pad_unsupported(f"Database.Connect ConnectionString: {_q('Server=%D%;Password=hunter2')} Connection=> C\n")
    from truestep.flow.convert_common import redact_source_text
    raw = redact_source_text(f"Database.Connect ConnectionString: {_q('Server=%D%;Password=hunter2;Pwd=%P%')} X")
    assert raw == "<redacted>"
    _pad_unsupported(f"Database.Connect ConnectionString: {_q('Server=s;Pwd=hunter2;X=1')} Connection=> C\n")
    _pad_unsupported(f"Database.Connect ConnectionString: {_q('Server=s;user password=hunter2')} Connection=> C\n")
    _pad_unsupported(f"Database.Connect ConnectionString: {_q('Server=s;PWD=%Pw%hunter2')} Connection=> C\n")


def test_pad_connection_string_variable_password_and_plain_text_stay():
    p, r = pad2flow.convert_text(f"Database.Connect ConnectionString: {_q('Server=%D%;Password=%P%')} Connection=> C\n", "t.txt")
    it = r["items"][0]
    assert it["status"] == "approximated" and any("bound to a `$secret`" in n for n in it["notes"])
    p, r = pad2flow.convert_text(f"Database.Connect ConnectionString: {_q('Server=s;Trusted=yes')} Connection=> C\n", "t.txt")
    assert r["items"][0]["status"] == "converted"


def _ui(tmp_path, activity):
    (tmp_path / "Main.xaml").write_text(
        f'<Activity x:Class="Main" {_UI_NS}><Sequence DisplayName="Main"><Sequence.Variables>'
        '<Variable x:TypeArguments="x:String" Name="srv" /><Variable x:TypeArguments="x:String" Name="pw" />'
        f'</Sequence.Variables>{activity}</Sequence></Activity>', encoding="utf-8")
    return uipath2flow.convert_path(tmp_path)


def test_uipath_password_concat_of_literals_is_a_secret(tmp_path):
    p, r = _ui(tmp_path, '<ui:AddCredential Password="[&quot;hun&quot; + &quot;ter2&quot;]" Username="[&quot;u&quot;]" Target="[&quot;t&quot;]" />')
    assert p["secrets"]
    _no_leak(p, r, "hun", "ter2")


def test_uipath_password_literal_mixed_with_variable_is_unsupported(tmp_path):
    p, r = _ui(tmp_path, '<ui:AddCredential Password="[srv + &quot;ter2&quot;]" Username="[&quot;u&quot;]" Target="[&quot;t&quot;]" />')
    assert any(i["status"] == "unsupported" and _INLINE in i["reason"] for i in r["items"])
    _no_leak(p, r, "ter2")


@pytest.mark.parametrize("expr", ["[&quot;Server=s;Password=hunter2&quot;]",
                                  "[&quot;Server=&quot; + srv + &quot;;Password=hunter2&quot;]",
                                  "[&quot;Server=s;pwd=&quot; + &quot;hunter2&quot;]"])
def test_uipath_connection_string_inline_password_is_unsupported(tmp_path, expr):
    p, r = _ui(tmp_path, f'<ui:DatabaseConnect ConnectionString="{expr}" ProviderName="[&quot;System.Data.SqlClient&quot;]" DisplayName="C" />')
    assert any(i["status"] == "unsupported" and _INLINE in i["reason"] for i in r["items"])
    assert not p.get("secrets")
    _no_leak(p, r, "hunter2")


def test_uipath_inline_credential_outside_a_connection_field_taints_only_its_texts(tmp_path):
    """接続文字列の欄でない引数の資格情報は、その文字列だけを taint する。辞書のキー 'path' まで taint すると、
    出力の JSON のキー "path" や "uipath" が <redacted> になって schema が壊れていた。"""
    p, r = _ui(tmp_path, '<ui:InvokeWorkflowFile WorkflowFileName="w.xaml" DisplayName="I"><ui:InvokeWorkflowFile.Arguments>'
               '<InArgument x:TypeArguments="x:String" x:Key="path">[&quot;Server=s;Password=hunter2&quot;]</InArgument>'
               '<InArgument x:TypeArguments="x:Boolean" x:Key="flag">True</InArgument>'
               '</ui:InvokeWorkflowFile.Arguments></ui:InvokeWorkflowFile>')
    assert [i["reason"] for i in r["items"] if i["status"] == "unsupported"] == [_INLINE]
    _no_leak(p, r, "hunter2", "redacted")
    validator("program.schema.json").validate(p)


def test_uipath_connection_string_variable_password_is_kept_with_note(tmp_path):
    p, r = _ui(tmp_path, '<ui:DatabaseConnect ConnectionString="[&quot;Server=s;Password=&quot; + pw]" ProviderName="[&quot;x&quot;]" DisplayName="C" />')
    its = [i for i in r["items"] if i["status"] != "unsupported" and i["kind"] == "DatabaseConnectNode"]
    assert its and any("bound to a `$secret`" in n for i in its for n in i.get("notes", []))


_BLOB = "AQAAANCMnd8BFdERjHoAwE/Cl+sBAAAA1234abcd=="


def test_uipath_get_password_dpapi_becomes_secret_reference(tmp_path):
    p, r = _ui(tmp_path, f'<ui:GetPassword ProtectedPassword="{_BLOB}" Result="[pw]" DisplayName="G" />')
    body = next(iter(p["flows"].values()))["body"]
    st = next(s for s in body if s["kind"] == "assign" and s.get("value", {}).get("$secret"))
    assert st["value"]["$secret"]["id"] in p["secrets"]
    assert any(i["status"] == "approximated" and i["kind"] == "GetPasswordNode" for i in r["items"])
    _no_leak(p, r, _BLOB, "AQAAANCM")


def test_safety_net_matches_bare_dpapi_blob():
    from truestep.flow.convert_common import redact
    assert _BLOB not in redact(f"x {_BLOB} y") and redact("x AQAAAB y") == "x AQAAAB y"
    p, r = pad2flow.convert_text(f"SET V TO {_q('a ' + _BLOB + ' b')}\n", "t.txt")
    _no_leak(p, r, _BLOB)
    assert any(a["code"] == "secret-redacted" for a in r["assumptions"])


# ---- round 6: structural, conservative credential handling (two accepted shapes, everything else redacted whole)
_UI_FIELD = ('<ui:AddCredential Password="{e}" Username="[&quot;u&quot;]" Target="[&quot;t&quot;]" />')
_UI_CONN = '<ui:DatabaseConnect ConnectionString="{e}" ProviderName="[&quot;x&quot;]" DisplayName="C" />'
_Q = "&quot;"


@pytest.mark.parametrize("tmpl,expr", [
    (_UI_FIELD, f"[If(String.IsNullOrEmpty(pw), {_Q}hunter2{_Q}, pw)]"),
    (_UI_FIELD, f"[pw + {_Q}ter2{_Q}.ToUpper()]"),
    (_UI_FIELD, f"[{_Q}hunter2{_Q}.Trim()]"),
    (_UI_FIELD, "[pw.Trim()]"),
    (_UI_FIELD, "[pw &amp; pw]"),
    (_UI_CONN, f"[{_Q}Server=s;Password={_Q} + If(pw Is Nothing, {_Q}hunter2{_Q}, pw)]"),
    (_UI_CONN, f"[{_Q}Server=s;Password={_Q} + pw.Trim()]"),
    (_UI_CONN, f"[{_Q}Server=s;Password={{hun;ter2}}{_Q}]"),
    (_UI_CONN, f"[{_Q}Server=s;Password=hun;ter2{_Q}]"),
])
def test_uipath_credential_other_shapes_are_unsupported_and_fully_redacted(tmp_path, tmpl, expr):
    p, r = _ui(tmp_path, tmpl.format(e=expr))
    assert any(i["status"] == "unsupported" and _INLINE in i["reason"] for i in r["items"])
    assert not p.get("secrets")
    _no_leak(p, r, "hunter2", "ter2", "hun;", "{hun", "Server=s")


@pytest.mark.parametrize("expr", ["[s]", "[s.Trim]"])
def test_uipath_credential_bare_name_is_unsupported_without_scrubbing_the_output(tmp_path, expr):
    # a name hides no literal: tainting 's' would scrub every 's' (the report's keys, "source", "items")
    p, r = _ui(tmp_path, _UI_FIELD.format(e=expr))
    assert any(i["status"] == "unsupported" and _INLINE in i["reason"] for i in r["items"])
    assert "<redacted>" not in json.dumps(p) + json.dumps(r)


@pytest.mark.parametrize("expr", ["[&lt;p&gt;hunterzz&lt;/p&gt;.Value]", "[&amp;HDEADBEEF.ToString()]"])
def test_uipath_credential_other_literal_shapes_stay_tainted(tmp_path, expr):
    # neither quote nor digit, but a literal: the same text in another activity's unparsed reason must not leak
    p, r = _ui(tmp_path, _UI_FIELD.format(e=expr) + f'<ui:LogMessage Message="{expr}" DisplayName="L" />')
    _no_leak(p, r, "hunterzz", "DEADBEEF")


def test_uipath_credential_number_is_a_secret(tmp_path):
    p, r = _ui(tmp_path, _UI_FIELD.format(e="[1234]"))
    assert p["secrets"] and p["truestepFlow"] == "0.1"
    _no_leak(p, r, "1234")


@pytest.mark.parametrize("text", [
    f"Ftp.OpenFTPConnection Host: {_q('h')} Password: {_q('%P + ' + chr(39) + 'ter2' + chr(39) + '%')} Connection=> C\n",
    f"Ftp.OpenFTPConnection Host: {_q('h')} Password: {_q('%' + chr(39) + 'hunter2' + chr(39) + '%')} Connection=> C\n",
    f"Database.Connect ConnectionString: {_q('Server=s;Password=%' + chr(39) + 'hunter2' + chr(39) + '%')} Connection=> C\n",
    f"Database.Connect ConnectionString: {_q('Server=s;PWD={hun;ter2}')} Connection=> C\n",
    f"Database.Connect ConnectionString: {_q('Server=s;Password=' + chr(34) + 'hun;ter2' + chr(34))} Connection=> C\n",
    f"Database.Connect ConnectionString: {_q('Server=s;Password=%P% hunter2')} Connection=> C\n",
])
def test_pad_credential_other_shapes_are_unsupported_and_fully_redacted(text):
    p, r = _pad_unsupported(text, "hunter2")
    _no_leak(p, r, "ter2", "hun;", "Server=s", "%P% ")


@pytest.mark.parametrize("line", [
    f"@@@ {_q('Server=s;PWD={hun;ter2}')}",
    f"Foo bar {_q('Server=s;Password=' + chr(34) + 'hun;ter2' + chr(34))} =>",
    f"@@@ {_q('Server=s;Password=%P% hunter2')}",
])
def test_pad_unrecognised_line_with_credential_key_is_redacted_whole(line):
    p, r = pad2flow.convert_text(line + "\n", "t.txt")
    _no_leak(p, r, "hun", "ter2", "Server=s")


def test_pad_unrecognised_line_without_credential_keeps_raw():
    p, r = pad2flow.convert_text("@@@ plain line\n", "t.txt")
    assert "plain line" in json.dumps(p)


def test_credential_secret_never_in_any_output_property(tmp_path):
    """Property-style: generated shapes around a secret never leak the secret substring."""
    import itertools
    sec = "Zq9xK7"
    pad_values = [f"{sec}", f"%P%{sec}", f"{sec}%P%", f"%P + '{sec}'%", f"%'{sec}'%", f"%If(P, '{sec}', Q)%",
                  f"{sec[:3]};{sec[3:]}", f"{{{sec[:3]};{sec[3:]}}}", f'"{sec[:3]};{sec[3:]}"', f"%P% {sec}"]
    pad_templates = ["Ftp.OpenFTPConnection Host: {q} Password: {v} Connection=> C\n"]
    for val, tpl in itertools.product(pad_values, pad_templates):
        text = tpl.format(q=_q("h"), v=_q(val))
        p, r = pad2flow.convert_text(text, "t.txt")
        blob = json.dumps(p) + json.dumps(r)
        assert sec not in blob and sec[:3] + ";" not in blob, text
    for key in ("Password", "pwd", "User Password", "PASSWORD "):
        for val in pad_values:
            for pre, post in (("", ""), ("Server=s;", ";X=1"), ("Server=%D%;", "")):
                cs = f"{pre}{key}={val}{post}"
                p, r = pad2flow.convert_text(f"Database.Connect ConnectionString: {_q(cs)} Connection=> C\n", "t.txt")
                blob = json.dumps(p) + json.dumps(r)
                assert sec not in blob and sec[:3] + ";" not in blob, cs
    ui_values = [f"{_Q}{sec}{_Q}", f"pw + {_Q}{sec}{_Q}", f"If(pw Is Nothing, {_Q}{sec}{_Q}, pw)", f"{_Q}{sec}{_Q}.ToUpper()",
                 f"String.Format({_Q}{{0}}{sec}{_Q}, pw)", f"pw + {_Q}{sec[:3]}{_Q} + {_Q}{sec[3:]}{_Q}", f"{_Q}{sec[:3]}{_Q} + pw.Trim()"]
    sub = tmp_path
    for i, val in enumerate(ui_values):
        d = sub / f"f{i}"
        d.mkdir()
        _ui(d, _UI_FIELD.format(e=f"[{val}]"))
        p, r = uipath2flow.convert_path(d)
        assert sec not in json.dumps(p) + json.dumps(r) and sec[:3] + _Q not in json.dumps(p), val
        d2 = sub / f"c{i}"
        d2.mkdir()
        cs = f"[{_Q}Server=s;Password={_Q} + ({val})]"
        _ui(d2, _UI_CONN.format(e=cs))
        p, r = uipath2flow.convert_path(d2)
        assert sec not in json.dumps(p) + json.dumps(r), val


# ---- round 7: fail closed by construction (credential-bearing statements, templates only)
_FTP = "Ftp.OpenFTPConnection Host: {q} Password: {v} Connection=> C\n"
_DBC = "Database.Connect ConnectionString: {v} Connection=> C\n"


@pytest.mark.parametrize("text", [
    _DBC.format(v=_q("%'Server=s;Password=hunter2'%")),
    _DBC.format(v=_q("%CS + ';Password=hunter2'%")),
    _DBC.format(v=_q("%If(c, 'Server=s;Password=hunter2', CS)%")),
    _DBC.format(v=_q("%If(c, 'Jet OLEDB:Database Password=hunter2', CS)%")),
    _DBC.format(v=_q("Provider=x;Jet OLEDB:Database Password=hunter2")),
    _DBC.format(v=_q("Server=s;User Password=hunter2")),
])
def test_pad_round7_credential_bearing_is_template_only(text):
    p, r = pad2flow.convert_text(text, "t.txt")
    its = [i for i in r["items"] if i["status"] == "unsupported"]
    assert its and all(i["reason"] == _INLINE for i in its)
    assert not p.get("secrets")
    _no_leak(p, r, "hunter2", "Server=s", "Jet OLEDB")


def test_pad_number_and_variable_in_credential_position():
    p, r = pad2flow.convert_text("Ftp.OpenFTPConnection Host: 'h' Password: 'hunter2' Connection=> C\n", "t.txt")
    assert p["secrets"]   # a single-quoted text is a literal, like $'''hunter2'''
    _no_leak(p, r, "hunter2")
    p, r = pad2flow.convert_text(_FTP.format(q=_q("h"), v="739215"), "t.txt")
    assert p["secrets"]
    _no_leak(p, r, "739215")
    p, r = pad2flow.convert_text(_FTP.format(q=_q("h"), v="P"), "t.txt")   # a bare variable read
    assert any(SECRET_EXPR_NOTE.format(field="Password") in (i.get("notes") or []) for i in r["items"])
    p, r = pad2flow.convert_text(_DBC.format(v=_q("Provider=x;Jet OLEDB:Database Password=%P%")), "t.txt")
    assert not [i for i in r["items"] if i["status"] == "unsupported"]


def test_uipath_round7_hidden_password_in_conditional_and_jet_key(tmp_path):
    for i, e in enumerate([f"[If(pw Is Nothing, {_Q}Server=s;Password=hunter2{_Q}, srv)]",
                           f"[{_Q}Provider=x;Jet OLEDB:Database Password=hunter2{_Q}]"]):
        d = tmp_path / f"d{i}"
        d.mkdir()
        p, r = _ui(d, _UI_CONN.format(e=e))
        its = [x for x in r["items"] if x["status"] == "unsupported"]
        assert its and all(x["reason"] == _INLINE for x in its)
        _no_leak(p, r, "hunter2", "Server=s", "Jet OLEDB")


def test_pad_raw_key_list_includes_token_and_credential():
    for key in ("AccessToken", "Credential"):
        p, r = pad2flow.convert_text(f"@@@ Foo.Bar {key}: {_q('hunter2')}\n", "t.txt")
        _no_leak(p, r, "hunter2")


def test_credential_leak_property_round7(tmp_path):
    """Generated nested shapes (conditionals, numbers, PAD expressions) never leak the secret substring."""
    import itertools
    sec = "Zq9xK7"
    cs_vals = [f"Server=s;Password={sec}", f"%'Server=s;Pwd={sec}'%", f"%If(c, 'Server=s;Password={sec}', CS)%",
               f"%If(c, '{sec};Password=1', CS)%", f"Jet OLEDB:Database Password={sec}", f"%CS + ';User Password={sec}'%",
               f"Server=%If(c, 'a;Pwd={sec}', b)%"]
    for v in cs_vals:
        p, r = pad2flow.convert_text(_DBC.format(v=_q(v)), "t.txt")
        assert sec not in json.dumps(p) + json.dumps(r), v
    pw_vals = [sec, f"%'{sec}'%", f"%If(c, '{sec}', Q)%", "739215", "0.5", f"%P + {sec}%", f"{sec}%P%"]
    for v in pw_vals:
        text = _FTP.format(q=_q("h"), v=v if v[0].isdigit() else _q(v))
        p, r = pad2flow.convert_text(text, "t.txt")
        blob = json.dumps(p) + json.dumps(r)
        assert sec not in blob and "739215" not in blob, v
    # a bare quoted token and a number as the password
    for v in (f"'{sec}'", "739215"):
        p, r = pad2flow.convert_text(_FTP.format(q=_q("h"), v=v), "t.txt")
        blob = json.dumps(p) + json.dumps(r)
        assert sec not in blob and "739215" not in blob, v
    ui_vals = [f"If(c, {_Q}Server=s;Password={sec}{_Q}, srv)", f"If(c, If(d, {_Q}x;Pwd={sec}{_Q}, srv), srv)",
               f"{_Q}Provider=x;Jet OLEDB:Database Password={sec}{_Q}", f"String.Format({_Q}Password={{0}}{sec}{_Q}, srv)"]
    for i, val in enumerate(ui_vals):
        d = tmp_path / f"u{i}"
        d.mkdir()
        p, r = _ui(d, _UI_CONN.format(e=f"[{val}]"))
        assert sec not in json.dumps(p) + json.dumps(r), val


# ---- round 8: one choke point for every node kind -----------------------------------------------------------
_CS = "Server=s;Password=hunter2"
_UI_NODES = [   # reviewer's shapes: statements that never went through the old classifier
    f'<ui:LogMessage Message="[&quot;{_CS}&quot;]" Level="Info" />',
    f'<WriteLine Text="[&quot;{_CS}&quot;]" />',
    f'<Throw Exception="[New Exception(&quot;{_CS}&quot;)]" />',
    f'<If Condition="[srv = &quot;{_CS}&quot;]"><If.Then><Sequence /></If.Then></If>',
    f'<If Condition="[srv = &quot;x&quot;]"><If.Then><WriteLine Text="[&quot;{_CS}&quot;]" /></If.Then></If>',
    f'<Assign><Assign.To><OutArgument x:TypeArguments="x:String">[srv]</OutArgument></Assign.To>'
    f'<Assign.Value><InArgument x:TypeArguments="x:String">[&quot;{_CS}&quot;]</InArgument></Assign.Value></Assign>',
    f'<ui:InterruptibleWhile Condition="[srv = &quot;{_CS}&quot;]"><Sequence /></ui:InterruptibleWhile>',
    f'<ui:MessageBox Text="[&quot;{_CS}&quot;]" />',
    f'<ui:FooBarBaz Bogus="{_CS}" />',
    '<ui:LogMessage Message="[&quot;Server=s;Pass&quot; + &quot;word=hunter2&quot;]" Level="Info" />',  # split key
    '<ui:LogMessage Message="[&quot;Server=s;Pass&quot; &amp; &quot;word=hunter2&quot;]" Level="Info" />',
    '<ui:LogMessage Message="[&quot;Server=s;Pass&quot; _\n + &quot;word=hunter2&quot;]" Level="Info" />',
    '<ui:LogMessage Message="[(&quot;Server=s;Pass&quot;) + &quot;word=hunter2&quot;]" Level="Info" />',  # folded
    '<If Condition="[srv = (&quot;Server=s;Pass&quot;) + &quot;word=hunter2&quot;]"><If.Then><Sequence /></If.Then></If>',
    '<Throw Exception="[New Exception((&quot;Server=s;Pass&quot;) + &quot;word=hunter2&quot;)]" />',
    '<ui:LogMessage Message="[&quot;Server=s;Pass&quot; + srv + &quot;word=hunter2&quot;]" Level="Info" />',
]


@pytest.mark.parametrize("act", _UI_NODES)
def test_uipath_round8_every_node_kind_is_checked(tmp_path, act):
    p, r = _ui(tmp_path, act)
    its = [x for x in r["items"] if x["status"] == "unsupported"]
    assert its and all(x["reason"] in (_INLINE,) or x["reason"].startswith("inside unsupported") or "not recognised" in x["reason"]
                       for x in its), its
    _no_leak(p, r, "hunter2", "Server=s")


def test_uipath_round8_variable_default_is_checked(tmp_path):
    (tmp_path / "Main.xaml").write_text(
        f'<Activity x:Class="Main" {_UI_NS}><Sequence DisplayName="Main"><Sequence.Variables>'
        f'<Variable x:TypeArguments="x:String" Name="srv" Default="{_CS}" />'
        '</Sequence.Variables></Sequence></Activity>', encoding="utf-8")
    p, r = uipath2flow.convert_path(tmp_path)
    assert [x for x in r["items"] if x["status"] == "unsupported"]
    _no_leak(p, r, "hunter2", "Server=s")


def test_uipath_round8_container_not_blocked_by_clean_siblings(tmp_path):
    p, r = _ui(tmp_path, f'<WriteLine Text="[&quot;ok&quot;]" /><WriteLine Text="[&quot;{_CS}&quot;]" />')
    sts = {x["status"] for x in r["items"]}
    assert "unsupported" in sts and "converted" in sts or "approximated" in sts
    _no_leak(p, r, "hunter2")


_PAD_NODES = [
    f"SET CS TO {_q(_CS)}\n",
    f"SET CS TO %'{_CS}'%\n",                 # the reason must not quote the value
    f"IF CS = {_q('Password=hunter2')} THEN\nEND\n",
    f"IF CS = 1 THEN\nELSE IF CS = {_q('Server=s;Pwd=hunter2')} THEN\nEND\n",
    f"LOOP WHILE CS = {_q('Password=hunter2')}\nEND\n",
    f"LOOP FOREACH x IN [{_q('Password=hunter2')}]\nEND\n",
    f"SWITCH CS\n    CASE = {_q('Password=hunter2')}\n    DEFAULT\nEND\n",
    f"SWITCH CS\n    CASE Contains({_q('Password=hunter2')}, False)\n    DEFAULT\nEND\n",
    f"Display.ShowMessage Message: {_q('Password=hunter2')}\n",
    f"@@@ Foo.Bar Password: {_q('hunter2')}\n",
    f"IF Contains({_q('Password=hunter2')}, 'a', False) THEN\nEND\n",
]


@pytest.mark.parametrize("text", _PAD_NODES)
def test_pad_round8_every_node_kind_is_checked(text):
    p, r = pad2flow.convert_text(text, "t.txt")
    its = [x for x in r["items"] if x["status"] == "unsupported"]
    assert its, text
    _no_leak(p, r, "hunter2", "Server=s", "Password=")


def test_pad_round8_set_with_percent_reason_is_template_only():
    p, r = pad2flow.convert_text(f"SET CS TO %'{_CS}'%\n", "t.txt")
    its = [x for x in r["items"] if x["status"] == "unsupported"]
    assert its and all(x["reason"] == _INLINE for x in its)
    _no_leak(p, r, "hunter2")


def test_unsupported_reason_with_credential_key_is_replaced():
    from truestep.flow.convert_common import Unsupported
    u = Unsupported("bad thing 'Server=s;Password=hunter2'")
    assert u.reason == _INLINE and "bad thing 'Server=s;Password=hunter2'" in u.taint


@pytest.mark.parametrize("text", ["Server=s;Password\t=x", "Server=s;Password\n=x", "Server=s;Password \t =x",
                                  "Server=s;UserPass=x", "DbPass=x", "a;MyPwd =x"])
def test_key_with_whitespace_before_equals_or_pass_substring(text):
    from truestep.flow.convert_common import has_cred_key
    assert has_cred_key(text)


@pytest.mark.parametrize("src", ["# Server=s;Password=hunter2\nSET A TO 1\n",
                                 "/# Server=s;Password=hunter2 #/\nSET A TO 1\n",
                                 "IF 1 = 1\n    # Server=s;Password=hunter2\n    SET A TO 1\nEND\n"])
def test_credential_comment_is_omitted(src):
    p, r = pad2flow.convert_text(src, "t.txt")
    dump = json.dumps([p, r], ensure_ascii=False)
    assert "hunter2" not in dump and "Password" not in dump
    assert "comment omitted: contained a credential-like key" in dump


@pytest.mark.parametrize("text", ["Jet OLEDB:Database Password=x", "PWD=x", "Server=s;Pass word=x", "PASSWORD = x ;",
                                  "x = \"Password=a\"", "User Password=x"])
def test_round8_key_match_still_finds_keys(text):
    from truestep.flow.convert_common import has_cred_key
    assert has_cred_key(text)


def test_credential_leak_property_round8_every_kind(tmp_path):
    """Every node kind x every credential-bearing value shape never leaks the secret."""
    sec = "Zq9xK7"
    vals = [f"Server=s;Password={sec}", f"Jet OLEDB:Database Password={sec}", f"x;Pwd={sec}"]
    pad_tpl = ["SET V TO {q}\n", "SET V TO %'{v}'%\n", "IF V = {q} THEN\nEND\n", "LOOP WHILE V = {q}\nEND\n",
               "LOOP FOREACH x IN [{q}]\nEND\n", "SWITCH V\n    CASE = {q}\nEND\n", "Display.ShowMessage Message: {q}\n",
               "IF Contains({q}, 'a', False) THEN\nEND\n", "Foo.Bar Whatever: {q}\n", "WAIT {q}\n"]
    for t in pad_tpl:
        for v in vals:
            p, r = pad2flow.convert_text(t.format(q=_q(v), v=v), "t.txt")
            assert sec not in json.dumps(p) + json.dumps(r), (t, v)
    ui_tpl = ['<ui:LogMessage Message="[&quot;{v}&quot;]" Level="Info" />', '<WriteLine Text="[&quot;{v}&quot;]" />',
              '<Throw Exception="[New Exception(&quot;{v}&quot;)]" />',
              '<If Condition="[srv = &quot;{v}&quot;]"><If.Then><Sequence /></If.Then></If>',
              '<ui:InterruptibleWhile Condition="[srv = &quot;{v}&quot;]"><Sequence /></ui:InterruptibleWhile>',
              '<ui:MessageBox Text="[&quot;{v}&quot;]" />', '<ui:FooBarBaz Bogus="{v}" />',
              '<ui:LogMessage Message="[&quot;x&quot;]" Level="Info" Extra="{v}" />']
    n = 0
    for t in ui_tpl:
        for v in vals:
            d = tmp_path / f"d{n}"
            d.mkdir()
            n += 1
            p, r = _ui(d, t.format(v=v))
            assert sec not in json.dumps(p) + json.dumps(r), (t, v)


def test_uipath_round8_unknown_password_attribute_never_leaks(tmp_path):
    p, r = _ui(tmp_path, '<ui:LogMessage Message="[&quot;x&quot;]" Level="Info" FooPassword="hunter2" />')
    _no_leak(p, r, "hunter2")


def test_uipath_literal_boolean_attributes_are_json_booleans(tmp_path):
    p, _ = uipath2flow.convert_path(FIX / "uipath_conv" / "literal_args")
    copies = [s for s in walk_statements(p["flows"][p["entry"]]["body"]) if s.get("capability") == "uipath.copyFile"]
    assert [c["args"]["overwrite"] for c in copies] == [False, True]


def test_uipath_typed_literal_only_for_known_argument_types():
    f = uipath2flow.UiPathConverter.typed_literal
    assert f("overwrite", "False") is False and f("is_draft", " tRUE ") is True
    assert f("timeout_ms", "42") == {"$int": "42"}
    assert f("text", "true") == "true"        # not in the type table: stays a string
    assert f("some_id", "42") == "42"
    assert f("overwrite", "Normal") == "Normal"


def test_pad_single_variable_template_is_wrapped_in_text():
    p, r = pad2flow.convert_text("SET Count TO 3\n"
                                   "File.WriteText File: $'''/x/a.txt''' TextToWrite: $'''%Count%''' IfFileExists: File.IfFileExists.Overwrite\n"
                                   "File.WriteText File: $'''/x/b.txt''' TextToWrite: $'''n=%Count%''' IfFileExists: File.IfFileExists.Overwrite\n",
                                   "t.txt")
    calls = [s for s in walk_statements(p["flows"]["main"]["body"]) if s["kind"] == "call"]
    assert calls[0]["args"]["TextToWrite"] == {"op": "text", "args": [{"var": "Count"}]}
    assert calls[1]["args"]["TextToWrite"] == {"op": "concat", "args": ["n=", {"op": "text", "args": [{"var": "Count"}]}]}


def test_pad_template_of_a_string_valued_expression_is_not_double_wrapped():
    assert pad2flow._is_string_valued({"op": "text", "args": [{"var": "A"}]})
    assert not pad2flow._is_string_valued({"var": "A"})


@pytest.mark.parametrize("activity, status", [
    ('<WriteLine />', "approximated"),
    ('<WriteLine><x:Null /><WriteLine.TextWriter><x:Null /></WriteLine.TextWriter></WriteLine>', "approximated"),
    ('<WriteLine Text="hi" TextWriter="[w]" />', "unsupported"),
    ('<WriteLine><WriteLine.Text>hi</WriteLine.Text></WriteLine>', "unsupported"),
])
def test_uipath_write_line_blank_and_unreadable(tmp_path, activity, status):
    # 知見391: 空行は空文字のログ。TextWriter あり・読めない Text は推測しない。
    p, r = _ui(tmp_path, activity)
    assert [i["status"] for i in r["items"] if i["action"] == "WriteLine"] == [status]
    if status == "approximated":
        assert '"message": ""' in json.dumps(p)


@pytest.mark.parametrize("expr", ["dt.RowCount", "dt.rowcount()", "dt.Rows.Count"])
def test_uipath_data_table_row_count(tmp_path, expr):
    # 知見392: UiPath の拡張 RowCount は Rows.Count と同じ行数。
    (tmp_path / "Main.xaml").write_text(
        f'<Activity x:Class="Main" {_UI_NS} xmlns:sd="clr-namespace:System.Data;assembly=System.Data">'
        '<Sequence><Sequence.Variables><Variable x:TypeArguments="sd:DataTable" Name="dt" />'
        '<Variable x:TypeArguments="x:Int32" Name="n" /></Sequence.Variables>'
        f'<Assign><Assign.To><OutArgument x:TypeArguments="x:Int32">[n]</OutArgument></Assign.To>'
        f'<Assign.Value><InArgument x:TypeArguments="x:Int32">[{expr}]</InArgument></Assign.Value></Assign>'
        '</Sequence></Activity>', encoding="utf-8")
    p, r = uipath2flow.convert_path(tmp_path)
    assert "table.rowCount" in json.dumps(p)
    assert not [i for i in r["items"] if i["status"] == "unsupported"]


def test_modern_excel_scope_and_read(tmp_path):
    xml = (ROOT.parent / "tests/fixtures/modern_excel_read.xaml").read_text().replace(
        "<e:ReadRangeX ", '<e:ReadRangeX VisibleOnly="False" ')
    path = tmp_path / "Main.xaml"
    path.write_text(xml.replace('Password="{x:Null}"', 'ReadOnly="True"'))
    program, _ = uipath2flow.convert_path(tmp_path)
    scope = next(iter(program["flows"].values()))["body"][0]
    assert scope["resource"]["kind"] == "uipath.excel_workbook"
    assert scope["close"]["args"]["save"] is False
    read = next(s for s in scope["body"] if s.get("capability") == "uipath.excelReadRange")
    assert read["args"]["workbook"] == {"$resource": scope["resource"]["name"]}
    assert read["args"]["sheetName"] == "Input"
    assert read["bind"]
    catalog = json.loads((ROOT / "catalogs/uipath.catalog.json").read_text())
    schemas = {a["id"]: a["inputSchema"] for a in catalog["actions"]}
    for call in [scope["open"], read, scope["close"]]:
        assert call["args"].keys() <= schemas[call["capability"]]["properties"].keys()
    # catalog-and-binding.md section 3: a resource parameter receives {"resource": {...}}
    for cap, arg, kind in [("uipath.excelReadRange", "workbook", "uipath.excel_workbook"),
                           ("uipath.wordAppendText", "document", "uipath.word_document"),
                           ("uipath.deleteSlide", "presentation", "uipath.powerpoint_presentation")]:
        assert schemas[cap]["properties"][arg] == {"type": "object", "x-flow-type": f"resource:{kind}"}
    path.write_text(xml.replace("Book.Sheet", "Other.Sheet"))
    _, report = uipath2flow.convert_path(tmp_path)
    assert any(i["status"] == "unsupported" and i["action"] == "ReadRangeX" for i in report["items"])


def test_word_scope_calls_match_the_source_catalog(tmp_path):
    program, _ = _ui(tmp_path, (
        '<ui:WordApplicationScope FileName="a.docx"><ui:WordApplicationScope.Body>'
        '<ActivityAction x:TypeArguments="ui:WordDocument"><ActivityAction.Argument>'
        '<DelegateInArgument x:TypeArguments="ui:WordDocument" Name="doc" /></ActivityAction.Argument>'
        '<ui:ReplaceTextInDocument Search="x" Replace="[srv]" /></ActivityAction>'
        '</ui:WordApplicationScope.Body></ui:WordApplicationScope>'))
    scope = program["flows"]["Main"]["body"][0]
    calls = [scope["open"], scope["body"][0], scope["close"]]
    catalog = {a["id"]: a for a in json.loads((ROOT / "catalogs/uipath.catalog.json").read_text())["actions"]}
    assert catalog[scope["open"]["capability"]]["resource"]["acquires"] == scope["resource"]["kind"]
    for call in calls:
        props = catalog[call["capability"]]["inputSchema"]["properties"]
        assert call["args"].keys() <= props.keys()
        for k, v in call["args"].items():
            if isinstance(v, dict) and "$resource" in v:
                assert props[k]["x-flow-type"] == f"resource:{scope['resource']['kind']}"
    assert scope["body"][0]["args"]["document"] == {"$resource": scope["resource"]["name"]}


def _pptx_scope(var, body, scope="PowerPointApplicationScope", path='PresentationPath="a.pptx"'):
    name = f' Name="{var}"' if var else ""
    return (f'<ui:{scope} {path}><ui:{scope}.Body><ActivityAction x:TypeArguments="x:Object">'
            f'<ActivityAction.Argument><DelegateInArgument x:TypeArguments="x:Object"{name} /></ActivityAction.Argument>'
            f'<Sequence>{body}</Sequence></ActivityAction></ui:{scope}.Body></ui:{scope}>')


def test_powerpoint_scope_calls_match_the_source_catalog(tmp_path):
    program, _ = _ui(tmp_path, _pptx_scope("P", '<ui:InsertTextInPresentation Presentation="[p]" ShapeName="T" '
                                                'SlideIndex="1" Text="[srv]" />'))
    scope = program["flows"]["Main"]["body"][0]
    call = scope["body"][0]
    catalog = {a["id"]: a for a in json.loads((ROOT / "catalogs/uipath.catalog.json").read_text())["actions"]}
    assert catalog[scope["open"]["capability"]]["resource"]["acquires"] == scope["resource"]["kind"]
    for c in (scope["open"], call, scope["close"]):
        assert c["args"].keys() <= catalog[c["capability"]]["inputSchema"]["properties"].keys()
    props = catalog[call["capability"]]["inputSchema"]["properties"]
    assert props["presentation"]["x-flow-type"] == f"resource:{scope['resource']['kind']}"
    assert call["args"]["presentation"] == {"$resource": scope["resource"]["name"]}


@pytest.mark.parametrize(("outer", "inner", "ref", "which"), [
    ("P", "Q", "P", 0), ("P", "P", "P", 1),
    # the source names the handle with the parser's default name: it still declares it
    ("Q", "PowerPointPresentationScope", "PowerPointPresentationScope", 1),
])
def test_powerpoint_presentation_names_the_scope_that_declares_it(tmp_path, outer, inner, ref, which):
    activity = f'<ui:DeleteSlide Presentation="[{ref}]" DeletePosition="1" />'
    program, _ = _ui(tmp_path, _pptx_scope(outer, _pptx_scope(inner, activity)))
    scopes = [program["flows"]["Main"]["body"][0]]
    scopes.append(scopes[0]["body"][0])
    assert scopes[1]["body"][0]["args"]["presentation"] == {"$resource": scopes[which]["resource"]["name"]}


@pytest.mark.parametrize("scope", ["ExcelApplicationScope", "WordApplicationScope"])
def test_powerpoint_presentation_passes_an_office_scope_with_no_handle_name(tmp_path, scope):
    """An Excel or Word scope with no Name declares no handle, so it does not hide the PowerPoint one of that name."""
    var = {"ExcelApplicationScope": "ExcelWorkbookScope", "WordApplicationScope": "WordDocumentScope"}[scope]
    path = 'WorkbookPath="a.xlsx"' if scope == "ExcelApplicationScope" else 'FilePath="a.docx"'
    activity = f'<ui:DeleteSlide Presentation="[{var}]" DeletePosition="1" />'
    program, _ = _ui(tmp_path, _pptx_scope(var, _pptx_scope(None, activity, scope, path)))
    outer = program["flows"]["Main"]["body"][0]
    assert outer["body"][0]["body"][0]["args"]["presentation"] == {"$resource": outer["resource"]["name"]}


@pytest.mark.parametrize("activity", [
    '<ui:DeleteSlide Presentation="[srv]" DeletePosition="1" />',  # outside any PowerPoint scope
    _pptx_scope("P", '<ui:DeleteSlide Presentation="[Q]" DeletePosition="1" />'),  # not the scope's handle
    _pptx_scope("srv", '<ui:DeleteSlide Presentation="[srv]" DeletePosition="1" />'),  # a flow variable of that name
    _pptx_scope("P", '<ui:DeleteSlide Presentation="[(P)]" DeletePosition="1" />'),  # not a bare name
    _pptx_scope("P", '<ui:DeleteSlide DeletePosition="1" />'),  # no Presentation
    # no handle name: the parser's default name is not declared in the source
    _pptx_scope(None, '<ui:DeleteSlide Presentation="[PowerPointPresentationScope]" DeletePosition="1" />'),
    # the nearer Excel handle P hides the PowerPoint one
    _pptx_scope("P", _pptx_scope("P", '<ui:DeleteSlide Presentation="[P]" DeletePosition="1" />',
                                 "ExcelApplicationScope", 'WorkbookPath="a.xlsx"')),
    # ... also when the source names the Excel handle with the parser's default name
    _pptx_scope("ExcelWorkbookScope", _pptx_scope("ExcelWorkbookScope",
                                                  '<ui:DeleteSlide Presentation="[ExcelWorkbookScope]" DeletePosition="1" />',
                                                  "ExcelApplicationScope", 'WorkbookPath="a.xlsx"')),
    # ... and a Word handle named with the parser's default name
    _pptx_scope("WordDocumentScope", _pptx_scope("WordDocumentScope",
                                                 '<ui:DeleteSlide Presentation="[WordDocumentScope]" DeletePosition="1" />',
                                                 "WordApplicationScope", 'FilePath="a.docx"')),
])
def test_powerpoint_presentation_not_a_scope_handle_is_unsupported(tmp_path, activity):
    _, report = _ui(tmp_path, activity)
    assert any(i["status"] == "unsupported" and i["action"] == "DeleteSlide" for i in report["items"])


@pytest.mark.parametrize(("action", "attrs"), [
    ("WriteRangeX", 'Source="[dt]"'), ("WriteRangeX", 'Append="True" Source="[dt]"'),  # 知見408 は codegen だけ
    ("ClearRangeX", ""),
])
def test_modern_excel_write_is_unsupported(tmp_path, action, attrs):
    xml = (ROOT.parent / "tests/fixtures/modern_excel_read.xaml").read_text().replace(
        "<e:ReadRangeX ", '<e:ReadRangeX VisibleOnly="False" ')
    ref = "Destination" if action == "WriteRangeX" else "TargetRange"
    write = f'<e:{action} {attrs} {ref}="[Book.Sheet(&quot;Input&quot;)]" />'
    (tmp_path / "Main.xaml").write_text(xml.replace('<WriteLine Text="[dt]" />', write))
    _, report = uipath2flow.convert_path(tmp_path)
    assert any(i["status"] == "unsupported" and i["action"] == action for i in report["items"])
    assert any(i["status"] == "unsupported" and i["action"] == "ExcelApplicationCard" for i in report["items"])


@pytest.mark.parametrize("create", ["", 'CreateNewFile="True"', 'CreateNewFile="False"'])
def test_modern_excel_create_and_resize(tmp_path, create):
    xml = (ROOT.parent / "tests/fixtures/modern_excel_read.xaml").read_text().replace(
        "<e:ReadRangeX ", '<e:ReadRangeX VisibleOnly="False" ')
    (tmp_path / "Main.xaml").write_text(xml.replace('CreateNewFile="False"', f'ResizeWindow="Maximize" {create}'))
    program, report = uipath2flow.convert_path(tmp_path)
    scope = next(iter(program["flows"].values()))["body"][0]
    assert scope["open"]["args"] == {"workbookPath": "book.xlsx"}
    assert scope["close"]["args"]["save"] is False
    assert "ResizeWindow" in json.dumps(report)
    assert "resizeWindow" not in scope["open"]["args"]


@pytest.mark.parametrize(("old", "new", "reason"), [
    ('Password="{x:Null}"', 'Password="secret123"', "Password set"),
    ("book.xlsx", "book.csv", "extension"),
])
def test_modern_excel_unsupported_card(tmp_path, old, new, reason):
    xml = (ROOT.parent / "tests/fixtures/modern_excel_read.xaml").read_text().replace(
        "<e:ReadRangeX ", '<e:ReadRangeX VisibleOnly="False" ')
    (tmp_path / "Main.xaml").write_text(xml.replace(old, new))
    program, report = uipath2flow.convert_path(tmp_path)
    card = next(iter(program["flows"].values()))["body"][0]
    assert card["kind"] == "unsupported" and reason in card["reason"]
    assert any(i["status"] == "unsupported" and i["action"] == "ReadRangeX" for i in report["items"])
    assert "secret123" not in json.dumps([program, report])


@pytest.mark.parametrize("visible", ["", 'VisibleOnly="True"'])
def test_modern_excel_flow_visible_rows_unsupported(tmp_path, visible):
    xml = (ROOT.parent / "tests/fixtures/modern_excel_read.xaml").read_text()
    (tmp_path / "Main.xaml").write_text(xml.replace("<e:ReadRangeX ", f"<e:ReadRangeX {visible} "))
    program, _ = uipath2flow.convert_path(tmp_path)
    stmt, = next(iter(program["flows"].values()))["body"]
    assert stmt["kind"] == "unsupported" and "VisibleOnly" in stmt["reason"]


@pytest.mark.parametrize("outer", ["SequenceX", "ExcelProcessScopeX", "ExcelApplicationCard"])
def test_modern_excel_flow_guards_entire_scope(tmp_path, outer):
    xml = (ROOT.parent / "tests/fixtures/modern_excel_read.xaml").read_text()
    xml = xml.replace("<e:ReadRangeX ", '<e:ReadRangeX VisibleOnly="False" ')
    xml = xml.replace('<WriteLine Text="[dt]" />', '<Sequence><e:ClearRangeX /></Sequence>')
    if outer != "SequenceX":
        xml = xml.replace("e:SequenceX", "Sequence")
    if outer == "ExcelApplicationCard":
        xml = xml[:xml.index("<e:ExcelProcessScopeX")] + xml[xml.index("<e:ExcelApplicationCard "):]
        xml = xml[:xml.index("</e:ExcelApplicationCard>")] + "</e:ExcelApplicationCard></Sequence></Activity>"
    (tmp_path / "Main.xaml").write_text(xml)
    program, _ = uipath2flow.convert_path(tmp_path)
    stmt, = next(iter(program["flows"].values()))["body"]
    assert stmt["kind"] == "unsupported" and stmt["action"] == outer
    assert "ClearRangeX" in stmt["reason"]


def test_modern_excel_flow_expression_text(tmp_path):
    xml = (ROOT.parent / "tests/fixtures/modern_excel_read.xaml").read_text()
    xml = xml.replace('WorkbookPath="book.xlsx"', "").replace(
        "<e:ExcelApplicationCard.Body>", '<e:ExcelApplicationCard.WorkbookPath><InArgument>'
        '<VisualBasicValue ExpressionText="&quot;input.xlsx&quot;" /></InArgument>'
        '</e:ExcelApplicationCard.WorkbookPath><e:ExcelApplicationCard.Body>')
    xml = xml.replace("<e:ReadRangeX ", '<e:ReadRangeX VisibleOnly="False" ')
    (tmp_path / "Main.xaml").write_text(xml)
    program, _ = uipath2flow.convert_path(tmp_path)
    scope, = next(iter(program["flows"].values()))["body"]
    assert scope["open"]["args"] == {"workbookPath": "input.xlsx"}
def test_uipath_invoke_results():
    c = uipath2flow.UiPathConverter("Main.xaml", {})
    c.scopes.append({})
    for name, ty in (("s", "string"), ("dt", "table"), ("i", "int"), ("x", "any")):
        c.declare(name, ty, ty, flow_level=False)

    def convert(expr):
        return c.vb(expr, "Main")

    op, var, integer = uipath2flow.op, uipath2flow.var, uipath2flow.lit_int
    assert convert('New LIST(Of String)({"a", "b"})') == (uipath2flow.lst("a", "b"), "list")
    for expr in ('Split(s, ":")(i)', 's.Split(":")(i)'):
        assert convert(expr) == (op("list.item", op("text.split", var("s"), ":"), var("i")), "string")
    assert convert('Split(s, ":")(-1)')[0]["args"][1] == op("neg", integer(1))
    assert convert('dt.Rows(i)("k")') == (op("table.cell", var("dt"), var("i"), "k"), "any")
    col = op("list.item", op("table.columns", var("dt")), integer(1))
    assert convert('dt.Rows(0)(1)') == (op("table.cell", var("dt"), integer(0), col), "any")
    assert convert('dt.Rows(i).Item("k")') == convert('dt.Rows(i)("k")')
    assert convert('dt.Rows(0).Item(1)') == (op("table.cell", var("dt"), integer(0), col), "any")
    assert convert('s.Split(":"c)') == (op("text.split", var("s"), ":"), "list")
    for t in ("Integer", "Int32", "Long"):
        assert convert(f"New List(Of {t})({{1}})") == (uipath2flow.lst(integer(1)), "list")
    for expr in ('New List(Of String)({1})', 'New List(Of String)({s})', 'New List(Of Integer)({"1"})',
                 'New List(Of Object)({1})', 's.Split("ab")', 's.Split("ab")(i)', 's.Split(s)',
                 'Split(s, ":")(s)', 's.Split(":")(1.5)', 's.Split(":")(1F)', 'dt.Rows(1D)(0)', 'dt.Rows(s)("k")', 'dt.Rows(x)(0)',
                 'New List(Of String)(3)', 'x.Rows(0)("k")', 'Directory.GetFiles(s)(0)', 'x.Rows(0).Item("k")', 'dt.Rows(s).Item("k")',
                 'User("a")("b")', 'dt.Select("x")(0)', 'x.First()("c")', 'dt.Rows.Find(1)("ID")'):
        with pytest.raises(uipath2flow.Unsupported):
            convert(expr)


def test_uipath_curly_double_quotes_delimit_strings(tmp_path):
    (tmp_path / "Main.xaml").write_text(
        f'<Activity x:Class="Main" {_UI_NS}><Sequence><Sequence.Variables>'
        '<Variable x:TypeArguments="x:String" Name="Yy" Default="[\u201cab\u201d]" /></Sequence.Variables>'
        '<WriteLine Text="[\u201cyy\u201d &amp; \u201ca\u201c\u201db&quot;]" /></Sequence></Activity>', encoding="utf-8")
    p, _ = uipath2flow.convert_path(tmp_path)
    flow = next(iter(p["flows"].values()))
    assert flow["locals"]["Yy"] == {"type": "string", "init": "ab"}
    assert flow["body"][-1]["message"] == {"op": "concat", "args": ["yy", 'a"b']}


@pytest.mark.parametrize("q", ["\u201c", "\uff02"])
def test_uipath_raw_bracket_attribute_reads_curly_quotes(tmp_path, q):
    # 生の [...] を読む属性も全角の引用符を区切りにする(知見442 のレビュー。前は固定のパスになっていた)
    p, _ = _ui(tmp_path, f'<ui:ExcelApplicationScope WorkbookPath="[&quot;a{q} &amp; srv &amp; {q}.xlsx&quot;]">'
                         '<ui:ExcelApplicationScope.Body><ActivityAction><Sequence /></ActivityAction>'
                         '</ui:ExcelApplicationScope.Body></ui:ExcelApplicationScope>')
    text = json.dumps(p, ensure_ascii=False)
    assert '"workbookPath": {"op": "concat"' in text and q not in text


def test_uipath_retry_scope_omitted_options_use_uipath_defaults(tmp_path):
    # 知見403: UiPath.System.Activities の RetryScope は省略時 3 回・5 秒
    p, r = _ui(tmp_path, '<ui:RetryScope><ui:RetryScope.ActivityBody><ActivityAction><Sequence>'
                         '<ui:LogMessage Level="Info" Message="[&quot;x&quot;]" /></Sequence></ActivityAction>'
                         '</ui:RetryScope.ActivityBody></ui:RetryScope>')
    st = next(s for f in p["flows"].values() for s in walk_statements(f["body"]) if s["kind"] == "retry")
    assert (st["max"], st["delayMs"]) == (3, 5000)
    assert {a["value"] for a in r["assumptions"] if a["code"] == "uipath-default"} == {3, 5000}


@pytest.mark.parametrize("props", [
    '<ui:RetryScope.NumberOfRetries><InArgument><CSharpValue>in_Config["n"]</CSharpValue></InArgument></ui:RetryScope.NumberOfRetries>',
    '', ])
def test_uipath_retry_scope_unreadable_option_or_continue_on_error_is_unsupported(tmp_path, props):
    # 知見403: 読めない要素の形を省略と取り違えない。ContinueOnError True は最後の例外を捨てる(未対応)
    attrs = '' if props else ' ContinueOnError="True"'
    p, r = _ui(tmp_path, f'<ui:RetryScope{attrs}>{props}<ui:RetryScope.ActivityBody><ActivityAction><Sequence>'
                         '<ui:LogMessage Level="Info" Message="[&quot;x&quot;]" /></Sequence></ActivityAction>'
                         '</ui:RetryScope.ActivityBody></ui:RetryScope>')
    assert not any(s["kind"] == "retry" for f in p["flows"].values() for s in walk_statements(f["body"]))
    assert any(i["status"] == "unsupported" and "RetryScope with" in i["reason"] for i in r["items"])


def test_uipath_retry_scope_defaults_are_unsupported_when_project_activity_settings_mention_it(tmp_path):
    # 知見403: .settings の活動設定が既定値を上書きしうる
    (tmp_path / ".settings").mkdir()
    (tmp_path / ".settings" / "x.json").write_text('{"RetryScope.NumberOfRetries": 10}', encoding="utf-8")
    _, r = _ui(tmp_path, '<ui:RetryScope RetryInterval="00:00:01"><ui:RetryScope.ActivityBody><ActivityAction><Sequence>'
                         '<ui:LogMessage Level="Info" Message="[&quot;x&quot;]" /></Sequence></ActivityAction>'
                         '</ui:RetryScope.ActivityBody></ui:RetryScope>')
    assert any(i["status"] == "unsupported" and ".settings" in i["reason"] for i in r["items"])
    (tmp_path / "project.json").write_text('{"main": "Main.xaml"}', encoding="utf-8")
    _, r = uipath2flow.convert_path(tmp_path / "Main.xaml")  # ファイルを渡しても project.json の親の .settings を見る
    assert any(i["status"] == "unsupported" and ".settings" in i["reason"] for i in r["items"])


def test_uipath_excel_scope_child_sheet_name_expression(tmp_path):
    # 知見445: スコープの中の活動の SheetName は生の文字列で持つが、`[式]` は VB の式として渡す。
    (tmp_path / "Main.xaml").write_text(
        f'<Activity x:Class="Main" {_UI_NS}><Sequence><Sequence.Variables>'
        '<Variable x:TypeArguments="x:String" Name="s" /></Sequence.Variables>'
        '<ui:ExcelApplicationScope WorkbookPath="a.xlsx"><ui:ExcelApplicationScope.Body>'
        '<ActivityAction x:TypeArguments="ui:WorkbookApplication"><ActivityAction.Argument>'
        '<DelegateInArgument x:TypeArguments="ui:WorkbookApplication" Name="ExcelWorkbookScope" />'
        '</ActivityAction.Argument><ui:ExcelWriteCell Cell="A1" SheetName="[s]" Text="hi" />'
        '</ActivityAction></ui:ExcelApplicationScope.Body></ui:ExcelApplicationScope></Sequence></Activity>',
        encoding="utf-8")
    p, _ = uipath2flow.convert_path(tmp_path)
    call = p["flows"]["Main"]["body"][0]["body"][0]
    assert call["args"]["sheetName"] == {"var": "s"}
    assert call["args"]["cell"] == "A1"
    (tmp_path / "Main.xaml").write_text((tmp_path / "Main.xaml").read_text().replace('"[s]"', '"%[s]"'))
    p, _ = uipath2flow.convert_path(tmp_path)
    assert p["flows"]["Main"]["body"][0]["body"][0]["args"]["sheetName"] == "[s]"


def test_uipath_legacy_if_else_if_is_unsupported(tmp_path):
    """知見464: 旧版の IfElseIf は条件を先に全部評価するので、flow の if の連鎖にしない(レビュー)。"""
    _, r = _ui(tmp_path, '<ui:IfElseIf />')
    assert [i["status"] for i in r["items"] if "IfElseIf" in json.dumps(i)] == ["unsupported"]


_SWITCH_WITH_DEFAULT = (
    '<Switch x:TypeArguments="x:String" Expression="[srv]"><Switch.Default><WriteLine Text="d" /></Switch.Default>'
    '<WriteLine x:Key="a" Text="A" /></Switch>'
)
_FLOW_SWITCH_WITH_DEFAULT = (
    '<Flowchart><Flowchart.StartNode><FlowSwitch x:TypeArguments="x:String" x:Name="__ReferenceID0" Expression="[srv]">'
    '<FlowSwitch.Default><FlowStep x:Name="__ReferenceID1"><WriteLine Text="d" /></FlowStep></FlowSwitch.Default>'
    '<FlowStep x:Key="a" x:Name="__ReferenceID2"><WriteLine Text="A" /></FlowStep></FlowSwitch></Flowchart.StartNode>'
    '<x:Reference>__ReferenceID0</x:Reference><x:Reference>__ReferenceID1</x:Reference>'
    '<x:Reference>__ReferenceID2</x:Reference></Flowchart>'
)


@pytest.mark.parametrize("activity", [_SWITCH_WITH_DEFAULT, _FLOW_SWITCH_WITH_DEFAULT])
def test_uipath_switch_default_is_the_last_else(tmp_path, activity):
    """パーサーは Default を先頭に置くが、case を捨てずに Default を最後の else にする(知見473)。"""
    p, _ = _ui(tmp_path, activity)
    text = json.dumps(p["flows"]["Main"]["body"])
    assert '"message": "A"' in text
    assert text.index('"message": "A"') < text.index('"message": "d"')


@pytest.mark.parametrize("activity", [_SWITCH_WITH_DEFAULT, _FLOW_SWITCH_WITH_DEFAULT])
def test_uipath_switch_on_a_string_keeps_nothing_apart_from_empty(tmp_path, activity):
    """知見502: Switch・FlowSwitch は CoreWF の NullKeyDictionary を引くので Nothing と "" を区別する
    (`=` の CompareString と違う)。case の条件は coalesce で包まない。"""
    p, _ = _ui(tmp_path, activity)
    text = json.dumps(p["flows"]["Main"]["body"])
    assert '"op": "eq", "args": [{"var": "srv"}, "a"]' in text
    assert "coalesce" not in text


def test_uipath_flowchart_nodes_without_x_name_are_converted(tmp_path):
    """x:Name の無い入れ子のフローノードも変換し、空の本体を converted と報告しない。"""
    activity = (
        '<Flowchart><Flowchart.StartNode><FlowStep><WriteLine Text="a" /><FlowStep.Next>'
        '<FlowSwitch x:TypeArguments="x:String" Expression="[srv]">'
        '<FlowSwitch.Default><FlowStep><WriteLine Text="d" /></FlowStep></FlowSwitch.Default>'
        '<FlowStep x:Key="k"><WriteLine Text="k" /></FlowStep></FlowSwitch>'
        '</FlowStep.Next></FlowStep></Flowchart.StartNode></Flowchart>'
    )
    p, _ = _ui(tmp_path, activity)
    text = json.dumps(p["flows"]["Main"]["body"])
    assert text.index('"message": "a"') < text.index('"message": "k"') < text.index('"message": "d"')


@pytest.mark.parametrize(("activity", "reason"), [
    ('<Flowchart><FlowStep x:Name="s"><WriteLine Text="a" /></FlowStep></Flowchart>', "no StartNode"),
    (('<Flowchart><Flowchart.StartNode><FlowStep x:Name="s" Next="{x:Reference nope}"><WriteLine Text="a" />'
      '</FlowStep></Flowchart.StartNode></Flowchart>'), "'nope'"),
    (('<Flowchart><Flowchart.StartNode><FlowStep x:Name="s"><WriteLine Text="a" /><FlowStep.Next>'
      '<Sequence /></FlowStep.Next></FlowStep></Flowchart.StartNode></Flowchart>'), "Sequence"),
])
def test_uipath_unresolved_flowchart_nodes_are_unsupported(tmp_path, activity, reason):
    """知見482: 解決できないフローノードを、フローチャートの終わりとして converted にしない。"""
    _, r = _ui(tmp_path, activity)
    assert any(i["status"] == "unsupported" and "Flowchart" in i["reason"] and reason in i["reason"] for i in r["items"])


@pytest.mark.parametrize("activity", [
    # Int32 の変数: .NET は CType(…, String) で "5" にするが、if の連鎖の eq は型を変換しない
    ('<Sequence><Sequence.Variables><Variable x:TypeArguments="x:Int32" Name="n" /></Sequence.Variables>'
     '<Switch x:TypeArguments="x:String" Expression="[n]"><WriteLine x:Key="5" Text="A" /></Switch></Sequence>'),
    '<Switch x:TypeArguments="x:String" Expression="[srv]"><WriteLine x:Key="{x:Null}" Text="A" /></Switch>',
    '<Switch x:TypeArguments="x:String" Expression="[srv.Trim]"><WriteLine x:Key="a" Text="A" /></Switch>',
])
def test_uipath_switch_unconfirmed_forms_are_unsupported(tmp_path, activity):
    """知見473: Switch は式を 1 度だけ T の値にして辞書を引く。if の連鎖で同じにならない形は変換しない。"""
    _, r = _ui(tmp_path, activity)
    assert any(i["status"] == "unsupported" and "Switch" in i["reason"] for i in r["items"])


def test_uipath_classic_set_value_with_unconfirmed_options_is_unsupported(tmp_path):
    """知見483: 既定でない Classic の設定を持つ Set Text は変換しない。"""
    target = ("<ui:SetValue.Target><ui:Target Selector=\"&lt;wnd cls='Edit' /&gt;\" /></ui:SetValue.Target>")
    _, r = _ui(tmp_path, f'<ui:SetValue Text="[srv]">{target}</ui:SetValue>')
    assert [i["status"] for i in r["items"] if i["action"] == "SetValue"] == ["approximated"]
    _, r = _ui(tmp_path, f'<ui:SetValue AlterIfDisabled="True" Text="[srv]">{target}</ui:SetValue>')
    assert [(i["status"], i["reason"]) for i in r["items"] if i["action"] == "SetValue"] == [
        ("unsupported", "Set Text with unconfirmed Classic options (AlterIfDisabled)")
    ]


@pytest.mark.parametrize("ty, flow_type", [("s:String[]", "list<string>"), ("sd:DataRow[]", "list<record>"),
                                           ("si:FileInfo[]", "list<any>")])
def test_uipath_array_variable_is_a_list(tmp_path, ty, flow_type):
    """一次元の配列は Split・配列リテラルの結果と同じ list。Count・Count() は要素数。"""
    assert uipath2flow.map_type(ty) == (flow_type, "list")
    p, r = _ui(tmp_path, f'<Sequence><Sequence.Variables><Variable x:TypeArguments="{ty}" Name="a" /></Sequence.Variables>'
                         '<If Condition="[a.Count = a.Count()]"><If.Then><WriteLine Text="A" /></If.Then></If></Sequence>')
    assert [i["status"] for i in r["items"] if i["action"] == "If"] == ["converted"]
    assert json.dumps(p).count('"list.count"') == 2


@pytest.mark.parametrize("ty", ["s:String[,]", "s:String[][]", "s:String", "s:Byte[]"])
def test_uipath_multidimensional_or_jagged_array_is_not_a_list(tmp_path, ty):
    assert uipath2flow.map_type(ty)[1] != "list"


def test_uipath_missing_condition_says_when_the_workflow_is_csharp(tmp_path):
    """C# の式は読まないので条件は無い。その理由を言う(uipath_xaml_findings の知見129)。VB の条件の無い If は今までどおり。"""
    cs = ('<If><If.Condition><InArgument x:TypeArguments="x:Boolean"><CSharpValue x:TypeArguments="x:Boolean">'
          'srv == pw</CSharpValue></InArgument></If.Condition><If.Then><WriteLine Text="A" /></If.Then></If>')
    _, r = _ui(tmp_path, cs)
    assert [i["reason"] for i in r["items"] if i["action"] == "If"] == [
        "missing condition (the workflow writes expressions in C#, which the converter does not read)"]
    _, r = _ui(tmp_path, '<If><If.Then><WriteLine Text="A" /></If.Then></If>')
    assert [i["reason"] for i in r["items"] if i["action"] == "If"] == ["missing condition"]


_CS_MSG = ('<InArgument x:TypeArguments="x:Object"><CSharpValue x:TypeArguments="x:Object">"a" + srv</CSharpValue>'
           '</InArgument>')


@pytest.mark.parametrize("activity", [
    f'<ui:LogMessage Level="Info"><ui:LogMessage.Message>{_CS_MSG}</ui:LogMessage.Message></ui:LogMessage>',
    f'<TerminateWorkflow><TerminateWorkflow.Reason>{_CS_MSG}</TerminateWorkflow.Reason></TerminateWorkflow>',
    ('<ui:ForEach x:TypeArguments="x:String"><ui:ForEach.Body><ActivityAction x:TypeArguments="x:Object">'
     '<ActivityAction.Argument><DelegateInArgument x:TypeArguments="x:Object" Name="item" /></ActivityAction.Argument>'
     '<WriteLine Text="A" /></ActivityAction></ui:ForEach.Body><ui:ForEach.Values><InArgument '
     'x:TypeArguments="scg:IEnumerable(x:String)"><CSharpValue x:TypeArguments="scg:IEnumerable(x:String)">'
     'new[] { srv }</CSharpValue></InArgument></ui:ForEach.Values></ui:ForEach>'),
])
def test_uipath_unread_csharp_value_is_not_null(tmp_path, activity):
    """C# のワークフローではパーサーが読めない式を None にする(知見129)。null や省略として変換しない(知見491)。"""
    p, r = _ui(tmp_path, activity)
    assert [i["reason"] for i in r["items"] if i["status"] == "unsupported" and i["path"] == "Main/root/body/0"] == [
        "value missing or written in C# (the workflow writes expressions in C#, which the converter does not read)"]
    assert not any(s["kind"] in ("log", "stop", "forEach") for f in p["flows"].values() for s in walk_statements(f["body"]))


def test_uipath_unset_value_in_vb_workflow_is_still_absent(tmp_path):
    p, _ = _ui(tmp_path, '<TerminateWorkflow />')
    assert [s["kind"] for f in p["flows"].values() for s in walk_statements(f["body"])] == ["stop"]


def test_uipath_csharp_generic_call_says_which_arguments_are_left_out(tmp_path):
    _, r = _ui(tmp_path, f'<ui:LogMessage Level="Info" Message="[&quot;x&quot;]" /><ui:CopyFile Overwrite="True">'
                         f'<ui:CopyFile.Path>{_CS_MSG}</ui:CopyFile.Path></ui:CopyFile>'
                         '<If><If.Condition><InArgument x:TypeArguments="x:Boolean"><CSharpValue x:TypeArguments="x:Boolean">'
                         'srv == pw</CSharpValue></InArgument></If.Condition></If>')
    it = next(i for i in r["items"] if i["action"] == "CopyFile")
    assert it["status"] == "approximated"
    assert any(n.startswith("arguments that are unset or written in C# are left out") and "path" in n.split(": ")[-1]
               for n in it["notes"])


@pytest.mark.parametrize("activity, reason", [
    # パーサーは読めない path を "" にする
    (('<ui:ExcelApplicationScope><ui:ExcelApplicationScope.WorkbookPath><InArgument x:TypeArguments="x:String">'
      '<CSharpValue x:TypeArguments="x:String">srv + ".xlsx"</CSharpValue></InArgument></ui:ExcelApplicationScope.WorkbookPath>'
      '<ui:ExcelApplicationScope.Body><ActivityAction><Sequence /></ActivityAction></ui:ExcelApplicationScope.Body>'
      '</ui:ExcelApplicationScope>'), "workbookPath not captured"),
    # 出力の欄が C# なら結果を捨てない
    (('<ui:ReadTextFile FileName="a.txt"><ui:ReadTextFile.Content><OutArgument x:TypeArguments="x:String">'
      '<CSharpReference x:TypeArguments="x:String">srv</CSharpReference></OutArgument></ui:ReadTextFile.Content>'
      '</ui:ReadTextFile>'), "argument content (taken as a result) missing or written in C#"),
    # 要素が C# の list の引数は要素が落ちている
    (('<ui:FilterDataTable DataTable="[srv]" OutputDataTable="[pw]" SelectColumnsMode="Keep"><ui:FilterDataTable.SelectColumns>'
      '<scg:List xmlns:scg="clr-namespace:System.Collections.Generic;assembly=mscorlib" x:TypeArguments="InArgument">'
      '<InArgument x:TypeArguments="x:String"><CSharpValue x:TypeArguments="x:String">"Status"</CSharpValue></InArgument>'
      '</scg:List></ui:FilterDataTable.SelectColumns></ui:FilterDataTable>'), "argument "),
])
def test_uipath_csharp_results_and_lists_are_unsupported(tmp_path, activity, reason):
    _, r = _ui(tmp_path, activity)
    assert [i["reason"][:len(reason)] for i in r["items"] if i["path"] == "Main/root/body/0"] == [reason]


def test_uipath_unreadable_variable_default_is_not_a_string(tmp_path):
    """C# の既定値の本文を文字列の既定値にしない(知見491)。"""
    p, r = _ui(tmp_path, '<Sequence><Sequence.Variables><Variable x:TypeArguments="x:Object" Name="t"><Variable.Default>'
                         '<CSharpValue x:TypeArguments="x:Object">null</CSharpValue></Variable.Default></Variable>'
                         '</Sequence.Variables><WriteLine Text="A" /></Sequence>')
    assert '"null"' not in json.dumps(p)
    assert any(i["action"] == "Variable.Default" and i["status"] == "unsupported" for i in r["items"])


def test_uipath_terminate_workflow_with_exception_is_unsupported(tmp_path):
    _, r = _ui(tmp_path, '<TerminateWorkflow Exception="[New Exception(&quot;boom&quot;)]" />')
    assert [i["status"] for i in r["items"] if i["action"] == "TerminateWorkflow"] == ["unsupported"]


def _index_if(ty, cond):
    return (f'<Sequence><Sequence.Variables><Variable x:TypeArguments="{ty}" Name="a" /></Sequence.Variables>'
            f'<If Condition="[{cond}]"><If.Then><WriteLine Text="A" /></If.Then></If></Sequence>')


@pytest.mark.parametrize("ty", ["s:String[]", "scg:List(x:String)"])
def test_uipath_list_index_is_list_item(tmp_path, ty):
    """知見492: 配列・List の添字は list.item。範囲外は flow の IndexOutOfRange(.NET も例外)。要素の型は宣言から。"""
    p, r = _ui(tmp_path, _index_if(ty, "a(0).Length = 1"))
    assert [i["status"] for i in r["items"] if i["action"] == "If"] == ["converted"]
    cond = next(s for f in p["flows"].values() for s in walk_statements(f["body"]) if s["kind"] == "if")["cond"]
    assert cond["args"][0] == {"op": "text.length", "args": [
        {"op": "list.item", "args": [{"var": "a"}, {"$int": "0"}]}]}


def test_uipath_datarow_column_name_is_record_get(tmp_path):
    p, r = _ui(tmp_path, _index_if("sd:DataRow", 'a(&quot;Name&quot;).ToString = &quot;x&quot;'))
    it = next(i for i in r["items"] if i["action"] == "If")
    assert it["status"] == "approximated" and any("matched exactly" in n for n in it["notes"])
    assert '{"op": "record.get", "args": [{"var": "a"}, "Name"]}' in json.dumps(p)


@pytest.mark.parametrize("ty, cond, by_name", [
    ("sd:DataRow", 'a.Item(&quot;Name&quot;).ToString = &quot;x&quot;', True),
    ("sd:DataTable", 'a.Rows(0)(&quot;Name&quot;) Is Nothing', True),
    ("sd:DataTable", "a.Rows(0)(1) Is Nothing", False),
])
def test_uipath_datarow_cells_note_dbnull_and_column_case(tmp_path, ty, cond, by_name):
    """table.cell・row.Item も record.get と同じ食い違い(DBNull・列の名前の大文字小文字)を注記する。"""
    p, r = _ui(tmp_path, _index_if(ty, cond))
    it = next(i for i in r["items"] if i["action"] == "If")
    assert it["status"] == "approximated" and any("DBNull" in n for n in it["notes"])
    assert by_name == any("matched exactly" in n for n in it["notes"])
    head = '{"op": "record.get", "args": [{"var": "a"}, "Name"]}' if ty == "sd:DataRow" else '{"op": "table.cell", "args": [{"var": "a"}'
    assert head in json.dumps(p)


@pytest.mark.parametrize("ty, cond", [
    ("sd:DataRow", "a(0) Is Nothing"),           # 列の番号: record の欄の並びは確かめていない
    ("x:String", 'a(0) = &quot;x&quot;'),       # String の Chars
    ("s:String[]", 'a(&quot;0&quot;) = &quot;x&quot;'),
    ("x:Object", "a(0) Is Nothing"),
])
def test_uipath_other_indexers_are_unsupported(tmp_path, ty, cond):
    _, r = _ui(tmp_path, _index_if(ty, cond))
    assert [i["status"] for i in r["items"] if i["action"] == "If"] == ["unsupported"]


@pytest.mark.parametrize("ty, cond", [("scg:List(x:Int32)", "a(0) + 1 = 2"), ("s:Double[]", "a(0) + 1 = 2")])
def test_uipath_list_item_has_the_element_type(tmp_path, ty, cond):
    """知見492: 要素の型は宣言から。Double は decimal で、その前提を記録する。"""
    _, r = _ui(tmp_path, _index_if(ty, cond))
    assert [i["status"] for i in r["items"] if i["action"] == "If"] == ["approximated" if "Double" in ty else "converted"]
    assert ("Double" in ty) == any(a["code"] == "double-as-decimal" for a in r["assumptions"])


@pytest.mark.parametrize("conv", ["CDbl", "CInt"])
def test_uipath_numeric_conversion_of_a_datarow_cell_is_unsupported(tmp_path, conv):
    """DataRow のセルは型が分からない(文字列なら VB は解析する)。"""
    _, r = _ui(tmp_path, _index_if("sd:DataRow", f'{conv}(a(&quot;n&quot;)) = 1'))
    assert [i["reason"] for i in r["items"] if i["action"] == "If"] == [f"{conv} of a value of type any"]


@pytest.mark.parametrize("target, value, ok", [
    ("x:Int32", "r(&quot;A&quot;)", False),       # セル(any): VB は文字列を解析・丸める
    ("x:String", "o", False),                      # Object: VB は CStr と同じ変換
    ("x:Int32", "d", False),                       # Decimal → Integer は VB で丸める
    ("x:Decimal", "n", True),                      # Integer → Decimal は広げる変換(expressions.md の int → decimal)
    ("x:Double", "n * 2", True),
    ("x:Byte", "n", False),                        # Int32 → Byte: VB は OverflowException
    ("x:Int32", "l + 1", False),                   # Int64 → Int32
    ("x:Single", "d", False),                      # Decimal → Single は精度を落とす
    ("x:Decimal", "db", False),                    # Double → Decimal は 15 桁に丸める
    ("x:Int64", "n", True),
    ("x:Int32", "Nothing", False),                 # VB の Integer の Nothing は 0
    ("x:String", "Nothing", True),
    ("x:Int32", "n + 1", True),
    ("x:Object", "n", True),
    ("x:String", "If(n = 1, &quot;a&quot;, Nothing)", True),   # Nothing の枝は String
    ("x:String", "If(n = 1, Nothing, Nothing)", True),
    ("x:Int32", "If(n = 1, 1, Nothing)", False),               # Integer の Nothing は 0(flow では null)
    ("x:String", "If(n = 1, &quot;a&quot;c, Nothing)", False),  # Char の Nothing は ChrW(0)
    ("x:String", "If(n = 1, (&quot;a&quot;c), Nothing)", False),
    ("x:String", "If(n = 1, If(n = 2, &quot;a&quot;c, &quot;b&quot;c), Nothing)", False),
    ("x:String", "IIf(n = 1, Nothing, &quot;a&quot;)", False),  # IIf は両方の枝を評価する
])
def test_uipath_assign_does_not_convert_implicitly(tmp_path, target, value, ok):
    """VB の Assign は値を変数の型へ暗黙に変換する。flow は値をそのまま入れるので、型の違う値は止める。"""
    (tmp_path / "Main.xaml").write_text(
        f'<Activity x:Class="Main" {_UI_NS} xmlns:sd="clr-namespace:System.Data;assembly=System.Data">'
        '<Sequence><Sequence.Variables><Variable x:TypeArguments="sd:DataRow" Name="r" />'
        '<Variable x:TypeArguments="x:Object" Name="o" /><Variable x:TypeArguments="x:Decimal" Name="d" />'
        '<Variable x:TypeArguments="x:Int64" Name="l" /><Variable x:TypeArguments="x:Double" Name="db" />'
        f'<Variable x:TypeArguments="x:Int32" Name="n" /><Variable x:TypeArguments="{target}" Name="v" />'
        '</Sequence.Variables>'
        f'<Assign><Assign.To><OutArgument x:TypeArguments="{target}">[v]</OutArgument></Assign.To>'
        f'<Assign.Value><InArgument x:TypeArguments="{target}">[{value}]</InArgument></Assign.Value></Assign>'
        '</Sequence></Activity>', encoding="utf-8")
    _, r = uipath2flow.convert_path(tmp_path)
    it = next(i for i in r["items"] if i["action"] == "Assign")
    assert (it["status"] != "unsupported") == ok, it
    if not ok:
        assert "converts it implicitly" in it["reason"] or "narrows it" in it["reason"]


def test_uipath_division_records_double_as_decimal(tmp_path):
    """VB の / は Double。flow の div は decimal で計算するので、その前提を記録する(1 回だけ)。"""
    _, r = _ui(tmp_path, _index_if("x:Int32", "a / 3 &gt; 1 AndAlso a / 2 &gt; 1"))
    assert [a["code"] for a in r["assumptions"]].count("double-as-decimal") == 1


def test_uipath_if_with_a_nothing_string_branch_is_approximated(tmp_path):
    """VB の比較は Nothing の String を "" と同じに扱う(If(False, "a", Nothing) = "" は True)。flow の eq(null, "") は false。"""
    (tmp_path / "Main.xaml").write_text(
        f'<Activity x:Class="Main" {_UI_NS}><Sequence><Sequence.Variables>'
        '<Variable x:TypeArguments="x:Int32" Name="n" /><Variable x:TypeArguments="x:String" Name="v" />'
        '</Sequence.Variables>'
        '<Assign><Assign.To><OutArgument x:TypeArguments="x:String">[v]</OutArgument></Assign.To>'
        '<Assign.Value><InArgument x:TypeArguments="x:String">[If(n = 1, &quot;a&quot;, Nothing)]</InArgument>'
        '</Assign.Value></Assign></Sequence></Activity>', encoding="utf-8")
    _, r = uipath2flow.convert_path(tmp_path)
    it = next(i for i in r["items"] if i["action"] == "Assign")
    assert it["status"] == "approximated", it



@pytest.mark.parametrize("value, status", [
    ("IIf(n = 1, v, &quot;a&quot;)", "converted"),
    ("IIf(n = 1, v.Trim(), &quot;a&quot;)", "approximated"),  # VB は v が Nothing なら n = 1 でなくても例外
    ("IIf(n = 1, v.ToString, &quot;a&quot;)", "approximated"),  # ドット付きの名前もメンバーの参照
    ("If(n = 1, v.Trim(), &quot;a&quot;)", "converted"),      # If は選んだ枝だけ評価する
])
def test_uipath_iif_evaluates_both_branches(tmp_path, value, status):
    """IIf は関数なので両方の枝を評価する。flow の cond は選んだ枝だけなので、失敗しうる枝があれば注記する。"""
    (tmp_path / "Main.xaml").write_text(
        f'<Activity x:Class="Main" {_UI_NS}><Sequence><Sequence.Variables>'
        '<Variable x:TypeArguments="x:Int32" Name="n" /><Variable x:TypeArguments="x:String" Name="v" />'
        '<Variable x:TypeArguments="x:String" Name="w" /></Sequence.Variables>'
        '<Assign><Assign.To><OutArgument x:TypeArguments="x:String">[w]</OutArgument></Assign.To>'
        f'<Assign.Value><InArgument x:TypeArguments="x:String">[{value}]</InArgument>'
        '</Assign.Value></Assign></Sequence></Activity>', encoding="utf-8")
    _, r = uipath2flow.convert_path(tmp_path)
    it = next(i for i in r["items"] if i["action"] == "Assign")
    assert it["status"] == status, it


@pytest.mark.parametrize("cond, expected", [
    ("v = &quot;&quot;", {"op": "eq", "args": [{"op": "coalesce", "args": [{"var": "v"}, ""]}, ""]}),
    ("v &lt; w", {"op": "lt", "args": [{"op": "coalesce", "args": [{"var": "v"}, ""]},
                                       {"op": "coalesce", "args": [{"var": "w"}, ""]}]}),
    ("v &lt;&gt; Nothing", {"op": "ne", "args": [{"op": "coalesce", "args": [{"var": "v"}, ""]}, ""]}),  # "" &lt;&gt; Nothing は False
    ("Nothing &gt;= v", {"op": "ge", "args": ["", {"op": "coalesce", "args": [{"var": "v"}, ""]}]}),
    # 両方の枝が Nothing の If は型が null でも "" に置き換えず、評価して coalesce で包む(VB では Object。遅延バインディングの
    # 比較も Nothing を "" とみなす、pwsh の ConditionalCompareObjectEqual で確認)
    ("If(v = w, Nothing, Nothing) = v", {"op": "eq", "args": [{"op": "coalesce", "args": [{"op": "cond", "args": [
        {"op": "eq", "args": [{"op": "coalesce", "args": [{"var": "v"}, ""]}, {"op": "coalesce", "args": [{"var": "w"}, ""]}]},
        None, None]}, ""]}, {"op": "coalesce", "args": [{"var": "v"}, ""]}]}),
])
def test_uipath_string_comparison_treats_nothing_as_empty(tmp_path, cond, expected):
    """VB の String の比較(Operators.CompareString)は Nothing を "" とみなす。変数は coalesce で包み、リテラルは包まない。"""
    p, r = _ui(tmp_path, '<Sequence><Sequence.Variables><Variable x:TypeArguments="x:String" Name="v" />'
                         '<Variable x:TypeArguments="x:String" Name="w" /></Sequence.Variables>'
                         f'<If Condition="[{cond}]"><If.Then><WriteLine Text="A" /></If.Then></If></Sequence>')
    assert [i["status"] for i in r["items"] if i["action"] == "If"] == ["converted"]
    assert json.dumps(expected) in json.dumps(p)


@pytest.mark.parametrize("ty, cond, expected, status", [
    # 全部 Nothing の If は捨てずに評価する。VB では Object の遅延バインディングの比較で、Nothing を相手の型の既定値と
    # みなす(pwsh の ConditionalCompareObjectEqual・Less で確認)
    ("x:Int32", "If(v = 1, Nothing, Nothing) = v", {"op": "eq", "args": [{"op": "coalesce", "args": [{"op": "cond", "args": [
        {"op": "eq", "args": [{"var": "v"}, {"$int": "1"}]}, None, None]}, {"$int": "0"}]}, {"var": "v"}]}, "converted"),
    ("x:Boolean", "v &lt;&gt; If(v, Nothing, Nothing)", {"op": "ne", "args": [{"var": "v"}, {"op": "coalesce", "args": [
        {"op": "cond", "args": [{"var": "v"}, None, None]}, False]}]}, "converted"),
    ("x:Int32", "v &lt; Nothing", {"op": "lt", "args": [{"var": "v"}, {"$int": "0"}]}, "converted"),  # Integer の Nothing は 0
    # Boolean の大小は VB では True=-1 で True < False。flow の lt は bool を受けないので論理式に
    ("x:Boolean", "v &lt; Nothing", {"op": "cond", "args": [{"var": "v"}, {"op": "not", "args": [False]}, {"op": "and", "args": [False, False]}]}, "converted"),
    ("x:Boolean", "v &lt;= True", {"op": "cond", "args": [{"var": "v"}, {"op": "or", "args": [True, True]}, {"op": "not", "args": [True]}]}, "converted"),
    ("x:Boolean", "Nothing &gt;= v", {"op": "cond", "args": [False, {"op": "and", "args": [{"var": "v"}, True]}, {"op": "or", "args": [{"var": "v"}, True]}]}, "converted"),
    # 型が null の式は False として比べる(dotnet の VB で確認)
    ("x:Boolean", "If(v, Nothing, Nothing) &gt; v", {"op": "cond", "args": [{"op": "coalesce", "args": [{"op": "cond", "args": [{"var": "v"}, None, None]}, False]}, {"op": "and", "args": [{"var": "v"}, False]}, {"op": "and", "args": [{"var": "v"}, True]}]}, "converted"),
    ("x:Int32", "(Not v) &lt; (Not v)", {"op": "not", "args": [{"var": "v"}]}, "approximated"),  # Integer の Not はビットごと
    ("x:Int32", "v = Nothing", {"op": "eq", "args": [{"var": "v"}, {"$int": "0"}]}, "converted"),  # Integer の Nothing は 0
    ("x:Boolean", "Nothing &lt;&gt; v", {"op": "ne", "args": [False, {"var": "v"}]}, "converted"),
    ("x:Decimal", "v = Nothing", {"op": "eq", "args": [{"var": "v"}, {"$int": "0"}]}, "converted"),
    ("x:Double", "v &lt;&gt; Nothing", {"op": "ne", "args": [{"var": "v"}, {"$int": "0"}]}, "converted"),
    ("x:Object", "v = Nothing", {"op": "isNull", "args": [{"var": "v"}]}, "approximated"),  # "" や 0 とも等しい
    ("x:DateTime", "If(v = v, Nothing, Nothing) = v", {"op": "eq", "args": [{"op": "cond", "args": [
        {"op": "eq", "args": [{"var": "v"}, {"var": "v"}]}, None, None]}, {"var": "v"}]}, "approximated"),  # MinValue と等しい
    ("x:Object", "v Is Nothing", {"op": "isNull", "args": [{"var": "v"}]}, "converted"),
])
def test_uipath_equals_nothing_uses_the_default_value(tmp_path, ty, cond, expected, status):
    """VB の `= Nothing` は Nothing を型の既定値にして比べる(Is Nothing は参照の比較)。"""
    p, r = _ui(tmp_path, f'<Sequence><Sequence.Variables><Variable x:TypeArguments="{ty}" Name="v" /></Sequence.Variables>'
                         f'<If Condition="[{cond}]"><If.Then><WriteLine Text="A" /></If.Then></If></Sequence>')
    assert [i["status"] for i in r["items"] if i["action"] == "If"] == [status]
    assert json.dumps(expected) in json.dumps(p)


# dotnet の VB(静的な Boolean の a < b など)の出力。True は -1 として比べる
_VB_BOOL_ORDER = {"&lt;": "FTFF", "&gt;": "FFTF", "&lt;=": "TTFT", "&gt;=": "TFTT"}  # (a, b) = TT, TF, FT, FF


@pytest.mark.parametrize("o", list(_VB_BOOL_ORDER))
def test_uipath_boolean_ordering_runs_like_vb(tmp_path, o):
    from truestep_pywinauto.runner import expr
    from truestep_pywinauto.runner.errors import FlowError
    p, r = _ui(tmp_path, '<Sequence><Sequence.Variables><Variable x:TypeArguments="x:Boolean" Name="a" />'
                         '<Variable x:TypeArguments="x:Boolean" Name="b" /></Sequence.Variables>'
                         f'<If Condition="[a {o} b]"><If.Then><WriteLine Text="A" /></If.Then></If></Sequence>')
    assert [i["status"] for i in r["items"] if i["action"] == "If"] == ["converted"]
    cond = next(s for f in p["flows"].values() for s in walk_statements(f["body"]) if s["kind"] == "if")["cond"]
    got = "".join("T" if expr.ev(cond, {"a": a, "b": b}) else "F" for a in (True, False) for b in (True, False))
    assert got == _VB_BOOL_ORDER[o]
    for a in (True, False):  # VB は両辺を評価する: 右辺の失敗を短絡で隠さない
        with pytest.raises(FlowError):
            expr.ev(cond, {"a": a})

@pytest.mark.parametrize("ptype, arg, ok", [
    ("InArgument(x:Int32)", '<InArgument x:TypeArguments="x:Int32" x:Key="p">10</InArgument>', True),
    ("InArgument(x:Int32)", '<InArgument x:TypeArguments="x:Int32" x:Key="p">[Nothing]</InArgument>', False),  # Integer の Nothing は 0
    ("InArgument(x:String)", '<InArgument x:TypeArguments="x:String" x:Key="p">[n]</InArgument>', False),
    ("InArgument(x:String)", '<InArgument x:TypeArguments="x:String" x:Key="p">[Nothing]</InArgument>', True),
    ("InArgument(x:Decimal)", '<InArgument x:TypeArguments="x:Decimal" x:Key="p">[n]</InArgument>', True),
    ("InArgument(x:Object)", '<InArgument x:TypeArguments="x:Object" x:Key="p">\n  <CSharpValue x:TypeArguments="x:Object">n</CSharpValue>\n</InArgument>', False),
    ("OutArgument(x:Int32)", '<OutArgument x:TypeArguments="x:Int32" x:Key="p">[s]</OutArgument>', False),
    ("OutArgument(x:Int32)", '<OutArgument x:TypeArguments="x:Int32" x:Key="p">[n]</OutArgument>', True),
    ("OutArgument(x:Int32)", '<OutArgument x:TypeArguments="x:Int32" x:Key="p">[d]</OutArgument>', False),  # Out は同じ型だけ
    ("InArgument(x:Int32)", '<InArgument x:TypeArguments="x:Object" x:Key="p">10</InArgument>', False),  # 型が違う
    ("InArgument(x:Decimal)", '<InArgument x:TypeArguments="x:Double" x:Key="p">1.5</InArgument>', False),
    ("InArgument(x:Int32)", '<InArgument x:TypeArguments="x:String" x:Key="p">10</InArgument>', False),
    ("InArgument(x:String)", '<InArgument x:TypeArguments="x:String" x:Key="p" />', False),  # 束ねていない(呼ばれる側の既定値)
    ("InArgument(x:String)", ('<InArgument x:TypeArguments="x:String" x:Key="p"><VisualBasicValue '
                              'x:TypeArguments="x:String" ExpressionText="s.Trim" /></InArgument>'), True),  # 子要素の式も読む
    ("InArgument(x:Int32)", ('<InArgument x:TypeArguments="x:Int32" x:Key="p"><Literal '
                             'x:TypeArguments="x:Int32" Value="10" /></InArgument>'), True),
    ("InArgument(x:Int32)", ('<InArgument x:TypeArguments="x:String" x:Key="p"><Literal '
                             'x:TypeArguments="x:String" Value="10" /></InArgument>'), False),  # リテラルの型で読む
    ("OutArgument(x:Int32)", ('<OutArgument x:TypeArguments="x:Int32" x:Key="p"><VisualBasicReference '
                              'x:TypeArguments="x:Int32" ExpressionText="n" /></OutArgument>'), True),
    ("InArgument(x:String)", ('<InArgument x:TypeArguments="x:String" x:Key="p"><Literal '
                              'x:TypeArguments="x:String" Value="" /></InArgument>'), True),  # 空の文字列を束ねる
    ("InArgument(x:String)", ('<InArgument x:TypeArguments="x:String" x:Key="p"><Literal '
                              'x:TypeArguments="x:String" Value="{}" /></InArgument>'), True),  # エスケープの後ろが空
    ("InArgument(x:String)", ('<InArgument x:TypeArguments="x:String" x:Key="p"><Literal '
                              'x:TypeArguments="x:String" /></InArgument>'), False),  # Value の無いリテラルは Nothing
    ("InArgument(x:String)", ('<InArgument x:TypeArguments="x:String" x:Key="p"><Literal '
                              'x:TypeArguments="x:String" Value="{x:Null}" /></InArgument>'), False),  # マークアップ拡張は読まない
])
def test_uipath_invoke_arguments_do_not_convert_implicitly(tmp_path, ptype, arg, ok):
    """Invoke Workflow File の引数も Assign と同じく VB の暗黙の変換を止める。リテラルは引数の型で読む。"""
    (tmp_path / "Main.xaml").write_text(
        f'<Activity x:Class="Main" {_UI_NS}><Sequence><Sequence.Variables>'
        '<Variable x:TypeArguments="x:Int32" Name="n" /><Variable x:TypeArguments="x:String" Name="s" />'
        '<Variable x:TypeArguments="x:Decimal" Name="d" />'
        '</Sequence.Variables><ui:InvokeWorkflowFile WorkflowFileName="Sub.xaml"><ui:InvokeWorkflowFile.Arguments>'
        f'{arg}</ui:InvokeWorkflowFile.Arguments></ui:InvokeWorkflowFile></Sequence></Activity>', encoding="utf-8")
    (tmp_path / "Sub.xaml").write_text(
        f'<Activity x:Class="Sub" {_UI_NS}><x:Members><x:Property Name="p" Type="{ptype}" /></x:Members>'
        '<Sequence /></Activity>', encoding="utf-8")
    program, r = uipath2flow.convert_path(tmp_path)
    it = next(i for i in r["items"] if i["action"] == "InvokeWorkflowFile")
    assert (it["status"] != "unsupported") == ok, it
    if ok and (arg.endswith('"x:Int32" x:Key="p">10</InArgument>') or 'Value="10"' in arg):  # 宣言の型で読む
        call, = program["flows"]["Main"]["body"]
        assert call["args"] == {"p": uipath2flow.lit_int(10)}


@pytest.mark.parametrize("value, status", [("Nothing", "unsupported"), ("(Nothing)", "unsupported"), ("s", "approximated"),
                                           ("&quot;a&quot; &amp; s", "converted")])
def test_uipath_invoke_nothing_uses_the_callee_default(tmp_path, value, status):
    """知見350: Nothing を渡すと UiPath は呼ばれる側の既定値を使う。flow は既定値を読まないので止める(変数は注記)。"""
    (tmp_path / "Main.xaml").write_text(
        f'<Activity x:Class="Main" {_UI_NS}><Sequence><Sequence.Variables><Variable x:TypeArguments="x:String" Name="s" />'
        '</Sequence.Variables><ui:InvokeWorkflowFile WorkflowFileName="Sub.xaml">'
        f'<ui:InvokeWorkflowFile.Arguments><InArgument x:TypeArguments="x:String" x:Key="p">[{value}]</InArgument>'
        '</ui:InvokeWorkflowFile.Arguments></ui:InvokeWorkflowFile></Sequence></Activity>', encoding="utf-8")
    (tmp_path / "Sub.xaml").write_text(
        f'<Activity x:Class="Sub" this:Sub.p="abc" xmlns:this="clr-namespace:" {_UI_NS}>'
        '<x:Members><x:Property Name="p" Type="InArgument(x:String)" /></x:Members><Sequence /></Activity>', encoding="utf-8")
    _, r = uipath2flow.convert_path(tmp_path)
    it = next(i for i in r["items"] if i["action"] == "InvokeWorkflowFile")
    assert it["status"] == status, it


@pytest.mark.parametrize("ptype, default, expected", [
    ("InArgument(x:Int32)", "", {"p": uipath2flow.lit_int(0)}),  # 値型は型の既定値(flow の null ではない)
    ("InArgument(x:Boolean)", "", {"p": False}),
    ("InArgument(x:String)", "", {"p": None}),
    ("InOutArgument(x:Int32)", "", {"p": uipath2flow.lit_int(0)}),
    ("OutArgument(x:Int32)", "", {}),
    ("InArgument(x:String)", ' this:Sub.p="abc"', None),  # 呼ばれる側の既定値は読まない
    ("InArgument(x:Int32)", ' this:Sub.p="[1 + 2]"', None),
    ("InArgument(x:Object)", "", {"p": None}),
    ("InArgument(scg:Dictionary(x:String, x:Object))", "", {"p": None}),  # 参照型は Nothing
    ("InArgument(s:DateTime)", "", None),  # 既定値は DateTime.MinValue(知見352)。flow の any では null になる
    ("InArgument(s:TimeSpan)", "", None),
    ("InArgument(sd:Image)", "", {"p": None}),  # System.Drawing.Image はクラス
    ("InArgument(ui:Image)", "", {"p": None}),  # UiPath.Core.Image もクラス
    ("InArgument(ui:Browser)", "", {"p": None}),
    ("InArgument(du:ExtractionResult)", "", {"p": None}),  # clr-namespace でない xmlns も名前空間に解決する
    ("InArgument(du:Taxonomy)", "", None),  # 一覧に無い型は止める
    ("InArgument(upamt:TaskData)", "", {"p": None}),
    ("InArgument(sd1:Bitmap)", "", None),  # 宣言の無い接頭辞
])
def test_uipath_invoke_without_an_argument_passes_the_default(tmp_path, ptype, default, expected):
    """知見350(実機): 渡さない In・InOut は呼ばれる側の既定値、無ければ型の既定値。flow の実行器は null にするので明示する。"""
    (tmp_path / "Main.xaml").write_text(
        f'<Activity x:Class="Main" {_UI_NS}><Sequence><ui:InvokeWorkflowFile WorkflowFileName="Sub.xaml" />'
        '</Sequence></Activity>', encoding="utf-8")
    (tmp_path / "Sub.xaml").write_text(
        f'<Activity x:Class="Sub"{default} xmlns:this="clr-namespace:" {_UI_NS} '
        'xmlns:scg="clr-namespace:System.Collections.Generic;assembly=mscorlib" '
        'xmlns:sd="clr-namespace:System.Drawing;assembly=System.Drawing" '
        'xmlns:du="http://schemas.uipath.com/workflow/activities/document-processing-contracts/results" '
        'xmlns:upamt="clr-namespace:UiPath.Persistence.Activities.Model.Task;assembly=UiPath.Persistence.Activities">'
        f'<x:Members><x:Property Name="p" Type="{ptype}" /></x:Members><Sequence /></Activity>', encoding="utf-8")
    program, r = uipath2flow.convert_path(tmp_path)
    it = next(i for i in r["items"] if i["action"] == "InvokeWorkflowFile")
    if expected is None:
        assert it["status"] == "unsupported" and "default value" in it["reason"], it
    else:
        assert it["status"] == "converted", it
        call, = program["flows"]["Main"]["body"]
        assert call.get("args", {}) == expected


@pytest.mark.parametrize("ptype, default, init, status", [
    ("OutArgument(x:Int32)", "", uipath2flow.lit_int(0), "converted"),  # 代入しなくても 0 を書き戻す
    ("OutArgument(x:Int32)", ' this:Sub.p="5"', None, "unsupported"),  # Out の既定値は測っていない
    ("OutArgument(x:Boolean)", "", False, "converted"),
    ("OutArgument(x:String)", "", None, "converted"),  # Nothing
    ("OutArgument(x:Object)", "", None, "converted"),
    ("OutArgument(s:DateTime)", "", None, "approximated"),  # 既定値は DateTime.MinValue、flow では null
    ("OutArgument(ui:QueueItem)", "", None, "converted"),  # クラス(既定値は Nothing)
    ("OutArgument(scg:IEnumerable(x:String))", "", None, "converted"),
    ("InOutArgument(x:Int32)", "", uipath2flow.lit_int(0), "converted"),  # 渡す値(args)が init より先。渡さなければ 0(知見350)
])
def test_uipath_out_argument_starts_at_the_type_default(tmp_path, ptype, default, init, status):
    """知見342(実機 run 37): Out は呼ぶ側の値を受けず型の既定値で始まり、呼び出し先が代入しなくても書き戻す。"""
    vtype = re.sub(r"^\w+Argument\((.*)\)$", r"\1", ptype)
    (tmp_path / "Main.xaml").write_text(
        f'<Activity x:Class="Main" xmlns:s="clr-namespace:System;assembly=mscorlib" {_UI_NS}><Sequence><Sequence.Variables>'
        f'<Variable x:TypeArguments="{vtype}" Name="v" /></Sequence.Variables>'
        '<ui:InvokeWorkflowFile WorkflowFileName="Sub.xaml"><ui:InvokeWorkflowFile.Arguments>'
        f'<{ptype.partition("(")[0]} x:TypeArguments="{vtype}" x:Key="p">[v]</{ptype.partition("(")[0]}>'
        '</ui:InvokeWorkflowFile.Arguments></ui:InvokeWorkflowFile></Sequence></Activity>', encoding="utf-8")
    (tmp_path / "Sub.xaml").write_text(
        f'<Activity x:Class="Sub"{default} xmlns:this="clr-namespace:" xmlns:s="clr-namespace:System;assembly=mscorlib" '
        'xmlns:scg="clr-namespace:System.Collections.Generic;assembly=mscorlib" '
        f'{_UI_NS}><x:Members><x:Property Name="p" Type="{ptype}" /></x:Members><Sequence /></Activity>', encoding="utf-8")
    program, r = uipath2flow.convert_path(tmp_path)
    it = next(i for i in r["items"] if i["action"] == "InvokeWorkflowFile")
    assert it["status"] == status, it
    assert program["flows"]["Sub"]["outputs"]["p"].get("init") == init


@pytest.mark.parametrize("vtype, item, ok, values", [
    ("scg:List(x:String)", "x:String", True, "xs"),
    ("scg:List(x:String)", "x:Object", True, "xs"),
    ("x:String[]", "x:String", True, "xs"),
    ("x:String", "x:Char", False, "xs"),  # flow の forEach は文字列を回さない(実行時の TypeMismatch)
    ("scg:List(x:Int32)", "x:String", False, "xs"),  # UiPath は要素ごとに (T) でキャストする(InvalidCastException)
    ("scg:List(x:Int64)", "x:Int32", False, "xs"),  # flow では同じ int でも .NET のキャストは失敗する
    ("scg:List(x:Double)", "x:Decimal", False, "xs"),
    ("scg:List(x:String)", "x:Char", False, "xs"),
    ("scg:List(x:Object)", "x:String", False, "xs"),  # 要素の型が分からない
    ("scg:List(s:DateTime)", "x:Char", False, "xs"),  # flow では両方 any でも .NET の型が違う
    ("scg:List(s:DateTime)", "s:DateTime", True, "xs"),
    ("sd:DataTable", "x:String", False, "xs"),
    ("sd:DataTable", "sd:DataRow", True, "xs.Rows"),
    ("sd:DataTable", "sd:DataRow", False, "xs"),  # ui:ForEach の Values は IEnumerable で、DataTable は IEnumerable でない
])
def test_uipath_for_each_needs_a_list_of_the_item_type(tmp_path, vtype, item, ok, values):
    (tmp_path / "Main.xaml").write_text(
        f'<Activity x:Class="Main" {_UI_NS} xmlns:sd="clr-namespace:System.Data;assembly=System.Data">'
        f'<Sequence><Sequence.Variables><Variable x:TypeArguments="{vtype}" Name="xs" /></Sequence.Variables>'
        f'<ui:ForEach x:TypeArguments="{item}" Values="[{values}]"><ui:ForEach.Body><ActivityAction x:TypeArguments="{item}">'
        f'<ActivityAction.Argument><DelegateInArgument x:TypeArguments="{item}" Name="it" /></ActivityAction.Argument>'
        '<WriteLine Text="A" /></ActivityAction></ui:ForEach.Body></ui:ForEach></Sequence></Activity>', encoding="utf-8")
    _, r = uipath2flow.convert_path(tmp_path)
    it = next(i for i in r["items"] if i["action"] == "ForEach")
    assert (it["status"] != "unsupported") == ok, it


@pytest.mark.parametrize("vtype, values, ok", [("sd:DataTable", "xs", True), ("sd:DataTable", "xs.Rows", False),
                                               ("scg:List(sd:DataRow)", "xs", False)])
def test_uipath_for_each_row_needs_a_data_table(tmp_path, vtype, values, ok):
    (tmp_path / "Main.xaml").write_text(
        f'<Activity x:Class="Main" {_UI_NS} xmlns:sd="clr-namespace:System.Data;assembly=System.Data">'
        f'<Sequence><Sequence.Variables><Variable x:TypeArguments="{vtype}" Name="xs" /></Sequence.Variables>'
        f'<ui:ForEachRow DataTable="[{values}]"><ui:ForEachRow.Body><ActivityAction x:TypeArguments="sd:DataRow">'
        '<ActivityAction.Argument><DelegateInArgument x:TypeArguments="sd:DataRow" Name="row" /></ActivityAction.Argument>'
        '<WriteLine Text="A" /></ActivityAction></ui:ForEachRow.Body></ui:ForEachRow></Sequence></Activity>', encoding="utf-8")
    _, r = uipath2flow.convert_path(tmp_path)
    it = next(i for i in r["items"] if i["action"] == "ForEach")
    assert (it["status"] != "unsupported") == ok, it


@pytest.mark.parametrize("vtype, item, values, ok", [
    ("scg:List(x:String)", "x:String", "xs", True),
    ("scg:List(x:String)", "x:Object", "xs", True),  # 参照型の要素の IEnumerable は共変
    ("x:String[]", "x:Object", "xs", True),
    ("scg:List(x:Int32)", "x:Object", "xs", False),  # 値型の要素は共変でない
    ("scg:List(x:Int64)", "x:Int32", "xs", False),
    ("scg:List(x:Object)", "x:Object", "xs", True),
    ("sd:DataTable", "sd:DataRow", "xs.Rows", False),  # DataRowCollection は IEnumerable<DataRow> でない
    ("sd:DataTable", "sd:DataRow", "xs", False),
])
def test_uipath_wf_for_each_needs_an_enumerable_of_the_item_type(tmp_path, vtype, item, values, ok):
    (tmp_path / "Main.xaml").write_text(
        f'<Activity x:Class="Main" {_UI_NS} xmlns:sd="clr-namespace:System.Data;assembly=System.Data">'
        f'<Sequence><Sequence.Variables><Variable x:TypeArguments="{vtype}" Name="xs" /></Sequence.Variables>'
        f'<ForEach x:TypeArguments="{item}" Values="[{values}]"><ActivityAction x:TypeArguments="{item}">'
        f'<ActivityAction.Argument><DelegateInArgument x:TypeArguments="{item}" Name="it" /></ActivityAction.Argument>'
        '<WriteLine Text="A" /></ActivityAction></ForEach></Sequence></Activity>', encoding="utf-8")
    _, r = uipath2flow.convert_path(tmp_path)
    it = next(i for i in r["items"] if i["action"] == "ForEach")
    assert (it["status"] != "unsupported") == ok, it


@pytest.mark.parametrize("vtype, caller, direction, ptype, value, ok", [
    ("x:Int64", "x:Int64", "In", "x:Int64", "n", True),
    ("x:Int64", "x:Int32", "In", "x:Int64", "n", False),  # 呼ぶ側と宣言の型が違うものの渡し方は確かめていない
    ("x:Double", "x:Int32", "In", "x:Object", "n", False),  # 式は呼ぶ側の Int32 で評価される(CInt の丸め)
    ("x:Int64", "x:Int32", "In", "x:Int32", "n", False),  # Int64 → Int32 は縮める変換(OverflowException)
    ("x:Int32", "x:Int32", "In", "x:Int32", "n + 1", True),
    ("x:String", "x:Object", "In", "x:Object", "n", True),
    ("x:String", "x:String", "In", "x:Object", "n", False),
    ("x:Int64", "x:Int64", "Out", "x:Int64", "n", True),
    ("x:Int64", "x:Int32", "Out", "x:Int32", "n", False),  # Int32 の結果を Int64 の変数に書く(確かめていない)
])
def test_uipath_invoke_argument_types(tmp_path, vtype, caller, direction, ptype, value, ok):
    (tmp_path / "Main.xaml").write_text(
        f'<Activity x:Class="Main" {_UI_NS}><Sequence><Sequence.Variables><Variable x:TypeArguments="{vtype}" Name="n" />'
        '</Sequence.Variables><ui:InvokeWorkflowFile WorkflowFileName="Sub.xaml">'
        f'<ui:InvokeWorkflowFile.Arguments><{direction}Argument x:TypeArguments="{caller}" x:Key="p">[{value}]</{direction}Argument>'
        '</ui:InvokeWorkflowFile.Arguments></ui:InvokeWorkflowFile></Sequence></Activity>', encoding="utf-8")
    (tmp_path / "Sub.xaml").write_text(
        f'<Activity x:Class="Sub" {_UI_NS}><x:Members><x:Property Name="p" Type="{direction}Argument({ptype})" /></x:Members>'
        '<Sequence /></Activity>', encoding="utf-8")
    _, r = uipath2flow.convert_path(tmp_path)
    it = next(i for i in r["items"] if i["action"] == "InvokeWorkflowFile")
    assert (it["status"] != "unsupported") == ok, it


@pytest.mark.parametrize("o, table", [("And", "TFFF"), ("Or", "TTTF"), ("AndAlso", "TFFF"), ("OrElse", "TTTF")])
def test_uipath_and_or_evaluate_like_vb(tmp_path, o, table):
    """VB の And・Or は短絡せず両辺を評価する(右辺の失敗を隠さない)。AndAlso・OrElse は短絡する。"""
    from truestep_pywinauto.runner import expr
    from truestep_pywinauto.runner.errors import FlowError
    p, r = _ui(tmp_path, '<Sequence><Sequence.Variables><Variable x:TypeArguments="x:Boolean" Name="a" />'
                         '<Variable x:TypeArguments="x:Boolean" Name="b" /></Sequence.Variables>'
                         f'<If Condition="[a {o} b]"><If.Then><WriteLine Text="A" /></If.Then></If></Sequence>')
    assert [i["status"] for i in r["items"] if i["action"] == "If"] == ["converted"]
    cond = next(s for f in p["flows"].values() for s in walk_statements(f["body"]) if s["kind"] == "if")["cond"]
    got = "".join("T" if expr.ev(cond, {"a": a, "b": b}) else "F" for a in (True, False) for b in (True, False))
    assert got == table
    short = {"AndAlso": False, "OrElse": True}.get(o)
    if short is None:  # 右辺の null・非 Boolean も黙って通さない
        for a in (True, False):
            for b, code in ((None, "NullValue"), ("x", "TypeMismatch")):
                with pytest.raises(FlowError) as ei:
                    expr.ev(cond, {"a": a, "b": b})
                assert ei.value.code == code
    for a in (True, False):
        if a is short:  # 短絡するので右辺は評価しない
            assert expr.ev(cond, {"a": a}) is a
        else:
            with pytest.raises(FlowError):
                expr.ev(cond, {"a": a})


def test_uipath_chained_and_stays_linear(tmp_path):
    """And・Or・大小比較を左に連ねても式は線形に増える(左辺を二度書かない)。"""
    names = [f"v{i}" for i in range(16)]
    decl = "".join(f'<Variable x:TypeArguments="x:Boolean" Name="{n}" />' for n in names)
    p, r = _ui(tmp_path, f'<Sequence><Sequence.Variables>{decl}</Sequence.Variables>'
                         f'<If Condition="[{" And ".join(names[:6])} Or {" Or ".join(names[6:12])} Or (((v12 &lt;= v13) &gt;= v14) &lt; v15)]">'
                         '<If.Then><WriteLine Text="A" /></If.Then></If></Sequence>')
    assert [i["status"] for i in r["items"] if i["action"] == "If"] == ["converted"]
    assert len(json.dumps(p)) < 20000


_NO_INPUT = "the entry workflow's In/InOut arguments cannot be given by the run (flow starts them as when no input is given)"


@pytest.mark.parametrize("ptype, default, init, notes", [
    ("InArgument(x:Int32)", "", uipath2flow.lit_int(0), []),  # 実行器は入口のフローを引数なしで始める(知見350)
    ("InOutArgument(x:Boolean)", "", False, []),
    ("InArgument(x:String)", "", None, []),  # Nothing
    ("InArgument(x:Int32)", ' this:Main.p="5"', None, ["In argument p: UiPath starts it as its declared default value, flow as null"]),
    ("InOutArgument(x:String)", ' this:Main.p="a"', None,
     ["InOut argument p: UiPath starts it as its declared default value (not measured for InOut), flow as null"]),
    ("InArgument(s:DateTime)", "", None, ["In argument p: UiPath starts it as the default value of s:DateTime, flow as null"]),
])
def test_uipath_entry_in_argument_starts_at_the_default(tmp_path, ptype, default, init, notes):
    """入口のフローの In・InOut は渡されないので、UiPath は宣言の既定値か型の既定値で始める(知見350)。"""
    (tmp_path / "Main.xaml").write_text(
        f'<Activity x:Class="Main"{default} xmlns:this="clr-namespace:" xmlns:s="clr-namespace:System;assembly=mscorlib" '
        f'{_UI_NS}><x:Members><x:Property Name="p" Type="{ptype}" /></x:Members><Sequence /></Activity>', encoding="utf-8")
    program, r = uipath2flow.convert_path(tmp_path)
    flow = program["flows"]["Main"]
    assert flow["params"]["p"].get("init") == init
    if ptype.startswith("InOut"):
        assert flow["outputs"]["p"].get("init") == init  # outputs の init が params の init を上書きしないように
    it = next(i for i in r["items"] if i["kind"] == "WorkflowFile")
    assert it["notes"] == [_NO_INPUT, *notes]
    assert it["status"] == "approximated"


@pytest.mark.parametrize("ptype, default", [
    ("InArgument(x:Int32)", ' this:Sub.p="5"'),
    ("InArgument(s:DateTime)", ""),
])
def test_uipath_called_in_argument_defaults_are_left_to_the_invoke(tmp_path, ptype, default):
    """呼ばれるフローの In の既定値は Invoke の側で扱う(渡さなければ unsupported)ので、WorkflowFile には注記しない。"""
    (tmp_path / "Main.xaml").write_text(
        f'<Activity x:Class="Main" {_UI_NS}><Sequence><ui:InvokeWorkflowFile WorkflowFileName="Sub.xaml" /></Sequence></Activity>',
        encoding="utf-8")
    (tmp_path / "Sub.xaml").write_text(
        f'<Activity x:Class="Sub"{default} xmlns:this="clr-namespace:" xmlns:s="clr-namespace:System;assembly=mscorlib" '
        f'{_UI_NS}><x:Members><x:Property Name="p" Type="{ptype}" /></x:Members><Sequence /></Activity>', encoding="utf-8")
    _, r = uipath2flow.convert_path(tmp_path)
    it = next(i for i in r["items"] if i["kind"] == "WorkflowFile" and i["action"] == "Sub.xaml")
    assert it["status"] == "converted" and "notes" not in it
    assert next(i for i in r["items"] if i["action"] == "InvokeWorkflowFile")["status"] == "unsupported"


@pytest.mark.parametrize("ptype, short", [
    ("InArgument(x:Double)", "Double"), ("OutArgument(s:Double[])", "Double"), ("InOutArgument(x:Single)", "Single")])
def test_uipath_double_argument_records_double_as_decimal(tmp_path, ptype, short):
    """引数の Double・Single(配列の要素も)も変数と同じく decimal に写す仮定を報告に残す(open-questions 7)。"""
    (tmp_path / "Main.xaml").write_text(
        f'<Activity x:Class="Main" xmlns:s="clr-namespace:System;assembly=mscorlib" {_UI_NS}>'
        f'<x:Members><x:Property Name="p" Type="{ptype}" /></x:Members><Sequence /></Activity>', encoding="utf-8")
    _, r = uipath2flow.convert_path(tmp_path)
    assert [a for a in r["assumptions"] if a["code"] == "double-as-decimal"] == [
        {"code": "double-as-decimal", "path": "Main", "detail": f"{short} mapped to decimal (open-questions 7)"}]


def test_uipath_same_double_assumption_is_recorded_once_per_flow(tmp_path):
    """Double の変数・引数が同じフローに何度出ても、同じ仮定は報告に一度だけ残す(#193 の残り)。"""
    (tmp_path / "Main.xaml").write_text(
        f'<Activity x:Class="Main" xmlns:s="clr-namespace:System;assembly=mscorlib" {_UI_NS}>'
        '<x:Members><x:Property Name="p" Type="InArgument(x:Double)" /><x:Property Name="q" Type="InArgument(x:Double)" />'
        '</x:Members><Sequence><Sequence.Variables><Variable x:TypeArguments="x:Double" Name="v" />'
        '</Sequence.Variables></Sequence></Activity>', encoding="utf-8")
    _, r = uipath2flow.convert_path(tmp_path)
    assert [(a["path"], a["detail"]) for a in r["assumptions"] if a["code"] == "double-as-decimal"] == [
        ("Main", "Double mapped to decimal (open-questions 7)"),
        ("Main/root", "Double mapped to decimal (open-questions 7)")]


@pytest.mark.parametrize("expr, status", [
    ("srv.StartsWith(&quot;a&quot;)", "approximated"),  # String の版は現在のカルチャで比べる(.NET の公式ドキュメント)
    ("srv.EndsWith(&quot;a&quot;)", "approximated"),
    ("srv.IndexOf(&quot;a&quot;).ToString", "approximated"),
    ("srv.StartsWith(&quot;a&quot;c)", "converted"),  # Char の版は序数
    ("srv.IndexOf(&quot; &quot;c).ToString", "converted"),
    ("srv.Contains(&quot;a&quot;)", "converted"),  # Contains(String) は序数
])
def test_uipath_culture_sensitive_string_search_is_approximated(tmp_path, expr, status):
    """flow の text.startsWith・endsWith・indexOf は序数。.NET の String の版は U+00AD などを無視しうる。"""
    _, r = _ui(tmp_path, f'<ui:LogMessage Message="[{expr}.ToString]" Level="Info" />')
    it = next(i for i in r["items"] if i["action"] == "LogMessage")
    assert it["status"] == status, it


@pytest.mark.parametrize("attrs", ['MaxIterations="3"', 'CurrentIndex="[i]"'])
def test_uipath_interruptible_loop_max_iterations_is_unsupported(tmp_path, attrs):
    """知見513: UiPath は MaxIterations で例外なしに抜ける(flow の max は LoopLimitExceeded)。"""
    _, r = _ui(tmp_path, f'<ui:InterruptibleWhile Condition="True" {attrs}><Sequence /></ui:InterruptibleWhile>')
    assert any("MaxIterations or CurrentIndex" in x.get("reason", "") for x in r["items"]), r["items"]


@pytest.mark.parametrize("attrs", ['MaxIterations="3"', 'CurrentIndex="[i]"', 'Condition="[True]"'])
def test_uipath_for_each_current_index_is_unsupported(tmp_path, attrs):
    """知見515: ui:ForEach の MaxIterations・CurrentIndex は flow の forEach に無い。"""
    _, r = _ui(tmp_path, f'<ui:ForEach x:TypeArguments="x:Object" Values="[New List(Of Object)]" {attrs}><ui:ForEach.Body>'
               '<ActivityAction x:TypeArguments="x:Object"><Sequence /></ActivityAction></ui:ForEach.Body></ui:ForEach>')
    assert any("MaxIterations, CurrentIndex or Condition" in x.get("reason", "") for x in r["items"]), r["items"]


def test_pad_index_and_count_of_a_list_variable():
    """書き込みがすべて list を作る action・list の in-place 更新の変数だけ X[n]・X[v]・X.Count を変換する。"""
    p, _ = pad2flow.convert_text("Text.SplitText.SplitWithDelimiter Text: $'''a,b''' CustomDelimiter: $''',''' IsRegEx: False Result=> L\n"
                                 "Variables.AddItemToList Item: 1 List: L\n"
                                 "SET A TO L[0]\nSET B TO L.Count\nSET C TO L[i]\n"
                                 "SET D TO $'''%L[1]%'''\nSET E TO L[0] + 1\n", "t.txt")
    body = p["flows"]["main"]["body"]
    L = {"var": "L"}
    assert [s.get("value") for s in body[2:]] == [
        {"op": "list.item", "args": [L, {"$int": "0"}]}, {"op": "list.count", "args": [L]},
        {"op": "list.item", "args": [L, {"var": "i"}]},
        {"op": "text", "args": [{"op": "list.item", "args": [L, {"$int": "1"}]}]},
        {"op": "pad.add", "args": [{"op": "list.item", "args": [L, {"$int": "0"}]}, {"$int": "1"}]}]
    assert "i" in p["inputs"] and "L" not in p["inputs"]
    validator("program.schema.json").validate(p)


def test_pad_set_to_a_list_literal():
    """SET X TO [..] は list の assign で、X は list（X.Count は approximated でない list.count）。
    リストに続く式は unsupported のまま。"""
    p, r = pad2flow.convert_text("SET L TO ['a', $'''b''', 1]\nSET A TO L.Count\nSET B TO L[0]\nSET C TO [1] + D\n", "t.txt")
    body = p["flows"]["main"]["body"]
    L = {"var": "L"}
    assert body[0]["value"] == {"list": ["a", "b", {"$int": "1"}]}
    assert [s.get("value") for s in body[1:3]] == [{"op": "list.count", "args": [L]},
                                                   {"op": "list.item", "args": [L, {"$int": "0"}]}]
    assert [i["status"] for i in r["items"]] == ["converted", "converted", "converted", "unsupported"], r["items"]
    validator("program.schema.json").validate(p)


def test_pad_set_to_an_empty_custom_object():
    """SET X TO {{ }} は空の record の assign で、後の X['a'] の SET は record.with（dusankuburic・perachu）。"""
    p, r = pad2flow.convert_text("SET C TO {{ }}\nSET C['a'] TO 1\n", "t.txt")
    body = p["flows"]["main"]["body"]
    assert body[0]["value"] == {"record": {}}
    assert body[1]["value"] == {"op": "record.with", "args": [{"var": "C"}, "a", {"$int": "1"}]}
    assert r["items"][0]["status"] == "converted"
    validator("program.schema.json").validate(p)


def test_pad_dot_property_of_a_custom_form_input_is_a_record_get():
    """Display.ShowCustomDialog の CustomFormData の X.Input（カードの Input.* の id、大文字で始まってもよい）は
    record.get（approximated、ZoeDekraker）。カードに無い名前の X.Other、X が他でも書かれる場合は unsupported のまま。"""
    card = '{ \\"body\\": [ { \\"type\\": \\"Input.Toggle\\", \\"id\\": \\"BehInput\\" } ] }'
    text = ("Display.ShowCustomDialog CardTemplateJson: '''" + card + "''' CustomFormData=> F ButtonPressed=> B\n"
            "SET A TO F.BehInput\nSET C TO F.Other\n")
    p, r = pad2flow.convert_text(text, "t.txt")
    sets = [b for b in p["flows"]["main"]["body"] if b["origin"]["action"] == "SET"]
    assert sets[0]["value"] == {"op": "record.get", "args": [{"var": "F"}, "BehInput"]}
    assert [i["status"] for i in r["items"] if i["action"] == "SET"] == ["approximated", "unsupported"], r["items"]
    validator("program.schema.json").validate(p)
    _, r = pad2flow.convert_text(text + "SET F TO B\n", "t.txt")   # F written some other way too
    assert r["items"][1]["status"] == "unsupported", r["items"]


def test_pad_set_of_a_custom_object_with_a_key_expression():
    """SET X[k] TO v・SET X[R['Name']] TO v（キーが変数・式）は X = record.with(X, キー, v)（approximated、
    dusankuburic・perachu）。{{ }} を代入されない X（型の分からないリストかもしれない）、X[a][b] は unsupported のまま。"""
    p, r = pad2flow.convert_text("SET C TO {{ }}\nSET C[K] TO 1\nSET C[R['Name']] TO R['Value']\n", "t.txt")
    c = {"var": "C"}
    get = {"op": "record.get", "args": [{"var": "R"}, "Value"]}
    assert [b["value"] for b in p["flows"]["main"]["body"][1:]] == [
        {"op": "record.with", "args": [c, {"var": "K"}, {"$int": "1"}]},
        {"op": "record.with", "args": [c, {"op": "record.get", "args": [{"var": "R"}, "Name"]}, get]}]
    assert [i["status"] for i in r["items"]] == ["converted", "approximated", "approximated"], r["items"]
    validator("program.schema.json").validate(p)
    for text in ("Variables.CreateNewList List=> L\nSET L[i] TO 1\n", "SET C TO {{ }}\nSET C[a][b] TO 1\n",
                 "SET L TO M\nSET L[i] TO 1\n"):
        _, r = pad2flow.convert_text(text, "t.txt")
        assert any(i["status"] == "unsupported" for i in r["items"] if i["action"] == "SET"), (text, r["items"])


@pytest.mark.parametrize("action", ["Text.ParseText.RegexParse", "Text.ParseText.Parse", "Text.RegexParse"])
def test_pad_parse_all_matches_outputs_are_lists(action):
    """知見139・142: 全件の Parse の Matches・OccurrencePositions はリスト（Text.RegexParse は旧い id）。"""
    p, _ = pad2flow.convert_text(f"{action} Text: $'''a1b2''' TextToFind: $'''\\d''' StartingPosition: 0 IgnoreCase: False "
                                 "OccurrencePositions=> P Matches=> M\nSET A TO M[0]\nSET B TO P[i]\n", "t.txt")
    assert [s.get("value") for s in p["flows"]["main"]["body"][1:]] == [
        {"op": "list.item", "args": [{"var": "M"}, {"$int": "0"}]},
        {"op": "list.item", "args": [{"var": "P"}, {"var": "i"}]}]


def test_pad_first_occurrence_parse_output_is_not_a_list():
    _, r = pad2flow.convert_text("Text.ParseText.RegexParseForFirstOccurrence Text: $'''a1''' TextToFind: $'''\\d''' "
                                 "StartingPosition: 0 IgnoreCase: False OccurrencePosition=> P Match=> M\nSET A TO M[0]\n", "t.txt")
    assert any("'M[0]' is not a plain variable name" in i.get("reason", "") for i in r["items"]), r["items"]


def test_pad_old_read_cells_output_is_a_table():
    p, _ = pad2flow.convert_text("Excel.ReadCells Instance: E StartColumn: 1 StartRow: 1 EndColumn: 2 EndRow: 3 "
                                 "ReadAsText: False FirstLineIsHeader: False RangeValue=> T\nSET A TO T[i]\n", "t.txt")
    assert p["flows"]["main"]["body"][1]["value"] == {"op": "table.row", "args": [{"var": "T"}, {"var": "i"}]}


@pytest.mark.parametrize("other", ["SET L TO 1", "LOOP FOREACH L IN Xs\nEND", "Variables.CreateNewDatatable DataTable=> L",
                                   "CALL F L: 1", "LOOP L FROM 1 TO 2 STEP 1\nEND", "L = 3",
                                   "FUNCTION F GLOBAL\nSET L TO 2\nEND FUNCTION", ""])
def test_pad_index_of_a_variable_not_known_to_be_a_list_stays_unsupported(other):
    head = "" if other == "" else "Variables.CreateNewList List=> L\n"
    _, r = pad2flow.convert_text(f"{head}{other}\nSET A TO L[0]\n", "t.txt")
    assert any("'L[0]' is not a plain variable name" in i.get("reason", "") for i in r["items"]), r["items"]


def test_pad_list_index_beyond_int32_is_unsupported():
    _, r = pad2flow.convert_text("Variables.CreateNewList List=> L\nSET A TO L[2147483648]\n", "t.txt")
    assert any("out of the int32 range" in i.get("reason", "") for i in r["items"]), r["items"]


def test_pad_column_of_a_foreach_row_over_a_table_variable():
    """表の変数を回す LOOP FOREACH の行変数の X['列'] は record.get（列名の大文字小文字の扱いが違いうるので approximated）。"""
    p, r = pad2flow.convert_text("Variables.CreateNewDatatable DataTable=> T\nLOOP FOREACH R IN T\n"
                                 "    SET A TO R['Amount']\n    SET B TO $'''%R['Amount']%'''\nEND\n", "t.txt")
    loop = p["flows"]["main"]["body"][1]
    get = {"op": "record.get", "args": [{"var": "R"}, "Amount"]}
    assert [s["value"] for s in loop["body"]] == [get, {"op": "text", "args": [get]}]
    assert [i["status"] for i in r["items"] if i["action"] == "SET"] == ["approximated", "approximated"]
    validator("program.schema.json").validate(p)


@pytest.mark.parametrize("other", ["SET R TO 1", "Variables.CreateNewList List=> T", "LOOP FOREACH R IN Xs\nEND", "",
                                   "LOOP FOREACH R IN T\nEND\nLOOP FOREACH R IN U\nEND",
                                   "LOOP FOREACH T IN Ls\nEND", "LOOP FOREACH T IN T\nEND", "LOOP FOREACH R IN %T%\nEND"])
def test_pad_field_of_a_value_not_known_to_be_a_row_is_a_record_get(other):
    """行と分からない値の X['名前'] も record.get にする（カスタムオブジェクトか行と見なす。approximated、別の型なら TypeMismatch）。"""
    head = "Variables.CreateNewDatatable DataTable=> T\n" if other else ""
    p, r = pad2flow.convert_text(f"{head}{other}\nLOOP FOREACH R IN T\n    SET A TO R['Amount']\nEND\n", "t.txt")
    assert p["flows"]["main"]["body"][-1]["body"][0]["value"] == {"op": "record.get", "args": [{"var": "R"}, "Amount"]}
    item = next(i for i in r["items"] if i["action"] == "SET" and i["path"].endswith("body/0"))
    assert item["status"] == "approximated" and any("taken to be a record" in n for n in item["notes"]), item


def test_pad_field_access_chains_and_stays_unsupported_on_a_list_or_table():
    """X['a']['b'] は record.get を重ねる。リストや表と分かっている変数の X['名前'] は unsupported のまま。"""
    p, _ = pad2flow.convert_text("SET A TO J['data']['Items']\n", "t.txt")
    assert p["flows"]["main"]["body"][0]["value"] == {"op": "record.get", "args": [
        {"op": "record.get", "args": [{"var": "J"}, "data"]}, "Items"]}
    validator("program.schema.json").validate(p)
    for head in ("Variables.CreateNewList List=> T", "Variables.CreateNewDatatable DataTable=> T"):
        _, r = pad2flow.convert_text(f"{head}\nSET A TO T['a']\n", "t.txt")
        assert any("is not a plain variable name" in i.get("reason", "") for i in r["items"]), r["items"]
    p, _ = pad2flow.convert_text("Variables.CreateNewList List=> L\nSET A TO L[0]['a']\n", "t.txt")
    assert p["flows"]["main"]["body"][1]["value"] == {"op": "record.get", "args": [
        {"op": "list.item", "args": [{"var": "L"}, {"$int": "0"}]}, "a"]}


def test_pad_set_of_a_custom_object_property_or_a_table_cell_updates_the_variable():
    """SET X['a']['b'] TO v は X = record.with(X, 'a', record.with(record.get(X, 'a'), 'b', v))、表と分かっている
    T の SET T[i]['列'] TO v は T = table.setCell(T, i, '列', v)（どちらも approximated）。リスト・表・行の
    X['a']、型の分からない U[0]['列']、L[0] への SET は unsupported のまま。"""
    p, r = pad2flow.convert_text("SET O['a']['b'] TO 1\nSET O['c'] TO 2\n"
                                 "Variables.CreateNewDatatable InputTable: { ^['A'], [1] } DataTable=> T\n"
                                 "SET T[i]['A'] TO 3\n", "t.txt")
    body = p["flows"]["main"]["body"]
    o = {"var": "O"}
    assert [(b["var"], b["value"]) for b in body if b["origin"]["action"] == "SET"] == [
        ("O", {"op": "record.with", "args": [o, "a", {"op": "record.with", "args": [
            {"op": "record.get", "args": [o, "a"]}, "b", {"$int": "1"}]}]}),
        ("O", {"op": "record.with", "args": [o, "c", {"$int": "2"}]}),
        ("T", {"op": "table.setCell", "args": [{"var": "T"}, {"var": "i"}, "A", {"$int": "3"}]})]
    assert [i["status"] for i in r["items"] if i["action"] == "SET"] == ["approximated"] * 3, r["items"]
    validator("program.schema.json").validate(p)
    for text in ("Variables.CreateNewList List=> L\nSET L['a'] TO 1\n",
                 "Variables.CreateNewDatatable DataTable=> T\nSET T['a'] TO 1\n", "SET U[0]['A'] TO 1\n", "Variables.CreateNewList List=> L\nSET L[0] TO 1\n",
                 "Variables.CreateNewDatatable DataTable=> T\nLOOP FOREACH R IN T\n    SET R['a'] TO 1\nEND\n"):
        _, r = pad2flow.convert_text(text, "t.txt")
        assert any(i["status"] == "unsupported" for i in r["items"] if i["action"] == "SET"), (text, r["items"])


def test_pad_dot_property_of_a_custom_object_is_a_record_get():
    """X.name（小文字で始まる名前）は custom object のプロパティとして record.get（approximated）。PAD の組み込みの
    プロパティ名（大文字小文字を問わない）や、リスト・表・行と分かっている変数のものは unsupported のまま。"""
    p, r = pad2flow.convert_text("SET A TO Confirm.orderNo\nSET B TO $'''%J.data.items%'''\n", "t.txt")
    body = p["flows"]["main"]["body"]
    assert body[0]["value"] == {"op": "record.get", "args": [{"var": "Confirm"}, "orderNo"]}
    assert body[1]["value"] == {"op": "text", "args": [{"op": "record.get", "args": [
        {"op": "record.get", "args": [{"var": "J"}, "data"]}, "items"]}]}
    assert all(i["status"] == "approximated" and any("taken to be a custom object" in n for n in i["notes"])
               for i in r["items"]), r["items"]
    validator("program.schema.json").validate(p)
    for text in ("SET A TO X.isEmpty\n", "SET A TO X.year\n", "SET A TO X.timeOfDay\n", "SET A TO X.Year\n",
"Variables.CreateNewList List=> X\nSET A TO X.a\n",
                 "Variables.CreateNewDatatable DataTable=> T\nSET A TO T[0].a\n"):
        _, r = pad2flow.convert_text(text, "t.txt")
        assert r["items"][-1]["status"] == "unsupported", (text, r["items"])


def test_pad_index_of_a_custom_object_property_is_a_list_item():
    """X.name[i]（JSON の配列）は record.get の結果をリストとみなして list.item（approximated）。"""
    p, r = pad2flow.convert_text("SET A TO R.schedule[0]\nSET B TO $'''%R.schedule[i].expense%'''\n", "t.txt")
    body = p["flows"]["main"]["body"]
    get = {"op": "record.get", "args": [{"var": "R"}, "schedule"]}
    assert body[0]["value"] == {"op": "list.item", "args": [get, {"$int": "0"}]}
    assert body[1]["value"] == {"op": "text", "args": [{"op": "record.get", "args": [
        {"op": "list.item", "args": [get, {"var": "i"}]}, "expense"]}]}
    assert all(i["status"] == "approximated" and any("taken to be a list" in n for n in i["notes"])
               for i in r["items"]), r["items"]
    validator("program.schema.json").validate(p)
    for text in ("Variables.CreateNewList List=> X\nSET A TO X.a[0]\n", "SET A TO X.columns[0]\n",
                 "SET A TO X.a[2147483648]\n", "SET A TO X.length[0]\n", "SET A TO X.toLower[i]\n"):
        _, r = pad2flow.convert_text(text, "t.txt")
        assert r["items"][-1]["status"] == "unsupported", (text, r["items"])


@pytest.mark.parametrize("text", ["IF J.a.b = 1 THEN\nEND\n", "SET A TO J.a.b + 1\n", "LOOP FOREACH O IN J.a.b\nEND\n",
                                  "SET A TO $'''%J.a.b%'''\n", "IF Contains(J.a.b, $'''x''', False) THEN\nEND\n",
                                  "LOOP i FROM 0 TO J.a.b STEP 1\nEND\n", "SWITCH J.a.b\n    CASE = 1\nEND\n",
                                  "SWITCH X\n    CASE = J.a.b\nEND\n"])
def test_pad_three_part_dotted_name_in_an_expression_is_a_property_access_not_an_enum(text):
    """式の中の X.Y.Z はパーサーが enum と読むが、式に enum は無いのでプロパティの参照（以前は "b" という文字列だった）。"""
    p, _ = pad2flow.convert_text(text, "t.txt")
    get = {"op": "record.get", "args": [{"op": "record.get", "args": [{"var": "J"}, "a"]}, "b"]}
    assert json.dumps(get) in json.dumps(p), p


def test_pad_three_part_dotted_name_in_an_action_parameter_stays_an_enum():
    """アクションの引数の X.Y.Z は enum のまま（最後の名前の文字列）。"""
    p, _ = pad2flow.convert_text("Logging.LogMessage Message: $'''m''' Level: Logging.LogLevel.WarningLevel\n", "t.txt")
    assert '"WarningLevel"' in json.dumps(p), p


def test_pad_count_of_a_value_of_unknown_type():
    """型の分からない値の X.Count は list.count、X.RowsCount は table.rowCount（approximated）。
    リストと分かっている変数の .RowsCount、行の .Count は unsupported のまま。"""
    p, r = pad2flow.convert_text("SET A TO X.Count\nSET B TO X['v'].RowsCount\n", "t.txt")
    body = p["flows"]["main"]["body"]
    assert body[0]["value"] == {"op": "list.count", "args": [{"var": "X"}]}
    assert body[1]["value"] == {"op": "table.rowCount", "args": [{"op": "record.get", "args": [{"var": "X"}, "v"]}]}
    assert any("taken to be a list" in n for n in r["items"][0]["notes"]), r["items"][0]
    validator("program.schema.json").validate(p)
    for text in ("Variables.CreateNewList List=> L\nSET A TO L.RowsCount\n",
                 "Variables.CreateNewDatatable DataTable=> T\nLOOP FOREACH R IN T\n    SET A TO R.Count\nEND\n"):
        _, r = pad2flow.convert_text(text, "t.txt")
        assert any("is not a plain variable name" in i.get("reason", "") for i in r["items"]), r["items"]
    # 表の行・セル・数、行の列の .Count は必ず失敗するので unsupported
    for ref in ("T[0].Count", "T[0]['a'].Count", "T.RowsCount.Count", "R['a'].Count"):
        _, r = pad2flow.convert_text("Variables.CreateNewDatatable DataTable=> T\nLOOP FOREACH R IN T\n"
                                     f"    SET A TO {ref}\nEND\n", "t.txt")
        assert any("which has no Count" in i.get("reason", "") for i in r["items"]), (ref, r["items"])
    # `X.Columns.Count`（% なし）は enum ではなくプロパティ参照（以前は文字列 "Count" になっていた）
    _, r = pad2flow.convert_text("SET A TO X.Columns.Count\n", "t.txt")
    assert any("is not a plain variable name" in i.get("reason", "") for i in r["items"]), r["items"]


def test_pad_file_properties():
    """型の分からない値の .Name・.NameWithoutExtension・.Extension・.Directory は path.*、.FullName は値そのもの
    （ファイル・フォルダーをパスの文字列とみなす。approximated）。リスト・行・表のセルのプロパティは unsupported。"""
    p, r = pad2flow.convert_text("Folder.GetFiles Folder: $'''C:\\d''' FileFilter: $'''*''' Files=> Files\n"
                                 "LOOP FOREACH F IN Files\n    SET A TO F.Name\n    SET B TO F.NameWithoutExtension\n"
                                 "    SET C TO $'''%F.Directory%\\%F.Extension%'''\n    SET D TO Files[0].FullName\nEND\n", "t.txt")
    body = p["flows"]["main"]["body"][1]["body"]
    assert body[0]["value"] == {"op": "path.fileName", "args": [{"var": "F"}]}
    assert body[1]["value"] == {"op": "path.withoutExtension", "args": [{"var": "F"}]}
    assert body[2]["value"] == {"op": "concat", "args": [
        {"op": "text", "args": [{"op": "path.directory", "args": [{"var": "F"}]}]}, "\\",
        {"op": "text", "args": [{"op": "path.extension", "args": [{"var": "F"}]}]}]}
    assert body[3]["value"] == {"op": "list.item", "args": [{"var": "Files"}, {"$int": "0"}]}
    notes = [n for i in r["items"] for n in i.get("notes", [])]
    assert any("taken to be a file or folder" in n and "path.fileName" in n for n in notes), notes
    assert any("is the path text itself" in n for n in notes), notes
    p, _ = pad2flow.convert_text("SET A TO F.FullName\nSET B TO F.Directory.Name\n", "t.txt")
    assert [s["value"] for s in p["flows"]["main"]["body"]] == [
        {"var": "F"}, {"op": "path.fileName", "args": [{"op": "path.directory", "args": [{"var": "F"}]}]}]
    validator("program.schema.json").validate(p)
    for text in ("Variables.CreateNewList List=> L\nSET A TO L.Name\n",
                 "Variables.CreateNewDatatable DataTable=> T\nLOOP FOREACH R IN T\n    SET A TO R.Name\nEND\n",
                 "Variables.CreateNewDatatable DataTable=> T\nSET A TO T[0]['a'].Extension\n",
                 "Variables.IncreaseVariable Value: F.Name IncrementValue: 1\n"):
        _, r = pad2flow.convert_text(text, "t.txt")
        assert any(i["status"] == "unsupported" for i in r["items"]), (text, r["items"])


def test_pad_text_properties():
    """型の分からない値・表のセルの .Length・.Trimmed・.ToLower・.ToUpper（大文字小文字は問わない）は text.*
    （テキストとみなす。approximated）。リスト・行・行数のプロパティは unsupported。"""
    p, r = pad2flow.convert_text("SET A TO X.Length\nSET B TO X.Trimmed\nSET C TO X.toLower\nSET D TO X.ToUpper\n"
                                 "Variables.CreateNewDatatable DataTable=> T\nLOOP FOREACH R IN T\n"
                                 "    SET E TO R['a'].Length\nEND\nSET F TO T[0]['a'].Trimmed\n", "t.txt")
    body = p["flows"]["main"]["body"]
    assert [s["value"] for s in body[:4]] == [{"op": fn, "args": [{"var": "X"}]}
                                              for fn in ("text.length", "text.trim", "text.lower", "text.upper")]
    assert body[5]["body"][0]["value"] == {"op": "text.length", "args": [
        {"op": "record.get", "args": [{"var": "R"}, "a"]}]}
    assert body[6]["value"]["op"] == "text.trim" and body[6]["value"]["args"][0]["op"] == "table.cell"
    notes = [n for i in r["items"] for n in i.get("notes", [])]
    assert any("taken to be text" in n and "text.lower" in n and "culture" in n for n in notes), notes
    validator("program.schema.json").validate(p)
    for text in ("Variables.CreateNewList List=> L\nSET A TO L.Length\n",
                 "Variables.CreateNewDatatable DataTable=> T\nLOOP FOREACH R IN T\n    SET A TO R.Length\nEND\n",
                 "Variables.CreateNewDatatable DataTable=> T\nSET A TO T[0].Trimmed\n",
                 "Variables.CreateNewDatatable DataTable=> T\nSET A TO T.RowsCount.Length\n"):
        _, r = pad2flow.convert_text(text, "t.txt")
        assert any(i["status"] == "unsupported" for i in r["items"]), (text, r["items"])


@pytest.mark.parametrize("line", ["SET A TO X[0]['a']", "SET A TO X.Y['a']", "SET A TO X['a'][0]",
                                  "SET A TO X['it''s']", "Variables.IncreaseVariable Value: X['a'] IncrementValue: 1"])
def test_pad_field_access_that_stays_unsupported(line):
    """prefix が読めない参照と、アクションの出力先の X['名前'] は unsupported のまま。"""
    _, r = pad2flow.convert_text(f"{line}\n", "t.txt")
    assert [i["status"] for i in r["items"]] == ["unsupported"], r["items"]


def test_pad_table_from_an_in_place_update_only_and_column_index_of_its_row():
    """行の R[n] は、行の元の表 T の n 番目の列名で record.get する（approximated）。"""
    p, r = pad2flow.convert_text("Variables.ClearDataTable DataTable: T\nLOOP FOREACH R IN T\n"
                                 "    IF R['a'] = 1 THEN\n    END\n    SET B TO R[0]\nEND\n", "t.txt")
    loop = p["flows"]["main"]["body"][1]["body"]
    assert loop[0]["cond"]["args"][0] == {"op": "record.get", "args": [{"var": "R"}, "a"]}
    assert loop[1]["value"] == {"op": "record.get", "args": [
        {"var": "R"}, {"op": "list.item", "args": [{"op": "table.columns", "args": [{"var": "T"}]}, {"$int": "0"}]}]}
    assert [i["status"] for i in r["items"] if i["action"] == "SET"] == ["approximated"]
    validator("program.schema.json").validate(p)
    p, r = pad2flow.convert_text("Variables.CreateNewDatatable DataTable=> T\nSET G TO T[0]\nLOOP FOREACH R IN T\n"
                                 "    SET B TO $'''%R[1]%%G[0]%'''\nEND\nSET C TO R[i]\n", "t.txt")
    cols = {"op": "table.columns", "args": [{"var": "T"}]}
    assert p["flows"]["main"]["body"][2]["body"][0]["value"] == {"op": "concat", "args": [
        {"op": "text", "args": [{"op": "record.get", "args": [{"var": r}, {"op": "list.item", "args": [cols, {"$int": i}]}]}]}
        for r, i in (("R", "1"), ("G", "0"))]}
    assert any("'R[i]' is not a plain variable name" in i.get("reason", "") for i in r["items"]), r["items"]


@pytest.mark.parametrize("aid", ["WebAutomation.ExtractData.ExtractHtmlTable", "WebAutomation.DataExtraction.ExtractTable",
                                 "WebAutomation.ExtractData.ExtractTableUsingPagingFromAllPages"])
def test_pad_web_table_extraction_is_a_table(aid):
    """Web の表の抽出の出力は Datatable（PAD のアクションの説明）。その行の R[n] は列の位置で読める。"""
    p, r = pad2flow.convert_text(f"{aid} BrowserInstance: B ExtractedData=> T\nLOOP FOREACH R IN T\n"
                                 "    SET A TO R[1]\nEND\n", "t.txt")
    assert p["flows"]["main"]["body"][1]["body"][0]["value"]["args"][1] == {"op": "list.item", "args": [
        {"op": "table.columns", "args": [{"var": "T"}]}, {"$int": "1"}]}
    assert [i["status"] for i in r["items"] if i["action"] == "SET"] == ["approximated"]
    _, r = pad2flow.convert_text("WebAutomation.ExtractData.ExtractList BrowserInstance: B ExtractedData=> T\n"
                                 "LOOP FOREACH R IN T\n    SET A TO R[1]\nEND\n", "t.txt")
    assert [i["status"] for i in r["items"] if i["action"] == "SET"] == ["unsupported"]   # list mode: rows unknown


def test_pad_date_part_of_the_current_datetime():
    """GetCurrentDateTime の出力の .Hour などは date.part。DayOfWeek（曜日名の文字列）と、別の書き込みもある変数は変換しない。"""
    get = "DateTime.GetCurrentDateTime.Local DateTimeFormat: DateTime.DateTimeFormat.DateAndTime CurrentDateTime=> D\n"
    p, r = pad2flow.convert_text(get + "SET H TO D.Hour\n", "t.txt")
    assert p["flows"]["main"]["body"][1]["value"] == {"op": "date.part", "args": [{"var": "D"}, "Hour"]}
    validator("program.schema.json").validate(p)
    for rest in ("SET H TO D.DayOfWeek\n", "SET D TO 1\nSET H TO D.Hour\n"):
        _, r = pad2flow.convert_text(get + rest, "t.txt")
        assert r["items"][-1]["status"] == "unsupported", r["items"]


def test_pad_datetime_add_of_a_datetime_is_date_add():
    """datetime の変数への DateTime.Add は date.add で、出力も datetime（.Year が date.part になる）。
    加算量が変数のとき・入力が datetime と分からないときは今までどおり call で、出力の .Year は変換しない。"""
    get = "DateTime.GetCurrentDateTime.Local DateTimeFormat: DateTime.DateTimeFormat.DateAndTime CurrentDateTime=> D\n"
    add = "DateTime.Add DateTime: {d} TimeToAdd: {n} TimeUnit: DateTime.TimeUnit.Months ResultedDate=> R\nSET Y TO R.Year\n"
    p, r = pad2flow.convert_text(get + add.format(d="D", n="-1"), "t.txt")
    body = p["flows"]["main"]["body"]
    assert body[1]["value"] == {"op": "date.add", "args": [{"var": "D"}, {"$int": "-1"}, "Months"]}
    assert body[2]["value"] == {"op": "date.part", "args": [{"var": "R"}, "Year"]}
    validator("program.schema.json").validate(p)
    p, r = pad2flow.convert_text(get + add.format(d="D", n="$'''-%D.Day%'''"), "t.txt")
    assert p["flows"]["main"]["body"][1]["value"]["args"][1]["op"] == "parseInt"
    assert r["items"][1]["status"] == "approximated"
    for n, status in (("2147483647", "converted"), ("2147483648", "approximated"), ("-2147483649", "approximated")):
        _, r = pad2flow.convert_text(get + add.format(d="D", n=n), "t.txt")
        assert r["items"][1]["status"] == status, (n, r["items"])
    for d, n in (("D", "N"), ("X", "1")):
        p, r = pad2flow.convert_text(get + add.format(d=d, n=n), "t.txt")
        assert p["flows"]["main"]["body"][1]["kind"] == "call"
        assert r["items"][-1]["status"] == "unsupported", r["items"]
    p, _ = pad2flow.convert_text(get + add.format(d="D", n="1").replace("Months", "Weeks"), "t.txt")
    assert p["flows"]["main"]["body"][1]["kind"] == "call"   # not a unit of date.add


def test_pad_datetime_add_of_two_variables_that_add_to_each_other():
    """S = Add(E)・E = Add(S) で、S が datetime から始まれば両方 date.add（型推論が反復のたびに入れ替わらない）。"""
    p, _ = pad2flow.convert_text(
        "DateTime.GetCurrentDateTime.Local CurrentDateTime=> S\n"
        "DateTime.Add DateTime: S TimeToAdd: 6 TimeUnit: DateTime.TimeUnit.Days ResultedDate=> E\n"
        "DateTime.Add DateTime: E TimeToAdd: 1 TimeUnit: DateTime.TimeUnit.Days ResultedDate=> S\n"
        "SET Y TO E.Year\n", "t.txt")
    body = p["flows"]["main"]["body"]
    assert [s.get("value", {}).get("op") for s in body[1:]] == ["date.add", "date.add", "date.part"]


@pytest.mark.parametrize("other", ["LOOP FOREACH R IN U\nEND", "SET R TO U[0]",
                                   "Variables.CreateNewDatatable DataTable=> T",
                                   "Variables.AddColumnToDataTable.AppendColumnToDataTable DataTable: T ColumnName: $'''b'''"])
def test_pad_column_index_of_a_row_from_two_tables_or_a_table_written_twice_stays_unsupported(other):
    """R[n] の列名は T の列から取るので、T を書くアクションが 2 つ以上あると（列が変わりうる）変換しない。"""
    _, r = pad2flow.convert_text("Variables.CreateNewDatatable DataTable=> T\nVariables.CreateNewDatatable DataTable=> U\n"
                                 f"{other}\nLOOP FOREACH R IN T\n    SET B TO R[0]\nEND\n", "t.txt")
    assert any("'R[0]' is not a plain variable name" in i.get("reason", "") for i in r["items"]), r["items"]


@pytest.mark.parametrize("update, converts", [
    ("Variables.AddRowToDataTable.AppendRowToDataTable DataTable: T RowToAdd: ['x']", True),
    ("Variables.DeleteRowFromDataTable DataTable: T RowIndex: 0", True),
    ("Variables.ModifyDataTableItem DataTable: T ColumnNameOrIndex: $'''a''' RowIndex: 0 Value: 1", True),
    ("Variables.SortDataTable.SortWithColumnName DataTable: T ColumnName: $'''a'''", True),
    ("Variables.DeleteEmptyRowsFromDataTable DataTable: T", True),
    ("Variables.AddColumnToDataTable.AppendColumnToDataTable DataTable: T ColumnName: $'''b'''", False),
    ("Variables.DeleteColumnFromDataTable.DeleteColumnWithIndex DataTable: T ColumnIndex: 0", False),
    ("Variables.ClearDataTable DataTable: T", True),
])
def test_pad_column_index_of_a_row_after_in_place_row_updates(update, converts):
    """行だけを変える操作は T の列を変えないので、R[n] の列名を T から取れる。列を足す操作があれば変換しない。"""
    for head in ("Variables.CreateNewDatatable DataTable=> T\n", ""):   # "": T is an input table, only updated in place
        _, r = pad2flow.convert_text(f"{head}{update}\nLOOP FOREACH R IN T\n    SET B TO R[0]\nEND\n", "t.txt")
        status = next(i for i in r["items"] if i["action"] == "SET")["status"]
        assert status == ("approximated" if converts or not head else "unsupported"), (head, r["items"])


def test_pad_reverse_list_and_delete_row_assign_list_reverse_and_table_remove_row():
    """ReverseList・DeleteRowFromDataTable はその場の更新なので、list.reverse・table.removeRow の結果を同じ変数に代入する。"""
    p, r = pad2flow.convert_text("Variables.ReverseList List: L\nVariables.DeleteRowFromDataTable DataTable: T RowIndex: 1\n", "t.txt")
    body = p["flows"]["main"]["body"]
    assert body[0]["var"] == "L" and body[0]["value"] == {"op": "list.reverse", "args": [{"var": "L"}]}
    assert body[1]["var"] == "T" and body[1]["value"] == {"op": "table.removeRow", "args": [{"var": "T"}, {"$int": "1"}]}
    assert [i["status"] for i in r["items"]] == ["converted", "converted"]
    validator("program.schema.json").validate(p)


@pytest.mark.parametrize("column, converts", [("$'''b'''", True), ("$'''1'''", False), ("$'''1.0'''", False), ("1", False), ("C", False)])
def test_pad_modify_data_table_item_assigns_table_set_cell_for_a_literal_column_name(column, converts):
    """ModifyDataTableItem は列名がリテラルの文字列なら table.setCell を代入する。数字や式は列番号かもしれないので変換しない。"""
    p, r = pad2flow.convert_text(f"Variables.ModifyDataTableItem DataTable: T ColumnNameOrIndex: {column} RowIndex: 1 Value: 9\n",
                                 "t.txt")
    assert r["items"][0]["status"] == ("approximated" if converts else "unsupported"), r["items"]
    if converts:
        assert p["flows"]["main"]["body"][0]["value"] == {"op": "table.setCell", "args": [
            {"var": "T"}, {"$int": "1"}, "b", {"$int": "9"}]}
        validator("program.schema.json").validate(p)


def test_pad_remove_duplicate_items_assigns_list_distinct():
    """RemoveDuplicateItemsFromList はその場の更新なので list.distinct の結果を代入する。残す要素と比較は PAD に記載がないので approximated。"""
    p, r = pad2flow.convert_text("Variables.RemoveDuplicateItemsFromList List: L IgnoreCase: True\n"
                                 "Variables.RemoveDuplicateItemsFromList List: L\n", "t.txt")
    body = p["flows"]["main"]["body"]
    assert body[0]["var"] == "L" and body[0]["value"] == {"op": "list.distinct", "args": [{"var": "L"}, True]}
    assert body[1]["value"]["args"][1] is False
    assert [i["status"] for i in r["items"]] == ["approximated", "approximated"]
    validator("program.schema.json").validate(p)
    _, r = pad2flow.convert_text("Variables.RemoveDuplicateItemsFromList List: L IgnoreCase: False NewList=> M\n", "t.txt")
    assert r["items"][0]["status"] == "unsupported"


def test_pad_sort_list_assigns_list_sort():
    """SortList（方向の指定は無い）は list.sort の結果を代入する。文字列の順は PAD と違うかもしれないので approximated。"""
    p, r = pad2flow.convert_text("Variables.SortList.SortList List: L\n", "t.txt")
    assert p["flows"]["main"]["body"][0]["value"] == {"op": "list.sort", "args": [{"var": "L"}]}
    assert r["items"][0]["status"] == "approximated"
    validator("program.schema.json").validate(p)


def test_pad_sort_list_by_property_is_unsupported():
    """SortListByProperty はその場で並べ替える。capability call にすると変更が失われるので unsupported。"""
    p, r = pad2flow.convert_text("Variables.SortList.SortListByProperty List: L Property1: $'''age''' "
                                 "SortDirection1: Variables.SortDirection.Descending\n", "t.txt")
    assert p["flows"]["main"]["body"][0]["kind"] == "unsupported"
    assert r["items"][0]["status"] == "unsupported"


def test_pad_clear_data_table_with_known_columns_assigns_an_empty_table():
    """ClearDataTable は行を消して見出しを残す（PAD のアクションの説明）。列の分かる表なら同じ列の空の表を代入する。"""
    p, r = pad2flow.convert_text("Variables.CreateNewDatatable InputTable: { ^['a', 'b'], [1, 2] } DataTable=> T\n"
                                 "Variables.ClearDataTable DataTable: T\n"
                                 "Variables.AddRowToDataTable.AppendRowToDataTable DataTable: T RowToAdd: [3, 4]\n", "t.txt")
    body = p["flows"]["main"]["body"]
    assert body[1]["var"] == "T" and body[1]["value"] == {"$table": {"columns": ["a", "b"], "rows": []}}
    assert body[2]["value"]["op"] == "table.addRow"   # ClearDataTable は列を変えないので列が分かったまま
    assert [i["status"] for i in r["items"] if "ClearDataTable" in i["action"]] == ["converted"]
    validator("program.schema.json").validate(p)
    p, _ = pad2flow.convert_text("Variables.CreateNewDatatable InputTable: { } DataTable=> T\n"
                                 "Variables.ClearDataTable DataTable: T\n", "t.txt")
    assert p["flows"]["main"]["body"][1]["value"] == {"$table": {"columns": [], "rows": []}}


def test_pad_clear_data_table_with_unknown_columns_filters_out_every_row():
    """列の分からない表の ClearDataTable は、先頭の列で eq "" と ne "" の table.filter を重ねて行を 0 にする（approximated）。"""
    for text in ("Variables.ClearDataTable DataTable: T\n",
                 ("Variables.CreateNewDatatable InputTable: { ^['a'] } DataTable=> T\nVariables.MergeDataTables "
                  "FirstDataTable: T SecondDataTable: U MergeMode: Variables.MergeMode.AddExtraColumns\n"
                  "Variables.ClearDataTable DataTable: T\n"),
                 ("Variables.CreateNewDatatable DataTable=> T\nVariables.CreateNewDatatable DataTable=> T\n"
                  "Variables.ClearDataTable DataTable: T\n")):
        p, r = pad2flow.convert_text(text, "t.txt")
        t, first = {"var": "T"}, {"op": "list.item", "args": [{"op": "table.columns", "args": [{"var": "T"}]}, {"$int": "0"}]}
        assert p["flows"]["main"]["body"][-1] == {**p["flows"]["main"]["body"][-1], "var": "T", "value": {
            "op": "table.filter", "args": [{"op": "table.filter", "args": [t, first, "eq", ""]}, first, "ne", ""]}}
        assert [i["status"] for i in r["items"] if "ClearDataTable" in i["action"]] == ["approximated"], r["items"]
        validator("program.schema.json").validate(p)


def test_pad_rows_count_row_and_cell_of_a_table_variable():
    """表の変数の X.RowsCount・X[i]・X[i][j]・X[i]['列'] は table.rowCount・table.row・table.cell（セルは approximated）。"""
    p, r = pad2flow.convert_text("Variables.CreateNewDatatable DataTable=> T\n"
                                 "SET A TO T.RowsCount\nSET B TO T[0]\nSET C TO T[i][1]\nSET D TO $'''%T[0]['Name']%'''\n",
                                 "t.txt")
    T = {"var": "T"}
    assert [s["value"] for s in p["flows"]["main"]["body"][1:]] == [
        {"op": "table.rowCount", "args": [T]}, {"op": "table.row", "args": [T, {"$int": "0"}]},
        {"op": "table.cell", "args": [T, {"var": "i"}, {"op": "list.item", "args": [{"op": "table.columns", "args": [T]},
                                                                                    {"$int": "1"}]}]},
        {"op": "text", "args": [{"op": "table.cell", "args": [T, {"$int": "0"}, "Name"]}]}]
    assert [i["status"] for i in r["items"] if i["action"] == "SET"] == ["converted", "converted", "approximated", "approximated"]
    validator("program.schema.json").validate(p)


@pytest.mark.parametrize("ref, reason", [("T[0][c]", "is a variable"), ("T[2147483648][0]", "out of the int32 range"),
                                         ("T[0][2147483648]", "out of the int32 range")])
def test_pad_table_cell_with_a_variable_column_or_a_huge_index_is_unsupported(ref, reason):
    _, r = pad2flow.convert_text(f"Variables.CreateNewDatatable DataTable=> T\nSET A TO {ref}\n", "t.txt")
    assert any(reason in i.get("reason", "") for i in r["items"]), r["items"]


def test_pad_table_access_in_a_condition():
    p, r = pad2flow.convert_text("Variables.CreateNewDatatable DataTable=> T\nIF T.RowsCount > 0 THEN\nEND\n"
                                 "IF T[i]['a'] = 1 THEN\nEND\n", "t.txt")
    body = p["flows"]["main"]["body"]
    assert body[1]["cond"]["args"][0] == {"op": "table.rowCount", "args": [{"var": "T"}]}
    assert body[2]["cond"]["args"][0] == {"op": "table.cell", "args": [{"var": "T"}, {"var": "i"}, "a"]}
    assert any("column name is matched exactly" in n for i in r["items"] for n in i.get("notes", [])), r["items"]


def test_pad_row_taken_by_index_reads_its_columns():
    """`SET G TO T[i]`（T は表）の G は行で、G['a'] は record.get。T が表でなければ G は行にならない。"""
    p, r = pad2flow.convert_text("Variables.CreateNewDatatable DataTable=> T\nSET G TO T[i]\nSET A TO G['a']\n", "t.txt")
    body = p["flows"]["main"]["body"]
    assert body[1]["value"] == {"op": "table.row", "args": [{"var": "T"}, {"var": "i"}]}
    assert body[2]["value"] == {"op": "record.get", "args": [{"var": "G"}, "a"]}
    # G が行と分からなくても G['a'] は record.get（「record と見なす」注記つき）。T[0] は T がリストなら list.item。
    p, r = pad2flow.convert_text("Variables.CreateNewList List=> T\nSET G TO T[0]\nSET A TO G['a']\n", "t.txt")
    assert p["flows"]["main"]["body"][1]["value"]["op"] == "list.item"
    for text in ("Variables.CreateNewList List=> T\nSET G TO T[0]\nSET A TO G['a']\n",
                 "SET T TO 1\nSET G TO T[0]\nSET A TO G['a']\n",
                 "Variables.CreateNewDatatable DataTable=> T\nSET G TO T[0]\nSET G TO 1\nSET A TO G['a']\n"):
        p, r = pad2flow.convert_text(text, "t.txt")
        assert p["flows"]["main"]["body"][-1]["value"] == {"op": "record.get", "args": [{"var": "G"}, "a"]}
        assert any("taken to be a record" in n for n in r["items"][-1].get("notes", [])), r["items"][-1]


@pytest.mark.parametrize("ref", ["T[0][1]", "T[0]['a']"])
def test_pad_table_access_of_a_variable_not_known_to_be_a_table_stays_unsupported(ref):
    _, r = pad2flow.convert_text(f"Variables.CreateNewDatatable DataTable=> T\nSET T TO 1\nSET A TO {ref}\n", "t.txt")
    assert any("is not a plain variable name" in i.get("reason", "") for i in r["items"]), r["items"]


def test_pad_loop_with_a_compound_bound():
    """`LOOP i FROM 0 TO T.RowsCount - 1 STEP 1` は行ごと未認識にならず、境界の式を変換する。"""
    p, r = pad2flow.convert_text("Variables.CreateNewDatatable DataTable=> T\nLOOP i FROM 0 TO T.RowsCount - 1 STEP 1\nEND\n",
                                 "t.txt")
    loop = p["flows"]["main"]["body"][1]
    assert loop["kind"] == "forRange"
    assert [i["status"] for i in r["items"] if i["action"] == "LOOP"] == ["approximated"]  # TO の含む・含まないが未確定
    assert loop["to"] == {"op": "sub", "args": [{"op": "table.rowCount", "args": [{"var": "T"}]}, {"$int": "1"}]}
    validator("program.schema.json").validate(p)


@pytest.mark.parametrize("bound", ["FROM 1 TO Trim(N) STEP 1", "FROM Trim(N) TO 3 STEP 1", "FROM 1 TO 3 STEP Trim(N)"])
def test_pad_loop_bound_that_is_a_function_call_is_not_read_as_a_variable(bound):
    """1 トークンの `Trim(N)` は VarRef になるが、PAD の変数名ではないので {"var": "Trim(N)"} にしない。"""
    p, r = pad2flow.convert_text(f"LOOP i {bound}\nEND\n", "t.txt")
    assert p["flows"]["main"]["body"][0]["kind"] == "unsupported"
    assert "Trim(N)" not in p.get("inputs", {})
    assert any("'Trim(N)' is not a plain variable name" in i.get("reason", "") for i in r["items"]), r["items"]


def test_pad_non_ascii_variable_names_are_plain_variables():
    p, _ = pad2flow.convert_text("SET 件数 TO 3\nLOOP i FROM 1 TO 件数 STEP 1\n    SET 顧客名 TO $'''%件数%'''\nEND\n", "t.txt")
    assert p["flows"]["main"]["body"][1]["to"] == {"var": "件数"}
    assert {"件数", "顧客名"} <= set(p["globals"])


def test_pad_password_with_a_function_call_interpolation_is_unsupported():
    _pad_unsupported(f"Ftp.OpenFTPConnection Host: {_q('h')} Password: {_q('%Trim(hunter2)%')} Connection=> C\n")


def test_pad_create_new_datatable_becomes_a_table_literal():
    p, _ = pad2flow.convert_text(
        "Variables.CreateNewDatatable InputTable: { ^['a', 'b'], [$'''x''', 1] } DataTable=> T\n"
        "Variables.CreateNewDatatable InputTable: { } DataTable=> T2\n"
        "Variables.CreateNewDatatable InputTable: { ^['a', 'b'], [$'''%A%''', A / C] } DataTable=> T3\n"
        "Variables.CreateNewDatatable InputTable: { ^['a', 'a'] } DataTable=> T4\n", "t.txt")
    body = p["flows"]["main"]["body"]
    assert body[0]["kind"] == "assign"
    assert body[0]["value"] == {"$table": {"columns": ["a", "b"], "rows": [["x", {"$int": "1"}]]}}
    assert body[1]["value"] == {"$table": {"columns": [], "rows": []}}
    assert body[2]["value"] == {"op": "table.addRow", "args": [
        {"$table": {"columns": ["a", "b"], "rows": []}},
        {"record": {"a": {"op": "text", "args": [{"var": "A"}]}, "b": {"op": "div", "args": [{"var": "A"}, {"var": "C"}]}}}]}
    assert body[3]["kind"] == "unsupported" and "two columns of the same name" in body[3]["reason"]
    validator("program.schema.json").validate(p)


def test_pad_datatable_literal_outside_create_new_datatable_is_a_table_argument():
    p, _ = pad2flow.convert_text("Variables.FilterDataTable DataTable: T FilterParameters: { ^['RULE', 'COLUMN', "
                                 "'OPERATOR', 'VALUE'], [$'''Or''', $'''a''', $'''Equal''', 1] } "
                                 "FilteredDataTable=> F\n", "t.txt")
    assert p["flows"]["main"]["body"][0]["args"]["FilterParameters"] == {"$table": {
        "columns": ["RULE", "COLUMN", "OPERATOR", "VALUE"], "rows": [["Or", "a", "Equal", {"$int": "1"}]]}}


@pytest.mark.parametrize("line", ["ERROR => LastError Reset: True", "ERROR => LastError"])
def test_get_last_error_is_unsupported_with_its_own_reason(line):
    _, r = pad2flow.convert_text(line + "\n", "t.txt")
    [item] = r["items"]
    assert item["status"] == "unsupported" and "Get last error" in item["reason"]


def test_pad_row_column_name_with_spaces():
    """`linha['Valor NF']` の列名の空白で切らずに record.get にする（コーパスの registrar-liquidacao）。"""
    p, r = pad2flow.convert_text("Variables.CreateNewDatatable DataTable=> T\nLOOP FOREACH linha IN T\n"
                                 "    Text.FromNumber Number: linha['Valor NF'] DecimalPlaces: 2 FormattedNumber=> v\nEND\n",
                                 "t.txt")
    assert p["flows"]["main"]["body"][1]["body"][0]["args"]["Number"] == {
        "op": "record.get", "args": [{"var": "linha"}, "Valor NF"]}
    validator("program.schema.json").validate(p)
    assert [i["status"] for i in r["items"] if i["action"] == "Text.FromNumber"] == ["approximated"]


def test_pad_longer_if_and_loop_while_conditions_are_not_cut():
    """`IF a = 1 AND b = 2 THEN` を最初の比較だけにしない。条件全体を式として変換する。"""
    p, _ = pad2flow.convert_text("SET a TO 1\nSET b TO 2\nIF a = 1 AND b = 2 THEN\n    SET c TO 1\nEND\n"
                                 "LOOP WHILE (a) <= (b - 1)\n    SET a TO a + 1\nEND\n", "t.txt")
    body = p["flows"]["main"]["body"]
    a1, b2 = ({"op": "pad.eq", "args": [{"var": v}, {"$int": n}]} for v, n in (("a", "1"), ("b", "2")))
    assert body[2]["cond"] == {"op": "and", "args": [a1, b2]}
    assert body[3]["cond"] == {"op": "le", "args": [{"var": "a"}, {"op": "sub", "args": [{"var": "b"}, {"$int": "1"}]}]}
    validator("program.schema.json").validate(p)


@pytest.mark.parametrize("cond, want", [
    ("NOT Contains(a, $'''x''', False)", {"op": "not", "args": [{"op": "text.contains", "args": [{"var": "a"}, "x"]}]}),
    ("NotContains(a, $'''x''', False)", {"op": "not", "args": [{"op": "text.contains", "args": [{"var": "a"}, "x"]}]}),
    ("NotStartsWith(a, $'''x''', True)",
     {"op": "not", "args": [{"op": "text.startsWith", "args": [{"op": "text.upper", "args": [{"var": "a"}]},
                                                                {"op": "text.upper", "args": ["x"]}]}]}),
])
def test_pad_text_test_functions_in_conditions(cond, want):
    p, r = pad2flow.convert_text(f"SET a TO $'''q'''\nIF {cond} THEN\nEND\n", "t.txt")
    assert p["flows"]["main"]["body"][1]["cond"] == want
    assert r["items"][1]["status"] == "approximated"


def test_pad_case_with_a_text_function_tests_the_switch_subject():
    """`CASE StartsWith(v, False)` tests the SWITCH subject; the parser no longer splits it at the space."""
    p, r = pad2flow.convert_text("SET a TO $'''q'''\nSWITCH a\n    CASE StartsWith($'''x''', False)\n"
                                 "        SET a TO 1\n    CASE = $'''y'''\nEND\n", "t.txt")
    st = p["flows"]["main"]["body"][1]
    assert st["cond"] == {"op": "text.startsWith", "args": [{"var": "a"}, "x"]}
    assert st["else"][0]["cond"]["args"][1] == "y"
    assert "operands assumed to be text" in r["items"][-1]["notes"]


def test_pad_single_quoted_text_keeps_its_spaces_and_parentheses():
    """`'M(2016)'` is one value in a compound condition; `'SELF  PAY'` keeps both of its spaces."""
    p, r = pad2flow.convert_text("SET O TO {{ }}\nIF (O['a'] = 'M(2016)' AND O['d'] = 'SELF  PAY') = True THEN\nEND\n", "t.txt")
    text = json.dumps(p["flows"]["main"]["body"][1]["cond"])
    assert '"M(2016)"' in text and '"SELF  PAY"' in text
    assert r["items"][1]["status"] == "approximated"
    from truestep.pad.dsl.line_parser import _split_tokens
    assert _split_tokens("X.Y Title: 'abc Message: 'c'") == ["X.Y", "Title:", "'abc", "Message:", "'c'"]   # unclosed `'`


def test_pad_unknown_function_in_an_expression_stays_unsupported():
    _, r = pad2flow.convert_text("SET a TO 1\nIF a = 1 OR Blurgle(a) THEN\nEND\n", "t.txt")
    assert r["items"][1]["status"] == "unsupported" and "Blurgle()" in r["items"][1]["reason"]


def test_pad_text_test_functions_stay_unsupported_outside_conditions():
    _, r = pad2flow.convert_text("SET a TO $'''q'''\nSET b TO Contains(a, $'''x''', False)\n", "t.txt")
    assert r["items"][1]["status"] == "unsupported"


def test_pad_not_text_test_inside_a_compound_condition():
    p, _ = pad2flow.convert_text("SET a TO $'''q'''\nIF a = $'''x''' OR NotContains(a, $'''y''', False) THEN\nEND\n", "t.txt")
    assert p["flows"]["main"]["body"][1]["cond"]["args"][1] == {
        "op": "not", "args": [{"op": "text.contains", "args": [{"var": "a"}, "y"]}]}


_EMPTY = {"op": "or", "args": [{"op": "isNull", "args": [{"var": "a"}]}, {"op": "eq", "args": [{"var": "a"}, ""]}]}


@pytest.mark.parametrize("cond, want", [
    ("IsEmpty(a)", _EMPTY),
    ("IsNotEmpty(a)", {"op": "not", "args": [_EMPTY]}),
    ("a = 1 OR IsEmpty(a)", {"op": "or", "args": [{"op": "pad.eq", "args": [{"var": "a"}, {"$int": "1"}]}, _EMPTY]}),
    ("(IsEmpty(a)) = True", {"op": "pad.eq", "args": [_EMPTY, True]}),
])
def test_pad_is_empty_is_null_or_empty_text(cond, want):
    p, r = pad2flow.convert_text(f"SET a TO $'''q'''\nIF {cond} THEN\nEND\n", "t.txt")
    assert p["flows"]["main"]["body"][1]["cond"] == want
    assert r["items"][1]["status"] == "approximated"


@pytest.mark.parametrize("head, fn, count", [
    ("Variables.CreateNewDatatable DataTable=> a\n", "IsEmpty", "table.rowCount"),
    ("Variables.CreateNewList List=> a\n", "IsNotEmpty", "list.count"),
])
def test_pad_is_empty_function_on_a_table_or_list(head, fn, count):
    """知見218(実機): 条件の IsEmpty(T)・IsEmpty(L) は行・要素が 0 なら真。"""
    p, r = pad2flow.convert_text(f"{head}IF {fn}(a) THEN\nEND\n", "t.txt")
    e = {"op": "eq", "args": [{"op": count, "args": [{"var": "a"}]}, {"$int": "0"}]}
    assert p["flows"]["main"]["body"][1]["cond"] == (e if fn == "IsEmpty" else {"op": "not", "args": [e]})
    assert r["items"][1]["status"] == "converted", r["items"]
    validator("program.schema.json").validate(p)


@pytest.mark.parametrize("cond", ["NotIsEmpty(a)", "NotIsNotEmpty(a)", "IsEmpty(a, a)"])
def test_pad_is_empty_other_spellings_stay_unsupported(cond):
    _, r = pad2flow.convert_text(f"SET a TO $'''q'''\nIF {cond} THEN\nEND\n", "t.txt")
    assert r["items"][1]["status"] == "unsupported"


def test_pad_append_row_with_a_positional_list_to_a_table_of_known_columns():
    """RowToAdd のリストは列の順に入る（DataRow.ItemArray、知見124）。表を書くのが 1 個の CreateNewDatatable の
    リテラルだけなら列が分かるので table.addRow のレコードにする。列が分からない・数が違う・リストでないものは unsupported。"""
    head = "Variables.CreateNewDatatable InputTable: { ^['Flow Name', 'Value'] } DataTable=> T\n"
    p, r = pad2flow.convert_text(head + "Variables.AddRowToDataTable.AppendRowToDataTable DataTable: T "
                                 "RowToAdd: [R['Flow Name'], $'''x''']\n", "t.txt")
    assert p["flows"]["main"]["body"][1] | {"origin": None} == {
        "kind": "assign", "var": "T", "origin": None, "value": {"op": "table.addRow", "args": [{"var": "T"}, {"record": {
            "Flow Name": {"op": "record.get", "args": [{"var": "R"}, "Flow Name"]}, "Value": "x"}}]}}
    validator("program.schema.json").validate(p)
    for other, reason in [("", "has 1 values but the table has 2 columns"),
                          ("Variables.CreateNewDatatable DataTable=> T\n", "columns are not known"),
                          ("SET T TO 1\n", "columns are not known"),
                          (("Variables.MergeDataTables FirstDataTable: T SecondDataTable: U "
                            "MergeMode: Variables.MergeMode.AddExtraColumns\n"), "columns are not known"),
                          ("LOOP FOREACH T IN Ts\nEND\n", "columns are not known"),
                          ("CALL F T: 1\n", "columns are not known")]:
        _, r = pad2flow.convert_text(head + other + "Variables.AddRowToDataTable.AppendRowToDataTable DataTable: T "
                                     "RowToAdd: [1]\n", "t.txt")
        assert any(reason in i.get("reason", "") for i in r["items"]), (other, r["items"])
    _, r = pad2flow.convert_text(head + "Variables.AddRowToDataTable.AppendRowToDataTable DataTable: T RowToAdd: L\n",
                                 "t.txt")
    assert any("columns are not known" in i.get("reason", "") for i in r["items"]), r["items"]
    _, r = pad2flow.convert_text("Variables.CreateNewDatatable InputTable: { ^['a', 'a'] } DataTable=> T\n"
                                 "Variables.AddRowToDataTable.AppendRowToDataTable DataTable: T RowToAdd: [1, 2]\n",
                                 "t.txt")
    assert any("columns are not known" in i.get("reason", "") for i in r["items"]), r["items"]
    p, _ = pad2flow.convert_text(head + "Variables.MergeDataTables FirstDataTable: T SecondDataTable: U "
                                 "MergeMode: Variables.MergeMode.IgnoreExtraColumns\n"
                                 "Variables.AddRowToDataTable.AppendRowToDataTable DataTable: T RowToAdd: [1, 2]\n",
                                 "t.txt")
    assert p["flows"]["main"]["body"][-1]["value"]["op"] == "table.addRow"   # 列を足さない merge は列を変えない
    # 他のアクションのリストの引数も list になる（Images と同じ）
    p, _ = pad2flow.convert_text("Excel.FilterCellsFromExcel.FilterSimpleWorksheet Instance: E ColumnNameOrIndex: 1 "
                                 "SimpleFilterValues: [$'''a''', 2]\n", "t.txt")
    assert p["flows"]["main"]["body"][0]["args"]["SimpleFilterValues"] == {"list": ["a", {"$int": "2"}]}


def test_pad_table_literal_as_an_action_argument_is_a_table():
    """引数の表リテラルも CreateNewDatatable と同じく $table（式のセルを含む行は table.addRow）。見出しの無い
    `{[...], ...}` の列名は Column1, Column2, ...（実機未確認）。"""
    p, r = pad2flow.convert_text("Excel.WriteToExcel.WriteCell Instance: E Value: {['a', 1], ['b', 2] } Column: 1 Row: 1\n"
                                 "Excel.WriteToExcel.WriteCell Instance: E Value: { ^['A'], [X] } Column: 1 Row: 1\n", "t.txt")
    b0, b1 = p["flows"]["main"]["body"]
    assert b0["args"]["Value"] == {"$table": {"columns": ["Column1", "Column2"],
                                              "rows": [["a", {"$int": "1"}], ["b", {"$int": "2"}]]}}
    assert b1["args"]["Value"] == {"op": "table.addRow", "args": [{"$table": {"columns": ["A"], "rows": []}},
                                                                   {"record": {"A": {"var": "X"}}}]}
    assert [i["status"] for i in r["items"]] == ["converted"] * 2, r["items"]
    validator("program.schema.json").validate(p)


@pytest.mark.parametrize("sib", ["'a'", "'path'", "$'''path'''", "True"])
def test_pad_sibling_of_a_credential_is_not_tainted(sib):
    # 資格情報の隣の引数を taint すると、出力の "path" などのキーまで伏字になって schema が壊れていた(レビューの指摘)。
    text = f"IF Contains($'''Server=s;Password=hunter2''', {sib}, False) THEN\nEND\nDisplay.ShowMessage Message: 'pw12'\n"
    p, r = pad2flow.convert_text(text, "t.txt")   # conftest checks the schema
    _no_leak(p, r, "hunter2", "<redacted>")


def test_uipath_credential_probe_records_no_assumption(tmp_path):
    """The folded-key probe converts every field once more: it must not leave its own assumptions behind."""
    _p, r = _ui(tmp_path, '<Delay Duration="[TimeSpan.FromSeconds(1.5)]" />')
    assert not [a for a in r["assumptions"] if a["code"] == "double-as-decimal"], r["assumptions"]


def test_pad_is_empty_property_of_a_table_variable():
    """知見217(実機): 表の .IsEmpty は行が 0 なら真（列だけの表で真、行があれば偽）。"""
    p, r = pad2flow.convert_text("Variables.CreateNewDatatable DataTable=> T\nSET A TO T.isEmpty\n", "t.txt")
    assert p["flows"]["main"]["body"][-1]["value"] == {
        "op": "eq", "args": [{"op": "table.rowCount", "args": [{"var": "T"}]}, {"$int": "0"}]}, r["items"]
    validator("program.schema.json").validate(p)
