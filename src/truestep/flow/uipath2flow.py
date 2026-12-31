"""uipath2flow: UiPath project (.xaml files) -> flow program + conversion report.

    python -m truestep.flow.uipath2flow <Main.xaml | project-dir> -o <program.json> --report <report.json>

Every ``.xaml`` file is a flow; ``InvokeWorkflowFile`` becomes ``callFlow``. Control flow
(sequence, if, loops, try/catch, retry scope, switch, tree-shaped flowcharts) is converted; VB.NET
expressions are translated into the flow expression language where an exact or documented
equivalent exists. Every other activity becomes a capability call ``uipath.<activity>``. A construct
that cannot be converted becomes an ``unsupported`` statement and a report item (program.md
section 8); its nested activities are reported as unsupported too.
"""
from __future__ import annotations

import argparse
import dataclasses
import json
import re
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from .convert_common import (
    CONVERTER_VERSION, DEFAULT_LOOP_MAX, MAX_RETRY_DELAY_MS, MAX_RETRY_MAX, loop_max_arg, slug_secret_id, MAYBE_AFTER_EFFECT_NOTE, Report, Unsupported, dumps, finish_redaction, PLAINTEXT_SECRET_DETAIL, SECRET_EXPR_NOTE, INLINE_CREDENTIAL_REASON, VAR_MARK, OTHER_MARK, conn_credential, has_cred_key, source_strings, cred_taint, own_fields, CREDENTIAL_OUTPUT_DETAIL, lit_int, lit_number, loop_bound, lower_camel,
    lst, op, safe_name, valid_name, var,
)
from truestep.uipath.dsl import parse_workflow_file
from truestep.uipath.dsl.xaml_tree import UI_NS, X_NS, _parse_expr, activity_settings_mention
from truestep.uipath import expr as vb

TOOL = "uipath"
CONVERTER = f"uipath2flow {CONVERTER_VERSION}"

_IDENT = re.compile(r"^[A-Za-z_][A-Za-z0-9_]*$")
_TIMESPAN = re.compile(r"^(?:(\d+)\.)?(\d{1,2}):(\d{2}):(\d{2})(?:\.(\d{1,7}))?$")
_ARG = re.compile(r"^(InArgument|OutArgument|InOutArgument)\((.*)\)$")
_NODE_OUT_NAMES = {"result", "results", "output", "status_code", "response_headers", "chosen_button", "exists",
                   "current_index", "out_value"}
_READER_PREFIXES = ("Read", "ExcelRead", "Get", "Execute", "Lookup", "Deserialize", "Generate", "Build", "Filter",
                    "Join", "Merge", "Sort", "Extract", "Select", "Load", "Http", "Download", "UiElementExists",
                    "Verify", "PathExists", "FileExists", "FolderExists", "IsMatch", "Matches", "Replace",
                    "FormatValue", "TextToLeftRight", "WordRead", "Input")
_READER_OUT_NAMES = {"data_table", "content", "text", "value", "file_path", "output_data_table", "output_text",
                     "output_value", "path", "is_match", "files", "count", "mail_messages", "table", "string_value"}
_SECRET_FIELD = re.compile(r"(password|passphrase|secret|secure_string|secure_connection_string|credential|api_?key|token)", re.I)
_CONN_FIELD = re.compile(r"connection_?string", re.I)
# credential_type, credential_name, credentials_source; is_password is a flag that asks for masked input
_NOT_SECRET_FIELD = re.compile(r"_(type|name|source)$|^is_password$", re.I)
# activities whose password/credential field is an OUTPUT: the variable is assigned from a secret reference
_CRED_OUTPUT_NODES = {"GetSecureCredentialNode", "RequestCredentialNode", "GetUsernamePasswordXNode"}


def _is_secret_field(name: str) -> bool:
    return bool(_SECRET_FIELD.search(name)) and not _NOT_SECRET_FIELD.search(name)
_VB_STRING_LITERAL = re.compile(r'^"(?:[^"]|"")*"$')
_RESOURCE_ARG = (("Excel", "workbook"), ("Word", "document"))
_PRES_CLASSES = {"FindAndReplaceTextInPresentationNode", "InsertTextInPresentationNode", "SavePresentationFileAsNode",
                 "InsertSlideNode", "DeleteSlideNode"}
# Office scope fields that are not arguments of its open (source_catalog.py builds the open from the same list).
_SCOPE_NOT_OPEN_ARGS = ("scope_var", "scope_var_named", "body", "display_name")
_SCOPES = {  # class -> (resource kind, resource arg name used by the activities inside, path field)
    "ExcelApplicationCardNode": ("uipath.excel_workbook", "workbook", "workbook_path"),
    "ExcelApplicationScopeNode": ("uipath.excel_workbook", "workbook", "workbook_path"),
    "WordApplicationScopeNode": ("uipath.word_document", "document", "file_name"),
    "PowerPointApplicationScopeNode": ("uipath.powerpoint_presentation", "presentation", "presentation_path"),
}
_LOG_LEVEL = {"trace": "debug", "debug": "debug", "info": "info", "warn": "warn", "warning": "warn", "error": "error", "fatal": "error"}


@dataclass
class Config:
    loop_max: int = DEFAULT_LOOP_MAX


class Local:
    __slots__ = ("name", "type", "ty")

    def __init__(self, name: str, type_: str, ty: str):
        self.name, self.type, self.ty = name, type_, ty


# The converter's type knowledge for raw (non-expression) literal attributes of generic activities, by dataclass
# field name: UiPath arguments declared Boolean / Int32. Everything not listed stays a string.
_BOOL_ARGS = frozenset({
    "overwrite", "overwrite_existing", "override_existing_file", "replace_existing", "is_body_html", "is_draft",
    "use_default_encoding", "recursive", "include_sub_directories", "include_sub_folders", "include_subfolders",
    "create_if_not_exists", "add_headers", "auto_detect_types", "enable_ssl", "mark_as_read", "only_unread_messages",
    "get_attachments", "match_case", "whole_words_only", "keep_extension", "kill_on_timeout", "wait_for_output",
    "use_transaction", "should_quote", "ignore_duplicates", "unicode_support", "skip_unsupported_files",
    "skip_without_permission", "extract_to_a_dedicated_folder", "use_column_header", "is_password",
})
_INT_ARGS = frozenset({"timeout_ms", "cursor_offset_x", "cursor_offset_y", "decimal_digits", "image_dpi"})


def snake_to_camel(s: str) -> str:
    parts = [p for p in s.split("_") if p]
    return parts[0] + "".join(p[:1].upper() + p[1:] for p in parts[1:]) if parts else s


def net_short(type_args: str) -> str:
    """.NET の型の短い名前(小文字)。``x:Int32`` → ``int32``。"""
    return re.split(r"[:.]", type_args.strip())[-1].lower()


def _net_type(type_args: str) -> str:
    """接頭辞を外した .NET の型の名前(小文字)。``scg:List(x:String)`` → ``list(string)``。ジェネリックの外側も比べる。"""
    return re.sub(r"[\w.]+:", "", type_args.replace(" ", "")).lower()


def map_type(type_args: str, rep: Report | None = None, path: str = "") -> tuple[str, str]:
    """(flow type, static type family) of a .NET type name as written in the XAML."""
    t = type_args.strip()
    short = re.split(r"[:.]", t)[-1] if not t.startswith(("scg:", "sco:")) else t
    key = short.lower()
    if key in ("string",):
        return "string", "string"
    if key in ("int32", "int64", "int16", "byte", "int", "integer", "long"):
        return "int", "int"
    if key in ("boolean", "bool"):
        return "bool", "bool"
    if key in ("decimal", "double", "single"):
        if rep is not None and key != "decimal":
            rep.assume("double-as-decimal", path, f"{short} mapped to decimal (open-questions 7)")
        return "decimal", "decimal"
    if key == "datatable":
        return "table", "table"
    if key in ("datarow",):
        return "record", "record"
    m = re.match(r"^(?:scg|sco):(?:List|Collection)\((.+)\)$", t)
    if m:
        inner = map_type(m.group(1), rep, path)[0]
        return (f"list<{inner}>" if inner in ("string", "int", "decimal", "bool", "datetime", "bytes", "record", "table", "any") else "list<any>"), "list"
    # 一次元の配列は Split・配列リテラルの結果と同じ list(知見490)。多次元・ジャグと Byte[](flow の bytes と食い違う)は any
    m = re.match(r"^([^\[\],]+)\[\]$", t)
    if m and re.split(r"[:.]", m.group(1))[-1].lower() != "byte":
        return map_type(f"scg:List({m.group(1)})", rep, path)
    return "any", "any"


def type_default(ty: str) -> Any:
    return {"int": lit_int(0), "decimal": lit_int(0), "bool": False}.get(ty)


_REFERENCE_TYPES = frozenset({
    "System.Object", "System.Exception", "System.IO.FileInfo", "System.IO.DirectoryInfo", "System.Security.SecureString",
    "System.Net.Mail.MailMessage", "System.Data.DataSet", "System.Drawing.Bitmap", "System.Drawing.Image",
    "System.Xml.Linq.XDocument", "Newtonsoft.Json.Linq.JObject", "Newtonsoft.Json.Linq.JArray", "Newtonsoft.Json.Linq.JToken",
    "ui:QueueItem",  # QueueItem は UiPath.Core のクラス(UiPath.System.Activities 22.4.5 の逆コンパイル)
    # UiPath.Core のクラス(UiPath.UIAutomation.Activities.Runtime 26.10.12 の UiPath.UiAutomation.Activities.dll)
    "ui:Browser", "ui:Window", "ui:Image",
    # UiPath.DocumentProcessing.Contracts 2.6.0・UiPath.Persistence.Activities 1.13.0 のクラス
    "UiPath.DocumentProcessing.Contracts.Results.ExtractionResult", "UiPath.DocumentProcessing.Contracts.Dom.Document",
    "UiPath.Persistence.Activities.Model.Task.TaskData"})
# clr-namespace でない xmlns の CLR の名前空間(UiPath.DocumentProcessing.Contracts 2.6.0 の XmlnsDefinition)
_DU_NS = "http://schemas.uipath.com/workflow/activities/document-processing-contracts/"
_XMLNS_CLR = {_DU_NS + "results": "UiPath.DocumentProcessing.Contracts.Results",
              _DU_NS + "dom": "UiPath.DocumentProcessing.Contracts.Dom"}
_REFERENCE_GENERICS = tuple(f"System.Collections.Generic.{g}(" for g in ("Dictionary", "IDictionary", "IEnumerable", "Queue"))


def any_default_is_null(net: str, xmlns: dict[str, str]) -> bool:
    """flow の型が any の .NET の型 ``net`` の既定値が null か。any には DateTime・TimeSpan などの値型も入る(既定値は
    MinValue など、知見352)ので、分かっている参照型のほかは False(参照型も止めすぎる側)。接頭辞はファイルの ``xmlns``
    で名前空間に解決する(同じ名前の別の名前空間の型、たとえば ``ui:Image`` を System.Drawing.Image とみなさない)。"""
    prefix, sep, rest = net.replace(" ", "").partition(":")
    ns = xmlns.get(prefix, "") if sep and "(" not in prefix else ""
    if ns == X_NS:  # x:Object などは XAML の組み込みで System の型
        full = "System." + rest
    elif ns == UI_NS:
        full = "ui:" + rest
    elif ns.startswith("clr-namespace:"):
        full = ns[len("clr-namespace:"):].split(";")[0] + "." + rest
    elif ns in _XMLNS_CLR:
        full = _XMLNS_CLR[ns] + "." + rest
    else:
        return False
    return full in _REFERENCE_TYPES or full.startswith(_REFERENCE_GENERICS)


CSHARP_NOTE = " (the workflow writes expressions in C#, which the converter does not read)"


class UiPathConverter:
    def __init__(self, source: str, files: dict[str, Path], cfg: Config | None = None):
        """``files``: relative posix path (e.g. ``Sub/Foo.xaml``) -> Path."""
        self.cfg = cfg or Config()
        self.entry_rel = ""
        self.source = source
        self.files = files
        self.retry_settings = False  # 知見403: .settings が RetryScope の既定値を上書きしうる(convert_path が設定する)
        self.csharp = False  # 変換中のファイルが C# の式を持つか(convert_flow が設定する)
        self.flow_names: dict[str, str] = {}
        for rel in sorted(files):
            base = safe_name(rel[:-5] if rel.lower().endswith(".xaml") else rel, "flow")
            name, n = base, 2
            while name in self.flow_names.values():
                name, n = f"{base}_{n}", n + 1
            self.flow_names[rel] = name
        self.report = Report(TOOL, CONVERTER, source, safe_name(Path(source).stem or source, "program"))
        self.parsed: dict[str, Any] = {}
        self.sigs: dict[str, dict[str, tuple[str, str]]] = {}   # flow name -> arg -> (direction, flow type)
        self.notes: list[str] = []
        self.res_n = 0
        # per flow
        self.flow = ""
        self.locals: dict[str, dict[str, Any]] = {}
        self.scopes: list[dict[str, Local]] = []
        self.used: set[str] = set()
        self.resources: list[tuple[str, str, str | None]] = []   # (resource name, arg name, handle name)
        self.in_catch = 0

    # ------------------------------------------------------------ entry
    def convert(self, entry_rel: str) -> tuple[dict[str, Any], dict[str, Any]]:
        for rel, p in self.files.items():
            try:
                self.parsed[rel] = parse_workflow_file(p)
            except Exception as e:  # parser: library / state machine / broken XML
                self.parsed[rel] = e
        for rel, wf in self.parsed.items():
            if not isinstance(wf, Exception):
                self.sigs[self.flow_names[rel]] = {
                    k: self.arg_sig(v) for k, v in wf.arguments.items()}
        flows: dict[str, Any] = {}
        self.entry_rel = entry_rel
        for rel in sorted(self.files):
            flows[self.flow_names[rel]] = self.convert_flow(rel)
        program: dict[str, Any] = {
            "truestepFlow": "0.1", "name": self.report.program, "culture": "invariant",
            "source": {"tool": TOOL, "converter": CONVERTER, "file": self.source},
            "entry": self.flow_names[entry_rel], "flows": flows,
        }
        r = self.report
        if r.secrets:
            program["secrets"] = sorted(r.secrets)
        r.note("Convention: activities without a dedicated lowering become capability calls named uipath.<activity> "
               "(the parser's node class, lower camel case); argument names are the parser's field names in lower camel case.")
        r.note("Convention: argument directions of such calls are inferred from field names (results are bound with 'bind'); "
               "these calls are 'approximated' until a catalog defines them.")
        r.note("Convention: a .NET Double/Single is mapped to decimal (open-questions 7).")
        return finish_redaction(r, program)

    @staticmethod
    def arg_sig(t: str) -> tuple[str, str]:
        m = _ARG.match(t)
        if not m:
            return "In", map_type(t)[0]
        return {"InArgument": "In", "OutArgument": "Out", "InOutArgument": "InOut"}[m.group(1)], map_type(m.group(2))[0]

    # ------------------------------------------------------------ flows
    def convert_flow(self, rel: str) -> dict[str, Any]:
        name = self.flow_names[rel]
        wf = self.parsed[rel]
        self.flow, self.locals, self.scopes, self.used, self.resources, self.in_catch = name, {}, [{}], set(), [], 0
        self.csharp = not isinstance(wf, Exception) and bool(wf.extra.get("csharp_expressions"))  # 知見129
        self.net: dict[str, str] = {}  # flow の変数の名前 → .NET の型の短い名前(小文字、知見494)
        root = f"{name}"
        if isinstance(wf, Exception):
            reason = f"workflow file not supported by the parser: {type(wf).__name__}"
            self.report.item(root, rel, "WorkflowFile", "unsupported", "unsupported", reason=reason)
            return {"body": [self.unsupported_stmt(root, rel, reason)]}
        params: dict[str, Any] = {}
        outputs: dict[str, Any] = {}
        notes: list[str] = []
        for argname, t in wf.arguments.items():
            direction, ftype = self.sigs[name][argname]
            inner = re.sub(r"^\w+Argument\((.*)\)$", r"\1", t)
            fname = self.declare(argname, ftype, map_type(inner, self.report, root)[1], flow_level=False, net=inner)
            decl = {"type": ftype}
            if type_default(ftype) is not None and argname not in wf.argument_defaults:
                # 知見342(実機 run 37): Out は型の既定値で始まり、代入しなくても書き戻す。知見350(run 41・42): 入口の In と
                # Invoke で渡さない In・InOut も型の既定値(入口の InOut は類推、未測定)。InOut は params と outputs の両方に付ける
                decl["init"] = type_default(ftype)
            if direction in ("In", "InOut"):
                params[fname] = dict(decl)
            if direction in ("Out", "InOut"):
                outputs[fname] = dict(decl)
            if (direction == "Out" or rel == self.entry_rel) and "init" not in decl and (
                    argname in wf.argument_defaults or (ftype == "any" and not any_default_is_null(inner, wf.xmlns))):
                # 呼ばれるフローの In・InOut は Invoke の側で扱う(渡さないものは args に明示する)
                start = ("its declared default value" + (f" (not measured for {direction})" if direction != "In" else "")
                         if argname in wf.argument_defaults else f"the default value of {inner}")
                notes.append(f"{direction} argument {argname}: UiPath starts it as {start}, flow as null")
        if rel == self.entry_rel and params:
            # UiPath は Main の In・InOut にジョブの入力を渡せる。flow の実行器は入口を引数なしで始める
            notes.insert(0, "the entry workflow's In/InOut arguments cannot be given by the run (flow starts them as when no input is given)")
        flow: dict[str, Any] = {}
        body: list[dict[str, Any]] = []
        self.report.item(root, rel, "WorkflowFile", "approximated" if notes else "converted", "flow", notes=notes or None)
        top = wf.root
        body += self.node(top, f"{root}/root", root_level=True)
        if params:
            flow["params"] = params
        if outputs:
            flow["outputs"] = outputs
        if self.locals.get(name_key(self)):
            flow["locals"] = self.locals[name_key(self)]
        flow["body"] = body
        return flow

    # ------------------------------------------------------------ variables and scopes
    def declare(self, src: str, ftype: str, ty: str, flow_level: bool = True, init: Any = None, net: str = "") -> str:
        base = safe_name(src, "v")
        fname, n = base, 2
        while fname in self.used:
            fname, n = f"{base}_{n}", n + 1
        if fname != src:
            self.report.assume("variable-renamed", self.flow, f"variable {src!r} declared as {fname!r} (flow forbids shadowing)", fname)
        self.used.add(fname)
        self.scopes[-1][src] = Local(fname, ftype, ty)
        if net:
            self.net[fname] = re.split(r"[:.]", net.strip())[-1].lower()
        if flow_level:
            d: dict[str, Any] = {"type": ftype}
            if init is not None:
                d["init"] = init
            self.locals.setdefault(name_key(self), {})[fname] = d
        return fname

    def lookup(self, name: str) -> Local | None:
        for sc in reversed(self.scopes):
            if name in sc:
                return sc[name]
        low = name.lower()
        for sc in reversed(self.scopes):
            for k, v in sc.items():
                if k.lower() == low:
                    return v
        return None

    def declare_variables(self, decls: list[Any], path: str, root_level: bool) -> list[dict[str, Any]]:
        """Declare Sequence/TryCatch variables; returns the assign statements that (re)initialise them."""
        pre: list[dict[str, Any]] = []
        for d in decls:
            ftype, ty = map_type(d.type_arguments, self.report, path)
            default = None
            if d.default is not None or d.default_unreadable:
                try:
                    if d.default_unreadable:  # C# の CSharpValue など(本文を文字列の既定値にしない)
                        raise Unsupported("default value written in a form the parser does not read"
                                          + (CSHARP_NOTE if self.csharp else ""))
                    self.precheck_credentials(d)
                    default = self.default_value(d.default, ty, path)
                except Unsupported as u:
                    self.report.taint(u.taint)
                    fname = self.declare(d.name, ftype, ty, net=d.type_arguments)
                    st = self.unsupported_stmt(path, "Variable.Default", f"default of {d.name}: {u.reason}")
                    self.report.item(f"{path}/var/{d.name}", "Variable.Default", "VariableDecl", "unsupported", "unsupported", reason=u.reason)
                    pre.append(st)
                    continue
            elif root_level:
                default = type_default(ty)
            if root_level:
                self.declare(d.name, ftype, ty, init=default, net=d.type_arguments)
            else:
                fname = self.declare(d.name, ftype, ty, net=d.type_arguments)
                val = default if default is not None else type_default(ty)
                pre.append(self.stmt("assign", path, "Variable", var=fname, value=val))
        return pre

    def default_value(self, text: str, ty: str, path: str) -> Any:
        t = text.strip()
        if t.startswith("[") and t.endswith("]"):
            return self.vb(t[1:-1], path)[0]  # 全角の引用符は parse_vb_expr が揃える(知見395・442)
        return self.literal_value(text, ty)

    @staticmethod
    def literal_value(text: str, ty: str) -> Any:
        if ty == "string" or ty == "any" or ty == "list":
            return text
        if ty == "int":
            try:
                return lit_int(int(text))
            except ValueError:
                raise Unsupported(f"literal {text!r} is not an integer")
        if ty == "decimal":
            try:
                return lit_number(text)
            except Exception:
                raise Unsupported(f"literal {text!r} is not a number")
        if ty == "bool":
            if text.lower() in ("true", "false"):
                return text.lower() == "true"
            raise Unsupported(f"literal {text!r} is not a boolean")
        return text

    # ------------------------------------------------------------ statement helpers
    def origin(self, path: str, action: str) -> dict[str, Any]:
        return {"tool": TOOL, "file": self.source, "path": path, "action": action}

    def stmt(self, kind: str, path: str, action: str, **fields: Any) -> dict[str, Any]:
        d: dict[str, Any] = {"kind": kind}
        d.update(fields)
        d["origin"] = self.origin(path, action)
        return d

    def unsupported_stmt(self, path: str, action: str, reason: str) -> dict[str, Any]:
        return {"kind": "unsupported", "tool": TOOL, "action": action, "reason": reason, "origin": self.origin(path, action)}

    # ------------------------------------------------------------ expressions
    def vb(self, text: str, path: str) -> tuple[Any, str]:
        tree, _ = vb.parse_vb_expr(text)
        if tree is None:
            raise Unsupported(f"VB expression not parsed: {text[:80]}")
        return self.E(tree)

    def given(self, e: Any) -> bool:
        """An optional field is set. In a C# workflow an unset field may be an unread C# expression (知見129)."""
        if e is None and self.csharp:
            raise Unsupported("value missing or written in C#" + CSHARP_NOTE)
        return e is not None

    def expr(self, e: Any, path: str, want: str | None = None) -> tuple[Any, str]:
        """Expr field (VbExpr | Literal | None) -> (flow expression, static type)."""
        if not self.given(e):
            return None, "null"
        if isinstance(e, vb_types().VbExpr):
            return self.vb(e.text, path)
        if isinstance(e, vb_types().Literal):
            ty = want or "string"
            return self.literal_value(e.value, ty), ty
        raise Unsupported(f"expression of type {type(e).__name__}")

    def to_str(self, e: Any, ty: str) -> Any:
        if ty in ("string", "null"):
            return e
        if ty in ("int", "decimal", "bool", "datetime"):
            return op("toString", e)
        self.approx("operand of unknown type converted with text(); VB's own formatting of dates, numbers and "
                    "objects is not reproduced")
        return op("text", e)

    def approx(self, note: str) -> None:
        if note not in self.cur_notes:
            self.cur_notes.append(note)

    cur_notes: list[str] = []

    def integer_index(self, node: Any) -> Any:
        index, ty = self.E(node)
        if ty != "int":
            raise Unsupported("index must be an Integer")
        return index

    def E(self, n: Any) -> tuple[Any, str]:
        T = vb
        if isinstance(n, T.StringLiteral):
            return n.value, "string"
        if isinstance(n, T.NumberLiteral):
            if isinstance(n.value, int) and n.type_char not in ("F", "D"):
                return lit_int(n.value), "int"
            self.report.assume("double-as-decimal", self.flow, f"literal {n.value} (Double) used as decimal")
            return lit_number(n.value), "decimal"
        if isinstance(n, T.BoolLiteral):
            return n.value, "bool"
        if isinstance(n, T.NothingLiteral):
            return None, "null"
        if isinstance(n, T.Paren):
            return self.E(n.inner)
        if isinstance(n, T.Ident):
            return self.ident(n.name)
        if isinstance(n, T.UnaryOp):
            e, ty = self.E(n.operand)
            if n.op == "Not":
                if ty != "bool":  # VB の Not は整数ならビットごと(flow の not は bool だけ)
                    self.approx("operand type not Boolean: Not assumed to be logical (VB Not is bitwise on integers)")
                return op("not", e), "bool"
            if n.op == "-":
                return op("neg", e), ty
            return e, ty
        if isinstance(n, T.ArrayLiteral):
            return lst(*[self.E(i)[0] for i in n.items]), "list"
        if isinstance(n, T.InterpolatedString):
            return self.interpolated(n.raw)
        if isinstance(n, T.BinOp):
            return self.binop(n)
        if isinstance(n, T.Invoke):
            kind = T.invoke_kind(n)
            target = n.target
            if kind == "list":
                return self.E(n.args[0])
            if kind == "split":
                if isinstance(target, T.FuncCall) and target.name.lower() == "split":
                    if len(target.args) != 2:
                        raise Unsupported("Split expects two arguments")
                    items = op("text.split", *[self.E(a)[0] for a in target.args])
                else:
                    items, ty = self.E(target)
                    if ty != "list":
                        raise Unsupported("Split result is not a list")
                return op("list.item", items, self.integer_index(n.args[0])), "string"
            if kind == "cell":
                cell = self.table_cell(target, n.args[0])
                if cell:
                    return cell
            raise Unsupported("expression node Invoke")
        if isinstance(n, T.FuncCall):
            return self.funccall(n)
        if isinstance(n, T.ChainedAccess):
            if (n.members[0].lower() == "item" and len(n.members) == 1 and n.args is not None and len(n.args) == 1
                    and T.invoke_kind(T.Invoke(n.target, n.args)) == "cell"):
                cell = self.table_cell(n.target, n.args[0])  # dt.Rows(i).Item("列") は dt.Rows(i)("列") と同じ
                if cell:
                    return cell
            e, ty = self.E(n.target)
            for i, m in enumerate(n.members):
                args = n.args if (i == len(n.members) - 1 and n.args is not None) else None
                e, ty = self.member(e, ty, m, args)
            return e, ty
        if isinstance(n, T.NewObject):
            raise Unsupported(f"New {n.class_name}(...) in an expression")
        raise Unsupported(f"expression node {type(n).__name__}")

    def table_cell(self, rows: Any, arg: Any) -> tuple[Any, str] | None:
        """``dt.Rows(i)(列)``(知見394・493)。dt が表の変数でなければ None。"""
        loc = self.lookup(rows.name.split(".")[0])
        if not (loc and loc.ty == "table"):
            return None
        table = var(loc.name)
        col, ty = self.E(arg)
        if ty == "int":
            col = op("list.item", op("table.columns", table), col)
        elif ty != "string":
            raise Unsupported("unknown DataTable column type")
        self.cell_notes(by_name=ty == "string")
        return op("table.cell", table, self.integer_index(rows.args[0]), col), "any"

    _CONST = {"string.empty": ("", "string"), "vbcrlf": ("\r\n", "string"), "vblf": ("\n", "string"),
              "vbtab": ("\t", "string"), "environment.newline": ("\r\n", "string"), "vbnewline": ("\r\n", "string")}

    # VB/.NET built-ins from a public-corpus census (names only): `Now` (the current date and
    # time), `Environment` (a .NET class; `Environment.NewLine` is lowered in `_CONST` above),
    # `DateTime`, `StringSplitOptions` and the `System` namespace. None has a lowering, so they
    # are reported as unsupported built-ins instead of the misleading "undeclared variable".
    _VB_BUILTINS = frozenset({"now", "environment", "datetime", "stringsplitoptions", "system"})

    def ident(self, name: str) -> tuple[Any, str]:
        c = self._CONST.get(name.lower())
        if c:
            return c
        parts = name.split(".")
        loc = self.lookup(parts[0])
        if loc is None:
            if parts[0].lower() in self._VB_BUILTINS:
                if len(parts) == 1:
                    raise Unsupported(f"VB/.NET built-in '{parts[0]}' is not supported")
                raise Unsupported(f"VB/.NET built-in '{parts[0]}' is not supported: '{name}'")
            raise Unsupported(f"name '{name}' is not a declared variable or argument")
        e, ty = var(loc.name), loc.ty
        for m in parts[1:]:
            e, ty = self.member(e, ty, m, None)
        return e, ty

    def member(self, e: Any, ty: str, m: str, args: tuple[Any, ...] | None) -> tuple[Any, str]:
        ml = m.lower()
        if ty == "record" and ml == "item" and args is not None and len(args) == 1:
            return self.row_get(e, args[0])
        a = [self.E(x) for x in args] if args is not None else []
        if ty == "error" and ml == "message" and args is None:
            return op("record.get", e, "message"), "string"
        if ml == "tostring" and not a:
            return (e, "string") if ty == "string" else (self.to_str(e, ty), "string")
        if ty in ("string", "any", "null"):
            if ty == "any":
                self.approx("receiver type unknown: assumed to be text")
            if ml == "length" and args is None:
                return op("text.length", e), "int"
            if ml == "toupper" and not a:
                return op("text.upper", e), "string"
            if ml == "tolower" and not a:
                return op("text.lower", e), "string"
            if ml == "trim" and not a:
                return op("text.trim", e), "string"
            if ml in ("startswith", "endswith", "indexof") and len(a) == 1 and not (
                    isinstance(args[0], vb.StringLiteral) and args[0].char):
                # .NET の StartsWith・EndsWith・IndexOf(String) は現在のカルチャで比べる(公式ドキュメント。Char の版と
                # Contains は序数)。U+00AD などの無視される文字や、ICU での "\r\n" の中の "\n" で結果が違う
                self.approx(f"String.{m}(String) compares with the current culture in .NET, flow compares ordinally")
            if ml in ("contains", "startswith", "endswith") and len(a) == 1:
                return op({"contains": "text.contains", "startswith": "text.startsWith", "endswith": "text.endsWith"}[ml], e, a[0][0]), "bool"
            if ml == "replace" and len(a) == 2:
                return op("text.replace", e, a[0][0], a[1][0]), "string"
            if ml == "indexof" and len(a) == 1:
                return op("text.indexOf", e, a[0][0]), "int"
            if ml == "split" and args and len(args) == 1:
                if not isinstance(args[0], vb.StringLiteral) or len(args[0].value) != 1:
                    raise Unsupported("String.Split requires a single-character literal")
                return op("text.split", e, a[0][0]), "list"
            if ml == "substring" and len(a) == 2:
                return op("text.substring", e, a[0][0], a[1][0]), "string"
            if ml == "substring" and len(a) == 1:
                return op("text.substring", e, a[0][0], op("sub", op("text.length", e), a[0][0])), "string"
        if ty == "table" and ml in ("rows", "count") and args is None:
            if ml == "rows":
                return e, "table-rows"
            return op("table.rowCount", e), "int"
        if ty == "table" and ml == "rowcount" and args in (None, ()):  # UiPath の拡張(知見392)
            return op("table.rowCount", e), "int"
        if ty == "table-rows" and ml == "count" and args is None:
            return op("table.rowCount", e), "int"
        if ty == "list" and ml == "count" and args in (None, ()):  # Count() は Enumerable.Count で要素数と同じ
            return op("list.count", e), "int"
        raise Unsupported(f"member '.{m}' on a value of type {ty}")

    @staticmethod
    def bool_cond(a: Any, b: Any, if_true: Any, if_false: Any) -> Any:
        """両辺を評価する Boolean の二項演算(VB の And・Or・大小比較)。a で分け、どちらの枝でも b を真理値として評価する
        (null・非 Boolean で失敗する)。枝は "b"・"!b"・True・False。a は一度だけ書くので、左に連ねても式は線形
        shortcut: b は両方の枝に書くので、右に入れ子にした式(x And (y And z))は深さごとに倍になる。実例が出たら直す"""
        # "b" も and(b, True) にして b を真理値として検査する(素の b は null を黙って返す)
        arm = {"b": op("and", b, True), "!b": op("not", b), True: op("or", b, True), False: op("and", b, False)}
        return op("cond", a, arm[if_true], arm[if_false])

    def binop(self, n: Any) -> tuple[Any, str]:
        o = n.op
        ol = o.lower()
        a, ta = self.E(n.left)
        b, tb = self.E(n.right)
        num = ("int", "decimal")
        if ol in ("is", "isnot"):
            if tb != "null":
                raise Unsupported("Is/IsNot is supported only against Nothing")
            e = op("isNull", a)
            return (e if ol == "is" else op("not", e)), "bool"
        if o == "&":
            return op("concat", self.to_str(a, ta), self.to_str(b, tb)), "string"
        if o == "+":
            if ta == "string" and tb == "string":
                return op("concat", a, b), "string"
            if ta in num and tb in num:
                return op("add", a, b), "decimal" if "decimal" in (ta, tb) else "int"
            self.approx("operand types unknown: '+' modelled as numeric add")
            return op("add", a, b), "any"
        arith = {"-": "sub", "*": "mul", "/": "div", "\\": "idiv", "mod": "mod"}
        if ol in arith:
            name = arith[ol]
            if not (ta in num and tb in num):
                self.approx("operand types unknown: arithmetic may raise TypeMismatch at run time")
            rt = "decimal" if name == "div" or "decimal" in (ta, tb) else ("int" if ta == tb == "int" else "any")
            if name == "div":
                self.report.assume("double-as-decimal", self.flow, "'/' gives a Double in VB; computed as decimal")
            return op(name, a, b), rt
        if o == "^":
            raise Unsupported("operator ^ (no power function in v0)")
        if "string" in (ta, tb) and {ta, tb} <= {"string", "null"} and o in ("=", "<>", "<", ">", "<=", ">="):
            # VB の String の比較(Operators.CompareString)は Nothing を "" とみなす(`s = Nothing` も。pwsh・VB で確認)。
            # flow は null を区別するので、Nothing のリテラルは "" に、リテラルでない側は coalesce で包む
            # 型が null でも式(両方の枝が Nothing の If など)は評価するので、"" にするのは Nothing のリテラル(None)だけ。
            # その式は VB では Object で、遅延バインディングの比較も Nothing を "" とみなす(下の注記)
            a, b = ("" if x is None else x if isinstance(x, str) else op("coalesce", x, "") for x in (a, b))
            ta = tb = "string"
        cmps = ("=", "<>", "<", ">", "<=", ">=")
        zero = type_default(tb if ta == "null" else ta) if o in cmps and (ta == "null") != (tb == "null") else None
        if zero is not None:
            # Nothing は相手の型の既定値として比べる。リテラルは VB の変換、型が null の式(両方の枝が Nothing の If)は
            # Object の遅延バインディングの比較(ConditionalCompareObjectEqual・Less が Nothing を 0・False とみなす。pwsh で確認)
            a, b = (zero if x is None else op("coalesce", x, zero) if t == "null" else x for x, t in ((a, ta), (b, tb)))
            ta = tb = ta if ta != "null" else tb
        if o in ("=", "<>"):
            if (tb == "null" and b is None) or (ta == "null" and a is None):  # Nothing のリテラル。null 型の式は下で評価する
                x, other = (a, ta) if tb == "null" and b is None else (b, tb)
                # VB の `= Nothing` は Nothing を型の既定値にして比べる(int・decimal・bool は上で済み。Object は
                # ConditionalCompareObjectEqual で "" や 0 とも等しい。VB で確認)。Is Nothing と違う
                if other in ("any", "datetime"):
                    self.approx("VB '= Nothing' compares with the type's default value (\"\", 0, MinValue); flow tests null")
                e = op("isNull", x)
                return (e if o == "=" else op("not", e)), "bool"
            if ta == "any" or tb == "any" or ta != tb:
                self.approx("operand types unknown or different: VB '=' coercion is not modelled")
            return op("eq" if o == "=" else "ne", a, b), "bool"
        cmp = {"<": "lt", ">": "gt", "<=": "le", ">=": "ge"}
        if o in cmp:
            if ta == tb == "bool":
                # flow の lt は bool を受けないので論理式にする。VB は True を -1 として比べ True < False
                # (静的な Boolean も Object の遅延バインディングも同じ。dotnet の VB と pwsh で確認)。
                # VB は両辺を評価するので、a で分けたどちらの枝でも b を評価する(bool_cond)
                t, f = {"<": ("!b", False), ">": (False, "b"), "<=": (True, "!b"), ">=": ("b", True)}[o]
                return self.bool_cond(a, b, t, f), "bool"
            if ta != tb or ta == "any":
                self.approx("operand types unknown or different: ordering may raise TypeMismatch at run time")
            return op(cmp[o], a, b), "bool"
        logic = {"and": "and", "andalso": "and", "or": "or", "orelse": "or", "xor": "xor"}
        if ol in logic:
            if ta != "bool" or tb != "bool":
                self.approx("operand types unknown: And/Or/Xor assumed to be boolean (VB also has bitwise forms; "
                            "And/Or are modelled short-circuiting, VB evaluates both sides)")
            elif ol in ("and", "or"):
                # VB の And・Or は短絡しない(両辺を評価する)。flow の and・or は短絡するので a で分けて b を必ず評価する
                return self.bool_cond(a, b, *(("b", False) if ol == "and" else (True, "b"))), "bool"
            return op(logic[ol], a, b), "bool"
        raise Unsupported(f"operator {o}")

    def funccall(self, n: Any) -> tuple[Any, str]:
        name = n.name
        nl = name.lower()
        if "." in name and nl not in ("string.isnullorempty", "string.isnullorwhitespace", "string.join", "timespan.fromseconds"):
            first, rest = name.split(".", 1)
            loc = self.lookup(first)
            if loc is not None:
                e, ty = var(loc.name), loc.ty
                segs = rest.split(".")
                for i, m in enumerate(segs):
                    e, ty = self.member(e, ty, m, n.args if i == len(segs) - 1 else None)
                return e, ty
            raise Unsupported(f"call of {name}()")
        loc = self.lookup(name)
        if loc is not None:
            return self.indexer(loc, name, n.args)
        args = [self.E(x) for x in n.args]
        def A(i: int) -> Any:
            return args[i][0]
        k = len(args)
        if nl == "cstr" and k == 1:
            return self.to_str(args[0][0], args[0][1]), "string"
        if nl in ("cint", "clng", "cdbl", "cdec", "csng") and k == 1 and args[0][1] not in ("string", "int", "decimal"):
            # 型の分からない値(DataRow のセルなど)・Boolean などは VB の変換と toInt・素通しが食い違う
            raise Unsupported(f"{name} of a value of type {args[0][1]}")
        if nl in ("cint", "clng") and k == 1:
            t = args[0][1]
            if t == "string":
                self.approx("CInt/CLng of a string uses parseInt; VB would also parse and round a decimal string")
                return op("parseInt", A(0)), "int"
            if t == "int":
                return A(0), "int"
            return op("toInt", op("math.round", A(0))), "int"
        if nl in ("cdbl", "cdec", "csng") and k == 1:
            self.report.assume("double-as-decimal", self.flow, f"{name} produces decimal")
            return (op("parseDecimal", A(0)) if args[0][1] == "string" else A(0)), "decimal"
        if nl == "isnothing" and k == 1:
            return op("isNull", A(0)), "bool"
        if nl in ("if", "iif") and k == 3:
            t1, t2 = args[1][1], args[2][1]
            # If の Nothing の枝は他方の型になる。値型(int・decimal・bool・Char)では Nothing は 0・False・ChrW(0) で flow の null と違う。
            # IIf は両方の枝を評価する(Nothing の判定の後ろの枝が例外を投げる)ので広げない
            if (nl == "if" and "null" in (t1, t2) and {t1, t2} - {"null"} <= {"string", "list", "record", "table"}
                    and not any(self.has_char(x) for x in n.args[1:])):
                t1 = t2 = ({t1, t2} - {"null"} or {"null"}).pop()
                if t1 == "string":
                    self.approx("a Nothing String stays null in flow; VB treats it as \"\" in comparisons and '&' (the "
                                "converter models '&' and comparisons with a String), other uses are not checked")
            # IIf は関数なので両方の枝を評価する(選ばない枝の例外も投げる)。flow の cond は選んだ枝だけ。読むだけで失敗しない枝なら同じ
            # Ident は `v.Length` のようなメンバーの参照も含む(受け手が Nothing なら例外)ので、ドットの無い名前だけ
            if nl == "iif" and not all(isinstance(x, (vb.StringLiteral, vb.NumberLiteral, vb.BoolLiteral, vb.NothingLiteral))
                                       or isinstance(x, vb.Ident) and "." not in x.name for x in n.args[1:]):
                self.approx("IIf evaluates both branches in VB (an error in the branch not taken is raised); "
                            "flow evaluates only the chosen one")
            return op("cond", A(0), A(1), A(2)), t1 if t1 == t2 else "any"
        if nl == "string.isnullorempty" and k == 1:
            return op("or", op("isNull", A(0)), op("eq", A(0), "")), "bool"
        if nl == "string.isnullorwhitespace" and k == 1:
            return op("or", op("isNull", A(0)), op("eq", op("text.trim", A(0)), "")), "bool"
        if nl == "string.join" and k == 2:
            return op("text.join", A(0), A(1)), "string"
        if nl == "len" and k == 1:
            return op("text.length", A(0)), "int"
        if nl == "ucase" and k == 1:
            return op("text.upper", A(0)), "string"
        if nl == "lcase" and k == 1:
            return op("text.lower", A(0)), "string"
        if nl == "trim" and k == 1:
            return op("text.trim", A(0)), "string"
        raise Unsupported(f"function or indexer {name}()")

    def has_char(self, node: Any) -> bool:
        """部分木に Char のリテラルがあるか(括弧・入れ子の If の中の Char も String と見分けない。広く倒す)。"""
        if isinstance(node, vb.StringLiteral):
            return node.char
        if isinstance(node, (list, tuple)):
            return any(self.has_char(x) for x in node)
        if dataclasses.is_dataclass(node):
            return any(self.has_char(getattr(node, f.name)) for f in dataclasses.fields(node))
        return False

    def indexer(self, loc: Local, name: str, args: Any) -> tuple[Any, str]:
        """``arr(i)``・``list(i)``・``row("列")``(知見492)。"""
        if len(args) == 1 and loc.ty == "list":
            el = loc.type[5:-1] if loc.type.startswith("list<") else "any"
            return (op("list.item", var(loc.name), self.integer_index(args[0])),
                    el if el in ("string", "int", "decimal", "bool", "record", "table") else "any")
        if len(args) == 1 and loc.ty == "record":
            return self.row_get(var(loc.name), args[0])
        raise Unsupported(f"indexer {name}() on a value of type {loc.ty}")

    def row_get(self, row: Any, arg: Any) -> tuple[Any, str]:
        """DataRow の ``row("列")``・``row.Item("列")``(列の名前だけ。列の番号は record の欄の並びを確かめていない)。"""
        col, ty = self.E(arg)
        if ty != "string":
            raise Unsupported("DataRow column by index or of unknown type")
        self.cell_notes(by_name=True)
        return op("record.get", row, col), "any"

    def cell_notes(self, by_name: bool) -> None:
        if by_name:
            self.approx("DataRow column names are matched exactly; .NET also finds a column whose name differs only in case")
        self.approx("an empty cell is null; .NET gives DBNull, which is not Nothing (Is Nothing is False) and "
                    "does not convert to String or a number implicitly (InvalidCastException)")

    def interpolated(self, raw: str) -> tuple[Any, str]:
        body = raw[2:-1]
        parts: list[Any] = []
        buf = ""
        i = 0
        while i < len(body):
            c = body[i]
            if c == '"' and body[i + 1:i + 2] == '"':
                buf += '"'; i += 2; continue
            if c == "{" and body[i + 1:i + 2] == "{":
                buf += "{"; i += 2; continue
            if c == "}" and body[i + 1:i + 2] == "}":
                buf += "}"; i += 2; continue
            if c == "{":
                depth, j, inq = 1, i + 1, False
                while j < len(body) and depth:
                    ch = body[j]
                    if inq:
                        if ch == '"':
                            if body[j + 1:j + 2] == '"':
                                j += 1
                            else:
                                inq = False
                    elif ch == '"':
                        inq = True
                    elif ch == "{":
                        depth += 1
                    elif ch == "}":
                        depth -= 1
                    j += 1
                inner = body[i + 1:j - 1]
                if re.search(r"(?<![\w\"])[,:](?!\s*\")", inner) and not inner.strip().startswith('"'):
                    pass
                if ":" in inner.replace('":"', "") and re.search(r"\w:\w", inner) is None and ":" in inner:
                    raise Unsupported("interpolation with a format specifier")
                if buf:
                    parts.append(buf); buf = ""
                e, ty = self.vb(inner, "")
                parts.append(self.to_str(e, ty))
                i = j
                continue
            buf += c
            i += 1
        if buf:
            parts.append(buf)
        from .convert_common import literal_concat
        return literal_concat(parts) if parts else "", "string"

    def want_var(self, e: Any, what: str) -> Local:
        if isinstance(e, vb_types().VbExpr) and _IDENT.match(e.text.strip()):
            loc = self.lookup(e.text.strip())
            if loc is not None:
                return loc
            raise Unsupported(f"{what} '{e.text.strip()}' is not a declared variable or argument")
        raise Unsupported(f"{what} is not a plain variable" + (CSHARP_NOTE if e is None and self.csharp else ""))

    def cond(self, e: Any, path: str) -> Any:
        if e is None:
            raise Unsupported("missing condition" + (CSHARP_NOTE if self.csharp else ""))
        v, ty = self.expr(e, path, "bool")
        if ty not in ("bool", "any"):
            raise Unsupported(f"condition has type {ty}, not bool")
        return v

    def timespan_ms(self, e: Any) -> int:
        T = vb_types()
        self.given(e)
        if isinstance(e, T.Literal):
            m = _TIMESPAN.match(e.value.strip())
            if m:
                d, h, mi, s, frac = m.groups()
                ms = (((int(d or 0) * 24 + int(h)) * 60 + int(mi)) * 60 + int(s)) * 1000
                return ms + (int((frac + "000")[:3]) if frac else 0)
            raise Unsupported(f"time span literal {e.value!r}")
        if isinstance(e, T.VbExpr):
            tree, _ = vb.parse_vb_expr(e.text)
            if isinstance(tree, vb.FuncCall) and len(tree.args) == 1 and isinstance(tree.args[0], vb.NumberLiteral):
                unit = {"timespan.fromseconds": 1000, "timespan.fromminutes": 60000, "timespan.frommilliseconds": 1,
                        "timespan.fromhours": 3600000}.get(tree.name.lower())
                if unit:
                    return int(round(tree.args[0].value * unit))
            if isinstance(tree, vb.NewObject) and tree.class_name.lower() == "timespan" and all(isinstance(x, vb.NumberLiteral) for x in tree.args) and len(tree.args) == 3:
                h, mi, s = (x.value for x in tree.args)
                return int(((h * 60 + mi) * 60 + s) * 1000)
        raise Unsupported("duration is not a literal time span")

    # ------------------------------------------------------------ nodes
    def node(self, n: Any, path: str, root_level: bool = False) -> list[dict[str, Any]]:
        """Converts one activity. Its notes live in its own list (a child never changes the notes of
        its container); an unsupported activity leaves no trace of its partial work."""
        saved_notes, self.cur_notes = self.cur_notes, []
        mark_items, mark_assume = len(self.report.items), len(self.report.assumptions)
        scopes = len(self.scopes)
        res = len(self.resources)
        try:
            self.precheck_credentials(n)
            return self._node(n, path, root_level)
        except Unsupported as u:
            del self.report.items[mark_items:]
            del self.report.assumptions[mark_assume:]
            del self.scopes[scopes:]
            del self.resources[res:]
            self.report.taint(u.taint)
            return self.fail(n, path, u.reason)
        finally:
            self.cur_notes = saved_notes

    def fail(self, n: Any, path: str, reason: str) -> list[dict[str, Any]]:
        action = self.action_name(n)
        self.report.item(path, action, type(n).__name__, "unsupported", "unsupported", reason=reason)
        self.mark(n, path, "unsupported", f"inside unsupported {path}")
        return [self.unsupported_stmt(path, action, reason)]

    @staticmethod
    def action_name(n: Any) -> str:
        c = type(n).__name__
        if c == "UnknownActivityNode":
            return re.sub(r"^\{[^}]*\}", "", n.tag)
        return c[:-4] if c.endswith("Node") else c

    def done(self, n: Any, path: str, emits: str, notes: list[str] | None = None, status: str | None = None) -> None:
        all_notes = [*self.cur_notes, *(notes or [])]
        st = status or ("approximated" if self.cur_notes else "converted")
        self.report.item(path, self.action_name(n), type(n).__name__, st, emits, notes=all_notes or None)

    # generic traversal of nested nodes
    def child_nodes(self, obj: Any, path: str) -> list[tuple[Any, str]]:
        """Directly nested activities of ``obj`` with generic paths (arms are looked through)."""
        out: list[tuple[Any, str]] = []
        if not dataclasses.is_dataclass(obj):
            return out
        for f in dataclasses.fields(obj):
            v = getattr(obj, f.name)
            items = v if isinstance(v, list) else [v]
            for i, x in enumerate(items):
                if x is None or not dataclasses.is_dataclass(x) or isinstance(x, type):
                    continue
                cn = type(x).__name__
                p = f"{path}/{f.name}" + (f"/{i}" if isinstance(v, list) else "")
                if cn.endswith("Node"):
                    out.append((x, p))
                elif cn in ("CatchArm", "SwitchArm", "FlowSwitchArm"):
                    out += self.child_nodes(x, p)
        return out

    def mark(self, n: Any, path: str, status: str, reason: str, stack: tuple[int, ...] = ()) -> None:
        stack = (*stack, id(n))
        for c, p in self.child_nodes(n, path):
            if id(c) in stack:   # a cycle of a flowchart: the node is already reported on this path
                continue
            self.report.item(p, self.action_name(c), type(c).__name__, status, "unsupported" if status == "unsupported" else "none",
                             reason=reason if status == "unsupported" else None,
                             notes=[reason] if status != "unsupported" else None)
            self.mark(c, p, status, reason, stack)

    def block(self, nodes: list[Any], path: str) -> list[dict[str, Any]]:
        out: list[dict[str, Any]] = []
        for i, c in enumerate(nodes):
            out += self.node(c, f"{path}/{i}")
        return out

    def _node(self, n: Any, path: str, root_level: bool) -> list[dict[str, Any]]:
        c = type(n).__name__
        if c in ("SequenceXNode", "ExcelProcessScopeXNode", "ExcelApplicationCardNode", "ReadRangeXNode",
                 "WriteRangeXNode", "ClearRangeXNode"):
            from truestep.uipath.dsl.traversal import modern_excel_issue

            issue = modern_excel_issue([n], flow=True)
            if issue:
                raise Unsupported(issue)
        if c == "SetValueNode" and n.unsupported_options:  # 知見483: 既定でない Classic の設定は確かめていない
            raise Unsupported(f"Set Text with unconfirmed Classic options ({', '.join(n.unsupported_options)})")
        h = getattr(self, f"n_{c}", None)
        if h is not None:
            return h(n, path, root_level) if c in ("SequenceNode", "SequenceXNode", "FlowchartNode") else h(n, path)
        if c in _SCOPES:
            return self.n_office_scope(n, path)
        # a node with nested activities that has no dedicated lowering
        if self.child_nodes(n, path):
            raise Unsupported(f"container activity {self.action_name(n)} has no flow equivalent")
        if c == "UnknownActivityNode":
            raise Unsupported(n.reason or f"activity {self.action_name(n)} is not recognised by the parser")
        return self.generic_call(n, path)

    # ---- control flow
    def n_SequenceNode(self, n: Any, path: str, root_level: bool = False) -> list[dict[str, Any]]:
        if not root_level:
            self.scopes.append({})
        pre = self.declare_variables(n.variables, path, root_level)
        body = self.block(n.body, f"{path}/body")
        if not root_level:
            self.scopes.pop()
        self.done(n, path, "inline", ["sequence is inlined"] if not root_level else None)
        return [*pre, *body]

    n_SequenceXNode = n_SequenceNode

    def n_ReadRangeXNode(self, n: Any, path: str) -> list[dict[str, Any]]:
        classic = vb_types().ExcelReadRangeNode(sheet_name=n.sheet_name, data_table=n.data_table,
                                               add_headers=n.add_headers, display_name=n.display_name)
        return self.generic_call(classic, path)

    def n_ExcelProcessScopeXNode(self, n: Any, path: str) -> list[dict[str, Any]]:
        self.done(n, path, "inline", ["Excel process settings ignored"], status="approximated")
        return self.block(n.body, f"{path}/body")

    def n_AssignNode(self, n: Any, path: str) -> list[dict[str, Any]]:
        loc = self.want_var(n.target, "assignment target")
        v, ty = self.expr(n.value, path, loc.ty if loc.ty in self._SCALAR else None)
        self.no_implicit_conversion(ty, loc.ty, "assigning")
        narrow = self.narrowing(self.net.get(loc.name), v)
        if narrow:
            raise Unsupported(f"assigning {narrow} to a variable of .NET type {self.net[loc.name]} "
                              "(VB narrows it: overflow or lost precision)")
        st = self.stmt("assign", path, "Assign", var=loc.name, value=v)
        self.done(n, path, "assign")
        return [st]

    _SCALAR = ("int", "decimal", "bool", "string")

    def no_implicit_conversion(self, ty: str, to: str, what: str) -> None:
        """VB は型の違う値を暗黙に変換する(Nothing も Integer では 0)。flow は値をそのまま入れる。int → decimal は仕様の広げる変換(知見494)。"""
        if to in self._SCALAR and ty != to and (ty, to) not in (("null", "string"), ("int", "decimal")):
            raise Unsupported(f"{what} a value of type {ty} to a variable of type {to} (VB converts it implicitly)")

    _INT_RANK = {"byte": 1, "int16": 2, "int32": 3, "int": 3, "integer": 3, "int64": 4, "long": 4}

    def narrowing(self, t: str | None, value: Any) -> str:
        """flow の int・decimal はいくつもの .NET の型をまとめる。値が読む変数の .NET の型から .NET の型 t(net_short の形)へ
        縮める変換になるなら、その説明。

        shortcut: 値の中の変数だけを見る(CLng(…) などの関数の結果の .NET の型は見ない)。
        """
        if t not in self._INT_RANK and t not in ("single", "double", "decimal"):
            return ""
        names: set[str] = set()
        def walk(x: Any) -> None:
            if isinstance(x, dict):
                if isinstance(x.get("var"), str):
                    names.add(x["var"])
                for y in x.values():
                    walk(y)
            elif isinstance(x, list):
                for y in x:
                    walk(y)
        walk(value)
        for n in sorted(names):
            s = self.net.get(n)
            if s in self._INT_RANK:
                if (t in self._INT_RANK and self._INT_RANK[s] > self._INT_RANK[t]) or t == "single" or (t == "double" and s == "int64"):
                    return f"a value computed from {n} ({s})"
            elif s in ("single", "double", "decimal") and s != t and not (t == "double" and s == "single"):
                return f"a value computed from {n} ({s})"
        return ""

    def n_MultipleAssignNode(self, n: Any, path: str) -> list[dict[str, Any]]:
        out = []
        for i, a in enumerate(n.assignments):
            out += self.n_AssignNode(a, f"{path}/assignments/{i}")
        self.done(n, path, "assign")
        return out

    def n_IfNode(self, n: Any, path: str) -> list[dict[str, Any]]:
        cond = self.cond(n.condition, path)
        st = self.stmt("if", path, "If", cond=cond, then=self.block(n.then_body, f"{path}/then_body"))
        if n.else_body:
            st["else"] = self.block(n.else_body, f"{path}/else_body")
        self.done(n, path, "if")
        return [st]

    def n_IfElseIfNode(self, n: Any, path: str) -> list[dict[str, Any]]:
        # 知見464: 旧版は条件をすべて先に評価する。flow の if の連鎖では表せないので変換しない。
        raise Unsupported("IfElseIf (legacy) is not converted to flow")

    def n_IfElseIfV2Node(self, n: Any, path: str) -> list[dict[str, Any]]:
        def build(k: int) -> list[dict[str, Any]]:
            if k >= len(n.else_ifs):
                return self.block(n.else_body, f"{path}/else_body")
            b = n.else_ifs[k]
            bp = f"{path}/else_ifs/{k}"
            cond = self.cond(b.condition, bp)
            st = self.stmt("if", bp, "ElseIf", cond=cond, then=self.block(b.then_body, f"{bp}/then_body"))
            self.report.item(bp, "ElseIf", "IfElseIfBlockNode", "converted", "if")
            rest = build(k + 1)
            if rest:
                st["else"] = rest
            return [st]

        st = self.stmt("if", path, "IfElseIf", cond=self.cond(n.condition, path), then=self.block(n.then_body, f"{path}/then_body"))
        rest = build(0)
        if rest:
            st["else"] = rest
        self.done(n, path, "if")
        return [st]

    def loop_var(self, name: str, ftype: str, ty: str) -> str:
        return self.declare(name, ftype, ty)

    def max_for(self, path: str, what: str, literal: int | None = None) -> int:
        m, d = loop_bound(literal, self.cfg.loop_max)
        if d:
            self.report.assume("loop-max-default", path, f"{what} has no literal iteration count; max chosen by the converter", m)
        elif literal is not None and m < literal:
            self.report.assume("loop-max-clamped", path, f"{what} needs {literal} iterations; max clamped to the converter limit "
                               "(the run ends with a terminal LoopLimitExceeded)", m)
        return m

    def n_ForEachNode(self, n: Any, path: str) -> list[dict[str, Any]]:
        if n.max_iterations is not None or n.current_index is not None or n.has_condition:  # 知見515
            raise Unsupported("For Each with MaxIterations, CurrentIndex or Condition is not modeled")
        coll, cty = self.expr(n.values, path)
        ftype, ty = map_type(n.type_arguments, self.report, path)
        if cty not in ("list", "table", "table-rows", "any") or (cty != "list" and cty != "any" and ftype not in ("record", "any")):
            # flow の forEach はリストと表(行は record)だけを回す。String の Char などは実行時の TypeMismatch になる
            raise Unsupported(f"For Each of {n.type_arguments} over a {cty}: flow iterates lists and tables of rows only")
        if cty != "any" and ((n.kind == "row") != (cty == "table") or (n.kind == "wf" and cty == "table-rows")):
            # ForEachRow は DataTable だけ。ui:ForEach の Values は IEnumerable で DataTable は IEnumerable でない。ForEach<T> の
            # Values は IEnumerable<T> で DataRowCollection は IEnumerable<DataRow> でない(pwsh で確認、知見499)。any は見ない
            raise Unsupported(f"For Each ({n.kind}) over a {cty}")
        var = coll["var"] if isinstance(coll, dict) and set(coll) == {"var"} else None
        loc = next((v for sc in self.scopes for v in sc.values() if v.name == var), None)  # flow の名前(改名の後)で探す
        m = re.fullmatch(r"list<(\w+)>", loc.type) if loc else None
        if m:
            # UiPath の ForEach は要素ごとに (T) でキャストする(逆コンパイルで確認)。Int32 → Int64・Double → Decimal も
            # InvalidCastException(pwsh で確認)なので .NET の型の名前で比べる。要素の型の分からないリスト(any)は Object だけ
            # self.net は List(…) の要素の型を "int32)"、配列を "string[]" の形で持つ。残りに ")" があれば入れ子で分からない
            elem = re.sub(r"\)$|\[\]$", "", self.net.get(var, ""))
            item = net_short(n.type_arguments)
            if n.kind == "wf":
                # IEnumerable<T> へのキャスト。参照型の要素は共変(List(Of String) は IEnumerable(Of Object))、値型は共変でない
                # (List(Of Int32) は IEnumerable(Of Object) でない、pwsh で確認)。Object へは知っている参照型だけ通す
                ok = (item == elem or (item == "object" and elem in ("string", "datarow", "datatable", "exception"))
                      if elem else m.group(1) != "any" and ftype == m.group(1))
            elif m.group(1) == "any":
                ok = ftype == "any" and (not elem or ")" in elem or item in ("object", elem))
            else:
                ok = item == "object" or (item == elem if elem else ftype == m.group(1))
            if not ok:
                raise Unsupported(f"For Each of {n.type_arguments} over a {loc.type}")
        self.scopes.append({})
        fname = self.declare(n.item_var, ftype, ty, net=n.type_arguments)
        body = self.block(n.body, f"{path}/body")
        self.scopes.pop()
        st = self.stmt("forEach", path, "ForEach", var=fname, **{"in": coll}, max=self.max_for(path, "ForEach"), body=body)
        self.done(n, path, "forEach")
        return [st]

    def n_RepeatNumberOfTimesXNode(self, n: Any, path: str) -> list[dict[str, Any]]:
        cnt, _ = self.expr(n.number_of_times, path, "int")
        start, _ = self.expr(n.start_at, path, "int") if self.given(n.start_at) else (lit_int(0), "int")
        literal = None
        if isinstance(cnt, dict) and "$int" in cnt and start == lit_int(0):
            literal = int(cnt["$int"])
        self.scopes.append({})
        fname = self.loop_var(n.item_var, "int", "int")
        body = self.block(n.body, f"{path}/body")
        self.scopes.pop()
        to = op("sub", op("add", start, cnt), lit_int(1))
        st = self.stmt("forRange", path, "RepeatNumberOfTimes", var=fname, **{"from": start, "to": to}, max=self.max_for(path, "RepeatNumberOfTimes", literal), body=body)
        self.done(n, path, "forRange", ["a count of 0 still runs the body once is NOT modelled: forRange needs from <= to" ] if False else None)
        return [st]

    def n_WhileNode(self, n: Any, path: str) -> list[dict[str, Any]]:
        if n.max_iterations is not None or n.current_index is not None:  # 知見513: UiPath は上限で例外なしに抜ける
            raise Unsupported("loop with MaxIterations or CurrentIndex is not modeled")
        cond = self.cond(n.condition, path)
        st = self.stmt("while", path, "While", cond=cond, max=self.max_for(path, "While"), body=self.block(n.body, f"{path}/body"))
        self.done(n, path, "while")
        return [st]

    def n_DoWhileNode(self, n: Any, path: str) -> list[dict[str, Any]]:
        if n.max_iterations is not None or n.current_index is not None:  # 知見513: UiPath は上限で例外なしに抜ける
            raise Unsupported("loop with MaxIterations or CurrentIndex is not modeled")
        cond = self.cond(n.condition, path)
        st = self.stmt("while", path, "DoWhile", cond=cond, testAfter=True, max=self.max_for(path, "DoWhile"), body=self.block(n.body, f"{path}/body"))
        self.done(n, path, "while")
        return [st]

    def n_BreakNode(self, n: Any, path: str) -> list[dict[str, Any]]:
        self.done(n, path, "break")
        return [self.stmt("break", path, "Break")]

    def n_ContinueNode(self, n: Any, path: str) -> list[dict[str, Any]]:
        self.done(n, path, "continue")
        return [self.stmt("continue", path, "Continue")]

    def n_ReturnNode(self, n: Any, path: str) -> list[dict[str, Any]]:
        self.done(n, path, "return")
        return [self.stmt("return", path, "Return")]

    def switch_subject(self, expression: Any, arms: Any, ty: str, path: str) -> Any:
        """Switch<T>・FlowSwitch<T> は式を 1 度だけ T の値にして辞書を引く(知見473)。if の連鎖の eq は式を case ごとに
        評価し、型を変換しないので、T と同じ型の変数・リテラルのときだけ変換する。"""
        subject, sty = self.expr(expression, path, ty if ty != "any" else None)
        if ty == "any" or sty != ty:
            raise Unsupported(f"Switch of {ty} on a value of type {sty}: the conversion to the case type is not modeled")
        if isinstance(subject, dict) and set(subject) != {"var"}:
            raise Unsupported("Switch on an expression: the if chain would evaluate it once per case")
        if any(a.key is not None and a.key.startswith("{") for a in arms):
            raise Unsupported("Switch case key that is a markup extension ({x:Null}) or not an x:Key attribute")
        return subject

    def n_SwitchNode(self, n: Any, path: str) -> list[dict[str, Any]]:
        ftype, ty = map_type(n.type_arguments, self.report, path)
        subject = self.switch_subject(n.expression, n.arms, ty, path)
        # パーサーは Default を先頭に置く。Default は case がどれも一致しないときの最後の else(知見473)
        order = sorted(range(len(n.arms)), key=lambda i: n.arms[i].key is None)

        def build(k: int) -> list[dict[str, Any]]:
            if k >= len(order):
                return []
            a = n.arms[order[k]]
            ap = f"{path}/arms/{order[k]}"
            if a.key is None:
                return self.block(a.body, ap)
            key = self.literal_value(a.key, ty)
            st = self.stmt("if", path, "Case", cond=op("eq", subject, key), then=self.block(a.body, ap))
            rest = build(k + 1)
            if rest:
                st["else"] = rest
            return [st]

        out = build(0)
        self.done(n, path, "if", ["Switch lowered to an if chain"])
        return out

    def n_TryCatchNode(self, n: Any, path: str) -> list[dict[str, Any]]:
        self.scopes.append({})
        pre = self.declare_variables(n.variables, path, False)
        body = [*pre, *self.block(n.try_body, f"{path}/try_body")]
        catches = []
        notes: list[str] = []
        for k, arm in enumerate(n.catches):
            ap = f"{path}/catches/{k}"
            codes = ["*"] if exception_code(arm.exception_type) == "uipath.Exception" else [exception_code(arm.exception_type)]
            if codes != ["*"]:
                notes.append(f"exception type {arm.exception_type} mapped to the error code {codes[0]} (the catalog must declare it); "
                             "the .NET type hierarchy is not modelled: only this exact type is caught")
            self.scopes.append({})
            entry: dict[str, Any] = {"codes": codes}
            if arm.var_name:
                entry["as"] = self.declare(arm.var_name, "record", "error")
            self.in_catch += 1
            try:
                entry["body"] = self.block(arm.body, ap)
            finally:
                self.in_catch -= 1
            self.scopes.pop()
            catches.append(entry)
        fin = self.block(n.finally_body, f"{path}/finally_body") if n.finally_body else None
        self.scopes.pop()
        if not catches and fin is None:
            self.done(n, path, "inline", ["TryCatch without catches or finally is inlined"])
            return body
        st = self.stmt("try", path, "TryCatch", body=body)
        if catches:
            st["catch"] = catches
        if fin is not None:
            st["finally"] = fin
        if catches:
            self.report.assume("catch-before-effect-only", path,
                               "MaybeAfterEffect errors are not handled (program.md section 4.1); the source handled all errors",
                               [c for e in catches for c in e["codes"]])
            notes.append(MAYBE_AFTER_EFFECT_NOTE)
            self.done(n, path, "try", notes, status="approximated")
        else:
            self.done(n, path, "try", notes)
        return [st]

    def n_RetryScopeNode(self, n: Any, path: str) -> list[dict[str, Any]]:
        if n.condition_has_body:
            raise Unsupported("RetryScope with a condition activity")
        if n.unread_properties:
            raise Unsupported(f"RetryScope with {', '.join(n.unread_properties)} set in a form that could not be read")
        if n.continue_on_error not in (None, vb_types().Literal(value="False")):
            raise Unsupported("RetryScope with ContinueOnError set")
        if self.retry_settings and (n.number_of_retries is None or n.retry_interval is None):
            raise Unsupported("RetryScope with an omitted option that the project's activity settings (.settings) may override")
        def lit(e: Any, default: int) -> int:
            if e is None:
                return default
            v, _ = self.expr(e, path, "int")
            if isinstance(v, dict) and "$int" in v:
                return int(v["$int"])
            raise Unsupported("RetryScope count is not a literal")
        retries = lit(n.number_of_retries, 3)
        if not 1 <= retries <= MAX_RETRY_MAX:
            raise Unsupported(f"RetryScope count outside 1..{MAX_RETRY_MAX}")
        delay = self.timespan_ms(n.retry_interval) if n.retry_interval is not None else 5000
        # 知見403: UiPath.System.Activities の既定。プロジェクト設定による上書きは読まない。
        if n.number_of_retries is None:
            self.report.assume("uipath-default", path, "RetryScope NumberOfRetries not set: UiPath default 3 used", 3)
        if n.retry_interval is None:
            self.report.assume("uipath-default", path, "RetryScope RetryInterval not set: UiPath default 5 s used", 5000)
        st = self.stmt("retry", path, "RetryScope", max=retries, delayMs=min(delay, MAX_RETRY_DELAY_MS), on=["*"],
                       body=self.block(n.body, f"{path}/body"))
        self.report.assume("catch-before-effect-only", path,
                           "MaybeAfterEffect errors are not retried (program.md section 4.2); the source retried all errors", ["*"])
        self.done(n, path, "retry", ["NumberOfRetries taken as the total number of attempts", MAYBE_AFTER_EFFECT_NOTE],
                  status="approximated")
        return [st]

    def n_ThrowNode(self, n: Any, path: str) -> list[dict[str, Any]]:
        e = n.exception
        if isinstance(e, vb_types().VbExpr):
            tree, _ = vb.parse_vb_expr(e.text)
            if isinstance(tree, vb.NewObject) and len(tree.args) == 1:
                t = tree.class_name.split(".")[-1]
                code = exception_code(tree.class_name)
                msg, ty = self.E(tree.args[0])
                st = self.stmt("throw", path, "Throw", code=code, message=self.to_str(msg, ty))
                self.done(n, path, "throw", [f"exception type {t} raised as the error code {code}, the code a Catch of this type matches"])
                return [st]
        raise Unsupported("Throw of an exception that is not 'New <Type>(message)'")

    def n_RethrowNode(self, n: Any, path: str) -> list[dict[str, Any]]:
        if not self.in_catch:
            raise Unsupported("Rethrow outside a catch")
        self.done(n, path, "rethrow")
        return [self.stmt("rethrow", path, "Rethrow")]

    def n_TerminateWorkflowNode(self, n: Any, path: str) -> list[dict[str, Any]]:
        if n.exception is not None:
            raise Unsupported("TerminateWorkflow with an Exception")
        fields: dict[str, Any] = {"outcome": "failed"}
        if self.given(n.reason):
            m, ty = self.expr(n.reason, path)
            fields["message"] = self.to_str(m, ty)
        st = self.stmt("stop", path, "TerminateWorkflow", **fields)
        self.done(n, path, "stop")
        return [st]

    def n_DelayNode(self, n: Any, path: str) -> list[dict[str, Any]]:
        ms = self.timespan_ms(n.duration)
        if not 0 <= ms <= 3_600_000:
            raise Unsupported("Delay outside 0..3600 seconds")
        st = self.stmt("wait", path, "Delay", ms=lit_int(ms))
        self.done(n, path, "wait")
        return [st]

    def n_LogMessageNode(self, n: Any, path: str) -> list[dict[str, Any]]:
        level = _LOG_LEVEL.get((n.level or "info").lower())
        if level is None:
            raise Unsupported(f"log level {n.level!r}")
        m, ty = self.expr(n.message, path)
        st = self.stmt("log", path, "LogMessage", level=level, message=self.to_str(m, ty))
        self.done(n, path, "log", ["Trace/Fatal map to debug/error"] if (n.level or "").lower() in ("trace", "fatal") else None)
        return [st]

    def n_WriteLineNode(self, n: Any, path: str) -> list[dict[str, Any]]:
        # 知見391: text=None は読めなかった形。空行と確定したときだけ空文字。
        if n.has_text_writer:
            raise Unsupported("WriteLine with a TextWriter")
        if not n.blank_line:
            self.given(n.text)
        if n.text is None and not n.blank_line:
            raise Unsupported("WriteLine with no Text captured")
        m, ty = self.expr(vb_types().Literal(value="") if n.blank_line else n.text, path)
        st = self.stmt("log", path, "WriteLine", level="info", message=self.to_str(m, ty))
        self.done(n, path, "log", ["output panel text written to the run log"], status="approximated")
        return [st]

    def n_CommentNode(self, n: Any, path: str) -> list[dict[str, Any]]:
        self.report.item(path, "Comment", "CommentNode", "ignored", "none", notes=["annotation without effect"])
        return []

    def n_CommentOutNode(self, n: Any, path: str) -> list[dict[str, Any]]:
        self.report.item(path, "CommentOut", "CommentOutNode", "ignored", "none", notes=["disabled activities do not run"])
        self.mark(n, path, "ignored", "inside a Comment Out (disabled)")
        return []

    def n_InvokeWorkflowFileNode(self, n: Any, path: str) -> list[dict[str, Any]]:
        target = self.resolve_file(n.workflow_file)
        if target is None:
            raise Unsupported(f"workflow file {n.workflow_file} is not part of the project")
        callee = self.flow_names[target]
        sig = self.sigs.get(callee)
        if sig is None:
            raise Unsupported(f"workflow {n.workflow_file} could not be parsed")
        args: dict[str, Any] = {}
        bind: dict[str, str] = {}
        for k, v in n.arguments.items():
            if k not in sig:
                raise Unsupported(f"argument {k} is not declared by {n.workflow_file}")
            direction, ptype = sig[k]
            fname = safe_name(k)
            declared = re.sub(r"^\w+Argument\((.*)\)$", r"\1", self.parsed[target].arguments[k])
            caller = n.argument_types.get(k) or (v.type_arguments if isinstance(v, vb_types().Literal) else None)
            if caller and _net_type(caller) != _net_type(declared):
                # 式は呼ぶ側の x:TypeArguments で評価される(CInt の丸めなど)。CoreWF の AreTypesCompatible は広げる変換・参照の
                # 代入を通すが、UiPath の Invoke Workflow File の入力は Robot の実行器(非公開)が渡し、書き戻しは型が合わないと
                # JSON を経て変換する(知見501)。どちらも flow の意味論と同じか確かめていないので型の違うものは止める。
                # flow は Int64・Double などを畳むので .NET の名前で比べる。以下の変換の判定は呼ぶ側 = 宣言の型を前提にする
                raise Unsupported(f"argument {k}: the caller passes {caller}, the callee declares {declared}")
            if v is None or (isinstance(v, vb_types().Literal) and not str(v.value).strip()):
                # 空の要素(束ねていない。UiPath は呼ばれる側の既定値・値型は 0、知見350)と、
                # パーサーが読まない子要素の式(CSharpValue・空白だけのリテラルなど)はどちらもここに来て見分けられない
                raise Unsupported(f"argument {k}: no value read (empty, or an expression element the reader skips)")
            if direction in ("In", "InOut"):
                e, ty = self.expr(v, path, ptype if ptype in self._SCALAR else None)
                self.no_implicit_conversion(ty, ptype, f"argument {k}: passing")
                narrow = self.narrowing(net_short(declared), e)
                if narrow:
                    raise Unsupported(f"argument {k}: passing {narrow} as .NET type {declared} (VB narrows it: overflow or lost precision)")
                if direction == "In" and k in self.parsed[target].argument_defaults and ty not in ("int", "decimal", "bool"):
                    # 知見350: In に Nothing を渡すと UiPath は呼ばれる側の既定値を使う(値型は 0)。flow は既定値を読まない
                    if ty == "null":
                        raise Unsupported(f"argument {k}: Nothing makes UiPath use the callee's default value (not read)")
                    if not (isinstance(e, str) or (isinstance(e, dict) and e.get("op") == "concat")):  # 定数・& は Nothing にならない
                        self.approx(f"argument {k}: if the value is Nothing at run time, UiPath uses the callee's default value instead")
                args[fname] = e
            if direction in ("Out", "InOut"):
                loc = self.want_var(v, f"output argument {k}")
                if direction == "Out" and k in self.parsed[target].argument_defaults:
                    # 知見342 は Out の既定値(this:X.o)を測っていない
                    raise Unsupported(f"argument {k}: the callee declares a default value for the Out argument (not measured)")
                if direction == "Out" and ptype == "any" and not any_default_is_null(declared, self.parsed[target].xmlns):
                    self.approx(f"argument {k}: if the callee does not assign it, UiPath writes back the default value of {declared}, flow null")
                if loc.ty in self._SCALAR and (ptype != loc.ty or self.net.get(loc.name, net_short(declared)) != net_short(declared)):
                    # 広げる変換も Out の場所の式で通るか確かめていない。flow の int・decimal は .NET の型を畳むので名前でも比べる
                    raise Unsupported(f"argument {k}: binding a value of type {ptype} ({declared}) to a variable of type {loc.ty} "
                                      f"({self.net.get(loc.name, '?')})")
                bind[loc.name] = fname
        for k, (direction, ptype) in sig.items():
            if direction == "Out" or k in n.arguments:
                continue
            # 知見350(実機 run 41・42): 渡さない In・InOut は呼ばれる側の既定値、無ければ型の既定値(Nothing・0・False)。
            # 変換は宣言の既定値を init に読まない(型の既定値の init だけ)ので明示して渡す
            if k in self.parsed[target].argument_defaults:
                raise Unsupported(f"argument {k} is not passed: UiPath uses the callee's default value (not read)")
            declared = re.sub(r"^\w+Argument\((.*)\)$", r"\1", self.parsed[target].arguments[k])
            if ptype == "any" and not any_default_is_null(declared, self.parsed[target].xmlns):
                # any には DateTime・TimeSpan などの値型も入る(既定値は MinValue など、知見352)。参照型か見分けないので止める
                raise Unsupported(f"argument {k} is not passed: the default value of {declared} is not modelled")
            args[safe_name(k)] = type_default(ptype)
        st = self.stmt("callFlow", path, "InvokeWorkflowFile", flow=callee, args=args)
        if bind:
            st["bind"] = bind
        notes = ["ContinueOnError is not modelled"] if n.continue_on_error is not None else None
        self.done(n, path, "callFlow", notes, status="approximated" if notes else None)
        return [st]

    def resolve_file(self, ref: str) -> str | None:
        r = ref.replace("\\", "/").lstrip("./")
        if r in self.files:
            return r
        for rel in self.files:
            if rel.lower() == r.lower() or rel.lower().endswith("/" + r.lower()):
                return rel
        return None

    # ---- flowchart (tree-shaped only)
    def n_FlowchartNode(self, n: Any, path: str, root_level: bool = False) -> list[dict[str, Any]]:
        if not root_level:
            self.scopes.append({})
        pre = self.declare_variables(n.variables, path, root_level)
        seen: set[int] = set()

        def chain(f: Any, p: str) -> list[dict[str, Any]]:
            out: list[dict[str, Any]] = []
            while f is not None:
                if id(f) in seen:
                    raise Unsupported("flowchart has a join or a loop (only tree-shaped flowcharts are structured)")
                seen.add(id(f))
                c = type(f).__name__
                self.precheck_credentials(f)
                if c == "FlowStepNode":
                    out += self.block(f.body, f"{p}/body")
                    self.report.item(p, "FlowStep", c, "converted", "inline")
                    f, p = f.next, f"{p}/next"
                elif c == "FlowDecisionNode":
                    cond = self.cond(f.condition, p)
                    st = self.stmt("if", p, "FlowDecision", cond=cond, then=chain(f.true_branch, f"{p}/true_branch"))
                    els = chain(f.false_branch, f"{p}/false_branch")
                    if els:
                        st["else"] = els
                    self.report.item(p, "FlowDecision", c, "converted", "if")
                    out.append(st)
                    return out
                elif c == "FlowSwitchNode":
                    ftype, ty = map_type(f.type_arguments, self.report, p)
                    subject = self.switch_subject(f.expression, f.arms, ty, p)

                    order = sorted(range(len(f.arms)), key=lambda i: f.arms[i].key is None)  # Default は最後(知見473)

                    def arms(k: int, order: list[int] = order) -> list[dict[str, Any]]:
                        if k >= len(order):
                            return []
                        a = f.arms[order[k]]
                        ap = f"{p}/arms/{order[k]}/node"
                        if a.key is None:
                            return chain(a.node, ap)
                        st = self.stmt("if", p, "FlowSwitchCase", cond=op("eq", subject, self.literal_value(a.key, ty)), then=chain(a.node, ap))
                        rest = arms(k + 1)
                        if rest:
                            st["else"] = rest
                        return [st]

                    out += arms(0)
                    self.report.item(p, "FlowSwitch", c, "converted", "if")
                    return out
                else:
                    raise Unsupported(f"flowchart node {c}")
            return out

        body = chain(n.start, f"{path}/start")
        if not root_level:
            self.scopes.pop()
        self.done(n, path, "inline", ["flowchart structured as nested statements"])
        return [*pre, *body]

    def n_ParallelNode(self, n: Any, path: str) -> list[dict[str, Any]]:
        raise Unsupported("Parallel is not in flow v0")

    def n_ParallelForEachNode(self, n: Any, path: str) -> list[dict[str, Any]]:
        raise Unsupported("ParallelForEach is not in flow v0")

    # ---- office scopes (resources)
    def n_office_scope(self, n: Any, path: str) -> list[dict[str, Any]]:
        c = type(n).__name__
        kind, argname, pathfield = _SCOPES[c]
        self.res_n += 1
        rname = safe_name(f"{self.flow}_{n.scope_var}_{self.res_n}")
        act = self.action_name(n)
        self.precheck_credentials(n)
        cap = "uipath.excelApplicationScope" if c == "ExcelApplicationCardNode" else "uipath." + lower_camel(act)
        if getattr(n, pathfield) in (None, ""):  # パーサーは読めない path(要素の形・C#)を "" にする
            raise Unsupported(f"{snake_to_camel(pathfield)} not captured" + (CSHARP_NOTE if self.csharp else ""))
        open_args = {snake_to_camel(pathfield): self.field_value(getattr(n, pathfield), path)}
        left_out: list[str] = []
        for f in dataclasses.fields(n):
            if c == "ExcelApplicationCardNode" or f.name == pathfield or f.name in _SCOPE_NOT_OPEN_ARGS:
                continue
            v = getattr(n, f.name)
            if v is None:
                left_out.append(snake_to_camel(f.name))
                continue
            if _is_secret_field(f.name) and not self.is_variable_ref(v):
                if not self.credential_computed(f.name, v, path):
                    open_args[snake_to_camel(f.name)] = self.secret_ref(path, f.name)
                    continue
            elif self.conn_checked(f.name, v):
                self.check_connection_string(f.name, v, path)
            open_args[snake_to_camel(f.name)] = self.field_value(v, path)
        auto = getattr(n, "auto_save", None)
        save = not (isinstance(auto, str) and auto.strip().lower() == "false")
        if c == "ExcelApplicationCardNode":
            save = False  # Supported Modern activities only read existing files.
            if n.resize_window:
                self.cur_notes.append("ResizeWindow ignored because the workbook has no Excel window")
        # the parser fills in a default name when the source names no handle: nothing can refer to it
        handle = n.scope_var if c == "ExcelApplicationCardNode" or n.scope_var_named else None
        self.resources.append((rname, argname, handle))
        body = self.block(n.body, f"{path}/body")
        self.resources.pop()
        st = self.stmt("scope", path, act, resource={"name": rname, "kind": kind},
                       open={"capability": cap + ".open", "args": open_args},
                       close={"capability": cap + ".close", "args": {argname: {"$resource": rname}, "save": save}},
                       body=body)
        if self.csharp and left_out:
            self.cur_notes.append(self.csharp_left_out(left_out))
        self.done(n, path, "scope", [("the scope closes (and saves) the document when left" if save else
                                      "Saving is disabled in the source: the scope closes without saving"),
                                     "close also runs when the scope is left by an error (program.md section 5.1)"
                                     + ("; partial edits are then saved" if save else "")])
        return [st]

    @staticmethod
    def csharp_left_out(names: list[str]) -> str:
        return ("arguments that are unset or written in C# are left out" + CSHARP_NOTE + ": "
                + ", ".join(sorted(names)))

    def is_variable_ref(self, v: Any) -> bool:
        T = vb_types()
        return isinstance(v, T.VbExpr) and bool(_IDENT.match(v.text.strip())) and self.lookup(v.text.strip()) is not None

    def is_computed(self, v: Any) -> bool:
        """A value computed at run time (an expression other than a plain string literal): it is not plaintext."""
        T = vb_types()
        if isinstance(v, T.VbExpr):
            return not _VB_STRING_LITERAL.match(v.text.strip())
        if isinstance(v, str):
            t = v.strip()
            return len(t) >= 2 and t.startswith("[") and t.endswith("]") and not _VB_STRING_LITERAL.match(t[1:-1].strip())
        return False

    @staticmethod
    def literal_parts(e: Any) -> list[str | None]:
        """Parts of a flow string expression: a literal is a str, a pure single variable read is None, anything else
        (call, conditional, ...) is the OTHER_MARK string. Concatenations are flattened."""
        if isinstance(e, str):
            return [e]
        if isinstance(e, dict) and e.get("op") == "concat":
            return [p for a in e["args"] for p in UiPathConverter.literal_parts(a)]
        if isinstance(e, dict) and set(e) == {"var"}:
            return [None]
        return [OTHER_MARK]

    @staticmethod
    def source_text(v: Any) -> str:
        return str(getattr(v, "text", v))

    @classmethod
    def literal_taint(cls, v: Any) -> list[str]:
        """The value text, unless it is only a name like 's' or 'pw.Trim()': a name hides no literal, and tainting it
        would scrub the output's own keys and values. Every other shape (XML, hex, date, curly quotes) is tainted."""
        t = cls.source_text(v)
        return [] if re.fullmatch(r"\[?\s*[A-Za-z_]\w*(\.[A-Za-z_]\w*(\(\))?)*\s*\]?", t.strip()) else [t]

    def credential_parts(self, v: Any, path: str) -> list[str | None]:
        try:
            return self.literal_parts(self.field_value(v, path))
        except Unsupported:
            raise Unsupported(INLINE_CREDENTIAL_REASON, self.literal_taint(v))

    def credential_computed(self, name: str, v: Any, path: str) -> bool:
        """A password-like value. False: a pure literal (also a concatenation of literals): the caller makes a secret
        reference. True: exactly one variable read, kept with a note. Anything else is unsupported, and the whole
        value text is replaced by ``<redacted>`` everywhere."""
        if not self.is_computed(v) or re.fullmatch(r"\[\s*[0-9]+(\.[0-9]+)?\s*\]|[0-9]+(\.[0-9]+)?", self.source_text(v).strip()):
            return False   # a number is a literal too (a PIN): a secret reference, as in PAD
        parts = self.credential_parts(v, path)
        if all(isinstance(p, str) and OTHER_MARK not in p for p in parts):
            return False
        if parts == [None]:
            self.approx(SECRET_EXPR_NOTE.format(field=name))
            return True
        raise Unsupported(INLINE_CREDENTIAL_REASON, self.literal_taint(v))

    def credentials_bearing(self, v: Any) -> bool:
        """Any source string inside the argument holds a ``key=`` naming pass/password/pwd, also once the string
        literals of any concatenation in it are folded (a key split as ``("Server=s;Pass") + "word=x"``, also
        inside a comparison or a call argument; a part that is not a literal folds to nothing)."""
        if any(has_cred_key(t) for t in source_strings(v)):
            return True
        notes, assumed = list(self.cur_notes), len(self.report.assumptions)
        try:
            e = self.field_value(v, "")
        except Unsupported:
            return False
        finally:   # a probe only: the conversion records its own notes and assumptions
            self.cur_notes[:] = notes
            del self.report.assumptions[assumed:]

        def folded(x: Any) -> bool:
            if isinstance(x, dict):
                if x.get("op") == "concat" and has_cred_key("".join(p for p in self.literal_parts(x) if p and p != OTHER_MARK)):
                    return True
                return any(folded(y) for y in x.values())
            return isinstance(x, list) and any(folded(y) for y in x)
        return folded(e)

    def check_connection_string(self, name: str, v: Any, path: str) -> None:
        """Only a password key carrying exactly one variable read passes; a hidden or any other password is inline."""
        bearing = self.credentials_bearing(v)
        marked = "".join(VAR_MARK if p is None else p for p in self.credential_parts(v, path))
        status = conn_credential(marked)
        if status == "inline" or (bearing and (OTHER_MARK in marked or status != "variable")):
            texts = source_strings(v)
            raise Unsupported(INLINE_CREDENTIAL_REASON, texts if _CONN_FIELD.search(name) else cred_taint(texts, v))
        if status == "variable":
            self.approx(SECRET_EXPR_NOTE.format(field=name))

    def precheck_credentials(self, n: Any) -> None:
        """The one choke point: runs for EVERY node of every kind (``node`` and each flowchart node) BEFORE any
        per-kind conversion, over the node's own source fields found by a generic walk (``own_fields``), so an
        unsupported credential-bearing activity is reported by template only and a new kind is covered by default."""
        saved = list(self.cur_notes)
        try:
            for name, v in own_fields(n):
                if _is_secret_field(name):
                    if not self.is_variable_ref(v):
                        self.credential_computed(name, v, "")
                elif self.conn_checked(name, v):
                    self.check_connection_string(name, v, "")
        finally:
            self.cur_notes[:] = saved

    def conn_checked(self, name: str, v: Any) -> bool:
        return bool(_CONN_FIELD.search(name)) or self.credentials_bearing(v)

    def secret_ref(self, path: str, field_name: str, output: bool = False) -> dict[str, Any]:
        """A password-like source value is never copied: it becomes a secret reference the user provisions."""
        sid = slug_secret_id(self.report.program, path, field_name)
        self.report.secret(sid)
        if output:
            self.report.assume("secret-to-provision", path, CREDENTIAL_OUTPUT_DETAIL.format(field=field_name, sid=sid), sid)
            return {"$secret": {"id": sid}}
        self.report.assume("secret-to-provision", path, PLAINTEXT_SECRET_DETAIL.format(field=field_name, sid=sid), sid)
        self.approx(f"plaintext value of '{field_name}' replaced by a secret reference")
        return {"$secret": {"id": sid}}

    # ---- generic capability call
    def field_value(self, v: Any, path: str) -> Any:
        T = vb_types()
        if isinstance(v, (T.VbExpr, T.Literal)):
            return self.expr(v, path)[0]
        if isinstance(v, bool):
            return v
        if isinstance(v, int):
            return lit_int(v)
        if isinstance(v, str):
            t = v.strip()
            if len(t) >= 2 and t.startswith("[") and t.endswith("]"):
                return self.vb(t[1:-1], path)[0]   # a bracketed attribute is a VB expression, not text
            return v
        if isinstance(v, dict):
            return {"record": {k: self.field_value(x, path) for k, x in v.items() if x is not None}}
        if isinstance(v, list):
            return lst(*[self.field_value(x, path) for x in v])
        if dataclasses.is_dataclass(v) and not isinstance(v, type):
            return {"record": {snake_to_camel(f.name): self.field_value(getattr(v, f.name), path)
                               for f in dataclasses.fields(v) if getattr(v, f.name) is not None}}
        raise Unsupported(f"argument of type {type(v).__name__}")

    @staticmethod
    def typed_literal(name: str, v: str) -> Any:
        """A raw (non-expression) attribute of a generic activity. Only arguments in the converter's type table
        (``_BOOL_ARGS`` / ``_INT_ARGS``) are typed; any other string stays a string, even ``"true"`` or ``"42"``."""
        t = v.strip()
        if name in _BOOL_ARGS and t.lower() in ("true", "false"):
            return t.lower() == "true"
        if name in _INT_ARGS and re.fullmatch(r"-?\d+", t):
            return lit_int(int(t))
        return v

    def generic_call(self, n: Any, path: str) -> list[dict[str, Any]]:
        T = vb_types()
        c = type(n).__name__
        act = self.action_name(n)
        reader = c.startswith(_READER_PREFIXES)
        args: dict[str, Any] = {}
        bind: dict[str, str] = {}
        guessed: list[str] = []
        as_input: list[str] = []
        pre: list[dict[str, Any]] = []
        left_out: list[str] = []
        if c == "GetPasswordNode" and getattr(n, "protected_password", None) and self.is_variable_ref(n.result):
            # the DPAPI input is never decoded or copied: the result variable is assigned from a secret reference
            loc = self.lookup(n.result.text.strip())
            sid = slug_secret_id(self.report.program, path, "protectedPassword")
            self.report.secret(sid)
            self.report.assume("secret-to-provision", path, "DPAPI-protected value replaced by a secret reference; "
                               f"provision it with `truestep secret set {sid}`", sid)
            st = self.stmt("assign", path, act, var=loc.name, value={"$secret": {"id": sid}})
            self.done(n, path, "assign", ["the DPAPI-protected password is not decoded; provide the value as a secret"],
                      status="approximated")
            return [st]
        for f in dataclasses.fields(n):
            if c == "SendOutlookMailNode" and f.name == "files":
                continue  # Outlook attachments are currently supported only by Python codegen.
            if f.name in ("display_name", "extra_attrs", "has_populated_collections", "has_populated_files",
                          "unread_options", "result_type"):  # 知見406: 読めたかと型は引数ではない
                continue
            if c in _PRES_CLASSES and f.name == "presentation":
                continue  # names the scope's handle (not a flow variable): resolved below
            v = getattr(n, f.name)
            if isinstance(v, str):  # a raw attribute: `[VB]`, `%[text]`, `{}` and {x:Null} read as codegen does (知見445)
                parsed = _parse_expr(v)
                v = parsed if parsed is None or isinstance(parsed, T.VbExpr) else parsed.value
            if v is None:
                if self.csharp and (f.name in _NODE_OUT_NAMES or (reader and f.name in _READER_OUT_NAMES)):
                    raise Unsupported(f"argument {snake_to_camel(f.name)} (taken as a result) missing or written in C#"
                                      + CSHARP_NOTE)
                left_out.append(snake_to_camel(f.name))
                continue
            if self.csharp and not isinstance(v, (str, bool, int, T.VbExpr, T.Literal)):
                # パーサーは読めない要素(C#)を黙って落とし(_parse_property_element_list)、field_value は None の欄を外す
                raise Unsupported(f"argument {snake_to_camel(f.name)} may have dropped parts" + CSHARP_NOTE)
            arg = snake_to_camel(f.name)
            if _is_secret_field(f.name):
                if self.is_variable_ref(v):
                    loc = self.lookup(v.text.strip())
                    if c in _CRED_OUTPUT_NODES:
                        # an output that receives the credential: the variable is defined from a secret reference
                        pre.append(self.stmt("assign", path, act, var=loc.name, value=self.secret_ref(path, f.name, output=True)))
                        guessed.append(arg)
                        continue
                    # an input variable leaks nothing: normal path (the "passed as inputs" note covers it)
                elif self.credential_computed(f.name, v, path):
                    pass   # variables only: kept as an expression; the variable carries a secret
                else:
                    args[arg] = self.secret_ref(path, f.name)
                    continue
            elif self.conn_checked(f.name, v):
                self.check_connection_string(f.name, v, path)
            if isinstance(v, T.VbExpr) and _IDENT.match(v.text.strip()) and (f.name in _NODE_OUT_NAMES or (reader and f.name in _READER_OUT_NAMES)
                                                                                       or (c in _CRED_OUTPUT_NODES and f.name == "username")):
                loc = self.lookup(v.text.strip())
                if loc is not None:
                    bind[loc.name] = arg
                    guessed.append(arg)
                    continue
            args[arg] = self.typed_literal(f.name, v) if isinstance(v, str) else self.field_value(v, path)
            if isinstance(v, T.VbExpr) and _IDENT.match(v.text.strip()) and self.lookup(v.text.strip()) is not None:
                as_input.append(arg)
        for pref, argname in _RESOURCE_ARG:
            if c.startswith(pref):
                for rname, an, _ in reversed(self.resources):
                    if an == argname:
                        args[argname] = {"$resource": rname}
                        break
        if c in _PRES_CLASSES:
            # Presentation="[P]" names the handle of the PowerPoint scope that declares P (VB names ignore case)
            pv = n.presentation
            pname = pv.text.strip().lower() if isinstance(pv, T.VbExpr) and _IDENT.match(pv.text.strip()) else None
            if pname is not None and self.lookup(pname) is not None:
                pname = None  # a flow variable of that name: which one the activity sees is not checked
            # the innermost handle of that name, whatever its kind (an Excel handle P hides an outer PowerPoint P)
            r, an = next(((r, an) for r, an, var in reversed(self.resources)
                          if pname is not None and var is not None and var.lower() == pname), (None, None))
            rname = r if an == "presentation" else None
            if rname is None:
                raise Unsupported("Presentation is not the handle of an enclosing PowerPoint scope")
            args["presentation"] = {"$resource": rname}
        fields: dict[str, Any] = {"capability": "uipath." + lower_camel(act), "args": args}
        if bind:
            fields["bind"] = bind
        st = self.stmt("call", path, act, **fields)
        notes = ["capability name and argument directions are conventions until a catalog defines them"]
        if c == "SendOutlookMailNode" and n.files:
            notes.append(f"{len(n.files)} attachment(s) (Files) are not carried into the flow IR")
        if guessed:
            notes.append("treated as results: " + ", ".join(sorted(guessed)))
        if self.csharp and left_out:
            notes.append(self.csharp_left_out(left_out))
        if as_input:
            notes.append("variables passed as inputs (the source argument direction is not modelled; an output "
                         "would not be assigned): " + ", ".join(sorted(as_input)))
        self.done(n, path, "call", notes, status="approximated")
        return [*pre, st]


def exception_code(type_name: str) -> str:
    """``uipath.<ExceptionTypeName>`` from a .NET type as written in the XAML (program.md section 4)."""
    simple = re.split(r"[:.]", type_name.strip())[-1]
    simple = re.sub(r"[^A-Za-z0-9]", "", simple) or "Error"
    return "uipath." + simple[0].upper() + simple[1:]


def name_key(c: UiPathConverter) -> str:
    return c.flow


_VB_TYPES: Any = None


def vb_types() -> Any:
    global _VB_TYPES
    if _VB_TYPES is None:
        from truestep.uipath.dsl import types as t
        _VB_TYPES = t
    return _VB_TYPES


def find_project(path: Path) -> tuple[str, dict[str, Path], str]:
    """(source name, relative path -> file, entry relative path)."""
    if path.is_file():
        return path.name, {path.name: path}, path.name
    files = {p.relative_to(path).as_posix(): p for p in sorted(path.rglob("*.xaml"))}
    if not files:
        raise SystemExit(f"no .xaml files under {path}")
    entry = None
    pj = path / "project.json"
    if pj.is_file():
        try:
            entry = json.loads(pj.read_text(encoding="utf-8")).get("main")
        except (ValueError, OSError):
            entry = None
    if entry not in files:
        entry = "Main.xaml" if "Main.xaml" in files else sorted(files)[0]
    return path.name, files, entry


def convert_path(path: str | Path, cfg: Config | None = None) -> tuple[dict[str, Any], dict[str, Any]]:
    source, files, entry = find_project(Path(path))
    conv = UiPathConverter(source, files, cfg)
    start = Path(path).resolve()
    start = start if start.is_dir() else start.parent
    # codegen の _render_project と同じく project.json のある親をプロジェクトとみなす
    root = next((d for d in (start, *start.parents) if (d / "project.json").is_file()), start)
    conv.retry_settings = activity_settings_mention(root, "RetryScope")
    return conv.convert(entry)


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="uipath2flow", description="Convert a UiPath project (.xaml) to a flow program.")
    ap.add_argument("input", help="a .xaml file or a project directory")
    ap.add_argument("-o", "--output", required=True)
    ap.add_argument("--report", required=True)
    ap.add_argument("--loop-max", type=loop_max_arg, default=DEFAULT_LOOP_MAX)
    a = ap.parse_args(argv)
    program, report = convert_path(a.input, Config(a.loop_max))
    Path(a.output).write_text(dumps(program), encoding="utf-8")
    Path(a.report).write_text(dumps(report), encoding="utf-8")
    s = report["summary"]
    print(f"{report['source']['file']}: {s['converted']} converted, {s['approximated']} approximated, "
          f"{s['unsupported']} unsupported, {s['ignored']} ignored", file=sys.stderr)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
