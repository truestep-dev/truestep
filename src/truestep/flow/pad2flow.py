"""pad2flow: Power Automate Desktop clipboard DSL -> flow program + conversion report.

    python -m truestep.flow.pad2flow <input.txt> -o <program.json> --report <report.json>

The converter works on the block tree of ``truestep.pad.dsl``. Every source construct
becomes one *item* of the conversion report. A construct that cannot be expressed in flow v0
becomes an ``unsupported`` statement in place (program.md section 8) and an item with status
``unsupported``; nothing is dropped silently. If a container (loop, if, error handler) is
unsupported, its whole subtree is unsupported (each nested construct gets its own item).
"""
from __future__ import annotations

import argparse
import copy
import json
import re
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from .convert_common import (
    CONVERTER_VERSION, DEFAULT_LOOP_MAX, MAX_RETRY_DELAY_MS, MAX_RETRY_MAX, int_range_arg, loop_max_arg, redact, redact_source_text, finish_redaction, PLAINTEXT_SECRET_DETAIL, SECRET_EXPR_NOTE, INLINE_CREDENTIAL_REASON, VAR_MARK, OTHER_MARK, conn_credential, has_cred_key, source_strings, own_fields, CRED_WORDS, Report, Unsupported, capability_name, dumps, literal_concat,
    lit_int, lit_number, loop_bound, lst, op, record, safe_name, slug_secret_id, valid_name, var,
)
from .convert_common import MAYBE_AFTER_EFFECT_NOTE, cred_taint
from truestep.pad.control_repository import _split_control_repository
from truestep.pad.dsl import (
    ActionRecord, BlockNode, BlockRecord, CallRecord, CaseDefaultRecord, CaseRecord, CommentRecord, ConditionalNode,
    DatatableLiteral, DpapiSensitiveLiteral, ElseIfActionRecord, ElseIfFunctionRecord, ElseIfRecord, EnumRef, FunctionNode,
    FunctionRecord, GuardedNode,
    IfActionRecord, IfFunctionRecord, IfRecord, IgnoredLineRecord, ImageRepositoryRefList, KeywordRecord,
    LoopForeachRecord, LoopRecord, LoopWhileRecord, OnBlockErrorRecord, OnErrorNode, OnErrorRecord,
    OnErrorRepeatRecord, RawExpr, RawRecord,
    SetVariableRecord, SwitchNode, UiElementRef, VarRef, WaitActionRecord, build_block_tree, parse_dsl,
)
from truestep.pad.expr import Atom, BinOp, FuncCall, Paren, UnaryOp, parse_expr
from . import pad_ui

TOOL = "pad"
CONVERTER = f"pad2flow {CONVERTER_VERSION}"
FLOW = "main"

# PAD actions that change one of their variable arguments in place. v0 has no expression for most
# of the updates; a plain capability call would silently lose the change, so they are unsupported.
INPLACE_UNSUPPORTED = {
    "Variables.AddRowToDataTable.AppendRowToDataTable", "Variables.AddColumnToDataTable.AppendColumnToDataTable",
    "Variables.ClearDataTable", "Variables.DeleteColumnFromDataTable.DeleteColumnWithName",
    "Variables.DeleteDuplicateRowsFromDataTable", "Variables.DeleteEmptyRowsFromDataTable",
    "Variables.DeleteRowFromDataTable", "Variables.ModifyDataTableItem", "Variables.SortDataTable.SortWithColumnName",
    "Variables.SortList.SortList", "Variables.SortList.SortListByProperty", "Variables.ReverseList",
    "Variables.ShuffleList", "Variables.RemoveDuplicateItemsFromList", "Variables.AddColumnToDataTable.InsertColumnToDataTable",
    "Variables.DeleteColumnFromDataTable.DeleteColumnWithIndex", "Variables.SortDataTable.SortWithColumnIndex",
    "Variables.AddRowToDataTable.InsertItemToDataTable",
}
# In-place table actions that change rows only: a row's column names, read from the table, stay the same.
# ClearDataTable "deletes all the rows in the data table but keeps the table headers" (PAD actions reference).
_ROWS_ONLY = {
    "Variables.ClearDataTable",
    "Variables.AddRowToDataTable.AppendRowToDataTable", "Variables.DeleteDuplicateRowsFromDataTable",
    "Variables.DeleteEmptyRowsFromDataTable", "Variables.DeleteRowFromDataTable", "Variables.ModifyDataTableItem",
    "Variables.SortDataTable.SortWithColumnName", "Variables.SortDataTable.SortWithColumnIndex",
    "Variables.AddRowToDataTable.InsertItemToDataTable",
}

# UI actions (spec/ui.md section 4): the source catalog flags generated from these (source_catalog.py).
# SETS_FOCUS: the call moves the text focus to its target element (Click does not). IMPLICIT_TARGET: the call
# acts on whatever has the focus and needs a uiContext. KEY_TEXT_ARG: the argument that holds PAD key syntax.
UI_SETS_FOCUS = frozenset({"pad.uiAutomation.focusTextField"})
UI_IMPLICIT_TARGET = frozenset({"pad.mouseAndKeyboard.sendKeys.focusAndSendKeys"})
UI_KEY_TEXT_ARG = {"pad.mouseAndKeyboard.sendKeys.focusAndSendKeys": "TextToSend",
                   "pad.mouseAndKeyboard.sendKeys.focusAndSendKeysByInstanceOrHandle": "TextToSend",
                   "pad.mouseAndKeyboard.sendKeys.focusAndSendKeysByTitleClass": "TextToSend"}

# UI lifecycle actions (spec/ui.md sections 4 and 5): launch resolution, synthetic screens, instance threading.
# Observed argument names in a 308-flow PAD corpus (parser-based census; names only, no sample bodies):
#   System.RunApplication[.RunApplication]: ApplicationPath, CommandLineArguments, WindowStyle, WorkingDirectory;
#     WindowStyle enums: System.ProcessWindowStyle.{Normal, Maximized}, System.WindowStyle.Maximized (once);
#     outputs: ProcessId, WindowHandle (once, on ...AndWaitToLoad). No `Arguments`, no `Minimized` observed.
#   UIAutomation.GetWindow.GetUseTimeout: Control, BringWindowToFront (False), Timeout (5); output WindowInstance.
#   MouseAndKeyboard.SendKeys.FocusAndSendKeysByInstanceOrHandle: TextToSend, DelayBetweenKeystrokes,
#     SendTextAsHardwareKeys (False and True both observed), WindowInstance (always a variable).
#   MouseAndKeyboard.SendKeys.FocusAndSendKeysByTitleClass: Title, Class, TextToSend (once an int),
#     DelayBetweenKeystrokes, SendTextAsHardwareKeys. Title once a variable, Class always literal text.
#   UIAutomation.CloseWindow.{CloseByTitleClass (Title, Class), CloseByInstanceOrHandle (WindowInstance),
#     Close (Window)}.
#   UIAutomation.PopulateTextField[.PopulateTextField]: ClickType (SingleClick), Mode (Replace, Append once),
#     Text, TextField; .SimulatePopulateTextField: Mode (Replace only), Text, TextField (no ClickType).
# Error-handler census over the same corpus: only catch-all, 'all', and web-automation case names observed;
# no named cases for the system/uiAutomation/mouseAndKeyboard modules (see source_catalog.py).
UI_RUN_APPLICATION = "pad.system.runApplication.runApplication"
UI_GET_WINDOW = "pad.uiAutomation.getWindow.getUseTimeout"
UI_BY_INSTANCE = frozenset({"pad.mouseAndKeyboard.sendKeys.focusAndSendKeysByInstanceOrHandle",
                            "pad.uiAutomation.closeWindow.closeByInstanceOrHandle"})
UI_BY_TITLE_CLASS = frozenset({"pad.mouseAndKeyboard.sendKeys.focusAndSendKeysByTitleClass",
                               "pad.uiAutomation.closeWindow.closeByTitleClass"})
_UI_OTHER_WINDOW = UI_BY_INSTANCE | UI_BY_TITLE_CLASS | {UI_RUN_APPLICATION}   # window changes without a $ui screen
_BY_TITLE_CLASS_AIDS = frozenset({"MouseAndKeyboard.SendKeys.FocusAndSendKeysByTitleClass",
                                  "UIAutomation.CloseWindow.CloseByTitleClass"})
_BY_INSTANCE_AIDS = frozenset({"MouseAndKeyboard.SendKeys.FocusAndSendKeysByInstanceOrHandle",
                               "UIAutomation.CloseWindow.CloseByInstanceOrHandle"})
_LOOP_KINDS = ("forEach", "forRange", "while")

# Type inference for index, column and Count access (X[i], X.Count, Row['column']): outputs that are always a
# list or always a table (datatable), by action.
_LIST_OUTPUT = {
    "Variables.CreateNewList": "List", "Variables.MergeLists": "OutputList", "Variables.SubtractLists": "OutputList",
    "Variables.FindCommonListItems": "OutputList", "Variables.RetrieveDataTableColumnIntoList": "ColumnAsList",
    "Text.SplitText.Split": "Result", "Text.SplitText.SplitWithDelimiter": "Result",
    "Folder.GetFiles": "Files", "Folder.GetSubfolders": "Subfolders",
    "File.ReadTextFromFile.ReadTextAsList": "Contents", "Excel.GetAllWorksheets": "Worksheets",
    "File.Copy": "CopiedFiles", "File.Move": "MovedFiles",
    # design/dsl_format_findings.md 知見139・142: the all-matches parses give lists. Text.RegexParse is the old id
    # (seen in old flows with the plural outputs OccurrencePositions/Matches, not the first-occurrence Match)
    "Text.ParseText.Parse": "Matches", "Text.ParseText.RegexParse": "Matches", "Text.RegexParse": "Matches",
}
# Second list outputs of the same actions (an action has one entry in _LIST_OUTPUT).
_LIST_OUTPUT2 = {"Text.ParseText.Parse": "OccurrencePositions", "Text.ParseText.RegexParse": "OccurrencePositions",
                 "Text.RegexParse": "OccurrencePositions"}
_TABLE_OUTPUT = {
    "Variables.CreateNewDatatable": "DataTable", "Variables.FilterDataTable": "FilteredDataTable",
    "File.ReadFromCSVFile.ReadCSV": "CSVTable", "Excel.ReadFromExcel.ReadAllCells": "RangeValue",
    "Excel.ReadFromExcel.ReadCells": "RangeValue", "Excel.ReadCells": "RangeValue",   # old id: seen with FirstLineIsHeader; one cell is Excel.ReadCell
    "Database.ExecuteSqlStatement.Execute": "Result",
    "Database.ExecuteSqlStatement.ConnectAndExecute": "Result",
    # Extract data from web page: "Datatable" (PAD actions reference); only the table modes, whose rows are records
    **{f"WebAutomation.{ns}.Extract{kind}{paging}": "ExtractedData" for ns in ("ExtractData", "DataExtraction")
       for kind in ("Table", "HtmlTable")
       for paging in ("", "UsingPagingFromAllPages", "UsingPagingFromNumberOfPages")},
}
# Outputs that are always a flow datetime (the only datetime-producing action converted to a flow value).
_DATETIME_OUTPUT = {"DateTime.GetCurrentDateTime.Local": "CurrentDateTime"}
# PAD datetime properties that are date.part ints; DayOfWeek is not here: PAD gives the day's name ("Monday").
_DATE_PART = re.compile(r"^([A-Za-z_][A-Za-z0-9_]*)\.(Year|Month|Day|Hour|Minute|Second|Millisecond|DayOfYear)$")
# Actions that update their List argument in place (the variable stays a list).
_LIST_INPLACE = ("Variables.AddItemToList", "Variables.ClearList", "Variables.RemoveItemFromList",
                 "Variables.SortList", "Variables.ReverseList", "Variables.ShuffleList",
                 "Variables.RemoveDuplicateItemsFromList")
_LIST_ACCESS = re.compile(r"^([A-Za-z_][A-Za-z0-9_]*)(?:\[([0-9]+|[A-Za-z_][A-Za-z0-9_]*)\]|\.(Count))$")
_TABLE_ACCESS = re.compile(r"^([A-Za-z_][A-Za-z0-9_]*)(?:\[([0-9]+|[A-Za-z_][A-Za-z0-9_]*)\]"
                           r"(?:\[([0-9]+|[A-Za-z_][A-Za-z0-9_]*)\]|\['([^'%]+)'\])?|\.(RowsCount))$")
_ROW_OF = re.compile(r"^([A-Za-z_][A-Za-z0-9_]*)\[(?:[0-9]+|[A-Za-z_][A-Za-z0-9_]*)\]$")
_ROW_INDEX = re.compile(r"^([A-Za-z_][A-Za-z0-9_]*)\[([0-9]{1,9})\]$")
_COLUMN_ACCESS = re.compile(r"^([A-Za-z_][A-Za-z0-9_]*)\['([^'%]+)'\]$")   # a '' escape inside stays unsupported
_FIELD_ACCESS = re.compile(r"^(.+)\['([^'%]+)'\]$")   # any readable value of unknown type, then ['name']
_COUNT_ACCESS = re.compile(r"^(.+)\.(Count|RowsCount)$")   # any readable value of unknown type
_SET_CELL = re.compile(r"^([A-Za-z_][A-Za-z0-9_]*)\[([0-9]+|[A-Za-z_][A-Za-z0-9_]*)\]\['([^'%]+)'\]$")
_SET_FIELDS = re.compile(r"^([A-Za-z_][A-Za-z0-9_]*)((?:\['[^'%]+'\])+)$")
_DOT_NAME = re.compile(r"^([A-Za-z_][A-Za-z0-9_]*)\.([A-Za-z_][A-Za-z0-9_]*)$")
_SET_KEY = re.compile(r"^([A-Za-z_][A-Za-z0-9_]*)\[([A-Za-z_].*)\]$")   # X[k]: k a variable or an expression on one
_DOT_FIELD = re.compile(r"^(.+)\.([a-z][A-Za-z0-9_]*)$")   # a custom object property; PAD's own are PascalCase
_DOT_INDEX = re.compile(r"^(.+\.[a-z][A-Za-z0-9_]*)\[([0-9]+|[A-Za-z_][A-Za-z0-9_]*)\]$")   # an item of such a property
# shortcut: PAD's own properties written in lower case are guessed from the property lists of the PAD
# documentation (text, datetime, file, folder, list, datatable, error, mail); add any found in a flow.
_BUILTIN_PROPS = frozenset({
    "length", "isempty", "tolower", "toupper", "trimmed", "isnumber", "tonumber", "todatetime", "count", "rowscount",
    "columns", "columnheadersrow", "year", "month", "day", "dayofweek", "dayofyear", "hour", "minute", "second", "timeofday",
    "millisecond", "fullname", "name", "namewithoutextension", "extension", "directory", "rootpath", "parent",
    "size", "creationtime", "lastaccessed", "lastmodified", "ishidden", "issystem", "isreadonly", "isarchive",
    "exists", "filescount", "folderscount", "message", "location", "details", "errordetails", "actionname",
    "subject", "bodytext", "from", "to", "cc", "date", "attachments", "mailfolder", "uid",
})
_PATH_ACCESS = re.compile(r"^(.+)\.(FullName|Name|NameWithoutExtension|Extension|Directory)$")   # a file or folder
# Text properties; any case, as PAD's own properties are also written in lower case (sistema.toLower).
_TEXT_ACCESS = re.compile(r"^(.+)\.(?i:(Length|Trimmed|ToLower|ToUpper))$")
_TEXT_OPS = {"length": "text.length", "trimmed": "text.trim", "tolower": "text.lower", "toupper": "text.upper"}
_PATH_OPS = {"Name": "path.fileName", "NameWithoutExtension": "path.withoutExtension",
             "Extension": "path.extension", "Directory": "path.directory"}


_DATE_ADD_UNITS = {f"DateTime.TimeUnit.{u}" for u in ("Seconds", "Minutes", "Hours", "Days", "Months", "Years")}


def _date_add_input(r: ActionRecord) -> str | None:
    """The DateTime variable of a DateTime.Add that converts to date.add once that variable is a datetime."""
    p = r.params
    if (isinstance(p.get("DateTime"), VarRef) and len(r.output_vars) == 1
            and isinstance(p.get("TimeUnit"), EnumRef) and p["TimeUnit"].value in _DATE_ADD_UNITS
            and isinstance(p.get("TimeToAdd"), (int, str)) and not isinstance(p["TimeToAdd"], bool)):
        return p["DateTime"].name
    return None


def _form_inputs(records: list[Any]) -> dict[str, set[str]]:
    """The ids of the inputs (Input.* elements) of the card of each Display.ShowCustomDialog, by the variable
    its CustomFormData goes to (when nothing else writes it): PAD's form data is a custom object with one
    property per input."""
    out: dict[str, set[str]] = {}

    def walk(node: Any, ids: set[str]) -> None:
        if isinstance(node, dict):
            if str(node.get("type", "")).startswith("Input.") and isinstance(node.get("id"), str):
                ids.add(node["id"])
            for x in node.values():
                walk(x, ids)
        elif isinstance(node, list):
            for x in node:
                walk(x, ids)

    other: set[str] = set()   # written some other way too: X.Count may then be a list's count
    for r in records:
        outs = dict(getattr(r, "output_vars", None) or {})
        if isinstance(r, ActionRecord) and r.action_id == "Display.ShowCustomDialog":
            v = outs.pop("CustomFormData", None)
            try:
                card = json.loads(str(r.params.get("CardTemplateJson")))
            except ValueError:
                card = None
                other.add(v)
            if v and card is not None:
                walk(card, out.setdefault(v, set()))
        other.update(outs.values())
        if isinstance(r, SetVariableRecord):
            other.add(r.var_name)
        elif isinstance(r, LoopRecord):
            other.add(r.loop_var)
        elif isinstance(r, LoopForeachRecord):
            other.add(r.item_var)
        elif isinstance(r, CallRecord):
            other.update(r.params)
        elif isinstance(r, RawRecord):
            other.update(re.findall(r"[A-Za-z_][A-Za-z0-9_]*", r.text))
    return {v: ids for v, ids in out.items() if v not in other}


def _brackets_balanced(s: str) -> bool:
    """No ']' in s closes a '[' that s does not open (so X[a][b] is not read as X with the key 'a][b')."""
    depth = 0
    for c in s:
        depth += (c == "[") - (c == "]")
        if depth < 0:
            return False
    return depth == 0


def _var_types(records: list[Any]) -> tuple[dict[str, str], dict[str, str], dict[str, tuple[str, ...]]]:
    """``list``, ``table``, ``row``, ``datetime`` (GetCurrentDateTime, or DateTime.Add of a datetime) or ``text`` (a SET of text) for the variables that hold that kind of value wherever they are read:
    every write in the file (PAD variables are globals shared by all subflows) gives the same kind. A list or
    table comes from a known output or an in-place update; a row is the variable of a LOOP FOREACH over a
    table variable or of `SET G TO T[i]` with T a table variable. Any other write (SET, loop counters, CALL
    arguments, other outputs, a FOREACH over anything else) or a mention in an unparsed line rules the variable out.
    Also returns the table each row variable comes from, for the rows that come from one table variable only,
    written by one action only (its columns then cannot change between taking a row and reading it by position),
    and the columns of the table variables written by one action only, a CreateNewDatatable with a literal."""
    kinds: dict[str, set[str]] = {}
    literal_columns: dict[str, tuple[str, ...]] = {}
    table_writes: dict[str, int] = {}
    foreach: list[tuple[str, str | None]] = []
    added: list[tuple[str, str | None]] = []   # DateTime.Add: the result is a datetime when its input is one

    def put(name: str, kind: str) -> None:
        kinds.setdefault(name, set()).add(kind)

    for r in records:
        if isinstance(r, RawRecord):
            for n in re.findall(r"[A-Za-z_][A-Za-z0-9_]*", r.text):
                put(n, "other")
        elif isinstance(r, SetVariableRecord):
            m = _ROW_OF.match(r.value.name) if isinstance(r.value, VarRef) else None
            if m:
                foreach.append((r.var_name, m.group(1)))   # a row once m.group(1) settles as a table
            else:
                put(r.var_name, "list" if isinstance(r.value, list) else "text" if isinstance(r.value, str)
                    else "other")   # `{ }` is a datatable; a text value (with or without %..%) converts to a string
        elif isinstance(r, LoopRecord):
            put(r.loop_var, "other")
        elif isinstance(r, LoopForeachRecord):
            foreach.append((r.item_var, r.collection.name if isinstance(r.collection, VarRef) else None))
        elif isinstance(r, CallRecord):
            for n in r.params:
                put(n, "other")
        if isinstance(r, ActionRecord):
            if r.action_id in ("Variables.IncreaseVariable", "Variables.DecreaseVariable") and isinstance(
                    r.params.get("Value"), VarRef):
                put(r.params["Value"].name, "other")   # updated in place to a number
            if r.action_id.startswith(_LIST_INPLACE) and isinstance(r.params.get("List"), VarRef):
                put(r.params["List"].name, "list")
            if (r.action_id == "Variables.MergeDataTables" and isinstance(r.params.get("FirstDataTable"), VarRef)
                    and r.params.get("MergeMode") != EnumRef("Variables.MergeMode.IgnoreExtraColumns")):
                first = r.params["FirstDataTable"].name   # updated in place, and other modes may add columns
                table_writes[first] = table_writes.get(first, 0) + 1
            if r.action_id in INPLACE_UNSUPPORTED and isinstance(r.params.get("DataTable"), VarRef):
                put(r.params["DataTable"].name, "table")
                if r.action_id not in _ROWS_ONLY:
                    table_writes[r.params["DataTable"].name] = table_writes.get(r.params["DataTable"].name, 0) + 1
        for p, v in (getattr(r, "output_vars", None) or {}).items():
            aid = r.action_id if isinstance(r, ActionRecord) else None
            if aid == "DateTime.Add" and p == "ResultedDate":
                added.append((v, _date_add_input(r)))
            else:
                put(v, "list" if p in (_LIST_OUTPUT.get(aid), _LIST_OUTPUT2.get(aid)) else "table" if _TABLE_OUTPUT.get(aid) == p
                    else "datetime" if _DATETIME_OUTPUT.get(aid) == p else "other")
            if aid == "Variables.CreateNewDatatable" and p == "DataTable":
                t = r.params.get("InputTable")
                if t == [] or isinstance(t, DatatableLiteral) and len(set(t.columns)) == len(t.columns):
                    literal_columns[v] = t.columns if t else ()
            table_writes[v] = table_writes.get(v, 0) + 1
    def settle(ks: dict[str, set[str]]) -> dict[str, str]:
        return {n: next(iter(k)) for n, k in ks.items() if len(k) == 1 and k != {"other"}}

    # A FOREACH item variable is written too (it may be a table variable itself): repeat until the rows are
    # decided from the final table types.
    # DateTime.Add results start as datetimes and drop out when their input is not one: two variables that
    # add to each other (S = Add(E), E = Add(S)) then settle instead of flipping between iterations.
    types = settle({**{n: set(k) for n, k in kinds.items()},
                    **{out: kinds.get(out, set()) | {"datetime"} for out, _ in added}})
    for _ in range(len(foreach) + len(added) + 1):
        ks = {n: set(k) for n, k in kinds.items()}
        for item, coll in foreach:
            ks.setdefault(item, set()).add("row" if coll is not None and types.get(coll) == "table" else "other")
        for out, src in added:
            ks.setdefault(out, set()).add("datetime" if src is not None and types.get(src) == "datetime" else "other")
        new = settle(ks)
        if new == types:
            break
        types = new
    sources: dict[str, set[str | None]] = {}
    for item, coll in foreach:
        if types.get(item) == "row" and table_writes.get(coll, 0) <= 1:   # 0: only updated in place (an input table)
            sources.setdefault(item, set()).add(coll)
    columns = {n: c for n, c in literal_columns.items() if types.get(n) == "table" and table_writes.get(n) == 1}
    return types, {n: next(iter(t)) for n, t in sources.items() if len(t) == 1}, columns


_CMP = {"=": "eq", "<>": "ne", "<": "lt", ">": "gt", "<=": "le", ">=": "ge"}
_PCT_ESCAPE = "'%'"          # PAD writes a literal percent sign as %'%'%
_NUM = re.compile(r"^-?\d+(\.\d+)?$")
_PAD_VAR = re.compile(r"[^\W\d]\w*")   # a PAD variable name: letters, digits and '_', not starting with a digit


def _plain_var(name: str) -> bool:
    return valid_name(name) and _PAD_VAR.fullmatch(name) is not None


_STRING_OPS = {"text", "concat", "toString", "text.upper", "text.lower", "text.trim", "text.replace", "text.substring",
               "text.join"}


def _is_string_valued(e: Any) -> bool:
    """True when the converted expression is known to yield a string (a string literal or a string operator)."""
    return isinstance(e, str) or (isinstance(e, dict) and e.get("op") in _STRING_OPS)


def _exe_name(s: str) -> str:
    """An executable name for launch resolution (spec/ui.md section 4): the base name of the path, minus a
    trailing ``.exe``, lower-cased (``C:\\Windows\\System32\\NOTEPAD.EXE`` -> ``notepad``). ``""`` when no name
    can be taken."""
    base = s.replace("/", "\\").rsplit("\\", 1)[-1]
    if base.lower().endswith(".exe"):
        base = base[:-len(".exe")]
    return base.lower()


def _volatile_title_detail(screen: str) -> str:
    """The shared VolatileTitle warning text (spec/ui.md section 2.6) for repository and synthetic screens."""
    return (f"the title of screen '{screen}' is compared with eq and the flow edits or sends keys "
            "into it; the title can change with the state (an editor shows a changed marker) and "
            "later calls then time out. Not rewritten: another window could match")


@dataclass
class Config:
    loop_max: int = DEFAULT_LOOP_MAX      # bound for loops whose iteration count is not a literal
    repeat_max: int = 3                   # attempts for "REPEAT ACTION" (PAD gives no number in the DSL)
    repeat_delay_ms: int = 1000
    local_time_zone: str = "UTC"          # PAD "local time" has no zone in flow


_PLAIN_SECRET_KEY = re.compile(r"(?i)(" + CRED_WORDS + ")")
# a connection-string parameter may embed "Password=..." / "Pwd=..." (structural: parameter name, not free text)
_PLAIN_SECRET_VALUE_KEY = re.compile(r"(?i)connection\s*_?string")


def _keyword_text(name: str, args: list[str]) -> str:
    return redact_source_text(re.sub(r"\x00STR\d+\x00", '"..."', " ".join([name, *args])))


class _Ctx:
    """Per-statement scratch: notes that make the item ``approximated``."""

    def __init__(self) -> None:
        self.notes: list[str] = []

    def approx(self, text: str) -> None:
        if text not in self.notes:
            self.notes.append(text)


class PadConverter:
    def __init__(self, file: str, cfg: Config | None = None):
        self.cfg = cfg or Config()
        self.file = file
        self.stem = Path(file).stem
        self.report = Report(TOOL, CONVERTER, file, safe_name(self.stem, "program"))
        self.reads: dict[str, None] = {}
        self.writes: dict[str, None] = {}
        self.temp_n = 0
        self.in_catch = 0
        self.in_cond = False   # inside an IF / ELSE IF / LOOP WHILE condition (comparison())
        self.ctx = _Ctx()
        self.ui: pad_ui.UiRepository | None = None     # the control repository of the flow text, if any
        self.selectors: dict[str, Any] | None = None   # the selectors file (None: no UI selector was expressible)
        self.synthetic: dict[tuple[str, str], str] = {}  # (Class, Title) -> synthetic screen name (ByTitleClass)
        self.synthetic_names: set[str] = set()           # synthetic screen names (never match a launch)
        self.subflows: dict[str, str] = {}               # FUNCTION name -> flow key (CALL resolution)
        self.var_types: dict[str, str] = {}              # list / table / row variables (_var_types)
        self.row_tables: dict[str, str] = {}             # row variable -> the table variable it comes from
        self.table_columns: dict[str, tuple[str, ...]] = {}   # table variable -> its columns, when known
        self.form_inputs: dict[str, set[str]] = {}       # CustomFormData variable -> the input ids of its card
        self.objects: set[str] = set()                   # variables set to {{ }} (SET X[k] TO v)
        self.text_vars: set[str] = set()                 # variables only ever SET to text
        self.loops = 0                                   # PAD loops around the statement being converted
        self.gotos: dict[str, str] | None = None         # innermost loop is a LABEL/GOTO loop: label -> break/continue

    # ------------------------------------------------------------ entry
    def convert(self, text: str) -> tuple[dict[str, Any], dict[str, Any]]:
        body_text, repo = _split_control_repository(text)
        if repo is not None:
            self.ui = pad_ui.read_repository(repo)
            self.selectors = self.ui.selectors()
            self.report.note("The control repository section is converted to a selectors file (screens and controls as "
                             "UIA selectors; UI elements in calls are {\"$ui\": \"Screen/Control\"} references); "
                             "screenshots and images are not converted.")
        records = parse_dsl(text)
        self.var_types, self.row_tables, self.table_columns = _var_types(records)
        # variables every write of which is a SET of text: kept apart, since var_types None means "type unknown"
        self.text_vars = {n for n, k in self.var_types.items() if k == "text"}
        self.var_types = {n: k for n, k in self.var_types.items() if k != "text"}
        self.form_inputs = _form_inputs(records)
        # variables set to an empty custom object somewhere (a list of unknown type written as L[i] is not one)
        self.objects = {r.var_name for r in records if isinstance(r, SetVariableRecord) and r.value == {}}
        tree = build_block_tree(records)
        main_nodes = [n for n in tree if not isinstance(n, FunctionNode)]
        func_nodes = [n for n in tree if isinstance(n, FunctionNode)]
        func_keys: list[tuple[str, FunctionNode]] = []
        taken = {FLOW}
        for fn in func_nodes:
            base = safe_name(fn.header.name, "flow")
            key, i = base, 2
            while key in taken:
                key, i = f"{base}_{i}", i + 1
            taken.add(key)
            if fn.header.name in self.subflows:
                self.report.note(f"duplicate subflow '{redact_source_text(fn.header.name)[:80]}': "
                                 "CALL resolves to the first one")
            else:
                self.subflows[fn.header.name] = key
            func_keys.append((key, fn))
        flows: dict[str, Any] = {}
        # entry: main when the top level holds anything (or nothing at all: an empty main, as
        # before); a lone FUNCTION file runs that subflow directly.
        entry = FLOW
        if not main_nodes and len(func_keys) == 1:
            entry = func_keys[0][0]
            self.report.note(f"entry is the single FUNCTION '{redact_source_text(func_nodes[0].header.name)[:80]}' "
                             "of the file (the top level holds no statements)")
        if entry == FLOW:
            body = self.block(main_nodes, FLOW)
            self.ui_pass(body)
            flows[FLOW] = {"body": body}
            if not main_nodes and len(func_keys) > 1:
                self.report.note(f"{len(func_keys)} subflows and no top-level statements: main is empty, "
                                 "entry is main")
        for key, fn in func_keys:
            fbody = self.block(fn.body, key)
            self.ui_pass(fbody)
            flows[key] = {"body": fbody}
            self.done(fn, key, "flow")
        if func_keys:
            self.report.note("Convention: FUNCTION subflows become flows; CALL becomes callFlow (PAD variables "
                             "are shared globals, so call arguments are plain assignments around a bare callFlow).")
        if self.ui is not None:
            self.selectors = self.ui.selectors()   # synthetic screens join the selectors file, if any were made
        if self.synthetic:
            names = sorted(set(self.synthetic.values()))
            self.report.note("Title/Class arguments of ByTitleClass calls were rewritten to Control references to "
                             f"synthetic screen(s): {', '.join(repr(n) for n in names)}")
        program: dict[str, Any] = {
            "truestepFlow": "0.1", "name": self.report.program, "culture": "invariant",
            "source": {"tool": TOOL, "converter": CONVERTER, "file": self.file},
        }
        inputs = {n: {"type": "any"} for n in self.reads if n not in self.writes}
        glob = {n: {"type": "any"} for n in self.writes}
        if inputs:
            program["inputs"] = inputs
        if glob:
            program["globals"] = glob
        if self.report.secrets:
            program["secrets"] = sorted(self.report.secrets)
        program["entry"] = entry
        program["flows"] = flows
        self.report.note("Convention: PAD output parameters (Name=>) become result fields of the same name (bind: variable -> field).")
        self.report.note("Convention: PAD enum values (Namespace.Enum.Value) are passed as the string of the last segment.")
        self.report.note("Convention: all variables are typed 'any'; variables never assigned in the flow are run inputs.")
        return finish_redaction(self.report, program)

    # ------------------------------------------------------------ UI selectors and uiContext (spec/ui.md)
    def ui_ref(self, path: tuple[str, ...]) -> str:
        if self.ui is None:
            raise Unsupported("NoSelector: the flow text has no control repository, so the UI element "
                              f"'{' / '.join(path)}' cannot be resolved to a selector")
        try:
            return self.ui.resolve(path)
        except pad_ui.UiRefError as e:
            raise Unsupported(str(e))

    def check_keys(self, cap: str, args: dict[str, Any]) -> None:
        """A literal key text is checked statically (ui.md section 5.3); a computed one is checked by the tool."""
        name = UI_KEY_TEXT_ARG.get(cap)
        text = args.get(name) if name else None
        if isinstance(text, str):
            _, err = pad_ui.parse_keys(text)
            if err:
                raise Unsupported(f"{err[0]}: {err[1]} (key text of {name})")

    def ui_pass(self, body: list[dict[str, Any]]) -> None:
        """Decides the ``uiContext`` of every implicit-target call (ui.md section 4) and reports it; then warns
        about volatile selectors. Runs over the converted statements of one flow."""
        self.ui_items = {}
        for it in self.report.items:
            self.ui_items.setdefault(it["path"], it)
        self.ui_used: dict[str, str] = {}      # reference -> path of the first call that uses it
        self.ui_edits: dict[str, str] = {}      # screen -> path of the first call that edits or sends keys into it
        self.ui_block(body, None)
        for screen, path in self.ui_edits.items():
            if self.ui is not None and pad_ui.window_title_is_exact(self.ui, screen):
                self.report.assume("VolatileTitle", path, _volatile_title_detail(screen), screen)
        if self.ui is not None and self.selectors is not None:
            for code, entry, detail in self.ui.warnings:
                if pad_ui.ref_text(entry) in self.ui_used:
                    self.report.assume(code, self.ui_used[pad_ui.ref_text(entry)], f"{' / '.join(entry)}: {detail}",
                                       pad_ui.ref_text(entry))

    @staticmethod
    def _ui_refs(st: dict[str, Any]) -> list[str]:
        return [v["$ui"] for v in st.get("args", {}).values() if isinstance(v, dict) and set(v) == {"$ui"}]

    def ui_block(self, stmts: list[dict[str, Any]], screen_in: str | None, launched_in: str | None = None) -> None:
        """One block. ``focus`` (an element) and ``screen`` are the nearest preceding determination in this block;
        a loop body also sees the screen before the loop; branches, error handling and sub-flow calls are not crossed
        (what is after an ``if``, a loop or an error-handling statement: spec/ui.md sections 4.4 and 4.5).
        ``launched`` is the raw screen name when the current screen came from a RunApplication launch (else None)."""
        focus: str | None = None
        screen: str | None = screen_in
        launched: str | None = launched_in
        writes = [self._stmt_writes(st) for st in stmts]
        flows = [self._has_callflow(st) for st in stmts]
        for idx, st in enumerate(stmts):
            k = st["kind"]
            if k == "call":
                cap = st["capability"]
                refs = self._ui_refs(st)
                path = st["origin"]["path"]
                for r in refs:
                    self.ui_used.setdefault(r, path)
                if cap == UI_RUN_APPLICATION:
                    hit = self.launch_screen(st)
                    if hit is not None:      # no hit: skipped, the search continues further back
                        screen, launched = pad_ui.ref_text((hit,)), hit
                if cap in UI_BY_INSTANCE:
                    self.ui_thread(st, stmts, idx, writes, flows)
                if cap in UI_IMPLICIT_TARGET:
                    self.ui_send(st, focus, screen, launched)
                    if st["kind"] == "call":     # not turned unsupported
                        text = st["args"].get(UI_KEY_TEXT_ARG[cap])
                        keys, err = pad_ui.parse_keys(text) if isinstance(text, str) else ([], None)
                        if not isinstance(text, str) or pad_ui.moves_focus(keys):
                            focus = None         # a computed text may hold any key
                if cap in UI_SETS_FOCUS or cap in UI_IMPLICIT_TARGET:
                    for r in ([st["uiContext"]["$ui"]] if "uiContext" in st else refs):
                        self.ui_edits.setdefault(r.split("/")[0], path)
                if refs:
                    screen, launched = refs[0].split("/")[0], None
                    if cap in UI_SETS_FOCUS and "/" in refs[0]:
                        focus = refs[0]
            elif k in _LOOP_KINDS or k == "if":
                touched, after, keys = self._branch_screen(st, screen)     # before a send inside turns unsupported
                if k == "if":
                    self.ui_block(st["then"], None)
                    self.ui_block(st.get("else", []), None)
                elif not touched or after == screen:     # a later run starts where the last run left the screen
                    self.ui_block(st["body"], screen, launched)
                else:
                    self.ui_block(st["body"], None)
                if keys:         # keys or a focus change inside: the element after it is not known
                    focus = None
                if touched:      # spec/ui.md section 4.5: the screen is kept only when it is certainly S
                    focus, launched = None, (launched if after == screen else None)
                    screen = after
            elif k in ("try", "retry", "scope"):
                keys = self._touches([st])[2]
                self.ui_block(st["body"], None)
                for arm in st.get("catch", []) or []:
                    self.ui_block(arm["body"], None)
                if st.get("finally"):
                    self.ui_block(st["finally"], None)
                touched, after = self._try_screen(st)
                if keys:
                    focus = None
                if touched:      # spec/ui.md section 4.4: it names one screen S, or the screen after it is unknown
                    focus, screen, launched = None, after, None
            elif k == "callFlow":
                focus = screen = launched = None

    def ui_send(self, st: dict[str, Any], focus: str | None, screen: str | None, launched: str | None) -> None:
        path = st["origin"]["path"]
        item = self.ui_items.get(path)
        if focus is None and screen is None:
            reason = ("ImplicitTargetUnresolved: the keys go to whatever has the focus, and no preceding call in the same "
                      "block names a UI element or screen (a sub-flow call is not crossed; a branch, a loop or an error handler "
                      "only as spec/ui.md sections 4.4 and 4.5 say)")
            action = st["origin"]["action"]
            note = st.get("note")
            st.clear()
            st.update(self.unsupported_stmt(path, action, reason))
            if note:
                st["note"] = note
            if item is not None:
                item.pop("notes", None)
                item.update(status="unsupported", emits="unsupported", reason=reason)
            return
        if focus is not None:
            st["uiContext"] = {"$ui": focus}
            strength, text = "element", (f"PAD sends to whatever has the focus; flow sends only while the focus is on "
                                         f"'{focus}' (the process of its window)")
        else:
            st["uiContext"] = {"$ui": screen}
            strength, text = "screen", (f"PAD sends to whatever has the focus; flow sends only while the foreground "
                                        f"window is screen '{screen}' (which element has the focus is not known)")
        self.report.assume("ui-context", path, text, strength)
        notes = [text]
        if launched is not None:
            launch_text = (f"the implicit target is resolved to screen '{launched}' from the launched application "
                           "(its window matches the executable name); keys are sent only while the foreground "
                           "window is that screen")
            self.report.assume("launch-resolved", path, launch_text, launched)
            notes.append(launch_text)
        if item is not None:
            if item["status"] == "converted":
                item["status"] = "approximated"
            item["notes"] = [*item.get("notes", []), *notes]

    def launch_screen(self, st: dict[str, Any]) -> str | None:
        """The screen a RunApplication call launches (spec/ui.md section 4): the literal ApplicationPath's executable
        name must match the ProcessName ``eq`` values of exactly one screen (all window steps, ``eq`` only).
        Synthetic screens never match. None: no screen, two or more, a non-literal path, or no executable name."""
        if self.ui is None:
            return None
        arg = st["args"].get("ApplicationPath")
        if not isinstance(arg, str):
            return None
        exe = _exe_name(arg)
        if not exe:
            return None
        hits = []
        for name, scr in self.ui.screens.items():
            if name in self.synthetic_names:
                continue
            for step in scr.get("window", []):
                v = (step.get("match", {}).get("ProcessName") or {}).get("eq")
                if isinstance(v, str) and _exe_name(v) == exe:
                    hits.append(name)
                    break
        return hits[0] if len(hits) == 1 else None

    @staticmethod
    def _stmt_writes(st: dict[str, Any]) -> set[str]:
        """Every variable the statement writes: ``assign`` vars and call ``bind``/``into`` (nested blocks included).
        Only these three count for instance threading (spec/ui.md section 4)."""
        out: set[str] = set()

        def visit(s: dict[str, Any]) -> None:
            k = s.get("kind")
            if k == "assign":
                out.add(s["var"])
            elif k in ("call", "callFlow"):
                out.update((s.get("bind") or {}).keys())
                if "into" in s:
                    out.add(s["into"])
            for key in ("then", "else", "body", "finally"):
                b = s.get(key)
                if isinstance(b, list):
                    for c in b:
                        visit(c)
            for arm in s.get("catch", []) or []:
                for c in arm.get("body", []):
                    visit(c)

        visit(st)
        return out

    @staticmethod
    def _touches(block: list[dict[str, Any]]) -> tuple[set[str], bool, bool]:
        """What the statements (nested blocks included) do to windows (spec/ui.md section 4.4): the screens they name,
        whether they launch an application, act on a window by title/class or instance, or call a sub-flow, and whether
        they send keys or move the focus."""
        screens: set[str] = set()
        other = keys = False

        def visit(block: list[dict[str, Any]]) -> None:
            nonlocal other, keys
            for s in block:
                if s.get("kind") == "callFlow" or s.get("capability") in _UI_OTHER_WINDOW:
                    other = True
                if s.get("capability") in UI_IMPLICIT_TARGET | UI_SETS_FOCUS:
                    keys = True
                if s.get("kind") == "call":
                    screens.update(r.split("/")[0] for r in PadConverter._ui_refs(s))
                for key in ("then", "else", "body", "finally"):
                    if isinstance(s.get(key), list):
                        visit(s[key])
                for arm in s.get("catch", []) or []:
                    visit(arm.get("body", []))

        visit(block)
        return screens, other, keys

    @staticmethod
    def _try_screen(st: dict[str, Any]) -> tuple[bool, str | None]:
        """spec/ui.md section 4.4. ``(touched, S)``: touched when anything inside the error-handling statement names a
        screen, launches an application, acts on a window by title/class or instance, or calls a sub-flow; S is the one
        screen all of its references name when the body names it and nothing else of those happens inside (else None)."""
        body = PadConverter._touches(st["body"])[0]
        screens, other, _ = PadConverter._touches([st])
        touched = other or bool(screens)
        return touched, (next(iter(body)) if touched and not other and len(body) == 1 and screens == body else None)

    @staticmethod
    def _branch_screen(st: dict[str, Any], before: str | None) -> tuple[bool, str | None, bool]:
        """spec/ui.md section 4.5. ``(touched, S, keys)`` for an ``if`` or a loop, touched as in section 4.4. S is the one
        screen all of its references name, when nothing else touches windows inside and the screen is S whichever path
        runs: S was the screen before it, or every arm of the ``if`` names S (else None)."""
        screens, other, keys = PadConverter._touches([st])
        touched = other or bool(screens)
        if not touched or other or len(screens) != 1:
            return touched, None, keys
        s = next(iter(screens))
        arms = [st["then"], st.get("else") or []] if st["kind"] == "if" else []
        certain = s == before or (arms and all(PadConverter._names(a, s) for a in arms))
        return True, (s if certain else None), keys

    @staticmethod
    def _names(block: list[dict[str, Any]], s: str) -> bool:
        """True when every path through the block names screen ``s``: a call in it does, or an ``if`` in it whose
        every arm does (a loop may run zero times; an error handler is left to section 4.4)."""
        return any(st.get("kind") == "call" and any(r.split("/")[0] == s for r in PadConverter._ui_refs(st))
                   or st.get("kind") == "if" and all(PadConverter._names(a, s) for a in (st["then"], st.get("else") or []))
                   for st in block)

    @staticmethod
    def _has_callflow(st: dict[str, Any]) -> bool:
        """True when the statement is or contains a sub-flow call (a callee may write a same-named global)."""
        if st.get("kind") == "callFlow":
            return True
        for key in ("then", "else", "body", "finally"):
            b = st.get(key)
            if isinstance(b, list) and any(PadConverter._has_callflow(c) for c in b):
                return True
        return any(PadConverter._has_callflow(c) for arm in st.get("catch", []) or [] for c in arm.get("body", []))

    def ui_thread(self, st: dict[str, Any], stmts: list[dict[str, Any]], idx: int,
                  writes: list[set[str]], flows: list[bool]) -> None:
        """Instance threading (spec/ui.md section 4): a call that takes WindowInstance gets the screen as uiContext
        iff its variable is assigned exactly once in this block, by a GetWindow bind whose Control is a ``$ui``
        literal, with no other write to it and no sub-flow call between. One hop only (no ``b = a`` chains).
        On failure the call keeps no uiContext: it still runs, target-less, with no Expect."""
        arg = st["args"].get("WindowInstance")
        if not (isinstance(arg, dict) and set(arg) == {"var"}):
            return
        v = arg["var"]
        defs = [i for i in range(len(stmts)) if v in writes[i]]
        if len(defs) != 1 or defs[0] >= idx:
            return
        d = stmts[defs[0]]
        if d.get("kind") != "call" or d.get("capability") != UI_GET_WINDOW:
            return
        if (d.get("bind") or {}).get(v) != "WindowInstance":
            return
        ctrl = d.get("args", {}).get("Control")
        if not (isinstance(ctrl, dict) and set(ctrl) == {"$ui"}):
            return
        if any(flows[k] for k in range(defs[0] + 1, idx)):
            return
        screen = ctrl["$ui"].split("/")[0]
        st["uiContext"] = {"$ui": screen}
        path = st["origin"]["path"]
        text = (f"WindowInstance '{v}' comes from the GetWindow call at '{d['origin']['path']}' "
                f"(screen '{screen}'); this call runs only while the foreground window is that screen")
        self.report.assume("ui-context", path, text, "screen")
        item = self.ui_items.get(path)
        if item is not None:
            if item["status"] == "converted":
                item["status"] = "approximated"
            item["notes"] = [*item.get("notes", []), text]

    # ------------------------------------------------------------ helpers
    def origin(self, path: str, action: str) -> dict[str, Any]:
        return {"tool": TOOL, "file": self.file, "path": path, "action": action}

    def stmt(self, kind: str, path: str, action: str, **fields: Any) -> dict[str, Any]:
        d: dict[str, Any] = {"kind": kind}
        d.update(fields)
        d["origin"] = self.origin(path, action)
        return d

    def unsupported_stmt(self, path: str, action: str, reason: str, raw: str | None = None) -> dict[str, Any]:
        d: dict[str, Any] = {"kind": "unsupported", "tool": TOOL, "action": action, "reason": reason}
        if raw:
            d["raw"] = redact_source_text(raw)[:200]
        d["origin"] = self.origin(path, action)
        return d

    def var_name(self, name: str) -> str:
        if not _plain_var(name):
            raise Unsupported(f"variable reference '{name}' is not a plain variable name (property or index access)")
        return name

    def read(self, name: str) -> Any:
        m = _DATE_PART.match(name)
        if m and self.var_types.get(m.group(1)) == "datetime":
            return op("date.part", self.read(m.group(1)), m.group(2))
        m = _LIST_ACCESS.match(name)
        if m and self.var_types.get(m.group(1)) == "list":
            base = self.read(m.group(1))
            if m.group(3):
                return op("list.count", base)
            return op("list.item", base, self.index(name, m.group(2)))
        m = re.match(r"^([A-Za-z_][A-Za-z0-9_]*)\.(?i:IsEmpty)$", name)
        if m and self.var_types.get(m.group(1)) == "table":   # 知見217(実機): 列だけの表で真、行があれば偽
            return op("eq", op("table.rowCount", self.read(m.group(1))), lit_int(0))
        m = _TABLE_ACCESS.match(name)
        if m and self.var_types.get(m.group(1)) == "table":
            base = self.read(m.group(1))
            if m.group(5):
                return op("table.rowCount", base)
            row = self.index(name, m.group(2))
            if m.group(3) is None and m.group(4) is None:
                return op("table.row", base, row)
            if m.group(3) and not m.group(3).isdigit():
                raise Unsupported(f"the column in '{name}' is a variable: PAD reads a text value as a column name "
                                  "and a number as a column index, and the variable's type is not known")
            self.cell_notes(name, by_name=m.group(4) is not None)
            col = m.group(4) if m.group(4) is not None else op("list.item", op("table.columns", base),
                                                                  self.index(name, m.group(3)))
            return op("table.cell", base, row, col)
        m = _COLUMN_ACCESS.match(name)
        if m and self.var_types.get(m.group(1)) == "row":
            self.ctx.approx(f"'{m.group(1)}' is a row of a datatable: the column is read with "
                            "record.get, which matches the column name exactly (PAD may also match it ignoring case), and an "
                            "empty cell is null (PAD's DBNull may compare equal to empty text)")
            return op("record.get", self.read(m.group(1)), m.group(2))
        m = _ROW_INDEX.match(name)
        if m and m.group(1) in self.row_tables:
            table = self.row_tables[m.group(1)]
            self.ctx.approx(f"'{name}' reads a cell of a row of '{table}' by position: the column name is taken "
                            f"from the columns '{table}' has when it is read, and an empty cell is null "
                            "(PAD's DBNull may compare equal to empty text)")
            return op("record.get", self.read(m.group(1)),
                      op("list.item", op("table.columns", self.read(table)), lit_int(int(m.group(2)))))
        m = _FIELD_ACCESS.match(name)
        if m and self.var_types.get(m.group(1)) not in ("list", "table"):
            base = self.read(m.group(1))
            self.ctx.approx(f"'{m.group(1)}' is taken to be a record (a custom object or a datatable row): "
                            f"'{name}' is read with record.get, which matches the name exactly (PAD may match a "
                            "column name ignoring case) and fails on any other value (TypeMismatch, or NullValue for null); an empty "
                            "cell is null (PAD's DBNull may compare equal to empty text)")
            return op("record.get", base, m.group(2))
        m = _DOT_NAME.match(name)
        if m and m.group(2) in self.form_inputs.get(m.group(1), ()):
            self.ctx.approx(f"'{m.group(1)}' is taken to be the form data of a custom form: '{name}' (an input of the "
                            "form's card) is read with record.get, which matches the name exactly (PAD may match it "
                            "ignoring case) and fails on any other value (TypeMismatch, or KeyNotFound for a missing input)")
            return op("record.get", self.read(m.group(1)), m.group(2))
        m = _DOT_FIELD.match(name)
        if m and m.group(2).lower() not in _BUILTIN_PROPS and self.var_types.get(m.group(1)) is None:
            base = self.read(m.group(1))
            if isinstance(base, dict) and (str(base.get("op", "")).startswith("table.") or base.get("op") == "list.count"):
                raise Unsupported(f"'{m.group(1)}' is a datatable row, cell or count, which has no property {m.group(2)}")
            self.ctx.approx(f"'{m.group(1)}' is taken to be a custom object: '{name}' is read with record.get, which "
                            "matches the property name exactly (PAD may match it ignoring case) and fails on any other "
                            "value (TypeMismatch, or NullValue for null), also on a value with a PAD property of this name")
            return op("record.get", base, m.group(2))
        m = _DOT_INDEX.match(name)
        if m:
            base = self.read(m.group(1))
            if not (isinstance(base, dict) and base.get("op") == "record.get"):   # e.g. X.length: a PAD property
                raise Unsupported(f"'{m.group(1)}' is not a custom object property, which has no items")
            self.ctx.approx(f"'{m.group(1)}' is taken to be a list (a JSON array in a custom object): '{name}' is read "
                            "with list.item, which fails on any other value (TypeMismatch, or NullValue for null)")
            return op("list.item", base, self.index(name, m.group(2)))
        m = _COUNT_ACCESS.match(name) or _PATH_ACCESS.match(name) or _TEXT_ACCESS.match(name)
        if m and self.var_types.get(m.group(1)) is None:
            base = self.read(m.group(1))
            is_cell = isinstance(base, dict) and (base.get("op") == "table.cell" or base.get("op") == "record.get"
                                                  and self.var_types.get(base["args"][0].get("var")) == "row")
            if isinstance(base, dict) and base.get("op") in ("table.row", "list.count", "table.rowCount") or (
                    is_cell and m.re is not _TEXT_ACCESS):
                raise Unsupported(f"'{m.group(1)}' is a datatable row, cell or count, which has no {m.group(2)}")
            if m.re is _TEXT_ACCESS:
                fn = _TEXT_OPS[m.group(2).lower()]
                self.ctx.approx(f"'{m.group(1)}' is taken to be text: '{name}' is read with {fn}, which fails on any "
                                "other value (TypeMismatch, or NullValue for null, also for an empty datatable cell), also "
                                f"on a custom object with a property named {m.group(2)}"
                                + ("; PAD's ToLower/ToUpper may follow the culture (Turkish dotted I), text.lower/upper "
                                   "do not" if fn in ("text.lower", "text.upper") else ""))
                return op(fn, base)
            if m.re is _PATH_ACCESS:
                fn = _PATH_OPS.get(m.group(2))
                self.ctx.approx(f"'{m.group(1)}' is taken to be a file or folder, held as its path text (PAD reads a file "
                                "or folder object, whose path is resolved against the current directory and normalized, "
                                "and whose folder Name ignores a trailing separator): "
                                + (f"'{name}' is read with {fn}, which cuts the text at its last \\, / or drive ':' "
                                   "(and the name at its last '.') and fails on any other value (TypeMismatch, or NullValue "
                                   f"for null), also on a custom object with a property named {m.group(2)}" if fn
                                   else f"'{name}' is the path text itself, and any other value (a custom object with "
                                   "a property named FullName) is used whole"))
                return op(fn, base) if fn else base
            kind, fn = ("list", "list.count") if m.group(2) == "Count" else ("datatable", "table.rowCount")
            self.ctx.approx(f"'{m.group(1)}' is taken to be a {kind}: '{name}' is read with {fn}, which fails on "
                            "any other value (TypeMismatch, or NullValue for null), also on a custom object "
                            f"with a property named {m.group(2)}")
            return op(fn, base)
        self.reads.setdefault(self.var_name(name))
        return var(name)

    def index(self, name: str, i: str) -> Any:
        if i.isdigit() and int(i) >= 2**31:
            raise Unsupported(f"index in '{name}' is out of the int32 range")
        return lit_int(int(i)) if i.isdigit() else self.read(i)

    def cell_notes(self, name: str, by_name: bool) -> None:
        self.ctx.approx(f"'{name}' reads a datatable cell: "
                        + ("the column name is matched exactly (PAD may also match it ignoring case), and " if by_name else "")
                        + "an empty cell is null (PAD's DBNull may compare equal to empty text)")

    def set_target(self, name: str, v: Any) -> tuple[str, Any]:
        """The variable a SET writes and its new value: a cell of a table variable (`T[i]['column']`) or a
        property of a custom object (`X['a']['b']`) becomes an update of the whole variable."""
        m = _SET_CELL.match(name)
        if m and self.var_types.get(m.group(1)) == "table":
            t = m.group(1)
            self.ctx.approx(f"'{name}' is set with table.setCell: the column name '{m.group(3)}' is matched exactly "
                            "(PAD may also match it ignoring case), the value is stored as it is (PAD may convert it "
                            "to the column's type), and a row variable taken from the table earlier keeps its old cells")
            return self.write(t), op("table.setCell", self.read(t), self.index(name, m.group(2)), m.group(3), v)
        m = _SET_FIELDS.match(name)
        if m and self.var_types.get(m.group(1)) is None:
            x = m.group(1)
            keys = re.findall(r"\['([^'%]+)'\]", m.group(2))
            self.ctx.approx(f"'{x}' is taken to be a custom object: '{name}' is set with record.with, which makes a new "
                            "object (another variable, list item or property that holds the same PAD object, or the datatable "
                            "a row came from, keeps its old values), matches "
                            "the names exactly (PAD may match them ignoring case), adds a missing last property (also to a "
                            "datatable row, where PAD fails on a missing column), and "
                            "fails on any other value (TypeMismatch, or KeyNotFound for a missing inner property)")

            def put(base: Any, ks: list[str]) -> Any:
                inner = v if len(ks) == 1 else put(op("record.get", base, ks[0]), ks[1:])
                return op("record.with", base, ks[0], inner)

            return self.write(x), put(self.read(x), keys)
        m = _SET_KEY.match(name)
        if m and m.group(1) in self.objects and self.var_types.get(m.group(1)) is None and _brackets_balanced(m.group(2)):
            x = m.group(1)
            key = self.read(m.group(2))
            self.ctx.approx(f"'{x}' is taken to be a custom object (it is set to {{{{ }}}}): '{name}' is set with "
                            "record.with, which makes a new object (another variable, list item or property that holds "
                            "the same PAD object keeps its old values), uses the key's value as it is (a key that is not "
                            "text may differ from PAD), matches the name exactly (PAD may match it ignoring case), adds a "
                            "missing property, and fails on any other value (TypeMismatch)")
            return self.write(x), op("record.with", self.read(x), key, v)
        return self.write(name), v

    def write(self, name: str) -> str:
        self.writes.setdefault(self.var_name(name))
        return name

    # ------------------------------------------------------------ values and expressions
    def text(self, s: str) -> Any:
        """A PAD text value. Every ``%...%`` pair is an interpolation: a plain variable name, or an
        expression (parsed with the PAD expression grammar). ``%%`` (PAD's own escape; needs the raw text
        of the parser's PadText) and ``%'%'%`` are a literal percent sign."""
        raw = getattr(s, "raw", s)   # PadText keeps the source text with a literal '%' still written '%%'
        doubled = hasattr(s, "raw")
        s = raw
        if "%" not in s:
            return s
        parts: list[Any] = []   # str literals and (expression) tuples
        buf = ""
        pos = 0
        while pos < len(s):
            c = s[pos]
            if c != "%":
                buf += c
                pos += 1
                continue
            if doubled and s.startswith("%%", pos):
                buf += "%"
                pos += 2
                continue
            if s.startswith("%" + _PCT_ESCAPE + "%", pos):
                buf += "%"
                pos += len(_PCT_ESCAPE) + 2
                continue
            end = s.find("%", pos + 1)
            if end < 0:
                raise Unsupported("text has an unpaired '%'")
            inner = s[pos + 1:end]
            pos = end + 1
            if not inner.strip():
                raise Unsupported("text has an empty %% interpolation")
            if buf:
                parts.append(buf)
                buf = ""
            parts.append((self.interpolation(inner),))
        if buf:
            parts.append(buf)
        out: list[Any] = []
        for p in parts:
            if isinstance(p, tuple):
                if self.is_text(p[0]):
                    out.append(p[0])   # known to be a string already (also a variable only ever SET to text): nothing to convert
                    continue
                self.ctx.approx("interpolated values converted with text(); PAD's own formatting of dates, "
                                "numbers and lists is not reproduced")
                out.append(op("text", p[0]))
            else:
                out.append(p)
        return literal_concat(out)

    def interpolation(self, inner: str) -> Any:
        tokens = inner.split()
        quoted = re.fullmatch(r"\s*'([^']*)'\s*", inner)
        if quoted:   # a single-quoted text literal, e.g. %''% for empty text
            return quoted.group(1)
        if len(tokens) == 1 and _PAD_VAR.fullmatch(tokens[0]):
            return self.read(tokens[0])
        tree, _ = parse_expr(tokens, {})
        if tree is None:
            raise Unsupported(f"text interpolation %{inner}% is not an expression the converter can parse")
        return self.tree(tree)

    def expr_value(self, v: Any, where: str = "") -> Any:
        # the parser reads a bare `X.Y.Z` as an enum; outside action parameters PAD has no enum value, so it is
        # a property access
        return self.value(VarRef(v.value) if isinstance(v, EnumRef) else v, where)

    def value(self, v: Any, where: str = "") -> Any:
        if isinstance(v, bool):
            return v
        if isinstance(v, int):
            return lit_int(v)
        if isinstance(v, float):
            self.ctx.approx("float literal converted to decimal")
            return lit_number(v)
        if isinstance(v, str):
            return self.text(v)
        if isinstance(v, VarRef):
            return self.read(v.name)
        if isinstance(v, EnumRef):
            return v.value.rsplit(".", 1)[-1]
        if isinstance(v, UiElementRef):
            return {"$ui": self.ui_ref(v.path)}
        if isinstance(v, ImageRepositoryRefList):
            return lst(*v.names)
        if isinstance(v, DpapiSensitiveLiteral):
            sid = slug_secret_id(self.stem, where or "sensitive", str(len(self.report.secrets) + 1))
            self.report.secret(sid)
            self.report.assume("secret-to-provision", where, "DPAPI-protected PAD value replaced by a secret reference; "
                               f"provision it with `truestep secret set {sid}`", sid)
            return {"$secret": {"id": sid}}
        if isinstance(v, list):
            return lst(*[self.value(x, where) for x in v])
        if v == {}:
            return record()   # `{{ }}`
        if isinstance(v, DatatableLiteral):
            if len(set(v.columns)) != len(v.columns):
                raise Unsupported("the datatable has two columns of the same name")
            rows = [[self.value(c, where) for c in row] for row in v.rows]
            if all(self.lit_kind(c) for row in rows for c in row):
                return {"$table": {"columns": list(v.columns), "rows": rows}}
            table: Any = {"$table": {"columns": list(v.columns), "rows": []}}
            for row in rows:   # $table cells are literals: rows with an expression are added one by one
                table = op("table.addRow", table, record(**dict(zip(v.columns, row))))
            return table
        if isinstance(v, RawExpr):
            if v.tree is None:
                raise Unsupported(f"compound expression could not be parsed: {redact(v.text)[:80]}")
            return self.tree(v.tree)
        raise Unsupported(f"value of type {type(v).__name__}")

    def is_text(self, e: Any) -> bool:
        """Known to be a string: a string literal or operator, or a variable only ever SET to text."""
        return _is_string_valued(e) or isinstance(e, dict) and e.keys() == {"var"} and e["var"] in self.text_vars

    @staticmethod
    def lit_kind(e: Any) -> str | None:
        if isinstance(e, bool):
            return "bool"
        if isinstance(e, str):
            return "string"
        if isinstance(e, dict) and ("$int" in e or "$number" in e):
            return "number"
        return None

    def comparison(self, h: IfRecord | ElseIfRecord | LoopWhileRecord, path: str) -> Any:
        self.in_cond = True   # text tests only in conditions: no PAD capture has them in a SET expression
        try:
            if h.operator == "":   # the parser keeps a longer condition (`a = 1 AND b = 2`) whole in operand1
                return self.expr_value(h.operand1, path)
            return self.compare(h.operator, self.expr_value(h.operand1, path), self.expr_value(h.operand2, path))
        finally:
            self.in_cond = False

    def compare(self, operator: str, a: Any, b: Any) -> Any:
        name = _CMP.get(operator)
        if name is None:
            raise Unsupported(f"comparison operator '{operator}'")
        known = self.lit_kind(a) is not None and self.lit_kind(a) == self.lit_kind(b)
        if name in ("eq", "ne"):
            # two strings, one a literal with no digit: PAD compares them as text (no numeric coercion is possible)
            if known or self.is_text(a) and self.is_text(b) and any(
                    isinstance(x, str) and not any(c.isdigit() for c in x) for x in (a, b)):
                return op(name, a, b)
            self.ctx.approx("operand types unknown: PAD '=' coercion modelled by pad.eq")
            e = op("pad.eq", a, b)
            return e if name == "eq" else op("not", e)
        if not known:
            self.ctx.approx("operand types unknown: ordering comparison may raise TypeMismatch at run time")
        return op(name, a, b)

    def tree(self, n: Any) -> Any:
        if isinstance(n, Atom):
            # the parser reads a bare `X.Y.Z` as an enum; an expression has no enum value, so it is a property access
            return self.expr_value(n.value)
        if isinstance(n, Paren):
            return self.tree(n.inner)
        if isinstance(n, UnaryOp):
            if n.op == "NOT":
                return op("not", self.tree(n.operand))
            raise Unsupported(f"unary operator {n.op}")
        if isinstance(n, FuncCall):
            if not self.in_cond:
                raise Unsupported(f"function call {n.name}() in an expression")
            return self.text_test(n.name, [self.tree(x) for x in n.args], "function call", "in an expression")
        if isinstance(n, BinOp):
            if n.op in ("IN", "NOT IN"):
                raise Unsupported(f"operator {n.op}")
            a, b = self.tree(n.left), self.tree(n.right)
            if n.op in _CMP:
                return self.compare(n.op, a, b)
            if n.op in ("AND", "OR", "XOR"):
                return op(n.op.lower(), a, b)
            arith = {"+": "add", "-": "sub", "*": "mul", "/": "div", "mod": "mod"}
            if n.op in arith:
                both_num = self.lit_kind(a) == "number" and self.lit_kind(b) == "number"
                if n.op == "+" and not both_num:
                    self.ctx.approx("operand types unknown: PAD '+' (number or text) modelled by pad.add")
                    return op("pad.add", a, b)
                if not both_num:
                    self.ctx.approx("operand types unknown: arithmetic may raise TypeMismatch at run time")
                return op(arith[n.op], a, b)
        raise Unsupported(f"expression node {type(n).__name__}")

    # ------------------------------------------------------------ blocks
    def block(self, nodes: list[Any], path: str, start: int = 0) -> list[dict[str, Any]]:
        """A block. The first LABEL of the block that a GOTO of the block reaches (not through a loop)
        is structured: the statements from its first forward GOTO up to the LABEL become a
        ``while`` run once (GOTO -> ``break``), the statements after it up to its last backward GOTO
        a ``while true`` ending in ``break`` (GOTO -> ``continue``); then the next such LABEL after
        them. Any other GOTO stays unsupported."""
        items: list[tuple[int, Any]] = []   # (index, node), or (index, callable making the statements)
        i0 = 0
        while plan := self.goto_plan(nodes[i0:]):
            label, j, k, m = (x if isinstance(x, str) else x + i0 for x in plan)
            items += [(start + i, nodes[i]) for i in range(i0, j)]
            if j < k:
                e = k   # the comments just before the LABEL stay outside: the note of the statement after it
                while isinstance(nodes[e - 1], CommentRecord):
                    e -= 1
                items.append((start + j, lambda j=j, e=e, label=label: [self.stmt(
                    "while", f"{path}/{start + j}", f"GOTO {label}"[:80], cond=True, max=1,
                    body=self.goto_region(nodes[j:e], path, start + j, {label: "break"}))]))
                items += [(start + i, nodes[i]) for i in range(e, k)]
            items.append((start + k, lambda k=k, m=m, label=label: self.label_loop(nodes, path, start, label, k, m)))
            i0 = max(k, m) + 1
        items += [(start + i, nodes[i]) for i in range(i0, len(nodes))]
        return self._seq(items, path)

    def label_loop(self, nodes: list[Any], path: str, start: int, label: str, k: int, m: int) -> list[dict[str, Any]]:
        lp = f"{path}/{start + k}"
        kind, action = self.classify(nodes[k])
        out = []
        if m > k:
            targets = {label: "continue"}
            after = next((n for n in nodes[m + 1:] if not isinstance(n, CommentRecord)), None)
            if isinstance(after, KeywordRecord) and after.name == "LABEL" and len(after.args) == 1:
                targets.setdefault(after.args[0], "break")   # a LABEL right after the loop: its GOTO leaves it
            out.append(self.stmt("while", lp, action, cond=True, max=self.bound(lp, "LABEL/GOTO loop", None),
                                 body=self.goto_region(nodes[k + 1:m + 1], path, start + k + 1, targets)))
        self.report.item(lp, action, kind, "converted", "while" if m > k else "none", notes=[
            "LABEL: a backward GOTO is the continue of a while true from the LABEL to the last such GOTO"
            if m > k else "LABEL: a forward GOTO is the break of a while run once that ends at the LABEL"])
        return out

    def goto_plan(self, nodes: list[Any]) -> tuple[str, int, int, int] | None:
        """(label, first forward GOTO index, LABEL index, last backward GOTO index) of the block."""
        reach = [self._gotos(n) for n in nodes]
        for k, n in enumerate(nodes):
            if isinstance(n, KeywordRecord) and n.name == "LABEL" and len(n.args) == 1:
                at = [i for i, g in enumerate(reach) if n.args[0] in g]
                if at:
                    return n.args[0], min([*at, k]), k, max([*at, k])
        return None

    def _gotos(self, n: Any) -> set[str]:
        """Labels of the GOTOs inside ``n`` that a ``break``/``continue`` can reach (no loop between)."""
        if isinstance(n, KeywordRecord):
            return {n.args[0]} if n.name == "GOTO" and len(n.args) == 1 else set()
        if isinstance(n, BlockNode) and not isinstance(n.header, BlockRecord):
            return set()
        return set().union(*(self._gotos(c) for c, _ in self.children(n, "")))

    def goto_region(self, nodes: list[Any], path: str, start: int, targets: dict[str, str]) -> list[dict[str, Any]]:
        saved, self.gotos = self.gotos, targets
        try:
            body = self.block(nodes, path, start)
        finally:
            self.gotos = saved
        return [*body, self.stmt("break", f"{path}/{start}", "GOTO")]

    def _seq(self, items: list[tuple[int, Any]], path: str) -> list[dict[str, Any]]:
        """Comments become the ``note`` of the next statement of the block (else the last one)."""
        out: list[dict[str, Any]] = []
        pending: list[tuple[str, dict[str, Any]]] = []

        def attach(target: dict[str, Any]) -> None:
            text = "\n".join(t for t, _ in pending)
            target["note"] = (target["note"] + "\n" + text) if target.get("note") else text
            pending.clear()

        for i, n in items:
            p = f"{path}/{i}"
            if isinstance(n, CommentRecord):
                it = self.report.item(p, "#", "comment", "converted", "note",
                                      notes=["kept as the note of a neighbouring statement"])
                cred = has_cred_key(n.text)
                if cred:
                    it["notes"] = ["comment omitted: contained a credential-like key"]
                pending.append(("comment omitted: contained a credential-like key" if cred else n.text, it))
                continue
            stmts = n() if callable(n) else self.node(n, p)
            if pending and stmts:
                attach(stmts[0])
            out.extend(stmts)
        if pending:
            if out:
                attach(out[-1])
            else:
                for _, it in pending:
                    it.update(status="ignored", emits="none", notes=["comment in a block without statements"])
        return out

    def snapshot(self) -> tuple[Any, ...]:
        return self.report.snapshot(), dict(self.reads), dict(self.writes), self.temp_n

    def restore(self, snap: tuple[Any, ...]) -> None:
        self.report.restore(snap[0])
        self.reads.clear(); self.reads.update(snap[1])
        self.writes.clear(); self.writes.update(snap[2])
        self.temp_n = snap[3]

    def node(self, n: Any, path: str) -> list[dict[str, Any]]:
        """Converts one construct. Its notes live in its own context (a child never changes the
        notes of its container); an unsupported construct leaves no trace of its partial work."""
        saved, self.ctx = self.ctx, _Ctx()
        snap = self.snapshot()
        try:
            self.precheck_credentials(n)
            return self._node(n, path)
        except Unsupported as u:
            self.restore(snap)
            self.report.taint(u.taint)
            return self.fail(n, path, u.reason)
        finally:
            self.ctx = saved

    def fail(self, n: Any, path: str, reason: str) -> list[dict[str, Any]]:
        """Whole construct becomes one unsupported statement; its subtree is reported as unsupported."""
        kind, action = self.classify(n)
        raw = (n.restored or n.text) if isinstance(n, RawRecord) else None
        self.report.item(path, action, kind, "unsupported", "unsupported", reason=reason)
        self.mark_subtree(n, path)
        return [self.unsupported_stmt(path, action, reason, raw)]

    def done(self, n: Any, path: str, emits: str, extra_notes: list[str] | None = None) -> None:
        kind, action = self.classify(n)
        notes = [*self.ctx.notes, *(extra_notes or [])]
        self.report.item(path, action, kind, "approximated" if self.ctx.notes else "converted", emits,
                         notes=notes or None)

    # ------------------------------------------------------------ classification and subtrees
    @staticmethod
    def classify(n: Any) -> tuple[str, str]:
        if isinstance(n, ActionRecord):
            return "action", n.action_id
        if isinstance(n, WaitActionRecord):
            return "wait-action", n.action_id
        if isinstance(n, (IfActionRecord, ElseIfActionRecord)):
            return "condition-action", n.action_id
        if isinstance(n, SetVariableRecord):
            return "set", "SET"
        if isinstance(n, KeywordRecord):
            return "keyword", _keyword_text(n.name, n.args)[:80]
        if isinstance(n, CommentRecord):
            return "comment", "#"
        if isinstance(n, IgnoredLineRecord):
            return n.ignored_kind, redact_source_text(n.label)[:80]
        if isinstance(n, CallRecord):
            return "call", f"CALL {n.name}"[:80]
        if isinstance(n, FunctionNode):
            return "subflow", f"FUNCTION {n.header.name}"[:80]
        if isinstance(n, RawRecord):
            return "raw", "RAW"
        if isinstance(n, ConditionalNode):
            return "if", "IF"
        if isinstance(n, SwitchNode):
            return "switch", "SWITCH"
        if isinstance(n, BlockNode):
            h = n.header
            if isinstance(h, BlockRecord):
                return "block", "BLOCK"
            if isinstance(h, LoopForeachRecord):
                return "loop", "LOOP FOREACH"
            if isinstance(h, LoopWhileRecord):
                return "loop", "LOOP WHILE"
            return "loop", "LOOP"
        if isinstance(n, OnErrorNode):
            h = n.arms[0][0] if n.arms else None
            if isinstance(h, OnErrorRepeatRecord):
                return "on-error", "ON BLOCK ERROR REPEAT" if h.block else "ON ERROR REPEAT"
            return "on-error", "ON BLOCK ERROR" if isinstance(h, OnBlockErrorRecord) else "ON ERROR"
        if isinstance(n, GuardedNode):
            return PadConverter.classify(n.node)
        return "other", type(n).__name__

    def children(self, n: Any, path: str) -> list[tuple[Any, str]]:
        out: list[tuple[Any, str]] = []
        if isinstance(n, BlockNode):
            out += [(c, f"{path}/body/{i}") for i, c in enumerate(n.body)]
        elif isinstance(n, ConditionalNode):
            for k, (h, body) in enumerate(n.arms):
                if isinstance(h, (IfActionRecord, ElseIfActionRecord)):
                    out.append((h, f"{path}/arm{k}"))
                out += [(c, f"{path}/arm{k}/{i}") for i, c in enumerate(body)]
        elif isinstance(n, SwitchNode):
            for k, (h, body) in enumerate(n.arms):
                out += [(c, f"{path}/case{k}/{i}") for i, c in enumerate(body)]
        elif isinstance(n, GuardedNode):
            out.append((n.node, path))
            out.append((n.on_error, f"{path}/onError"))
        elif isinstance(n, FunctionNode):
            out += [(c, f"{path}/body/{i}") for i, c in enumerate(n.body)]
        elif isinstance(n, OnErrorNode):
            for k, (h, body) in enumerate(n.arms):
                out += [(c, f"{path}/arm{k}/{i}") for i, c in enumerate(body)]
        return out

    def mark_subtree(self, n: Any, path: str) -> None:
        for c, cp in self.children(n, path):
            if isinstance(c, GuardedNode) or cp == path:
                continue  # the guarded node itself was reported by its caller
            kind, action = self.classify(c)
            self.report.item(cp, action, kind, "unsupported", "unsupported", reason=f"inside unsupported {path}")
            self.mark_subtree(c, cp)
        if isinstance(n, GuardedNode):
            self.mark_guarded(n, path)

    def mark_guarded(self, n: GuardedNode, path: str) -> None:
        # the protected node shares the path of the GuardedNode: report its children, not itself
        self.mark_subtree(n.node, path)
        kind, action = self.classify(n.on_error)
        self.report.item(f"{path}/onError", action, kind, "unsupported", "unsupported", reason=f"inside unsupported {path}")
        self.mark_subtree(n.on_error, f"{path}/onError")

    # ------------------------------------------------------------ nodes
    def _node(self, n: Any, path: str) -> list[dict[str, Any]]:
        if isinstance(n, GuardedNode):
            return self.guarded(n, path)
        if isinstance(n, ActionRecord):
            return self.action(n, path)
        if isinstance(n, WaitActionRecord):
            return self.wait_action(n, path)
        if isinstance(n, SetVariableRecord):
            target, value = self.set_target(n.var_name, self.expr_value(n.value, path))
            st = self.stmt("assign", path, "SET", var=target, value=value)
            self.done(n, path, "assign")
            return [st]
        if isinstance(n, KeywordRecord):
            return self.keyword(n, path)
        if isinstance(n, ConditionalNode):
            return self.conditional(n, path)
        if isinstance(n, SwitchNode):
            return self.switch(n, path)
        if isinstance(n, BlockNode):
            return self.block_node(n, path)
        if isinstance(n, IgnoredLineRecord):
            return self.ignored_line(n, path)
        if isinstance(n, CallRecord):
            return self.call_flow(n, path)
        if isinstance(n, FunctionNode):
            raise Unsupported(f"FUNCTION '{redact(n.header.name)[:80]}' is nested inside another construct; "
                              "subflows are top-level only")
        if isinstance(n, OnErrorNode):
            if n.arms and isinstance(n.arms[0][0], OnErrorRepeatRecord):
                raise Unsupported("ON ERROR REPEAT without a protected statement")
            raise Unsupported("ON ERROR handler without a protected statement")
        if isinstance(n, RawRecord):
            raise Unsupported("line not recognised by the PAD parser")
        raise Unsupported(f"construct {type(n).__name__}")

    def ignored_line(self, r: IgnoredLineRecord, path: str) -> list[dict[str, Any]]:
        """A DISABLE / **REGION / @@ line: an ignored report item, no statement."""
        line = redact_source_text(re.sub(r"\x00[A-Z]+\d+\x00", '"..."', r.text))[:200]
        notes = {"disabled": "disabled in the designer: kept in the report, never runs",
                 "region": "designer region marker without effect",
                 "metadata": "export metadata without effect"}[r.ignored_kind]
        self.report.item(path, redact_source_text(r.label)[:80], r.ignored_kind, "ignored", "none",
                         notes=[notes, line])
        return []

    def call_flow(self, r: CallRecord, path: str) -> list[dict[str, Any]]:
        """CALL <name>: a callFlow to the parsed subflow. PAD variables are shared globals, so
        `in_x:` arguments are plain assignments before the call and `out_y=>` outputs are read
        back into the caller variable after it; the call itself carries no args."""
        callee = self.subflows.get(r.name)
        if callee is None:
            raise Unsupported(f"CALL to unknown subflow '{redact(r.name)[:80]}' "
                              "(no FUNCTION of this name in the file)")
        action = f"CALL {r.name}"[:80]
        stmts: list[dict[str, Any]] = []
        for k, v in r.params.items():
            if k == "callId":
                raise Unsupported("parameter named callId is reserved")
            stmts.append(self.stmt("assign", path, action, var=self.write(k), value=self.value(v, path)))
        stmts.append(self.stmt("callFlow", path, action, flow=callee, args={}))
        for p, v in r.output_vars.items():
            stmts.append(self.stmt("assign", path, action, var=self.write(v), value=self.read(p)))
        notes = []
        if r.params:
            notes.append("input arguments assigned to the shared variables before the call "
                         "(PAD variables are globals, so the callee reads them as its inputs)")
        if r.output_vars:
            notes.append("output arguments read back from the shared variables after the call")
        self.done(r, path, "callFlow", notes or None)
        return stmts

    # ---- actions
    @staticmethod
    def mark_credential(text: str) -> str:
        """Mark a credential value: ``%name%`` with a plain variable name -> VAR_MARK; any other ``%...%`` ->
        OTHER_MARK. A value that is exactly one plain variable read comes back as exactly VAR_MARK."""
        t = text.replace("%%", "\x01")
        def mark(m: re.Match) -> str:
            inner = m.group(1).strip()
            return VAR_MARK if _plain_var(inner) else OTHER_MARK
        marked = re.sub(r"%([^%]+)%", mark, t)
        return OTHER_MARK if "%" in marked else marked   # an unpaired % is never a plain value

    def precheck_credentials(self, n: Any) -> None:
        """The one choke point: runs for EVERY node of every kind before any per-kind conversion. Walks the node's
        own source representation generically (``own_fields``); a credential-bearing value that is not one of the
        two accepted shapes makes the node unsupported with the fixed reason (no source text in any output)."""
        for name, v in own_fields(n):
            if name == "params" and isinstance(v, dict):
                self.credential_kinds(v)
                continue
            texts = source_strings(v)
            if not any(has_cred_key(t) for t in texts):
                continue
            taint = cred_taint(texts, v)
            if not isinstance(v, str):
                raise Unsupported(INLINE_CREDENTIAL_REASON, taint)
            marked = self.mark_credential(str(getattr(v, "raw", v)))
            if OTHER_MARK in marked or conn_credential(marked) != "variable":
                raise Unsupported(INLINE_CREDENTIAL_REASON, taint)
            self.ctx.approx(SECRET_EXPR_NOTE.format(field=name))

    def credential_kinds(self, params: dict[str, Any]) -> dict[str, str]:
        """Fail closed by construction. A statement is credential-bearing when an argument sits in a credential
        parameter position (any value type) or any source text inside any argument holds a ``key=`` naming
        pass/password/pwd. Only two shapes are accepted: a pure literal in a credential position (``secret``) or
        one plain variable read (``variable``, also for the password of a connection string). Anything else raises
        ``Unsupported`` with the fixed reason; the report never sees an argument text."""
        kinds: dict[str, str] = {}
        for k, v in params.items():
            if v is None or v == "" or v == [] or isinstance(v, (EnumRef, DpapiSensitiveLiteral)):
                continue
            texts = source_strings(v)
            taint = [*texts, str(v)]
            if _PLAIN_SECRET_KEY.search(k):
                if isinstance(v, (bool, int, float)):
                    kinds[k] = "secret"
                elif isinstance(v, VarRef) and _plain_var(v.name):
                    kinds[k] = "variable"
                elif isinstance(v, str):
                    marked = self.mark_credential(str(getattr(v, "raw", v)))
                    if VAR_MARK not in marked and OTHER_MARK not in marked:
                        kinds[k] = "secret"
                    elif marked.strip() == VAR_MARK:
                        kinds[k] = "variable"
                    else:
                        raise Unsupported(INLINE_CREDENTIAL_REASON, taint)
                else:
                    raise Unsupported(INLINE_CREDENTIAL_REASON, taint)
            elif any(has_cred_key(t) for t in texts):
                taint = cred_taint(texts, v)
                if not isinstance(v, str):
                    raise Unsupported(INLINE_CREDENTIAL_REASON, taint)
                marked = self.mark_credential(str(getattr(v, "raw", v)))
                if OTHER_MARK in marked or conn_credential(marked) != "variable":
                    raise Unsupported(INLINE_CREDENTIAL_REASON, taint)
                kinds[k] = "variable"
        return kinds

    def arg_map(self, params: dict[str, Any], where: str) -> dict[str, Any]:
        args = {}
        for k in params:
            if k == "callId":
                raise Unsupported("parameter named callId is reserved")
        kinds = self.credential_kinds(params)
        for k, v in params.items():
            kind = kinds.get(k)
            if kind == "variable":
                self.ctx.approx(SECRET_EXPR_NOTE.format(field=k))
            elif kind == "secret":
                sid = slug_secret_id(self.stem, f"{where}.{k}")
                self.report.secret(sid)
                self.report.assume("secret-to-provision", where, PLAINTEXT_SECRET_DETAIL.format(field=k, sid=sid), sid)
                self.ctx.approx(f"plaintext value of '{k}' replaced by a secret reference")
                args[k] = {"$secret": {"id": sid}}
                continue
            args[k] = self.value(v, f"{where}.{k}")
        return args

    def action(self, r: ActionRecord, path: str) -> list[dict[str, Any]]:
        aid = r.action_id
        self.credential_kinds(r.params)   # before any lowering: a credential-bearing statement is converted by template only
        if aid == "Variables.AddRowToDataTable.AppendRowToDataTable":
            return self.append_row(r, path)
        if aid == "Variables.ClearDataTable":
            return self.clear_table(r, path)
        if aid == "Variables.ModifyDataTableItem":
            return self.modify_item(r, path)
        if aid in ("Variables.ReverseList", "Variables.DeleteRowFromDataTable", "Variables.RemoveDuplicateItemsFromList",
                   "Variables.SortList.SortList"):   # in INPLACE_UNSUPPORTED for the type inference
            return self.lowered(r, path)
        if aid in INPLACE_UNSUPPORTED:
            raise Unsupported("the action updates a variable in place; v0 has no list/table update function (open-questions 24)")
        if aid in _BY_INSTANCE_AIDS and isinstance(r.params.get("WindowInstance"), int):
            raise Unsupported("VolatileWindowHandle: WindowInstance is a literal window handle (an integer); handles are "
                              "reused by the OS, so resolving one can hit another window")
        if aid in _BY_TITLE_CLASS_AIDS:
            return self.title_class_action(r, path)
        low = self.lowered(r, path)
        if low is not None:
            return low
        args = self.arg_map(r.params, path)
        self.check_keys(capability_name("pad", aid), args)
        fields: dict[str, Any] = {"capability": capability_name("pad", aid), "args": args}
        if r.output_vars:
            fields["bind"] = {self.write(v): p for p, v in r.output_vars.items()}
        st = self.stmt("call", path, aid, **fields)
        self.done(r, path, "call")
        return [st]

    def append_row(self, r: ActionRecord, path: str) -> list[dict[str, Any]]:
        """RowToAdd is a list put into the new row by position (DataRow.ItemArray, finding 124): with the columns
        known from the one CreateNewDatatable literal that writes the table, it becomes a table.addRow record."""
        name = self.target_var(r, "DataTable")
        row = r.params.get("RowToAdd")
        columns = self.table_columns.get(name)
        if columns is None or not isinstance(row, list):
            raise Unsupported("RowToAdd is a positional list; table.addRow takes a record keyed by column name, "
                              "and the table's columns are not known when converting")
        if len(row) != len(columns):
            raise Unsupported(f"RowToAdd has {len(row)} values but the table has {len(columns)} columns")
        values = [self.value(v, f"{path}.RowToAdd") for v in row]
        st = self.stmt("assign", path, r.action_id, var=self.write(name),
                       value=op("table.addRow", self.read(name), record(**dict(zip(columns, values)))))
        self.done(r, path, "assign")
        return [st]

    def clear_table(self, r: ActionRecord, path: str) -> list[dict[str, Any]]:
        """ClearDataTable keeps the columns and drops every row: with the columns known (as for append_row),
        it assigns an empty table literal with those columns. Otherwise the rows whose first cell is "" and then
        those whose first cell is not "" are kept (table.filter eq, then ne), which leaves none and keeps the columns."""
        name = self.target_var(r, "DataTable")
        columns = self.table_columns.get(name)
        if columns is None:
            self.ctx.approx("ClearDataTable with the columns not known when converting: the rows are dropped with two "
                            "table.filter on the first column (eq \"\", then ne \"\"), which fails on a table with no "
                            "columns (IndexOutOfRange) or a first column holding a list, record or table (TypeMismatch); as in PAD, "
                            "null or a value that is not a table fails too (NullValue, TypeMismatch)")
            t = self.read(name)
            first = op("list.item", op("table.columns", t), lit_int(0))
            value = op("table.filter", op("table.filter", t, first, "eq", ""), first, "ne", "")
        else:
            value = {"$table": {"columns": list(columns), "rows": []}}
        st = self.stmt("assign", path, r.action_id, var=self.write(name), value=value)
        self.done(r, path, "assign")
        return [st]

    def modify_item(self, r: ActionRecord, path: str) -> list[dict[str, Any]]:
        """ModifyDataTableItem sets one cell: with a column name written as literal text, it assigns table.setCell.
        A number or an expression may be a column index, which v0 cannot tell from a name when converting."""
        name = self.target_var(r, "DataTable")
        column = self.value(r.params.get("ColumnNameOrIndex"), path)
        if not isinstance(column, str) or re.fullmatch(r"\s*[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?\s*", column):
            raise Unsupported("ModifyDataTableItem: ColumnNameOrIndex is not a column name written as literal text; "
                              "a number or an expression may be a column index (open-questions 24)")
        self.ctx.approx(f"ModifyDataTableItem sets the cell with table.setCell: the column name '{column}' is matched "
                        "exactly (PAD may also match it ignoring case), the value is stored as it is (PAD may convert it "
                        "to the column's type), and a row variable taken from the table earlier keeps its old cells")
        st = self.stmt("assign", path, r.action_id, var=self.write(name),
                       value=op("table.setCell", self.read(name), self.value(r.params["RowIndex"], path), column,
                                self.value(r.params["Value"], path)))
        self.done(r, path, "assign")
        return [st]

    def target_var(self, r: ActionRecord, param: str) -> str:
        v = r.params.get(param)
        if not isinstance(v, VarRef):
            raise Unsupported(f"parameter {param} is not a variable; the action updates it in place")
        return v.name

    def title_class_action(self, r: ActionRecord, path: str) -> list[dict[str, Any]]:
        """A ByTitleClass call (spec/ui.md section 4): Title/Class become a synthetic screen, and the call keeps
        only ``Control: {"$ui": <synthetic screen>}`` (replaced, never both). Both empty matches every window and
        is refused; a non-literal Title/Class has no static matcher and is refused too."""
        aid = r.action_id

        def lit(name: str) -> str:
            if name not in r.params:
                return ""
            v = self.value(r.params[name], path)
            if not isinstance(v, str):
                raise Unsupported(f"TitleClassNotLiteral: {name} of {aid} is not literal text, so no static window "
                                  "matcher can be built for it")
            return v

        title, cls = lit("Title"), lit("Class")
        if title == "" and cls == "":
            raise Unsupported("TitleClassEmpty: Title and Class are both empty, which matches every window")
        rest = {k: v for k, v in r.params.items() if k not in ("Title", "Class")}
        args = self.arg_map(rest, path)
        cap = capability_name("pad", aid)
        self.check_keys(cap, args)
        bind = {self.write(v): p for p, v in r.output_vars.items()} or None
        ref, name = self.synthetic_screen(cls, title, path)   # the only step that mutates outside the snapshot
        args["Control"] = {"$ui": ref}
        fields: dict[str, Any] = {"capability": cap, "args": args}
        if bind:
            fields["bind"] = bind
        st = self.stmt("call", path, aid, **fields)
        matchers = ", ".join(([f"ClassName eq '{cls}'"] if cls else []) + ([f"Name eq '{title}'"] if title else []))
        self.ctx.approx(f"Title and Class rewritten to a synthetic screen '{name}' (window match: {matchers})"
                        + ("; an empty Title is read as any title (unconfirmed)" if not title else ""))
        self.done(r, path, "call")
        return [st]

    def synthetic_screen(self, cls: str, title: str, path: str) -> tuple[str, str]:
        """The ``($ui ref, screen name)`` for a (Class, Title) pair: deterministic, one screen per pair, `` #2``…
        past a repository screen of the same name. A screen with a Name matcher gets the VolatileTitle warning."""
        key = (cls, title)
        if key in self.synthetic:
            name = self.synthetic[key]
            return pad_ui.ref_text((name,)), name
        if self.ui is None:
            self.ui = pad_ui.UiRepository()
        base = f'TitleClass Class="{cls}" Title="{title}"'
        name, n = base, 2
        while name in self.ui.screens:
            name, n = f"{base} #{n}", n + 1
        match: dict[str, Any] = {}
        if cls:
            match["ClassName"] = {"eq": cls}
        if title:
            match["Name"] = {"eq": title}
        self.ui.screens[name] = {"window": [{"controlType": "Window", "match": match}]}
        self.synthetic[key] = name
        self.synthetic_names.add(name)
        if title:
            self.report.assume("VolatileTitle", path, _volatile_title_detail(name), name)
        return pad_ui.ref_text((name,)), name

    def lowered(self, r: ActionRecord, path: str) -> list[dict[str, Any]] | None:
        aid, p = r.action_id, r.params
        if aid == "Variables.IncreaseVariable" or aid == "Variables.DecreaseVariable":
            name = self.target_var(r, "Value")
            inc = aid.endswith("IncreaseVariable")
            delta = self.value(p["IncrementValue" if inc else "DecrementValue"], path)
            cur = self.read(name)
            if inc:
                self.ctx.approx("operand types unknown: PAD '+' (number or text) modelled by pad.add")
                new = op("pad.add", cur, delta)
            else:
                self.ctx.approx("operand types unknown: arithmetic may raise TypeMismatch at run time")
                new = op("sub", cur, delta)
            st = self.stmt("assign", path, aid, var=self.write(name), value=new)
            self.done(r, path, "assign")
            return [st]
        if aid == "Variables.CreateNewDatatable" and "DataTable" in r.output_vars:
            t = p.get("InputTable")
            if t == []:
                t = DatatableLiteral((), ())   # `{ }` (findings 66, 74)
            if not isinstance(t, DatatableLiteral):
                return None
            st = self.stmt("assign", path, aid, var=self.write(r.output_vars["DataTable"]), value=self.value(t, path))
            self.done(r, path, "assign")
            return [st]
        if aid == "Variables.AddItemToList":
            name = self.target_var(r, "List")
            st = self.stmt("assign", path, aid, var=self.write(name),
                           value=op("list.append", self.read(name), self.value(p["Item"], path)))
            self.done(r, path, "assign")
            return [st]
        if aid == "Variables.ClearList":
            name = self.target_var(r, "List")
            st = self.stmt("assign", path, aid, var=self.write(name), value=lst())
            self.done(r, path, "assign")
            return [st]
        if aid == "Variables.RemoveItemFromList.RemoveItemFromListByIndex":
            name = self.target_var(r, "List")
            st = self.stmt("assign", path, aid, var=self.write(name),
                           value=op("list.remove", self.read(name), self.value(p["ItemIndex"], path)))
            self.done(r, path, "assign")
            return [st]
        if aid == "Variables.ReverseList":
            name = self.target_var(r, "List")
            st = self.stmt("assign", path, aid, var=self.write(name), value=op("list.reverse", self.read(name)))
            self.done(r, path, "assign")
            return [st]
        if aid == "Variables.RemoveDuplicateItemsFromList":
            name = self.target_var(r, "List")
            if set(r.output_vars.values()) - {name}:
                raise Unsupported("RemoveDuplicateItemsFromList with an output variable: the PAD reference documents none")
            self.ctx.approx("RemoveDuplicateItemsFromList: the first occurrence of each item is kept, in order, and items are "
                            "compared with eq (IgnoreCase folds case per code unit, only when every item is text); PAD "
                            "documents neither; a list of records or lists stops with TypeMismatch")
            st = self.stmt("assign", path, aid, var=self.write(name),
                           value=op("list.distinct", self.read(name), self.value(p.get("IgnoreCase", False), path)))
            self.done(r, path, "assign")
            return [st]
        if aid == "Variables.SortList.SortList":
            name = self.target_var(r, "List")
            self.ctx.approx("SortList: text is ordered by UTF-16 code unit (ordinal); PAD may use a culture order, and "
                            "a list of mixed types, nulls, records or lists stops with an error")
            st = self.stmt("assign", path, aid, var=self.write(name), value=op("list.sort", self.read(name)))
            self.done(r, path, "assign")
            return [st]
        if aid == "Variables.DeleteRowFromDataTable":
            name = self.target_var(r, "DataTable")
            st = self.stmt("assign", path, aid, var=self.write(name),
                           value=op("table.removeRow", self.read(name), self.value(p["RowIndex"], path)))
            self.done(r, path, "assign")
            return [st]
        if aid == "Variables.GenerateRandomNumber.RandomNumber":
            fields: dict[str, Any] = {"capability": "flow.random",
                                      "args": {"min": self.value(p["MinimumValue"], path), "max": self.value(p["MaximumValue"], path)}}
            if r.output_vars:
                fields["bind"] = {self.write(v): "value" for v in r.output_vars.values()}
            st = self.stmt("call", path, aid, **fields)
            self.done(r, path, "call")
            return [st]
        if aid == "DateTime.Add" and self.var_types.get(_date_add_input(r) or "") == "datetime":
            amount = self.value(p["TimeToAdd"], path)
            if isinstance(p["TimeToAdd"], str):
                # 知見219・220(実機): PAD も '1.5'・' 2 ' で止まり '-2' は通る。'+3' と 32 ビット超えは PAD だけ止まる
                self.ctx.approx("DateTime.Add: a text TimeToAdd is read with parseInt (digits and a sign only); PAD stops on "
                                "a fraction or spaces too, but also on a '+' sign and outside the 32-bit range")
                amount = op("parseInt", amount)
            elif not -2**31 <= p["TimeToAdd"] < 2**31:  # 知見220: 2147483648 は実機で止まる(負側は推定)
                self.ctx.approx("DateTime.Add: PAD stops on a TimeToAdd outside the 32-bit range; flow adds it")
            st = self.stmt("assign", path, aid, var=self.write(next(iter(r.output_vars.values()))),
                           value=op("date.add", self.read(p["DateTime"].name), amount, self.value(p["TimeUnit"], path)))
            self.done(r, path, "assign")
            return [st]
        if aid == "DateTime.GetCurrentDateTime.Local":
            self.report.assume("local-time-zone", path, "PAD local time has no zone in flow; flow.now is called with this zone",
                               self.cfg.local_time_zone)
            if "DateTimeFormat" in p:
                self.ctx.approx("DateTimeFormat ignored: flow datetimes carry no display format")
            fields = {"capability": "flow.now", "args": {"timeZone": self.cfg.local_time_zone}}
            if r.output_vars:
                fields["bind"] = {self.write(v): "now" for v in r.output_vars.values()}
            st = self.stmt("call", path, aid, **fields)
            self.done(r, path, "call")
            return [st]
        return None

    def wait_action(self, r: WaitActionRecord, path: str) -> list[dict[str, Any]]:
        args = self.arg_map(r.params, path)
        notes = []
        if r.timeout_seconds is not None:
            args["TimeoutSeconds"] = self.value(r.timeout_seconds, path)
            notes.append("FOR clause passed as the argument TimeoutSeconds")
        st = self.stmt("call", path, r.action_id, capability=capability_name("pad", r.action_id), args=args)
        self.done(r, path, "call", notes)
        return [st]

    def condition_call(self, h: Any, path: str) -> tuple[list[dict[str, Any]], Any]:
        """A condition that is an action (IF (Action ...) THEN): a call whose result field ``result`` is the bool."""
        self.temp_n += 1
        tmp = f"_cond{self.temp_n}"
        self.writes.setdefault(tmp)
        args = self.arg_map(h.params, path)
        call = self.stmt("call", path, h.action_id, capability=capability_name("pad", h.action_id), args=args, into=tmp)
        self.report.item(path, h.action_id, "condition-action", "converted", "call",
                         notes=["condition modelled as a call; the bool is the result field 'result'"])
        return [call], op("record.get", var(tmp), "result")

    # ---- keywords
    def keyword(self, r: KeywordRecord, path: str) -> list[dict[str, Any]]:
        name, args = r.name, r.args
        if name in ("EXIT", "NEXT") and args == ["LOOP"] and self.gotos is not None:
            raise Unsupported(f"{name} LOOP inside a LABEL/GOTO region: the loop the converter makes for the "
                              "GOTO would take it")
        if name in ("EXIT", "NEXT") and args == ["LOOP"] and not self.loops:
            raise Unsupported(f"{name} LOOP outside a loop (in a subflow, the loop of the caller is not known)")
        if name == "GOTO" and len(args) == 1 and args[0] in (self.gotos or {}):
            st = self.stmt(self.gotos[args[0]], path, "GOTO")  # type: ignore[index]
        elif name == "LABEL" and len(args) == 1:
            self.done(r, path, "none", ["LABEL without a GOTO that the converter structures: a jump target only"])
            return []
        elif name == "EXIT" and args == ["LOOP"]:
            st = self.stmt("break", path, "EXIT LOOP")
        elif name == "NEXT" and args == ["LOOP"]:
            st = self.stmt("continue", path, "NEXT LOOP")
        elif name == "EXIT" and args == ["FUNCTION"]:
            st = self.stmt("return", path, "EXIT FUNCTION")
        elif name == "EXIT" and args == ["Code:", "0"]:
            # Stop flow, End flow: Successfully (the variants with ErrorMessage or another Code stay unsupported)
            self.ctx.approx("EXIT Code: 0 read as PAD's Stop flow ending successfully: it ends the whole run, "
                            "also from inside a subflow (not checked on PAD)")
            st = self.stmt("stop", path, "EXIT Code: 0", outcome="succeeded")
        elif name == "NEXT" and args == ["ACTION"]:
            raise Unsupported("NEXT ACTION is meaningful only as the last statement of an error handler arm")
        elif name == "THROW" and args == ["ERROR"]:
            if not self.in_catch:
                raise Unsupported("THROW ERROR outside an error handler")
            st = self.stmt("rethrow", path, "THROW ERROR")
        elif name == "WAIT" and len(args) == 1 and _NUM.match(args[0]):
            ms = round(float(args[0]) * 1000)
            if not 0 <= ms <= 3_600_000:
                raise Unsupported("WAIT duration outside 0..3600 seconds")
            st = self.stmt("wait", path, "WAIT", ms=lit_int(ms))
        elif name == "WAIT":
            raise Unsupported("WAIT with a non-literal duration")
        elif name == "GOTO":
            raise Unsupported("GOTO: flow v0 has no goto; only a GOTO to a LABEL of an enclosing block, "
                              "with no loop between, is structured (program.md section 3)")
        elif name == "ERROR" and args[:1] == ["=>"]:
            raise Unsupported("Get last error (ERROR =>): flow v0 keeps no last error of the run; a caught error "
                              "is available only through the `as` variable of the catch arm that caught it "
                              "(program.md sections 4 and 4.1)")
        elif name == "END" and not args:
            raise Unsupported("END without an open block at this level (stray block end)")
        elif name == "END" and args == ["FUNCTION"]:
            raise Unsupported("END FUNCTION without a FUNCTION header at this level (stray subflow end)")
        elif name == "REPEAT":
            raise Unsupported("REPEAT ACTION is meaningful only as the last statement of an error handler arm")
        else:
            raise Unsupported(f"keyword {_keyword_text(name, args)}")
        self.done(r, path, st["kind"])
        return [st]

    # ---- conditions
    def header_cond(self, h: Any, path: str) -> tuple[list[dict[str, Any]], Any]:
        if isinstance(h, (IfRecord, ElseIfRecord)):
            return [], self.comparison(h, path)
        if isinstance(h, (IfFunctionRecord, ElseIfFunctionRecord)):
            return [], self.func_cond(h, path)
        if isinstance(h, (IfActionRecord, ElseIfActionRecord)):
            return self.condition_call(h, path)
        raise Unsupported(f"condition {type(h).__name__}")

    def func_cond(self, h: Any, path: str) -> Any:
        return self.text_test(h.function_name, [self.expr_value(x, path) for x in h.args], "condition function")

    def text_test(self, name: str, a: list[Any], what: str, where: str = "") -> Any:
        """`Contains`/`StartsWith`/`EndsWith` and their `Not` forms (PAD's 'does not contain' operators), `IsEmpty`/`IsNotEmpty`."""
        if name in ("IsEmpty", "IsNotEmpty") and len(a) == 1:
            kind = isinstance(a[0], dict) and set(a[0]) == {"var"} and self.var_types.get(a[0]["var"])
            if kind in ("table", "list"):   # 知見218(実機): 行・要素が 0 なら真
                e = op("eq", op("table.rowCount" if kind == "table" else "list.count", a[0]), lit_int(0))
            else:
                self.ctx.approx("IsEmpty modelled as null or empty text (a list or table of unknown type raises TypeMismatch)")
                e = op("or", op("isNull", a[0]), op("eq", a[0], ""))
            return e if name == "IsEmpty" else op("not", e)
        base = name.removeprefix("Not")
        if base in ("Contains", "StartsWith", "EndsWith") and len(a) == 3 and isinstance(a[2], bool):
            fn = {"Contains": "text.contains", "StartsWith": "text.startsWith", "EndsWith": "text.endsWith"}[base]
            self.ctx.approx("operands assumed to be text")
            x, y = a[0], a[1]
            if a[2]:
                x, y = op("text.upper", x), op("text.upper", y)
            e = op(fn, x, y)
            return e if base == name else op("not", e)
        raise Unsupported(f"{what} {name}(){' ' + where if where else ''}")

    def conditional(self, n: ConditionalNode, path: str) -> list[dict[str, Any]]:
        def build(k: int) -> list[dict[str, Any]]:
            h, body = n.arms[k]
            ap = f"{path}/arm{k}"
            if isinstance(h, KeywordRecord):  # ELSE
                return self.block(body, ap)
            pre, cond = self.header_cond(h, ap if isinstance(h, (IfActionRecord, ElseIfActionRecord)) else path)
            then = self.block(body, ap)
            rest = build(k + 1) if k + 1 < len(n.arms) else []
            st = self.stmt("if", path, "IF" if k == 0 else "ELSE IF", cond=cond, then=then)
            if rest:
                st["else"] = rest
            return [*pre, st]

        stmts = build(0)
        self.done(n, path, "if")
        return stmts

    def switch(self, n: SwitchNode, path: str) -> list[dict[str, Any]]:
        subject = self.expr_value(n.expression, path)
        arms = n.arms

        def build(k: int) -> list[dict[str, Any]]:
            if k >= len(arms):
                return []
            h, body = arms[k]
            ap = f"{path}/case{k}"
            if isinstance(h, CaseDefaultRecord):
                return self.block(body, ap)
            if h.args is not None:
                cond = self.text_test(h.operator, [subject, *(self.expr_value(x, ap) for x in h.args)], "CASE function")
            else:
                cond = self.compare(h.operator or "=", subject, self.expr_value(h.value, ap))
            st = self.stmt("if", path, "CASE", cond=cond, then=self.block(body, ap))
            rest = build(k + 1)
            if rest:
                st["else"] = rest
            return [st]

        stmts = build(0)
        self.done(n, path, "if", ["SWITCH lowered to an if chain"])
        return stmts

    # ---- loops and blocks
    def bound(self, path: str, what: str, requested: int | None) -> int:
        m, defaulted = loop_bound(requested, self.cfg.loop_max)
        if defaulted:
            self.report.assume("loop-max-default", path, f"{what} has no literal iteration count; max chosen by the converter", m)
        elif requested is not None and m < requested:
            self.report.assume("loop-max-clamped", path, f"{what} needs {requested} iterations; max clamped to the converter limit "
                               "(the run ends with a terminal LoopLimitExceeded)", m)
        return m

    def loop_body(self, nodes: list[Any], path: str) -> list[dict[str, Any]]:
        saved, self.gotos = self.gotos, None   # break/continue in a loop body are the loop's own
        self.loops += 1
        try:
            return self.block(nodes, path)
        finally:
            self.gotos = saved
            self.loops -= 1

    def block_node(self, n: BlockNode, path: str) -> list[dict[str, Any]]:
        h = n.header
        bp = f"{path}/body"
        if isinstance(h, BlockRecord):
            body = self.block(n.body, bp)
            self.done(n, path, "inline", ["BLOCK has no flow equivalent: its statements are inlined"])
            return body
        if isinstance(h, LoopRecord):
            start, end, step = (self.expr_value(x, path) for x in (h.start, h.end, h.step))
            if isinstance(h.step, int) and h.step == 0:
                raise Unsupported("LOOP with step 0")
            requested = None
            if all(isinstance(x, int) and not isinstance(x, bool) for x in (h.start, h.end, h.step)):
                requested = max(1, (h.end - h.start) // h.step + 1) if h.step else None
            mx = self.bound(path, "LOOP FROM/TO/STEP", requested)
            self.ctx.approx("the TO bound is treated as inclusive (forRange); one on-machine run "
                            "(design/dsl_format_findings.md finding 51) saw PAD exclude it: unconfirmed")
            body = self.loop_body(n.body, bp)
            st = self.stmt("forRange", path, "LOOP", var=self.write(h.loop_var), **{"from": start, "to": end},
                           step=step, max=mx, body=body)
        elif isinstance(h, LoopForeachRecord):
            coll = self.expr_value(h.collection, path)
            mx = self.bound(path, "LOOP FOREACH", None)
            body = self.loop_body(n.body, bp)
            st = self.stmt("forEach", path, "LOOP FOREACH", var=self.write(h.item_var), **{"in": coll}, max=mx, body=body)
        elif isinstance(h, LoopWhileRecord):
            cond = self.comparison(h, path)
            mx = self.bound(path, "LOOP WHILE", None)
            body = self.loop_body(n.body, bp)
            st = self.stmt("while", path, "LOOP WHILE", cond=cond, max=mx, body=body)
        else:
            raise Unsupported(f"block header {type(h).__name__}")
        self.done(n, path, st["kind"])
        return [st]

    # ---- error handling
    def guarded(self, g: GuardedNode, path: str) -> list[dict[str, Any]]:
        protected = self.node(g.node, path)
        if len(protected) == 1 and protected[0]["kind"] == "unsupported":
            # the protected statement is unsupported: the handler is unsupported with it
            kind, action = self.classify(g.on_error)
            self.report.item(f"{path}/onError", action, kind, "unsupported", "unsupported",
                             reason=f"protected statement {path} is unsupported")
            self.mark_subtree(g.on_error, f"{path}/onError")
            return protected
        oe = g.on_error
        ep = f"{path}/onError"
        saved, self.ctx = self.ctx, _Ctx()
        snap = self.snapshot()
        try:
            return self.handler(oe, g.node, protected, ep)
        except Unsupported as u:
            self.restore(snap)
            kind, action = self.classify(oe)
            self.report.item(ep, action, kind, "unsupported", "unsupported", reason=u.reason)
            self.mark_subtree(oe, ep)
            # the protected statements stay (they were converted); the handler is a visible gap
            return [*protected, self.unsupported_stmt(ep, action, u.reason)]
        finally:
            self.ctx = saved

    # The error handling modes of PAD (pad2py design/dsl_format_findings.md 34-41): an action has
    # "ON ERROR" with next action (default, no token), REPEAT ACTION or go to label; a BLOCK has
    # "ON BLOCK ERROR" with go to end of block (default, no token), NEXT ACTION, REPEAT ACTION, go to
    # beginning of block or go to label. REPEAT ACTION repeats the action that failed, NEXT ACTION
    # continues after the failing action inside the block, the default leaves the block.
    _MODE_TOKENS = {("REPEAT", "ACTION"): "repeat", ("NEXT", "ACTION"): "next"}

    def arm_mode(self, body: list[Any]) -> tuple[str, int | None]:
        """(mode, index of the mode keyword in ``body``); the keyword is the last real statement."""
        for j in range(len(body) - 1, -1, -1):
            b = body[j]
            if isinstance(b, CommentRecord):
                continue
            if isinstance(b, KeywordRecord):
                m = self._MODE_TOKENS.get((b.name, *b.args))
                if m:
                    return m, j
            break
        return "default", None

    def module_of(self, node: Any) -> str:
        if isinstance(node, (ActionRecord, WaitActionRecord)):
            return capability_name("pad", node.action_id).split(".")[1]
        raise Unsupported("a named error case of a block handler: the module that owns the case is not known")

    def source_error_code(self, case: str, node: Any) -> str:
        """``pad.<module>.<ErrorName>`` (program.md section 4)."""
        name = re.sub(r"[^A-Za-z0-9]", "", case) or "Error"
        return f"pad.{self.module_of(node)}.{name[0].upper() + name[1:]}"

    LEAF_KINDS = ("call", "assign", "wait")

    def wrap_leaves(self, stmts: list[dict[str, Any]], make: Any) -> list[dict[str, Any]]:
        """Applies ``make(stmt) -> [stmt]`` to every action of a block, descending into if and loops.
        Per-action wrapping is what PAD's NEXT ACTION and REPEAT ACTION mean: the failing action is
        handled on its own and an action that already succeeded is never run again."""
        out: list[dict[str, Any]] = []
        for st in stmts:
            k = st["kind"]
            if k in self.LEAF_KINDS:
                if k == "call" and str(st.get("into", "")).startswith("_cond"):
                    raise Unsupported("a condition action inside the block: the effect of a failing condition is not known")
                out += make(st)
            elif k == "if":
                st = dict(st)
                st["then"] = self.wrap_leaves(st["then"], make)
                if "else" in st:
                    st["else"] = self.wrap_leaves(st["else"], make)
                out.append(st)
            elif k in ("forEach", "forRange", "while"):
                st = dict(st)
                st["body"] = self.wrap_leaves(st["body"], make)
                out.append(st)
            elif k in ("break", "continue", "return", "rethrow", "stop", "throw", "unsupported", "log"):
                out.append(st)
            else:
                raise Unsupported(f"a nested {k} statement inside the block")
        return out

    def handler(self, oe: OnErrorNode, guarded: Any, protected: list[dict[str, Any]], ep: str) -> list[dict[str, Any]]:
        block_level = isinstance(guarded, BlockNode)
        # A leading `ON ERROR REPEAT n TIMES WAIT m` arm retries the protected statement first
        # (with the count/interval from the source, not configured defaults); following `ON ERROR`
        # arms then handle the final failure. It is always first and alone (validated here).
        repeat: tuple[int, int] | None = None
        repeat_block = False
        rest: list[tuple[Any, list[Any], int]] = []
        for k, (h, body) in enumerate(oe.arms):
            if isinstance(h, OnErrorRepeatRecord):
                if repeat is not None or rest:
                    raise Unsupported("ON ERROR REPEAT must be the first and only repeat arm of the handler group")
                repeat_block = h.block
                if any(not isinstance(b, CommentRecord) for b in body):
                    raise Unsupported("ON ERROR REPEAT with statements before the next arm or END is not supported")
                if not 1 <= h.count <= MAX_RETRY_MAX:
                    raise Unsupported(f"ON ERROR REPEAT count {h.count} is outside 1..{MAX_RETRY_MAX}")
                if not 0 <= h.wait_seconds * 1000 <= MAX_RETRY_DELAY_MS:
                    raise Unsupported(f"ON ERROR REPEAT wait {h.wait_seconds} s is outside 0..{MAX_RETRY_DELAY_MS // 1000} s")
                for i, b in enumerate(body):
                    if isinstance(b, CommentRecord):
                        self.report.item(f"{ep}/arm{k}/{i}", "#", "comment", "ignored", "none",
                                         notes=["comment in an ON ERROR REPEAT arm"])
                repeat = (h.count, h.wait_seconds * 1000)
            else:
                rest.append((h, body, k))
        arms: list[tuple[list[str], list[Any], str, int | None, str]] = []
        for h, body, k in rest:
            codes = ["*"] if h.case_name is None else [self.source_error_code(h.case_name, guarded)]
            mode, j = self.arm_mode(body)
            arms.append((codes, body, mode, j, f"{ep}/arm{k}"))
        # for a single action "next action" is also what no token means
        modes = {("default" if (a[2] == "next" and not block_level) else a[2]) for a in arms}
        if len(modes) > 1:
            raise Unsupported("the arms of the handler use different modes (" + ", ".join(sorted(modes)) + "): "
                              "a mixed handler is not expressed")
        mode = modes.pop() if modes else "default"
        if repeat is not None and not arms:
            return self.repeat_only(oe, guarded, protected, ep, *repeat)
        seen_all = False
        for codes, *_ in arms:
            if codes == ["*"]:
                seen_all = True
            elif seen_all:
                raise Unsupported("a named case after the catch-all case is unreachable in the source order; not converted")
        all_codes = [c for codes, *_ in arms for c in codes]
        notes = [MAYBE_AFTER_EFFECT_NOTE]
        for codes, *_ in arms:
            if codes != ["*"]:
                notes.append(f"named PAD error case mapped to the error code {codes[0]} (the catalog must declare it)")
        self.report.assume("catch-before-effect-only", ep,
                           "MaybeAfterEffect errors are not handled (program.md section 4.1); the source handled all errors",
                           all_codes)

        def mode_item(ap: str, j: int | None, body: list[Any], text: str, emits: str, extra: list[str]) -> None:
            if j is not None:
                self.report.item(f"{ap}/{j}", f"{text} ACTION", "keyword", "approximated", emits, notes=extra)
            for i, b in enumerate(body):
                if j is not None and isinstance(b, CommentRecord) and i > j:
                    self.report.item(f"{ap}/{i}", "#", "comment", "ignored", "none",
                                     notes=["comment after the handler's last statement"])

        if mode == "repeat":
            if repeat is not None:
                raise Unsupported("ON ERROR REPEAT combined with REPEAT ACTION arms is not supported")
            for codes, body, _, j, ap in arms:
                if any(not isinstance(b, CommentRecord) for b in body[:j]):
                    raise Unsupported("REPEAT ACTION after other statements of the arm: they would have to run before every repeat")
            if block_level:
                make = lambda st: [self.retry_stmt(st, ep, all_codes)]
                inner = self.wrap_leaves(protected, make)
                scope = "every action of the block is repeated on its own"
            else:
                if len(protected) != 1 or protected[0]["kind"] not in self.LEAF_KINDS or \
                        str(protected[0].get("into", "")).startswith("_cond"):
                    raise Unsupported("REPEAT ACTION on a statement that is not a single action")
                inner = [self.retry_stmt(protected[0], ep, all_codes)]
                scope = "the failing action is repeated"
            for codes, body, _, j, ap in arms:
                mode_item(ap, j, body, "REPEAT", "retry",
                          ["PAD's retry count and interval are not in the DSL: configured defaults used",
                           scope, "after the attempts are used up the error propagates", MAYBE_AFTER_EFFECT_NOTE])
                for i, b in enumerate(body):
                    if isinstance(b, CommentRecord) and i < (j or 0):
                        self.report.item(f"{ap}/{i}", "#", "comment", "ignored", "none", notes=["comment in a retry arm"])
            self.report.assume("repeat-action-defaults", ep, "REPEAT ACTION has no count/interval in the DSL",
                               {"max": self.cfg.repeat_max, "delayMs": self.cfg.repeat_delay_ms})
            kind, action = self.classify(oe)
            self.report.item(ep, action, kind, "approximated", "retry", notes=notes + [
                "PAD's retry count and interval are not in the DSL: configured defaults used"])
            return inner

        catch_arms: list[dict[str, Any]] = []
        arm_mode_of = {a[4]: a[2] for a in arms}.get
        for codes, body, _, j, ap in arms:
            real_body = body if j is None else body[:j]
            self.in_catch += 1
            try:
                arm_body = self.block(real_body, ap)
            finally:
                self.in_catch -= 1
            catch_arms.append({"codes": codes, "body": arm_body})
            if j is not None and arm_mode_of(ap) == "next":
                mode_item(ap, j, body, "NEXT", "none",
                          ["continue with the action after the failing one" + (" inside the block" if block_level else ""),
                           MAYBE_AFTER_EFFECT_NOTE])
        kind, action = self.classify(oe)
        repeat_note: str | None = None
        if repeat is not None:
            count, delay_ms = repeat
            rname = "ON BLOCK ERROR REPEAT" if repeat_block else "ON ERROR REPEAT"
            repeat_note = (f"{rname} {count} TIMES WAIT {delay_ms // 1000}: the protected statement is "
                           f"retried first (max {count} attempts in total, {delay_ms} ms apart); the arms run "
                           "on the final failure")
            self.report.assume("on-error-repeat", ep, repeat_note + " (WAIT read as seconds)",
                               {"max": count, "delayMs": delay_ms})
        if mode == "next" and block_level:
            def make(st: dict[str, Any]) -> list[dict[str, Any]]:
                inner = [self.retry_stmt(st, ep, ["*"], *repeat)] if repeat is not None else [st]
                return [self.stmt("try", ep, action, body=inner, catch=copy.deepcopy(catch_arms))]
            stmts = self.wrap_leaves(protected, make)
            note = "NEXT ACTION: each action of the block is protected on its own; the handler body runs once per failing action"
        else:
            inner_body = self.repeat_inner(protected, ep, repeat, block_level) if repeat is not None else protected
            stmts = [self.stmt("try", ep, action, body=inner_body, catch=catch_arms)]
            note = ("go to end of block: the block is left after the handler body" if block_level
                    else "continue with the next action after the handler body")
        self.report.item(ep, action, kind, "approximated", "try",
                         notes=[*notes, note] + ([repeat_note] if repeat_note else []))
        return stmts

    def repeat_inner(self, protected: list[dict[str, Any]], ep: str, repeat: tuple[int, int],
                     block_level: bool) -> list[dict[str, Any]]:
        """The protected statements with an `ON ERROR REPEAT` retry around them (per action for a
        block, like `REPEAT ACTION`)."""
        if block_level:
            return self.wrap_leaves(protected, lambda st: [self.retry_stmt(st, ep, ["*"], *repeat)])
        if len(protected) != 1 or protected[0]["kind"] not in self.LEAF_KINDS or \
                str(protected[0].get("into", "")).startswith("_cond"):
            raise Unsupported("ON ERROR REPEAT on a statement that is not a single action")
        return [self.retry_stmt(protected[0], ep, ["*"], *repeat)]

    def repeat_only(self, oe: OnErrorNode, guarded: Any, protected: list[dict[str, Any]], ep: str,
                    count: int, delay_ms: int) -> list[dict[str, Any]]:
        """`ON ERROR REPEAT n TIMES WAIT m` with no `ON ERROR` arms: a retry with the count and
        interval from the source (recorded like the `REPEAT ACTION` approximation)."""
        rh = oe.arms[0][0]
        rname = "ON BLOCK ERROR REPEAT" if isinstance(rh, OnErrorRepeatRecord) and rh.block else "ON ERROR REPEAT"
        inner = self.repeat_inner(protected, ep, (count, delay_ms), isinstance(guarded, BlockNode))
        scope = "every action of the block is repeated on its own" if isinstance(guarded, BlockNode) \
            else "the failing action is repeated"
        self.report.assume("on-error-repeat", ep,
                           f"{rname} {count} TIMES WAIT {delay_ms // 1000}: taken as max {count} "
                           f"attempts in total, {delay_ms} ms apart (WAIT read as seconds)",
                           {"max": count, "delayMs": delay_ms})
        kind, action = self.classify(oe)
        self.report.item(ep, action, kind, "approximated", "retry", notes=[
            MAYBE_AFTER_EFFECT_NOTE,
            f"REPEAT {count} TIMES taken as the total number of attempts",
            f"WAIT {delay_ms // 1000} taken as seconds",
            scope, "after the attempts are used up the error propagates"])
        return inner

    def retry_stmt(self, st: dict[str, Any], ep: str, codes: list[str], max: int | None = None,
                   delay_ms: int | None = None) -> dict[str, Any]:
        on = ["*"] if "*" in codes else list(dict.fromkeys(codes))
        action = "ON ERROR REPEAT" if max is not None else "REPEAT ACTION"
        return self.stmt("retry", ep, action, max=self.cfg.repeat_max if max is None else max,
                         delayMs=self.cfg.repeat_delay_ms if delay_ms is None else delay_ms,
                         on=on, body=[st])


def convert_text(text: str, file: str, cfg: Config | None = None) -> tuple[dict[str, Any], dict[str, Any]]:
    return PadConverter(file, cfg).convert(text)


def convert_file(path: str | Path, cfg: Config | None = None) -> tuple[dict[str, Any], dict[str, Any]]:
    p = Path(path)
    return convert_text(p.read_text(encoding="utf-8"), p.name, cfg)


def convert_text_with_selectors(text: str, file: str, cfg: Config | None = None
                                ) -> tuple[dict[str, Any], dict[str, Any], dict[str, Any] | None]:
    """Like ``convert_text``, plus the selectors file (None when the flow text has no expressible UI selector)."""
    c = PadConverter(file, cfg)
    program, report = c.convert(text)
    return program, report, c.selectors


def convert_file_with_selectors(path: str | Path, cfg: Config | None = None
                                ) -> tuple[dict[str, Any], dict[str, Any], dict[str, Any] | None]:
    p = Path(path)
    return convert_text_with_selectors(p.read_text(encoding="utf-8"), p.name, cfg)


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="pad2flow", description="Convert a Power Automate Desktop flow (clipboard DSL text) to a flow program.")
    ap.add_argument("input")
    ap.add_argument("-o", "--output", required=True, help="program JSON to write")
    ap.add_argument("--report", required=True, help="conversion report JSON to write")
    ap.add_argument("--loop-max", type=loop_max_arg, default=DEFAULT_LOOP_MAX, help="max iterations for loops without a literal count (default %(default)s)")
    ap.add_argument("--repeat-max", type=int_range_arg(1, MAX_RETRY_MAX), default=3,
                    help=f"attempts for REPEAT ACTION, 1..{MAX_RETRY_MAX} (default %(default)s)")
    ap.add_argument("--repeat-delay-ms", type=int_range_arg(0, MAX_RETRY_DELAY_MS), default=1000,
                    help=f"delay between REPEAT ACTION attempts in ms, 0..{MAX_RETRY_DELAY_MS} (default %(default)s)")
    ap.add_argument("--local-time-zone", default="UTC")
    ap.add_argument("--selectors", help="selectors JSON to write when the flow text has a control repository "
                    "(default: next to the program, <program stem>.selectors.json)")
    a = ap.parse_args(argv)
    cfg = Config(a.loop_max, a.repeat_max, a.repeat_delay_ms, a.local_time_zone)
    program, report, selectors = convert_file_with_selectors(a.input, cfg)
    Path(a.output).write_text(dumps(program), encoding="utf-8")
    if selectors is not None:
        out = Path(a.selectors) if a.selectors else Path(a.output).with_suffix(".selectors.json")
        out.write_text(dumps(selectors), encoding="utf-8")
    Path(a.report).write_text(dumps(report), encoding="utf-8")
    s = report["summary"]
    print(f"{report['source']['file']}: {s['converted']} converted, {s['approximated']} approximated, "
          f"{s['unsupported']} unsupported, {s['ignored']} ignored", file=sys.stderr)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
