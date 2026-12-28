"""Shared traversal for Python and flow conversion of UiPath scopes."""
import dataclasses

from .types import ClearRangeXNode, ExcelApplicationCardNode, Node, ReadRangeXNode, UnknownActivityNode, WriteRangeXNode


def iter_descendants(nodes: list[Node], opaque: tuple[type, ...] = (UnknownActivityNode,)):
    """`nodes` とその子孫を、dataclass のフィールドを総当たりして文書の順に返す。入れ物の種類を
    並べないので新しい入れ物も見落とさない。Flowchart は循環しうるので id で 1 回にする。"""
    seen: set[int] = set()
    stack: list[object] = list(reversed(nodes))
    while stack:
        obj = stack.pop()
        if id(obj) in seen:
            continue
        seen.add(id(obj))
        yield obj
        if isinstance(obj, opaque):
            continue
        if isinstance(obj, (list, tuple)):
            stack.extend(reversed(obj))
        elif isinstance(obj, dict):
            stack.extend(reversed(list(obj.values())))
        elif dataclasses.is_dataclass(obj) and not isinstance(obj, type):
            stack.extend(reversed([getattr(obj, f.name) for f in dataclasses.fields(obj)]))


def modern_excel_issue(nodes: list[Node], *, flow: bool = False) -> str | None:
    for obj in iter_descendants(nodes):
        if isinstance(obj, ExcelApplicationCardNode) and obj.reason:
            return f"Use Excel File {obj.reason}"
        if isinstance(obj, UnknownActivityNode) and "UiPath.Excel.Activities" in obj.tag:
            return obj.reason or f"unsupported Modern Excel activity {obj.tag.rsplit('}', 1)[-1]}"
        if flow and isinstance(obj, ReadRangeXNode) and obj.visible_only:
            return "ReadRangeX VisibleOnly requires hidden-row filtering unavailable in excelReadRange"
        if flow and isinstance(obj, (WriteRangeXNode, ClearRangeXNode)):
            return f"{type(obj).__name__[:-4]} has no flow equivalent (Excel used-range semantics)"
    return None
